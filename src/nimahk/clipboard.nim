## Synchronous Windows clipboard text access and change detection.

import std/[options, os]
import winim/lean
import ./waits

export options, waits.Duration, waits.initDuration

type
  ClipboardOwner* = HWND
  ClipboardSequence* = distinct uint32
  ClipboardTimeoutError* = object of OSError
  ClipboardTextSnapshot* = object
    ## A text-only snapshot for the current window station.
    text*: Option[string]
    sequence*: ClipboardSequence
  ClipboardTextTransform* = proc(text: string): string {.closure.}

const defaultClipboardTimeout* = initDuration(milliseconds = 250)

proc `==`*(a, b: ClipboardSequence): bool {.borrow.}

proc clipboardSequence*(): ClipboardSequence =
  ## Capture an opaque sequence from the current window station without
  ## opening the clipboard. Windows can return zero when access is unavailable.
  ClipboardSequence(cast[uint32](GetClipboardSequenceNumber()))

proc waitForChange*(since: ClipboardSequence;
                    timeout = defaultClipboardTimeout): Option[ClipboardSequence] =
  ## Return the first observed sequence different from since, or none on timeout.
  ## A zero timeout checks once. This polls without opening the clipboard or
  ## pumping messages. Compare snapshots from the same window station.
  var observed: ClipboardSequence
  let changed = waitUntil(proc(): bool =
    observed = clipboardSequence()
    observed != since
  , timeout)
  if changed: some(observed)
  else: none(ClipboardSequence)

proc openClipboardWithTimeout(owner: HWND; timeout: Duration) =
  var lastError: OSErrorCode
  let opened = waitUntil(proc(): bool =
    if OpenClipboard(owner) != 0:
      return true
    lastError = osLastError()
    false
  , timeout)
  if not opened:
    var error = newException(ClipboardTimeoutError, "OpenClipboard timed out")
    error.errorCode = int32(lastError)
    raise error

proc requireClipboardOwner(owner: ClipboardOwner) =
  if owner == 0 or GetWindowThreadProcessId(owner, nil) != GetCurrentThreadId():
    raise newException(ValueError, "Expected a clipboard owner on the calling thread")

proc createClipboardOwner(): ClipboardOwner =
  var windowClass = [WCHAR('S'), WCHAR('T'), WCHAR('A'), WCHAR('T'),
                     WCHAR('I'), WCHAR('C'), WCHAR(0)]
  result = CreateWindowExW(0, addr windowClass[0], nil, 0, 0, 0, 0, 0,
                           HWND_MESSAGE, 0, GetModuleHandleW(nil), nil)
  if result == 0:
    raiseOSError(osLastError(), "CreateWindowExW")

proc clear*(owner: ClipboardOwner; timeout = defaultClipboardTimeout) =
  ## Empty all clipboard formats. The owner must be a live window on the
  ## calling thread.
  requireClipboardOwner(owner)
  openClipboardWithTimeout(owner, timeout)
  defer: discard CloseClipboard()
  if EmptyClipboard() == 0:
    raiseOSError(osLastError(), "EmptyClipboard")

proc clear*(timeout = defaultClipboardTimeout) =
  ## Empty all formats using a temporary message-only owner.
  let owner = createClipboardOwner()
  defer: discard DestroyWindow(owner)
  clear(owner, timeout)

proc readOpenText(): Option[string] =
  if IsClipboardFormatAvailable(CF_UNICODETEXT) == 0:
    return none(string)

  let memory = GetClipboardData(CF_UNICODETEXT)
  if memory == 0:
    raiseOSError(osLastError(), "GetClipboardData")
  let bytes = GlobalSize(memory)
  if bytes == 0:
    raiseOSError(osLastError(), "GlobalSize")

  let locked = GlobalLock(memory)
  if locked == nil:
    raiseOSError(osLastError(), "GlobalLock")
  defer: discard GlobalUnlock(memory)

  # GlobalSize bounds the pointer reads, including for malformed clipboard data.
  let units = cast[ptr UncheckedArray[WCHAR]](locked)
  let limit = int(min(bytes div SIZE_T(sizeof(WCHAR)), SIZE_T(high(int32))))
  var length = 0
  while length < limit and units[length] != 0:
    inc length
  if length == limit:
    raise newException(OSError, "Clipboard Unicode text has no supported terminator")
  if length == 0:
    return some("")

  let wide = cast[LPCWCH](locked)
  let size = WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, wide,
                                 int32(length), nil, 0, nil, nil)
  if size == 0:
    raiseOSError(osLastError(), "WideCharToMultiByte")
  var value = newString(size)
  if WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, wide, int32(length),
                         cast[LPSTR](addr value[0]), size, nil, nil) == 0:
    raiseOSError(osLastError(), "WideCharToMultiByte")
  some(value)

proc getText*(timeout = defaultClipboardTimeout): Option[string] =
  ## Read UTF-8 text. None means no Unicode text format is available.
  ## Invalid clipboard data and Win32 failures raise OSError.
  openClipboardWithTimeout(0, timeout)
  defer: discard CloseClipboard()
  readOpenText()

proc requireClipboardSequence(): ClipboardSequence =
  result = clipboardSequence()
  if uint32(result) == 0:
    raise newException(OSError, "Clipboard sequence is unavailable")

proc snapshotText*(timeout = defaultClipboardTimeout): ClipboardTextSnapshot =
  ## Capture text and sequence under the same open. Capture the sequence
  ## after reading because delayed text may be rendered during the read.
  ## None in the text field means the Unicode text format is unavailable.
  openClipboardWithTimeout(0, timeout)
  defer: discard CloseClipboard()
  result.text = readOpenText()
  result.sequence = requireClipboardSequence()

proc prepareText(text: string): HGLOBAL =
  if '\0' in text or text.len > int(high(int32)):
    raise newException(ValueError, "Expected clipboard text without NUL within the Win32 length limit")

  var length: int32
  if text.len != 0:
    length = MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS,
                                 cast[LPCCH](text.cstring),
                                 int32(text.len), nil, 0)
    if length == 0:
      raiseOSError(osLastError(), "MultiByteToWideChar")

  let bytes = (SIZE_T(length) + 1) * SIZE_T(sizeof(WCHAR))
  result = GlobalAlloc(GMEM_MOVEABLE or GMEM_ZEROINIT, bytes)
  if result == 0:
    raiseOSError(osLastError(), "GlobalAlloc")

  try:
    if length != 0:
      let locked = GlobalLock(result)
      if locked == nil:
        raiseOSError(osLastError(), "GlobalLock")
      defer: discard GlobalUnlock(result)
      if MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS,
                             cast[LPCCH](text.cstring),
                             int32(text.len), cast[LPWSTR](locked), length) == 0:
        raiseOSError(osLastError(), "MultiByteToWideChar")
  except CatchableError:
    discard GlobalFree(result)
    raise

proc replaceText(text: Option[string]; owner: ClipboardOwner; timeout: Duration;
                 expected: Option[ClipboardSequence]): Option[ClipboardSequence] =
  requireClipboardOwner(owner)
  var memory = if text.isSome: prepareText(text.get()) else: HGLOBAL(0)
  defer:
    if memory != 0:
      discard GlobalFree(memory)

  openClipboardWithTimeout(owner, timeout)
  defer: discard CloseClipboard()
  if expected.isSome and requireClipboardSequence() != expected.get():
    return none(ClipboardSequence)
  if EmptyClipboard() == 0:
    raiseOSError(osLastError(), "EmptyClipboard")
  if memory != 0:
    if SetClipboardData(CF_UNICODETEXT, memory) == 0:
      raiseOSError(osLastError(), "SetClipboardData")
    memory = 0  # Windows owns the allocation after SetClipboardData succeeds.
  if expected.isSome:
    result = some(requireClipboardSequence())

proc setText*(text: string; owner: ClipboardOwner;
              timeout = defaultClipboardTimeout) =
  ## Replace clipboard contents with UTF-8 text. The owner must be a live
  ## window on the calling thread. A failure after EmptyClipboard can leave
  ## the clipboard empty.
  discard replaceText(some(text), owner, timeout, none(ClipboardSequence))

proc setText*(text: string; timeout = defaultClipboardTimeout) =
  ## Use a temporary message-only owner for callers without a window.
  let owner = createClipboardOwner()
  defer: discard DestroyWindow(owner)
  setText(text, owner, timeout)

proc replaceTextIfUnchanged*(text: string; expected: ClipboardSequence;
                             owner: ClipboardOwner;
                             timeout = defaultClipboardTimeout): Option[ClipboardSequence] =
  ## Replace all clipboard formats with Unicode text if the sequence matches.
  ## Use a sequence from the current window station. None means a conflict.
  ## The resulting sequence is captured before releasing the clipboard.
  ## A failure after emptying may leave the clipboard empty.
  replaceText(some(text), owner, timeout, some(expected))

proc replaceTextIfUnchanged*(text: string; expected: ClipboardSequence;
                             timeout = defaultClipboardTimeout): Option[ClipboardSequence] =
  let owner = createClipboardOwner()
  defer: discard DestroyWindow(owner)
  replaceTextIfUnchanged(text, expected, owner, timeout)

proc restoreTextIfUnchanged*(snapshot: ClipboardTextSnapshot; expected: ClipboardSequence;
                             owner: ClipboardOwner; timeout = defaultClipboardTimeout): bool =
  ## Replace all current formats with the snapshot's Unicode text, or empty
  ## the clipboard if the snapshot has no text. Use your write's sequence
  ## from the same window station. False means the sequence has changed.
  replaceText(snapshot.text, owner, timeout, some(expected)).isSome

proc restoreTextIfUnchanged*(snapshot: ClipboardTextSnapshot; expected: ClipboardSequence;
                             timeout = defaultClipboardTimeout): bool =
  let owner = createClipboardOwner()
  defer: discard DestroyWindow(owner)
  restoreTextIfUnchanged(snapshot, expected, owner, timeout)

proc transformTextIfUnchanged*(transform: ClipboardTextTransform; owner: ClipboardOwner;
                               timeout = defaultClipboardTimeout): Option[ClipboardSequence] =
  ## Call transform outside the open clipboard and replace all formats with
  ## Unicode text only if the sequence still matches. None means absent text
  ## or a conflict. The callback is called at most once, including for empty
  ## text. Timeout applies separately to each open.
  if transform == nil:
    raise newException(ValueError, "Expected a clipboard text transform")
  requireClipboardOwner(owner)
  let snapshot = snapshotText(timeout)
  if snapshot.text.isNone:
    return none(ClipboardSequence)
  replaceTextIfUnchanged(transform(snapshot.text.get()), snapshot.sequence, owner, timeout)

proc transformTextIfUnchanged*(transform: ClipboardTextTransform;
                               timeout = defaultClipboardTimeout): Option[ClipboardSequence] =
  let owner = createClipboardOwner()
  defer: discard DestroyWindow(owner)
  transformTextIfUnchanged(transform, owner, timeout)
