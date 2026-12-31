## Classic direct child control discovery and bounded edit and checkbox access.

import std/[options, os, strutils, times, unicode]
import winim/lean
import ./windows

export options, times.Duration, times.initDuration

type
  ControlInfo* = object
    handle*, parent*: WindowHandle
    className*: string
    id*: int32
    processId, threadId: DWORD
  ControlTimeoutError* = object of OSError
  ControlCheckState* = enum
    controlUnchecked, controlChecked, controlIndeterminate

const
  defaultControlTimeout* = initDuration(milliseconds = 250)
  maxControlTextUnits* = 65_536

proc readClassName(window: WindowHandle): string =
  var buffer: array[258, WCHAR]
  let copied = GetClassNameW(window, addr buffer[0], int32(buffer.len))
  if copied > 0:
    $cast[WideCString](addr buffer[0])
  else:
    ""

proc findChildControl*(parent: WindowHandle; className = "";
                       controlId = none(int32)): Option[ControlInfo] =
  ## Find the first matching immediate child of a live top-level window.
  ## An empty class or absent ID leaves that filter open. The returned handle
  ## is borrowed and can become invalid or be recycled after this call.
  if '\0' in className or validateUtf8(className) != -1:
    raise newException(ValueError, "Control class must be UTF-8 without NUL")
  if parent == 0 or IsWindow(parent) == 0 or GetAncestor(parent, GA_ROOT) != parent:
    return none(ControlInfo)

  var parentProcess: DWORD
  if GetWindowThreadProcessId(parent, addr parentProcess) == 0:
    return none(ControlInfo)
  let filter = newWideCString(className)
  var classFilter: LPCWSTR
  if className.len != 0:
    classFilter = filter
  var child: WindowHandle
  while true:
    child = FindWindowExW(parent, child, classFilter, nil)
    if child == 0:
      return none(ControlInfo)
    let id = GetDlgCtrlID(child)
    if controlId.isSome and controlId.get != id:
      continue
    var processId: DWORD
    let threadId = GetWindowThreadProcessId(child, addr processId)
    let actualClass = readClassName(child)
    if processId == parentProcess and threadId != 0 and actualClass.len != 0 and
        GetAncestor(child, GA_PARENT) == parent:
      return some(ControlInfo(handle: child, parent: parent,
        className: actualClass, id: id, processId: processId, threadId: threadId))

proc checkControl(control: ControlInfo; expectedClass: string) =
  var processId: DWORD
  let threadId = GetWindowThreadProcessId(control.handle, addr processId)
  if threadId == 0 or threadId != control.threadId or processId != control.processId or
      GetAncestor(control.handle, GA_PARENT) != control.parent or
      GetDlgCtrlID(control.handle) != control.id or
      readClassName(control.handle) != control.className:
    raise newException(ValueError, "Classic control snapshot no longer matches its window")
  # Keep bounded sends cross-process. Edit messages can also carry caller
  # buffers that a same-process window procedure could access after timeout.
  if processId == GetCurrentProcessId() or threadId == GetCurrentThreadId() or
      cmpIgnoreCase(control.className, expectedClass) != 0:
    raise newException(ValueError, "Expected a standard " & expectedClass &
      " control in another process")

proc controlStyle(control: ControlInfo): LONG_PTR =
  SetLastError(0)
  result = GetWindowLongPtrW(control.handle, GWL_STYLE)
  if result == 0 and osLastError().int != 0:
    raiseOSError(osLastError(), "GetWindowLongPtrW(control style)")

proc checkEdit(control: ControlInfo) =
  checkControl(control, "Edit")
  if IsWindowUnicode(control.handle) == 0:
    raise newException(ValueError, "Expected a Unicode Edit control in another process")
  if (controlStyle(control) and ES_PASSWORD) != 0:
    raise newException(ValueError, "Password control text is unavailable")

proc timeoutMilliseconds(timeout: Duration): UINT =
  if timeout <= initDuration() or timeout > initDuration(seconds = 60):
    raise newException(ValueError, "Control timeout must be positive and at most 60 seconds")
  var milliseconds = timeout.inMilliseconds
  if timeout > initDuration(milliseconds = milliseconds):
    inc milliseconds
  UINT(milliseconds)

proc sendControlMessage(control: ControlInfo; message: UINT; wParam: WPARAM;
                        lParam: LPARAM; milliseconds: UINT): DWORD_PTR =
  SetLastError(0)
  if SendMessageTimeoutW(control.handle, message, wParam, lParam,
      UINT(SMTO_BLOCK or SMTO_ABORTIFHUNG or SMTO_ERRORONEXIT),
      milliseconds, addr result) == 0:
    let code = osLastError()
    if code.int == ERROR_TIMEOUT:
      var error = newException(ControlTimeoutError, "Control message timed out")
      error.errorCode = int32(code)
      raise error
    if code.int == 0:
      raise newException(OSError, "Control message failed without a Windows error code")
    raiseOSError(code, "SendMessageTimeoutW(control)")

proc getControlText*(control: ControlInfo; timeout = defaultControlTimeout): string =
  ## Read a standard Unicode Edit in another process via WM_GETTEXT. Up to
  ## maxControlTextUnits UTF-16 units are supported. The timeout applies to
  ## each system message; password controls are refused.
  let milliseconds = timeoutMilliseconds(timeout)
  checkEdit(control)
  if sendControlMessage(control, EM_GETPASSWORDCHAR, 0, 0, milliseconds) != 0:
    raise newException(ValueError, "Password control text is unavailable")
  checkEdit(control)
  var buffer = newSeq[WCHAR](maxControlTextUnits + 2)
  let copied = sendControlMessage(control, WM_GETTEXT, WPARAM(buffer.len),
    cast[LPARAM](addr buffer[0]), milliseconds)
  if copied < 0 or copied > DWORD_PTR(maxControlTextUnits):
    raise newException(ValueError, "Control text exceeds the supported UTF-16 length")
  if copied == 0:
    return ""
  let source = cast[LPCWCH](addr buffer[0])
  let bytes = WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, source,
    int32(copied), nil, 0, nil, nil)
  if bytes == 0:
    raiseOSError(osLastError(), "WideCharToMultiByte(control text)")
  result = newString(bytes)
  if WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, source, int32(copied),
      cast[LPSTR](addr result[0]), bytes, nil, nil) == 0:
    raiseOSError(osLastError(), "WideCharToMultiByte(control text)")

proc setControlText*(control: ControlInfo; text: string;
                     timeout = defaultControlTimeout) =
  ## Replace text in a standard Unicode Edit in another process via WM_SETTEXT.
  ## Validate the intended target before calling. A timeout does not guarantee
  ## the target left its text unchanged. An unsuccessful edit raises OSError.
  let milliseconds = timeoutMilliseconds(timeout)
  if text.len > maxControlTextUnits * 3 or '\0' in text or validateUtf8(text) != -1:
    raise newException(ValueError, "Control text must be bounded UTF-8 without NUL")
  let wide = newWideCString(text)
  if wide.len > maxControlTextUnits:
    raise newException(ValueError, "Control text exceeds the supported UTF-16 length")
  checkEdit(control)
  if sendControlMessage(control, EM_GETPASSWORDCHAR, 0, 0, milliseconds) != 0:
    raise newException(ValueError, "Password control text is unavailable")
  checkEdit(control)
  let buffer: LPCWSTR = wide
  if sendControlMessage(control, WM_SETTEXT, 0, cast[LPARAM](buffer), milliseconds) == 0:
    raise newException(OSError, "Edit control rejected WM_SETTEXT")

proc checkBoxIsThreeState(control: ControlInfo): bool =
  checkControl(control, "Button")
  case controlStyle(control) and BS_TYPEMASK
  of BS_CHECKBOX, BS_AUTOCHECKBOX: false
  of BS_3STATE, BS_AUTO3STATE: true
  else: raise newException(ValueError, "Expected a standard checkbox")

proc getControlCheckState*(control: ControlInfo;
                           timeout = defaultControlTimeout): ControlCheckState =
  ## Read the state of a standard two-state or three-state checkbox in another
  ## process. A native response outside the supported states raises OSError.
  let milliseconds = timeoutMilliseconds(timeout)
  let threeState = checkBoxIsThreeState(control)
  case sendControlMessage(control, BM_GETCHECK, 0, 0, milliseconds)
  of BST_UNCHECKED: return controlUnchecked
  of BST_CHECKED: return controlChecked
  of BST_INDETERMINATE:
    if threeState:
      return controlIndeterminate
  else: discard
  raise newException(OSError, "Checkbox returned an unexpected check state")

proc setControlCheckState*(control: ControlInfo; state: ControlCheckState;
                           timeout = defaultControlTimeout) =
  ## Request a check state through BM_SETCHECK without moving focus or sending
  ## a click notification. Verify the resulting state when needed. The target
  ## can change independently or process the request after a timeout.
  let milliseconds = timeoutMilliseconds(timeout)
  let threeState = checkBoxIsThreeState(control)
  if state == controlIndeterminate and not threeState:
    raise newException(ValueError, "Indeterminate state requires a three-state checkbox")
  const nativeStates: array[ControlCheckState, WPARAM] =
    [WPARAM(BST_UNCHECKED), WPARAM(BST_CHECKED), WPARAM(BST_INDETERMINATE)]
  discard sendControlMessage(control, BM_SETCHECK, nativeStates[state], 0, milliseconds)
