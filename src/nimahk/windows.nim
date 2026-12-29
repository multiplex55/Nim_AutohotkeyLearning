## Top-level window discovery and state changes.


import std/[options, os, times]
import ./waits
export options

import winim/lean
import winim/winstr

const titleBufferLen = 512
# Leave room to distinguish a maximum-length class name from truncation.
const classBufferLen = 258

type
  WindowHandle* = HWND
  WindowRect* = object
    x*, y*, width*, height*: int
  WindowInfo* = object
    handle*: WindowHandle
    title*: string
    rect*: WindowRect

  LayeredAttributes = object
    color: COLORREF
    alpha: BYTE
    flags: DWORD
  WindowOpacityChange* = ref object
    window: WindowHandle
    processId, threadId: DWORD
    wasLayered, restored: bool
    original, applied: LayeredAttributes

  WindowPollingOptions* = object
    ##
    ## Controls how aggressively helper functions (like `winWait`) poll for
    ## windows. Use this to throttle repeated enumeration in tight loops and
    ## avoid unnecessary CPU usage.
    pollInterval*: Duration   ## Time to sleep between polls
    debounce*: Duration       ## Minimum spacing between polls

  EnumContext = object
    includeUntitled: bool
    acc: ptr seq[WindowInfo]
    titleBuf: ptr array[titleBufferLen, WCHAR]

const defaultWindowPolling* = WindowPollingOptions(
  pollInterval: initDuration(milliseconds = 100),
  debounce: initDuration(milliseconds = 0)
)

proc readTitleWithBuffer(hwnd: WindowHandle; buf: var array[titleBufferLen, WCHAR]): string =
  ## Read the title of a window using a reusable buffer to avoid repeated
  ## allocations when enumerating many windows.
  if hwnd == 0 or IsWindow(hwnd) == 0:
    return ""

  let copied = GetWindowText(hwnd, cast[LPWSTR](addr buf[0]), titleBufferLen.int32)
  if copied <= 0:
    return ""

  if copied < titleBufferLen:
    buf[copied] = WCHAR(0)
  $cast[LPWSTR](addr buf[0])

proc readTitle(hwnd: WindowHandle): string =
  var buf: array[titleBufferLen, WCHAR]
  result = readTitleWithBuffer(hwnd, buf)

proc toRect(r: RECT): WindowRect =
  WindowRect(
    x: int(r.left),
    y: int(r.top),
    width: int(r.right - r.left),
    height: int(r.bottom - r.top)
  )

proc windowInfoWithBuffer(hwnd: WindowHandle; buf: var array[titleBufferLen, WCHAR]): Option[WindowInfo] =
  if hwnd == 0 or IsWindow(hwnd) == 0:
    return none(WindowInfo)
  var r: RECT
  if GetWindowRect(hwnd, addr r) == 0:
    return none(WindowInfo)
  some(WindowInfo(handle: hwnd, title: readTitleWithBuffer(hwnd, buf), rect: toRect(r)))

proc windowInfo*(hwnd: WindowHandle): Option[WindowInfo] =
  var buf: array[titleBufferLen, WCHAR]
  result = windowInfoWithBuffer(hwnd, buf)

proc listWindows*(includeUntitled = false): seq[WindowInfo] =
  proc enumProc(hwnd: HWND, l: LPARAM): WINBOOL {.stdcall.} =
    if IsWindowVisible(hwnd) == 0:
      return 1

    let ctx = cast[ptr EnumContext](l)
    let title = readTitleWithBuffer(hwnd, ctx.titleBuf[])
    if not ctx.includeUntitled and title.len == 0:
      return 1

    var r: RECT
    if GetWindowRect(hwnd, addr r) != 0:
      ctx.acc[].add(WindowInfo(
        handle: hwnd,
        title: title,
        rect: toRect(r)
      ))
    1

  var acc: seq[WindowInfo]
  var titleBuf: array[titleBufferLen, WCHAR]
  var ctx = EnumContext(includeUntitled: includeUntitled, acc: addr acc, titleBuf: addr titleBuf)
  discard EnumWindows(enumProc, cast[LPARAM](addr ctx))
  acc

proc findWindowByTitle*(title: string): Option[WindowInfo] =
  for win in listWindows(includeUntitled = true):
    if win.title == title:
      return some(win)
  none(WindowInfo)

proc findWindowByClass*(className: string): Option[WindowInfo] =
  ## Return the first visible top-level window with this exact class name.
  ## Matching is case sensitive and includes windows without a title.
  if className.len == 0:
    return none(WindowInfo)
  var buf: array[classBufferLen, WCHAR]
  for win in listWindows(includeUntitled = true):
    let copied = GetClassNameW(win.handle, addr buf[0], classBufferLen.int32)
    if copied > 0 and copied < classBufferLen - 1:
      buf[copied] = WCHAR(0)
      if $cast[LPWSTR](addr buf[0]) == className:
        return some(win)
  none(WindowInfo)

proc findWindowByProcessId*(pid: int): Option[WindowInfo] =
  ## Return the first visible top-level window owned by this current PID.
  ## PIDs and returned window handles can be reused by Windows.
  if pid <= 0 or pid > int(high(uint32)):
    return none(WindowInfo)
  for win in listWindows(includeUntitled = true):
    var ownerPid: DWORD
    if GetWindowThreadProcessId(win.handle, addr ownerPid) != 0 and
        cast[uint32](ownerPid) == uint32(pid):
      return some(win)
  none(WindowInfo)

proc findWindowByHandle*(hwnd: WindowHandle): Option[WindowInfo] =
  windowInfo(hwnd)

proc activateWindow*(hwnd: WindowHandle): bool =
  if hwnd == 0 or IsWindow(hwnd) == 0:
    return false
  SetForegroundWindow(hwnd) != 0

proc setWindowVisible*(hwnd: WindowHandle; visible: bool): bool =
  ## Show or hide a window without requesting activation. Return Win32 success.
  if hwnd == 0 or IsWindow(hwnd) == 0:
    return false
  let visibility = if visible: SWP_SHOWWINDOW else: SWP_HIDEWINDOW
  SetWindowPos(hwnd, 0, 0, 0, 0, 0,
    UINT(SWP_NOMOVE or SWP_NOSIZE or SWP_NOZORDER or SWP_NOACTIVATE or visibility)) != 0

proc setWindowTopmost*(hwnd: WindowHandle; topmost: bool): bool =
  ## Change the window's topmost state without requesting activation.
  ## Return Win32 success.
  if hwnd == 0 or IsWindow(hwnd) == 0:
    return false
  let order = if topmost: HWND_TOPMOST else: HWND_NOTOPMOST
  SetWindowPos(hwnd, order, 0, 0, 0, 0,
    UINT(SWP_NOMOVE or SWP_NOSIZE or SWP_NOACTIVATE or SWP_NOOWNERZORDER)) != 0

proc extendedStyle(hwnd: WindowHandle): LONG_PTR =
  SetLastError(0)
  result = GetWindowLongPtrW(hwnd, GWL_EXSTYLE)
  if result == 0 and GetLastError() != 0:
    raiseOSError(osLastError(), "GetWindowLongPtrW(GWL_EXSTYLE)")

proc setExtendedStyle(hwnd: WindowHandle; style: LONG_PTR) =
  SetLastError(0)
  if SetWindowLongPtrW(hwnd, GWL_EXSTYLE, style) == 0 and GetLastError() != 0:
    raiseOSError(osLastError(), "SetWindowLongPtrW(GWL_EXSTYLE)")

proc layeredAttributes(hwnd: WindowHandle): LayeredAttributes =
  SetLastError(0)
  if GetLayeredWindowAttributes(hwnd, addr result.color, addr result.alpha,
                                addr result.flags) == 0:
    raiseOSError(osLastError(), "GetLayeredWindowAttributes (unsupported or inaccessible layered state)")

proc setLayeredAttributes(hwnd: WindowHandle; attributes: LayeredAttributes) =
  if SetLayeredWindowAttributes(hwnd, attributes.color, attributes.alpha,
                                attributes.flags) == 0:
    raiseOSError(osLastError(), "SetLayeredWindowAttributes")

proc sameWindow(change: WindowOpacityChange): bool =
  var pid: DWORD
  let thread = GetWindowThreadProcessId(change.window, addr pid)
  thread == change.threadId and pid == change.processId

proc setWindowOpacity*(hwnd: WindowHandle; alpha: uint8): WindowOpacityChange =
  ## Set constant opacity (0 transparent, 255 opaque) on a borrowed HWND.
  ## Keep the returned change to explicitly restore the preceding state.
  ## Existing constant attributes and color keys are preserved for restoration.
  ## Per-pixel or uninitialized layered windows raise OSError before mutation.
  ## Invalid handles raise ValueError. Windows failures raise OSError.
  ## Callers must coordinate changes and keep the original window alive.
  var pid: DWORD
  let thread = GetWindowThreadProcessId(hwnd, addr pid)
  if thread == 0:
    raise newException(ValueError, "Expected a valid window handle")
  let style = extendedStyle(hwnd)
  let wasLayered = (style and WS_EX_LAYERED) != 0
  result = WindowOpacityChange(window: hwnd, processId: pid, threadId: thread,
                               wasLayered: wasLayered)
  if wasLayered:
    result.original = layeredAttributes(hwnd)
    if result.original.flags == 0 or
        (result.original.flags and not DWORD(LWA_ALPHA or LWA_COLORKEY)) != 0:
      raise newException(OSError, "Unsupported layered-window attributes")
  result.applied = result.original
  result.applied.flags = result.applied.flags or LWA_ALPHA
  result.applied.alpha = alpha

  if not result.sameWindow():
    raise newException(ValueError, "Window identity changed before setting opacity")
  if not wasLayered:
    setExtendedStyle(hwnd, style or WS_EX_LAYERED)
  try:
    setLayeredAttributes(hwnd, result.applied)
  except OSError as error:
    if not wasLayered and result.sameWindow():
      try:
        setExtendedStyle(hwnd, extendedStyle(hwnd) and not LONG_PTR(WS_EX_LAYERED))
      except OSError as rollback:
        error.msg.add(" (could not roll back the layered style: " & rollback.msg & ")")
    raise error

proc restoreWindowOpacity*(change: WindowOpacityChange): bool =
  ## Restore a change once, preserving unrelated extended style bits.
  ## Return false if the change is nil, already restored, or no longer matches
  ## the original window and the applied opacity attributes. Windows failures
  ## raise OSError. Identity and attributes are checked, not locked. Use changes
  ## in reverse order on the same window and coordinate access with its owner.
  if change == nil or change.restored or not change.sameWindow():
    return false
  let style = extendedStyle(change.window)
  if (style and WS_EX_LAYERED) == 0:
    return false
  let current = layeredAttributes(change.window)
  if current.flags != change.applied.flags or current.alpha != change.applied.alpha or
      ((current.flags and LWA_COLORKEY) != 0 and current.color != change.applied.color) or
      not change.sameWindow():
    return false
  if change.wasLayered:
    setLayeredAttributes(change.window, change.original)
  else:
    setExtendedStyle(change.window, style and not LONG_PTR(WS_EX_LAYERED))
    discard RedrawWindow(change.window, nil, 0, RDW_INVALIDATE or RDW_FRAME or RDW_ALLCHILDREN)
  change.restored = true
  true

proc moveResizeWindow*(
  hwnd: WindowHandle,
  x, y, width, height: int,
  repaint = true
): bool =
  if hwnd == 0 or IsWindow(hwnd) == 0:
    return false
  MoveWindow(hwnd, x.int32, y.int32, width.int32, height.int32, repaint) != 0

proc winWait*(title: string; timeout: Duration = initDuration(seconds = 3);
              options: WindowPollingOptions = defaultWindowPolling): Option[WindowInfo] =
  var match: Option[WindowInfo]
  proc found(): bool =
    match = findWindowByTitle(title)
    match.isSome
  let interval = max(initDuration(milliseconds = 1), max(options.pollInterval, options.debounce))
  discard waitUntil(found, max(timeout, initDuration()), interval)
  match
