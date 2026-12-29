## Owner-thread Windows notification area support.

import std/os
import winim/lean
import winim/inc/[commctrl, shellapi]

type
  TrayEventKind* = enum
    trayActivate, trayContextMenu
  TrayEvent* = object
    kind*: TrayEventKind
    x*, y*: int32
  TrayCallback* = proc(event: TrayEvent) {.closure.}
  TrayMenuItem* = object
    label*: string
    action*: proc() {.closure.}
  TrayIcon* = ref object
    window: HWND
    image: HICON
    ownerThread: DWORD
    callback: TrayCallback
    polling, popupOpen: bool

const
  shellMessage = UINT(WM_APP + 1)
  receivedMessage = UINT(WM_APP + 2)
  menuWakeMessage = UINT(WM_APP + 3)
  iconId = UINT(1)

proc trayWindowProc(window: HWND; message: UINT; wParam: WPARAM; lParam: LPARAM;
                    subclassId: UINT_PTR; refData: DWORD_PTR): LRESULT {.stdcall.} =
  if message == shellMessage:
    # Sent notifications, including those handled inside the menu's own
    # message loop, must reach the polling loop rather than call user code.
    discard PostMessageW(window, receivedMessage, wParam, lParam)
    return 0
  if message == WM_NCDESTROY:
    discard RemoveWindowSubclass(window, trayWindowProc, subclassId)
  DefSubclassProc(window, message, wParam, lParam)

proc trayData(window: HWND): NOTIFYICONDATAW =
  NOTIFYICONDATAW(cbSize: DWORD(sizeof(NOTIFYICONDATAW)), hWnd: window, uID: iconId)

proc fillText(buffer: var openArray[WCHAR]; value, field: string) =
  if value.len >= buffer.len * 3 or '\0' in value:
    raise newException(ValueError, field & " contains NUL or exceeds its size limit")
  if MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, cast[LPCCH](value.cstring),
                        -1, addr buffer[0], int32(buffer.len)) == 0:
    let error = osLastError()
    if error.int in [ERROR_NO_UNICODE_TRANSLATION, ERROR_INSUFFICIENT_BUFFER]:
      raise newException(ValueError, field & " must fit as valid UTF-8")
    raiseOSError(error, "MultiByteToWideChar(" & field & ")")

proc requireOpen(icon: TrayIcon) =
  if icon == nil or icon.window == 0:
    raise newException(ValueError, "Expected an open tray icon")
  if icon.ownerThread != GetCurrentThreadId():
    raise newException(ValueError, "The tray icon belongs to another thread")

proc notifyShell(operation: DWORD; data: var NOTIFYICONDATAW; context: string) =
  SetLastError(0)
  if Shell_NotifyIconW(operation, addr data) == 0:
    raiseOSError(osLastError(), context)

proc openTrayIcon*(tooltip: string; onEvent: TrayCallback = nil;
                   image: HICON = 0): TrayIcon =
  ## Register a version-4 icon and copy the borrowed HICON. An omitted icon
  ## uses the standard application icon. Close on the calling thread before
  ## exit. Recreate the icon if Explorer restarts. Shell errors raise OSError.
  var data = trayData(0)
  fillText(data.szTip, tooltip, "Tray tooltip")
  let owned = TrayIcon(ownerThread: GetCurrentThreadId(), callback: onEvent)
  let source = if image == 0: LoadIconW(0, IDI_APPLICATION) else: image
  if source == 0:
    raiseOSError(osLastError(), "LoadIconW(tray)")
  let copied = CopyIcon(source)
  if copied == 0:
    raiseOSError(osLastError(), "CopyIcon(tray)")
  var keep = false
  defer:
    if not keep:
      discard DestroyIcon(copied)

  let windowClass = newWideCString("STATIC")
  let window = CreateWindowExW(0, windowClass, nil, WS_POPUP, 0, 0, 0, 0,
                                0, 0, GetModuleHandleW(nil), nil)
  if window == 0:
    raiseOSError(osLastError(), "CreateWindowExW(tray)")
  defer:
    if not keep:
      discard DestroyWindow(window)
  if SetWindowSubclass(window, trayWindowProc, UINT_PTR(1), 0) == 0:
    raiseOSError(osLastError(), "SetWindowSubclass(tray)")

  data.hWnd = window
  data.uFlags = DWORD(NIF_MESSAGE or NIF_ICON or NIF_TIP or NIF_SHOWTIP)
  data.uCallbackMessage = shellMessage
  data.hIcon = copied
  notifyShell(DWORD(NIM_ADD), data, "Shell_NotifyIconW(NIM_ADD)")
  var version = trayData(window)
  version.union1.uVersion = UINT(NOTIFYICON_VERSION_4)
  try:
    notifyShell(DWORD(NIM_SETVERSION), version, "Shell_NotifyIconW(NIM_SETVERSION)")
  except OSError:
    discard Shell_NotifyIconW(DWORD(NIM_DELETE), addr version)
    raise
  owned.window = window
  owned.image = copied
  keep = true
  owned

proc close*(icon: TrayIcon) =
  ## Delete the Shell icon and release the private window and copied image.
  ## Repeated close after successful cleanup does nothing.
  if icon == nil or (icon.window == 0 and icon.image == 0):
    return
  if icon.ownerThread != GetCurrentThreadId() or icon.popupOpen:
    raise newException(ValueError, "Close the tray icon on its owner thread outside a popup menu")

  var failure: ref OSError
  if icon.window != 0:
    var data = trayData(icon.window)
    try:
      notifyShell(DWORD(NIM_DELETE), data, "Shell_NotifyIconW(NIM_DELETE)")
    except OSError as error:
      failure = error
    if DestroyWindow(icon.window) == 0:
      if failure != nil:
        raise failure
      raiseOSError(osLastError(), "DestroyWindow(tray)")
    icon.window = 0
    icon.callback = nil
  if icon.image != 0:
    if DestroyIcon(icon.image) == 0:
      if failure != nil:
        raise failure
      raiseOSError(osLastError(), "DestroyIcon(tray)")
    icon.image = 0
  if failure != nil:
    raise failure

proc pollTrayEvents*(icon: TrayIcon; maxMessages = 32): int =
  ## Dispatch up to maxMessages private tray messages on the owner thread.
  ## Returns the number of callbacks called. Callback exceptions propagate.
  ## A nested poll returns zero. Keep callbacks short except for showTrayMenu.
  ## Call this as the consumer of the tray window's notification messages.
  ## Win32 may dispatch synchronous sent messages for other windows on this
  ## thread. The limit applies to the tray's posted messages and callbacks.
  icon.requireOpen()
  if maxMessages notin 1 .. 1024:
    raise newException(ValueError, "Expected a tray message limit from 1 to 1024")
  if icon.polling:
    return 0
  icon.polling = true
  defer: icon.polling = false
  var message: MSG
  # Let Win32 deliver sent Shell callbacks before draining the private posted
  # queue. The window procedure translates them without invoking user code.
  discard PeekMessageW(addr message, icon.window, shellMessage, menuWakeMessage,
                       PM_NOREMOVE or PM_QS_SENDMESSAGE)
  for _ in 0 ..< maxMessages:
    let window = icon.window
    if window == 0 or PeekMessageW(addr message, window, shellMessage, menuWakeMessage,
                                  PM_NOREMOVE or PM_QS_POSTMESSAGE) == 0 or
        message.message notin shellMessage .. menuWakeMessage:
      break
    if PeekMessageW(addr message, window, shellMessage, menuWakeMessage,
                    PM_REMOVE or PM_QS_POSTMESSAGE) == 0:
      break
    if message.message == WM_QUIT:
      PostQuitMessage(cast[int32](uint32(message.wParam and WPARAM(high(uint32)))))
      break
    if message.hwnd != window or message.message notin [shellMessage, receivedMessage] or
        UINT(HIWORD(message.lParam)) != iconId or icon.callback == nil:
      continue
    let eventCode = int(LOWORD(message.lParam))
    var kind: TrayEventKind
    case eventCode
    of NIN_SELECT, NIN_KEYSELECT: kind = trayActivate
    of WM_CONTEXTMENU: kind = trayContextMenu
    else: continue
    let callback = icon.callback
    callback(TrayEvent(kind: kind, x: int32(cast[int16](LOWORD(message.wParam))),
                       y: int32(cast[int16](HIWORD(message.wParam)))))
    inc result

proc showTrayMenu*(icon: TrayIcon; event: TrayEvent;
                   items: openArray[TrayMenuItem]): bool =
  ## Display a modal menu during a context-menu callback. Windows uses its
  ## standard mnemonic syntax in labels. A dismissal returns false. The
  ## selected action runs after menu resources have been released.
  icon.requireOpen()
  if not icon.polling or icon.popupOpen or event.kind != trayContextMenu or
      items.len notin 1 .. 64:
    raise newException(ValueError, "Expected a context-menu callback and 1 to 64 tray menu items")
  var selected: int
  block:
    let menu = CreatePopupMenu()
    if menu == 0:
      raiseOSError(osLastError(), "CreatePopupMenu(tray)")
    defer: discard DestroyMenu(menu)
    for index, item in items:
      if item.label.len == 0 or item.action == nil:
        raise newException(ValueError, "Tray menu items require a label and an action")
      var label: array[256, WCHAR]
      fillText(label, item.label, "Tray menu label")
      if AppendMenuW(menu, UINT(MF_STRING), UINT_PTR(index + 1), addr label[0]) == 0:
        raiseOSError(osLastError(), "AppendMenuW(tray)")
    icon.popupOpen = true
    defer: icon.popupOpen = false
    discard SetForegroundWindow(icon.window)
    SetLastError(0)
    selected = int(TrackPopupMenu(menu, UINT(TPM_RETURNCMD or TPM_NONOTIFY or TPM_RIGHTBUTTON),
                                 event.x, event.y, 0, icon.window, nil))
    let menuError = osLastError()
    discard PostMessageW(icon.window, menuWakeMessage, 0, 0)
    var data = trayData(icon.window)
    discard Shell_NotifyIconW(DWORD(NIM_SETFOCUS), addr data)
    if selected == 0 and menuError.int != 0:
      raiseOSError(menuError, "TrackPopupMenu(tray)")
  if selected == 0:
    return false
  if selected notin 1 .. items.len:
    raise newException(OSError, "Unexpected tray menu command")
  items[selected - 1].action()
  true

proc notify*(icon: TrayIcon; title, text: string) =
  ## Request a transient notification. Acceptance does not mean it was shown.
  ## Windows settings, quiet time, or lack of a Shell may suppress it.
  icon.requireOpen()
  if text.len == 0:
    raise newException(ValueError, "Expected nonempty notification text")
  var data = trayData(icon.window)
  fillText(data.szInfoTitle, title, "Notification title")
  fillText(data.szInfo, text, "Notification text")
  data.uFlags = DWORD(NIF_INFO or NIF_REALTIME)
  data.dwInfoFlags = DWORD(NIIF_INFO or NIIF_RESPECT_QUIET_TIME)
  notifyShell(DWORD(NIM_MODIFY), data, "Shell_NotifyIconW(NIM_MODIFY)")
