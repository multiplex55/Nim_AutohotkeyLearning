## Selective, owner-thread Win32 windows and standard controls.

import std/[os, tables, unicode]
import winim/lean

type
  GuiHandle* = HWND
  GuiRect* = tuple[x, y, width, height: int]
  GuiControlKind* = enum
    guiButton, guiEdit, guiCheckbox, guiList
  GuiEventKind* = enum
    guiClicked, guiTextChanged, guiCheckedChanged, guiSelectionChanged
  GuiCallback* = proc(event: GuiEventKind) {.closure.}
  GuiWindow* = ref object
    hwnd: HWND
    ownerThread: DWORD
    instance: HINSTANCE
    className: string
    controls: Table[int32, GuiControl]
    nextId: int32
    pending: array[256, QueuedGuiEvent]
    first, count: int
    overflowed, polling: bool
  GuiControl* = ref object
    owner: GuiWindow
    hwnd: HWND
    id: int32
    kind: GuiControlKind
    callback: GuiCallback
  QueuedGuiEvent = object
    id: int32
    kind: GuiEventKind

const maxTextUnits = 32_767

var managedWindows {.threadvar.}: Table[HWND, GuiWindow]
var windowSerial {.threadvar.}: uint64

proc queueEvent(window: GuiWindow; id: int32; kind: GuiEventKind) =
  if window.count == window.pending.len:
    window.overflowed = true
  else:
    window.pending[(window.first + window.count) mod window.pending.len] =
      QueuedGuiEvent(id: id, kind: kind)
    inc window.count

proc windowProc(hwnd: HWND; message: UINT; wParam: WPARAM;
                lParam: LPARAM): LRESULT {.stdcall.} =
  # No user callbacks run across the Win32 call boundary.
  if hwnd in managedWindows:
    let window = managedWindows[hwnd]
    case message
    of WM_COMMAND:
      let id = int32(LOWORD(wParam))
      let notification = HIWORD(wParam)
      if id in window.controls:
        let control = window.controls[id]
        if lParam != 0 and HWND(lParam) == control.hwnd and control.callback != nil:
          case control.kind
          of guiButton:
            if notification == BN_CLICKED:
              window.queueEvent(id, guiClicked)
          of guiEdit:
            if notification == EN_CHANGE:
              window.queueEvent(id, guiTextChanged)
          of guiCheckbox:
            if notification == BN_CLICKED:
              window.queueEvent(id, guiCheckedChanged)
          of guiList:
            if notification == LBN_SELCHANGE:
              window.queueEvent(id, guiSelectionChanged)
    of WM_NCDESTROY:
      managedWindows.del(hwnd)
      window.hwnd = 0
      window.controls.clear()
      window.first = 0
      window.count = 0
      window.overflowed = false
    else:
      discard
  DefWindowProcW(hwnd, message, wParam, lParam)

proc requireOwner(window: GuiWindow) =
  if window == nil or window.ownerThread != GetCurrentThreadId():
    raise newException(ValueError, "Expected the owning GUI thread")

proc requireWindow(window: GuiWindow) =
  window.requireOwner()
  if window.hwnd == 0 or window.hwnd notin managedWindows or
      managedWindows[window.hwnd] != window:
    raise newException(ValueError, "Expected an open GUI window")

proc requireControl(control: GuiControl) =
  if control == nil:
    raise newException(ValueError, "Expected a GUI control")
  control.owner.requireWindow()
  if control.id notin control.owner.controls or
      control.owner.controls[control.id] != control or
      GetDlgItem(control.owner.hwnd, control.id) != control.hwnd:
    raise newException(ValueError, "GUI control is no longer available")

proc requireKind(control: GuiControl; kind: GuiControlKind) =
  control.requireControl()
  if control.kind != kind:
    raise newException(ValueError, "Unexpected GUI control type")

proc validateText(text: string) =
  if text.len > maxTextUnits * 3 or '\0' in text or validateUtf8(text) != -1:
    raise newException(ValueError, "Expected bounded UTF-8 GUI text without NUL")
  if text.len != 0:
    let units = MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS,
      cast[LPCCH](text.cstring), int32(text.len), nil, 0)
    if units <= 0 or units > maxTextUnits:
      raise newException(ValueError, "GUI text exceeds the UTF-16 limit")

proc validateSize(width, height: int) =
  if width notin 1 .. int(high(int32)) or height notin 1 .. int(high(int32)):
    raise newException(ValueError, "Expected positive signed Win32 dimensions")

proc newGuiWindow*(title: string; width = 400; height = 250): GuiWindow =
  ## Create a hidden Unicode window. Explicitly close it on this thread
  ## even after a native WM_CLOSE, to release its registered window class.
  validateText(title)
  validateSize(width, height)
  let instance = GetModuleHandleW(nil)
  if instance == 0:
    raiseOSError(osLastError(), "GetModuleHandleW(GUI)")
  inc windowSerial
  let className = "NimAHK.Gui." & $GetCurrentThreadId() & "." & $windowSerial
  let wideClass = newWideCString(className)
  var registration = WNDCLASSEXW(
    cbSize: UINT(sizeof(WNDCLASSEXW)),
    lpfnWndProc: windowProc,
    hInstance: instance,
    hCursor: LoadCursorW(0, MAKEINTRESOURCEW(32512)),
    hbrBackground: HBRUSH(COLOR_WINDOW + 1),
    lpszClassName: wideClass)
  let window = GuiWindow(ownerThread: GetCurrentThreadId(), instance: instance,
    className: className, nextId: 1)
  if RegisterClassExW(addr registration) == 0:
    raiseOSError(osLastError(), "RegisterClassExW(GUI)")
  let hwnd = CreateWindowExW(0, wideClass, newWideCString(title),
    WS_OVERLAPPEDWINDOW, CW_USEDEFAULT, CW_USEDEFAULT, int32(width),
    int32(height), 0, 0, instance, nil)
  if hwnd == 0:
    let error = osLastError()
    discard UnregisterClassW(wideClass, instance)
    raiseOSError(error, "CreateWindowExW(GUI)")
  window.hwnd = hwnd
  managedWindows[hwnd] = window
  window

proc isOpen*(window: GuiWindow): bool =
  window.requireOwner()
  window.hwnd != 0

proc handle*(window: GuiWindow): GuiHandle =
  ## Borrow the native HWND while the window remains open.
  window.requireWindow()
  window.hwnd

proc handle*(control: GuiControl): GuiHandle =
  ## Borrow the native HWND while the control and its owner remain open.
  control.requireControl()
  control.hwnd

proc show*(window: GuiWindow) =
  ## Show the window without taking foreground focus.
  window.requireWindow()
  discard ShowWindow(window.hwnd, SW_SHOWNOACTIVATE)

proc close*(window: GuiWindow) =
  ## Destroy the owned window and its controls and release its window class.
  if window == nil:
    return
  window.requireOwner()
  if window.hwnd != 0 and DestroyWindow(window.hwnd) == 0:
    raiseOSError(osLastError(), "DestroyWindow(GUI)")
  if window.className.len != 0:
    if UnregisterClassW(newWideCString(window.className), window.instance) == 0:
      raiseOSError(osLastError(), "UnregisterClassW(GUI)")
    window.className.setLen(0)

proc addControl(window: GuiWindow; kind: GuiControlKind; bounds: GuiRect;
                text: string): GuiControl =
  window.requireWindow()
  validateSize(bounds.width, bounds.height)
  if bounds.x notin int(low(int32)) .. int(high(int32)) or
      bounds.y notin int(low(int32)) .. int(high(int32)):
    raise newException(ValueError, "GUI position exceeds signed Win32 coordinates")
  validateText(text)
  if window.nextId > 0xFFFF:
    raise newException(ValueError, "GUI control IDs exhausted")
  let controlClass = case kind
    of guiButton, guiCheckbox: "BUTTON"
    of guiEdit: "EDIT"
    of guiList: "LISTBOX"
  let extraStyle = case kind
    of guiButton: DWORD(BS_PUSHBUTTON)
    of guiEdit: DWORD(ES_AUTOHSCROLL)
    of guiCheckbox: DWORD(BS_AUTOCHECKBOX)
    of guiList: DWORD(LBS_NOTIFY or WS_VSCROLL)
  let border = if kind in {guiEdit, guiList}: DWORD(WS_EX_CLIENTEDGE) else: DWORD(0)
  let id = window.nextId
  let hwnd = CreateWindowExW(border, newWideCString(controlClass), newWideCString(text),
    DWORD(WS_CHILD or WS_VISIBLE or WS_TABSTOP) or extraStyle, int32(bounds.x),
    int32(bounds.y), int32(bounds.width), int32(bounds.height), window.hwnd,
    HMENU(id), window.instance, nil)
  if hwnd == 0:
    raiseOSError(osLastError(), "CreateWindowExW(GUI control)")
  let control = GuiControl(owner: window, hwnd: hwnd, id: id, kind: kind)
  window.controls[id] = control
  inc window.nextId
  if kind == guiEdit:
    discard SendMessageW(hwnd, EM_LIMITTEXT, WPARAM(maxTextUnits), 0)
  control

proc addButton*(window: GuiWindow; bounds: GuiRect; text: string): GuiControl =
  window.addControl(guiButton, bounds, text)

proc addEdit*(window: GuiWindow; bounds: GuiRect; text = ""): GuiControl =
  window.addControl(guiEdit, bounds, text)

proc addCheckbox*(window: GuiWindow; bounds: GuiRect; text: string): GuiControl =
  window.addControl(guiCheckbox, bounds, text)

proc addList*(window: GuiWindow; bounds: GuiRect): GuiControl =
  window.addControl(guiList, bounds, "")

proc setText*(control: GuiControl; text: string) =
  control.requireKind(guiEdit)
  validateText(text)
  if SetWindowTextW(control.hwnd, newWideCString(text)) == 0:
    raiseOSError(osLastError(), "SetWindowTextW(GUI Edit)")

proc text*(control: GuiControl): string =
  control.requireKind(guiEdit)
  SetLastError(0)
  let length = GetWindowTextLengthW(control.hwnd)
  if length == 0:
    let error = osLastError()
    if int(error) != 0:
      raiseOSError(error, "GetWindowTextLengthW(GUI Edit)")
    return ""
  if length < 0 or length > maxTextUnits:
    raise newException(ValueError, "GUI Edit text exceeds the UTF-16 limit")
  var buffer = newSeq[WCHAR](length + 1)
  SetLastError(0)
  if GetWindowTextW(control.hwnd, addr buffer[0], int32(buffer.len)) == 0:
    let error = osLastError()
    if int(error) != 0:
      raiseOSError(error, "GetWindowTextW(GUI Edit)")
  $cast[WideCString](addr buffer[0])

proc setChecked*(control: GuiControl; checked: bool) =
  control.requireKind(guiCheckbox)
  let state = if checked: WPARAM(BST_CHECKED) else: WPARAM(BST_UNCHECKED)
  discard SendMessageW(control.hwnd, BM_SETCHECK, state, 0)

proc checked*(control: GuiControl): bool =
  control.requireKind(guiCheckbox)
  SendMessageW(control.hwnd, BM_GETCHECK, 0, 0) == LRESULT(BST_CHECKED)

proc addItem*(control: GuiControl; item: string): int =
  control.requireKind(guiList)
  validateText(item)
  let wide = newWideCString(item)
  let data: LPCWSTR = wide
  let index = SendMessageW(control.hwnd, LB_ADDSTRING, 0, cast[LPARAM](data))
  if index < 0:
    raise newException(OSError, "Win32 list rejected the item")
  int(index)

proc selectedIndex*(control: GuiControl): int =
  ## Return the index of the selection, or -1 if no item is selected.
  control.requireKind(guiList)
  int(SendMessageW(control.hwnd, LB_GETCURSEL, 0, 0))

proc selectIndex*(control: GuiControl; index: int) =
  ## Select an existing item or pass -1 to clear selection.
  control.requireKind(guiList)
  let count = int(SendMessageW(control.hwnd, LB_GETCOUNT, 0, 0))
  if index < -1 or index >= count:
    raise newException(ValueError, "GUI list selection is out of range")
  let item = if index == -1: high(WPARAM) else: WPARAM(index)
  let applied = SendMessageW(control.hwnd, LB_SETCURSEL, item, 0)
  if index >= 0 and applied < 0:
    raise newException(OSError, "Win32 list rejected the selection")

proc onEvent*(control: GuiControl; callback: GuiCallback) =
  ## Register or clear a callback. It runs on the owner thread in pollGui.
  control.requireControl()
  control.callback = callback

proc pollGui*(window: GuiWindow; maxMessages = 32): int =
  ## Process up to maxMessages owned Win32 messages and up to the same number
  ## of control callbacks. Other windows and thread quit messages stay queued.
  ## A nested poll returns zero. Callback errors propagate to the caller.
  window.requireWindow()
  if maxMessages <= 0:
    raise newException(ValueError, "Expected a positive GUI polling budget")
  if window.polling:
    return 0
  window.polling = true
  defer: window.polling = false

  var message: MSG
  for _ in 0 ..< maxMessages:
    let hwnd = window.hwnd
    if hwnd == 0 or PeekMessageW(addr message, hwnd, 0, 0, PM_NOREMOVE) == 0 or
        message.message == WM_QUIT:
      break
    if PeekMessageW(addr message, hwnd, 0, 0, PM_REMOVE) == 0:
      break
    if message.message == WM_QUIT:
      PostQuitMessage(cast[int32](uint32(message.wParam and WPARAM(high(uint32)))))
      break
    discard TranslateMessage(addr message)
    discard DispatchMessageW(addr message)

  if window.overflowed:
    window.overflowed = false
    raise newException(OSError, "GUI event queue overflowed")
  for _ in 0 ..< maxMessages:
    if window.count == 0:
      break
    let event = window.pending[window.first]
    window.first = (window.first + 1) mod window.pending.len
    dec window.count
    if event.id in window.controls:
      let callback = window.controls[event.id].callback
      if callback != nil:
        callback(event.kind)
        inc result
