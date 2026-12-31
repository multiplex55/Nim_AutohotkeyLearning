## Start on an isolated interactive desktop and wait for READY on stdout.
## The title is "NimAHK native fixture <pid>" and the edit control ID is 101.
## The read-only and password edit control IDs are 102 and 103.
## Clicking the button (ID 201) writes "fixture button invoked" to that edit.
## The two-state and three-state checkbox IDs are 202 and 203.
## The client image has a four-color marker at (224, 52), sized 16 by 8.
## Post WM_CLOSE to the verified window for a normal exit. The fixture
## otherwise exits with status 2 after its 60-second lifetime.

import std/os
import winim/lean

const
  editId = 101'i32
  readOnlyEditId = 102'i32
  passwordEditId = 103'i32
  buttonId = 201'i32
  checkboxId = 202'i32
  triStateCheckboxId = 203'i32
  lifetimeTimer = UINT_PTR(1)
  lifetimeMs = 60_000'i32
  timeoutExit = 2

let invokedText = newWideCString("fixture button invoked")

proc paintMarkerTile(dc: HDC; x, y: int32; color: COLORREF) =
  let brush = CreateSolidBrush(color)
  if brush == 0:
    return
  defer: discard DeleteObject(brush)
  var rect = RECT(left: x, top: y, right: x + 8, bottom: y + 4)
  discard FillRect(dc, addr rect, brush)

proc paintMarker(dc: HDC) =
  if dc != 0:
    paintMarkerTile(dc, 224, 52, COLORREF(0x0000ff)) # Red.
    paintMarkerTile(dc, 232, 52, COLORREF(0xff0000)) # Blue.
    paintMarkerTile(dc, 224, 56, COLORREF(0x00ff00)) # Green.
    paintMarkerTile(dc, 232, 56, COLORREF(0x00ffff)) # Yellow.

proc fixtureProc(hwnd: HWND; message: UINT; wParam: WPARAM;
                 lParam: LPARAM): LRESULT {.stdcall.} =
  case message
  of WM_SETFOCUS:
    let edit = GetDlgItem(hwnd, editId)
    if edit != 0:
      discard SetFocus(edit)
  of WM_COMMAND:
    let sender = HWND(lParam)
    if int32(LOWORD(DWORD(wParam))) == buttonId and
        HIWORD(DWORD(wParam)) == BN_CLICKED and sender != 0 and
        GetDlgItem(hwnd, buttonId) == sender and GetParent(sender) == hwnd:
      let edit = GetDlgItem(hwnd, editId)
      if edit != 0:
        discard SetWindowTextW(edit, invokedText)
      return 0
  of WM_PAINT:
    var paint: PAINTSTRUCT
    let dc = BeginPaint(hwnd, addr paint)
    paintMarker(dc)
    discard EndPaint(hwnd, addr paint)
    return 0
  of WM_PRINTCLIENT:
    paintMarker(HDC(wParam))
    discard GdiFlush()
    return 0
  of WM_PRINT:
    let status = DefWindowProcW(hwnd, message, wParam, lParam)
    if (lParam and LPARAM(PRF_CLIENT)) != 0 and
        (lParam and LPARAM(PRF_NONCLIENT)) == 0:
      paintMarker(HDC(wParam))
      discard GdiFlush()
    return status
  of WM_DESTROY:
    PostQuitMessage(0)
    return 0
  else:
    discard
  DefWindowProcW(hwnd, message, wParam, lParam)

proc runFixture(): int =
  let instance = GetModuleHandleW(nil)
  if instance == 0:
    raiseOSError(osLastError(), "GetModuleHandleW")

  let className = newWideCString("NimAHK.NativeFixture")
  var windowClass = WNDCLASSEXW(
    cbSize: UINT(sizeof(WNDCLASSEXW)),
    lpfnWndProc: fixtureProc,
    hInstance: instance,
    hCursor: LoadCursorW(0, MAKEINTRESOURCEW(32512)),
    hbrBackground: HBRUSH(COLOR_WINDOW + 1),
    lpszClassName: className
  )
  if RegisterClassExW(addr windowClass) == 0:
    raiseOSError(osLastError(), "RegisterClassExW")
  defer: discard UnregisterClassW(className, instance)

  let pid = GetCurrentProcessId()
  let title = "NimAHK native fixture " & $pid
  let window = CreateWindowExW(0, className, newWideCString(title),
    WS_OVERLAPPEDWINDOW, CW_USEDEFAULT, CW_USEDEFAULT, 480, 160, 0, 0,
    instance, nil)
  if window == 0:
    raiseOSError(osLastError(), "CreateWindowExW (fixture)")
  defer:
    if IsWindow(window) != 0:
      discard DestroyWindow(window)

  let edit = CreateWindowExW(WS_EX_CLIENTEDGE, newWideCString("EDIT"), nil,
    WS_CHILD or WS_VISIBLE or WS_TABSTOP or ES_AUTOHSCROLL, 16, 16, 420, 28,
    window, HMENU(editId), instance, nil)
  if edit == 0:
    raiseOSError(osLastError(), "CreateWindowExW (edit)")

  let buttonClass = newWideCString("BUTTON")
  let button = CreateWindowExW(0, buttonClass,
    newWideCString("Invoke fixture button"),
    WS_CHILD or WS_VISIBLE or WS_TABSTOP or BS_PUSHBUTTON, 16, 52, 180, 28,
    window, HMENU(buttonId), instance, nil)
  if button == 0:
    raiseOSError(osLastError(), "CreateWindowExW (button)")

  let editClass = newWideCString("EDIT")
  let readOnlyEdit = CreateWindowExW(WS_EX_CLIENTEDGE, editClass,
    newWideCString("Fixture read-only"), WS_CHILD or WS_VISIBLE or ES_READONLY,
    256, 52, 108, 28, window, HMENU(readOnlyEditId), instance, nil)
  if readOnlyEdit == 0:
    raiseOSError(osLastError(), "CreateWindowExW (read-only edit)")
  let passwordEdit = CreateWindowExW(WS_EX_CLIENTEDGE, editClass,
    newWideCString("synthetic"), WS_CHILD or WS_VISIBLE or ES_PASSWORD,
    376, 52, 60, 28, window, HMENU(passwordEditId), instance, nil)
  if passwordEdit == 0:
    raiseOSError(osLastError(), "CreateWindowExW (password edit)")

  let checkbox = CreateWindowExW(0, buttonClass, newWideCString("Two-state"),
    WS_CHILD or WS_VISIBLE or BS_AUTOCHECKBOX, 16, 84, 140, 20,
    window, HMENU(checkboxId), instance, nil)
  if checkbox == 0:
    raiseOSError(osLastError(), "CreateWindowExW (two-state checkbox)")
  let triStateCheckbox = CreateWindowExW(0, buttonClass, newWideCString("Three-state"),
    WS_CHILD or WS_VISIBLE or BS_AUTO3STATE, 168, 84, 140, 20,
    window, HMENU(triStateCheckboxId), instance, nil)
  if triStateCheckbox == 0:
    raiseOSError(osLastError(), "CreateWindowExW (three-state checkbox)")

  let started = GetTickCount64()
  if SetTimer(window, lifetimeTimer, lifetimeMs, nil) == 0:
    raiseOSError(osLastError(), "SetTimer")
  defer:
    if IsWindow(window) != 0:
      discard KillTimer(window, lifetimeTimer)

  discard ShowWindow(window, SW_SHOWNOACTIVATE)
  if IsWindowVisible(window) == 0:
    raise newException(IOError, "Fixture window did not become visible")
  echo "READY ", pid, " ", window, " ", edit
  flushFile(stdout)

  var message: MSG
  while GetTickCount64() - started < lifetimeMs.int64:
    let received = GetMessageW(addr message, 0, 0, 0)
    if received == -1:
      raiseOSError(osLastError(), "GetMessageW")
    if received == 0:
      return int(message.wParam)
    if message.hwnd == window and message.message == WM_TIMER and
        message.wParam == WPARAM(lifetimeTimer):
      break
    discard TranslateMessage(addr message)
    discard DispatchMessageW(addr message)
  timeoutExit

when isMainModule:
  try:
    quit(runFixture())
  except CatchableError as error:
    stderr.writeLine(error.msg)
    quit(1)
