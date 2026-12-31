## Run only on an approved, isolated Windows input desktop provisioned by the
## operator. The fixture never switches desktops and owns both input targets.
## Launch without arguments to print usage without accessing the desktop.

import std/[os, strutils]
import winim/lean
import nimahk/[keyboard, mouse, waits]

const
  sample = "NimAHK fixture \u03A9 \u{1F98A}"
  hitPoint: MousePoint = (90, 72)
  deadline = initDuration(seconds = 2)

var mousePressed, mouseReleased: bool

proc fixtureProc(window: HWND; message: UINT; wParam: WPARAM;
                 lParam: LPARAM): LRESULT {.stdcall.} =
  if message in [UINT(WM_LBUTTONDOWN), UINT(WM_LBUTTONUP)] and
      cast[ULONG_PTR](GetMessageExtraInfo()) == syntheticMouseMarker:
    if message == WM_LBUTTONDOWN:
      mousePressed = true
    else:
      mouseReleased = true
    return 0
  DefWindowProcW(window, message, wParam, lParam)

proc requireInputDesktop(expected: string) =
  let desktop = GetThreadDesktop(GetCurrentThreadId())
  var name: array[256, WCHAR]
  var needed: DWORD
  if desktop == 0 or GetUserObjectInformationW(desktop, UOI_NAME,
      addr name[0], DWORD(sizeof(name)), addr needed) == 0:
    raiseOSError(osLastError(), "GetUserObjectInformationW(input desktop name)")
  if $cast[WideCString](addr name[0]) != expected:
    raise newException(IOError, "Fixture thread is on a different desktop")
  var isInput: WINBOOL
  if GetUserObjectInformationW(desktop, UOI_IO, addr isInput,
      DWORD(sizeof(isInput)), addr needed) == 0:
    raiseOSError(osLastError(), "GetUserObjectInformationW(input desktop status)")
  if isInput == 0:
    raise newException(IOError, "The named desktop is not receiving input")

proc requireForeground(expectedDesktop: string; window: HWND) =
  requireInputDesktop(expectedDesktop)
  if IsWindow(window) == 0 or GetForegroundWindow() != window:
    raise newException(IOError, "The owned fixture window is not foreground")

proc pump() =
  var message: MSG
  for _ in 0 ..< 32:
    if PeekMessageW(addr message, 0, 0, 0, PM_REMOVE) == 0:
      break
    if message.message == WM_QUIT:
      raise newException(IOError, "Fixture window closed")
    discard TranslateMessage(addr message)
    discard DispatchMessageW(addr message)

proc textOf(edit: HWND): string =
  var text: array[128, WCHAR]
  SetLastError(0)
  if GetWindowTextW(edit, addr text[0], int32(text.len)) == 0 and
      osLastError().int != 0:
    raiseOSError(osLastError(), "GetWindowTextW(owned Edit)")
  $cast[WideCString](addr text[0])

proc screenHit(window: HWND; point: MousePoint): bool =
  WindowFromPoint(POINT(x: int32(point.x), y: int32(point.y))) == window

proc verifyInput(desktopName: string) =
  if desktopName.len == 0 or desktopName.toLowerAscii() in
      ["default", "winlogon", "disconnect"]:
    raise newException(ValueError, "Use an approved, separately named input desktop")
  requireInputDesktop(desktopName)

  let instance = GetModuleHandleW(nil)
  let className = newWideCString("NimAHK.InputDeliveryFixture")
  var windowClass = WNDCLASSEXW(cbSize: UINT(sizeof(WNDCLASSEXW)),
    lpfnWndProc: fixtureProc, hInstance: instance,
    hCursor: LoadCursorW(0, MAKEINTRESOURCEW(32512)),
    hbrBackground: HBRUSH(COLOR_WINDOW + 1), lpszClassName: className)
  if RegisterClassExW(addr windowClass) == 0:
    raiseOSError(osLastError(), "RegisterClassExW(input fixture)")
  defer: discard UnregisterClassW(className, instance)

  let window = CreateWindowExW(0, className, newWideCString("NimAHK input fixture"),
    WS_OVERLAPPEDWINDOW, CW_USEDEFAULT, CW_USEDEFAULT, 360, 180,
    0, 0, instance, nil)
  if window == 0:
    raiseOSError(osLastError(), "CreateWindowExW(input fixture)")
  defer:
    if IsWindow(window) != 0:
      discard DestroyWindow(window)
  let edit = CreateWindowExW(WS_EX_CLIENTEDGE, newWideCString("EDIT"), nil,
    WS_CHILD or WS_VISIBLE or ES_AUTOHSCROLL, 16, 16, 280, 25,
    window, 0, instance, nil)
  if edit == 0:
    raiseOSError(osLastError(), "CreateWindowExW(input fixture Edit)")

  discard ShowWindow(window, SW_SHOW)
  discard SetForegroundWindow(window)
  discard SetFocus(edit)
  pump()
  requireForeground(desktopName, window)
  if GetFocus() != edit or GetParent(edit) != window or IsWindowUnicode(edit) == 0:
    raise newException(IOError, "The owned Unicode Edit is not focused")
  sendText(sample)
  if not waitUntil(proc(): bool =
    pump()
    requireForeground(desktopName, window)
    if GetFocus() != edit:
      raise newException(IOError, "Focus left the fixture Edit")
    textOf(edit) == sample
  , deadline):
    raise newException(IOError, "Unicode input did not reach the fixture Edit")

  let target = mapMousePoint(hitPoint, mouseClient, mouseScreen, window)
  requireForeground(desktopName, window)
  if not screenHit(window, target):
    raise newException(IOError, "The mouse test point is not on the fixture client")
  let original = cursorPosition()
  defer:
    # Skip restoration if the desktop, foreground or cursor moved independently.
    try:
      requireForeground(desktopName, window)
      if cursorPosition() == target and screenHit(window, target):
        moveMouse(original)
    except CatchableError:
      stderr.writeLine("Could not restore the fixture cursor safely")

  requireForeground(desktopName, window)
  if not screenHit(window, target):
    raise newException(IOError, "The mouse move target is no longer owned")
  moveMouse(hitPoint, mouseClient, window)
  pump()
  requireForeground(desktopName, window)
  if cursorPosition() != target or not screenHit(window, target):
    raise newException(IOError, "The cursor is not on the owned hit point")
  clickMouse()
  if not waitUntil(proc(): bool =
    pump()
    requireForeground(desktopName, window)
    mousePressed and mouseReleased
  , deadline):
    raise newException(IOError, "Marked mouse click did not reach the fixture client")
  echo "Verified Unicode keyboard delivery and a marked mouse click on owned controls"

when isMainModule:
  let args = commandLineParams()
  if args.len == 2 and args[0] == "--verify-isolated-input":
    try:
      verifyInput(args[1])
    except CatchableError as error:
      quit(error.msg, 1)
  else:
    echo "Usage: check_input_delivery --verify-isolated-input <exact isolated desktop name>"
