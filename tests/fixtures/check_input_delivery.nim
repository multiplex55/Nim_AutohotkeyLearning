## Run only on an approved, isolated Windows input desktop provisioned by the
## operator. The fixture never switches desktops and owns both input targets.
## Launch without arguments to print usage without accessing the desktop.

import std/[os, strutils]
import winim/lean
import nimahk/[hotkeys, keyboard, mouse, remap, waits]

const
  sample = "NimAHK fixture \u03A9 \u{1F98A}"
  hitPoint: MousePoint = (90, 72)
  deadline = initDuration(seconds = 2)
  gestureDeadline = initDuration(seconds = 20)
  remapSource = VK_F9
  remapDestination = VK_F10
  hotkey = VK_F11

type RemapObservation = enum
  remapIdle, remapWaiting, remapPressed, remapReleased, remapUnexpected

var mousePressed, mouseReleased: bool
var remapObservation: RemapObservation

proc fixtureProc(window: HWND; message: UINT; wParam: WPARAM;
                 lParam: LPARAM): LRESULT {.stdcall.} =
  if message in [UINT(WM_LBUTTONDOWN), UINT(WM_LBUTTONUP)] and
      cast[ULONG_PTR](GetMessageExtraInfo()) == syntheticMouseMarker:
    if message == WM_LBUTTONDOWN:
      mousePressed = true
    else:
      mouseReleased = true
    return 0
  if remapObservation != remapIdle and
      message in [UINT(WM_KEYDOWN), UINT(WM_KEYUP),
                  UINT(WM_SYSKEYDOWN), UINT(WM_SYSKEYUP)] and
      wParam in [WPARAM(remapSource), WPARAM(remapDestination)]:
    if wParam == WPARAM(remapDestination) and
        cast[ULONG_PTR](GetMessageExtraInfo()) == syntheticKeyboardMarker:
      if message == WM_KEYDOWN and remapObservation == remapWaiting:
        remapObservation = remapPressed
      elif message == WM_KEYUP and remapObservation == remapPressed:
        remapObservation = remapReleased
      else:
        remapObservation = remapUnexpected
    else:
      # A source key leaked through, or the destination was not ours.
      remapObservation = remapUnexpected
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

proc pump(window: HWND = 0) =
  var message: MSG
  for _ in 0 ..< 32:
    if PeekMessageW(addr message, window, 0, 0, PM_REMOVE) == 0:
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

proc withFixtureWindow(desktopName: string;
                       verify: proc(desktopName: string; window: HWND)) =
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
  verify(desktopName, window)

proc verifyInput(desktopName: string; window: HWND) =
  let edit = CreateWindowExW(WS_EX_CLIENTEDGE, newWideCString("EDIT"), nil,
    WS_CHILD or WS_VISIBLE or ES_AUTOHSCROLL, 16, 16, 280, 25,
    window, 0, GetModuleHandleW(nil), nil)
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

proc keysAreReleased(): bool =
  for key in [VK_CONTROL, VK_MENU, VK_SHIFT, VK_LWIN, VK_RWIN,
              hotkey, remapSource, remapDestination]:
    if GetAsyncKeyState(int32(key)) < 0:
      return false
  true

proc verifyHooks(desktopName: string; window: HWND) =
  discard ShowWindow(window, SW_SHOW)
  discard SetForegroundWindow(window)
  discard SetFocus(window)
  pump(window)
  requireForeground(desktopName, window)
  if GetFocus() != window or not keysAreReleased():
    raise newException(IOError, "Focus the fixture and release the test keys")

  block:
    let runtime = newHotkeyRuntime()
    defer: runtime.close()
    var observed = false
    discard runtime.registerHotkey({hotkeyControl, hotkeyAlt, hotkeyShift},
      hotkey, proc() = observed = true)
    echo "Press and release Ctrl+Alt+Shift+F11 once within 20 seconds."
    flushFile(stdout)
    if not waitUntil(proc(): bool =
      requireForeground(desktopName, window)
      # Leave the runtime's private WM_HOTKEY messages to pollHotkeys.
      pump(window)
      requireForeground(desktopName, window)
      discard runtime.pollHotkeys()
      observed and keysAreReleased()
    , gestureDeadline):
      raise newException(IOError, "Hotkey did not dispatch and release before the deadline")

  requireForeground(desktopName, window)
  if GetFocus() != window or not keysAreReleased():
    raise newException(IOError, "Focus the fixture and release the test keys")
  remapObservation = remapWaiting
  defer: remapObservation = remapIdle
  let remapper = startRemapper([(source: int(remapSource), destination: int(remapDestination))])
  defer: remapper.close()
  echo "Tap and release F9 once within 20 seconds. Leave F10 untouched."
  flushFile(stdout)
  if not waitUntil(proc(): bool =
    requireForeground(desktopName, window)
    pump(window)
    requireForeground(desktopName, window)
    if GetFocus() != window:
      raise newException(IOError, "Keyboard focus left the fixture")
    remapper.checkRemapError()
    if remapObservation == remapUnexpected:
      raise newException(IOError, "Observed a leaked source or unexpected destination event")
    remapObservation == remapReleased and keysAreReleased()
  , gestureDeadline):
    raise newException(IOError, "Marked destination press and release did not reach the fixture")
  remapper.close()
  pump(window)
  requireForeground(desktopName, window)
  if remapObservation != remapReleased:
    raise newException(IOError, "A source or extra destination event was queued")
  echo "Verified OS hotkey dispatch and marked F9 to F10 remap delivery"

when isMainModule:
  let args = commandLineParams()
  try:
    if args.len == 2 and args[0] == "--verify-isolated-input":
      withFixtureWindow(args[1], verifyInput)
    elif args.len == 2 and args[0] == "--verify-isolated-hooks":
      withFixtureWindow(args[1], verifyHooks)
    else:
      echo "Usage: check_input_delivery --verify-isolated-input|--verify-isolated-hooks <exact isolated desktop name>"
  except CatchableError as error:
    quit(error.msg, 1)
