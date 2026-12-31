## The cross-desktop run requires an approved disposable Windows Shell host
## with two existing test virtual desktops. Only the operator switches them.

import std/os
import winim/lean
import nimahk/[desktops, waits]

const
  queryDeadline = initDuration(seconds = 3)
  switchDeadline = initDuration(seconds = 30)

proc createFixtureWindow(title: string): HWND =
  result = CreateWindowExW(0, newWideCString("STATIC"), newWideCString(title),
    WS_OVERLAPPEDWINDOW, CW_USEDEFAULT, CW_USEDEFAULT, 320, 140,
    0, 0, GetModuleHandleW(nil), nil)
  if result == 0:
    raiseOSError(osLastError(), "CreateWindowExW(virtual desktop fixture)")
  discard ShowWindow(result, SW_SHOWNOACTIVATE)

proc requireOwned(window: HWND) =
  var pid: DWORD
  if GetWindowThreadProcessId(window, addr pid) != GetCurrentThreadId() or
      pid != GetCurrentProcessId() or GetAncestor(window, GA_ROOT) != window:
    raise newException(IOError, "The owned virtual desktop fixture window is unavailable")

proc destroyFixtureWindow(window: HWND) =
  if IsWindow(window) != 0:
    requireOwned(window)
    if DestroyWindow(window) == 0:
      raiseOSError(osLastError(), "DestroyWindow(virtual desktop fixture)")

proc pump(window: HWND) =
  var message: MSG
  for _ in 0 ..< 32:
    if PeekMessageW(addr message, window, 0, 0, PM_REMOVE) == 0:
      break
    if message.message == WM_QUIT:
      raise newException(IOError, "The virtual desktop fixture was closed")
    discard TranslateMessage(addr message)
    discard DispatchMessageW(addr message)
  requireOwned(window)

proc currentDesktopOf(window: HWND): VirtualDesktopId =
  var desktop: VirtualDesktopId
  if not waitUntil(proc(): bool =
    pump(window)
    if not isWindowOnCurrentDesktop(window):
      return false
    desktop = windowDesktopId(window)
    desktop != default(VirtualDesktopId)
  , queryDeadline):
    raise newException(IOError, "The fixture window is not assigned to the current desktop")
  desktop

proc waitForAssignment(window: HWND; desktop: VirtualDesktopId): bool =
  waitUntil(proc(): bool =
    pump(window)
    windowDesktopId(window) == desktop
  , queryDeadline)

proc expectRejectedMove(window: HWND; destination: VirtualDesktopId) =
  var rejected = false
  try:
    moveWindowToDesktop(window, destination)
  except ValueError:
    rejected = true
  doAssert rejected, "Invalid virtual desktop move unexpectedly accepted"

proc verifySameDesktop() =
  let window = createFixtureWindow("NimAHK same-desktop fixture")
  defer: destroyFixtureWindow(window)
  expectRejectedMove(window, default(VirtualDesktopId))
  expectRejectedMove(0, default(VirtualDesktopId))
  let original = currentDesktopOf(window)
  requireOwned(window)
  moveWindowToDesktop(window, original)
  if not waitForAssignment(window, original):
    raise newException(IOError, "A same-desktop move changed the fixture assignment")
  echo "Verified virtual desktop move API with an unchanged owned-window assignment"

proc verifyIsolatedMove() =
  let source = createFixtureWindow("NimAHK virtual desktop source fixture")
  defer: destroyFixtureWindow(source)
  let original = currentDesktopOf(source)

  echo "Switch manually to the other existing test virtual desktop within 30 seconds."
  flushFile(stdout)
  if not waitUntil(proc(): bool =
    pump(source)
    not isWindowOnCurrentDesktop(source)
  , switchDeadline, initDuration(milliseconds = 100)):
    raise newException(IOError, "The source fixture stayed on the current desktop")

  let marker = createFixtureWindow("NimAHK virtual desktop destination fixture")
  defer: destroyFixtureWindow(marker)
  let destination = currentDesktopOf(marker)
  requireOwned(source)
  if destination == original or windowDesktopId(source) != original or
      not isWindowOnCurrentDesktop(marker):
    raise newException(IOError, "Expected distinct verified source and destination desktops")

  # Once the move is attempted, restore only the disposable source window.
  # The outer defers still destroy both fixtures if restoration fails.
  try:
    moveWindowToDesktop(source, destination)
    if not waitForAssignment(source, destination):
      raise newException(IOError, "The fixture did not reach the destination desktop")
  finally:
    requireOwned(source)
    if windowDesktopId(source) != original:
      moveWindowToDesktop(source, original)
      if not waitForAssignment(source, original):
        raise newException(IOError, "The fixture did not return to its original desktop")
  echo "Verified moving and restoring an owned window between two virtual desktops"

when isMainModule:
  try:
    let args = commandLineParams()
    if args == @["--verify-same-desktop"]:
      verifySameDesktop()
    elif args == @["--verify-isolated-move"]:
      verifyIsolatedMove()
    else:
      echo "Usage: check_virtual_desktop_move --verify-same-desktop | --verify-isolated-move"
  except CatchableError as error:
    quit(error.msg, 1)
