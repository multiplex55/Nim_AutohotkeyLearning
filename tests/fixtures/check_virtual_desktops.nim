## Query virtual desktop metadata of exactly one disposable owned window.

import std/os
import winim/lean
import nimahk/[desktops, processes, waits]

proc windowPid(window: HWND): DWORD =
  discard GetWindowThreadProcessId(window, addr result)

proc verify(executable: string) =
  let child = launchProcess(executable)
  let immediate = initDuration()
  let shutdown = initDuration(seconds = 2)
  defer:
    try:
      if child.waitForExit(immediate).isNone:
        discard child.terminate(1)
        discard child.waitForExit(shutdown)
    finally:
      child.close()

  let process = child.processId()
  let pid = cast[DWORD](uint32(process))
  let className = newWideCString("NimAHK.NativeFixture")
  let title = newWideCString("NimAHK native fixture " & $process)
  var window: HWND
  let ready = waitUntil(proc(): bool =
    if child.waitForExit(immediate).isSome:
      raise newException(IOError, "Fixture exited before virtual desktop query")
    let candidate = FindWindowW(className, title)
    if candidate == 0 or windowPid(candidate) != pid or IsWindowVisible(candidate) == 0:
      return false
    window = candidate
    true
  , initDuration(seconds = 5))
  if not ready:
    raise newException(IOError, "Timed out waiting for the owned fixture")

  var rejected = false
  try:
    discard windowDesktopId(VirtualDesktopWindow(0))
  except ValueError:
    rejected = true
  doAssert rejected
  let desktop = windowDesktopId(window)
  doAssert desktop != default(VirtualDesktopId)
  doAssert ($desktop).len == 38
  # The user's current virtual desktop can change independently of this query.
  discard isWindowOnCurrentDesktop(window)

  if child.waitForExit(immediate).isSome or windowPid(window) != pid:
    raise newException(IOError, "Fixture window disappeared before shutdown")
  if PostMessageW(window, WM_CLOSE, 0, 0) == 0:
    raiseOSError(osLastError(), "PostMessageW(owned fixture close)")
  let status = child.waitForExit(shutdown)
  if status.isNone or status.get() != 0:
    raise newException(IOError, "Fixture did not shut down cleanly")
  echo "Verified virtual desktop identity and membership queries on the owned window"

when isMainModule:
  if paramCount() != 1:
    quit("Usage: check_virtual_desktops <native-fixture.exe>")
  try:
    verify(paramStr(1))
  except CatchableError as error:
    quit(error.msg)
