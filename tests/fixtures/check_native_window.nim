## Run with the separately built fixture executable on an isolated desktop.
import std/[os, osproc]
import winim/lean
import nimahk/waits
import nimahk/windows

const
  editId = 101'i32
  fixtureClass = "NimAHK.NativeFixture"
  startupTimeout = initDuration(seconds = 5)
  shutdownTimeout = initDuration(seconds = 3)

proc windowProcess(window: HWND): DWORD =
  discard GetWindowThreadProcessId(window, addr result)

proc checkWindowControls(window: HWND; pid: int) =
  let owned = findWindowByProcessId(pid)
  doAssert owned.isSome and owned.get.handle == window, "PID lookup must return the fixture"
  # A concurrent fixture may be the first visible match for the shared class.
  doAssert findWindowByClass(fixtureClass).isSome, "Class lookup must find a visible fixture"
  doAssert findWindowByClass(fixtureClass & '\0').isNone, "Class lookup must match the full name"
  doAssert findWindowByProcessId(0).isNone
  doAssert findWindowByProcessId(-1).isNone
  doAssert findWindowByProcessId(int(high(uint32)) + 1).isNone
  doAssert not setWindowVisible(0, true)
  doAssert not setWindowTopmost(0, true)

  doAssert setWindowVisible(window, false), "Could not hide the fixture"
  doAssert IsWindowVisible(window) == 0 and findWindowByProcessId(pid).isNone
  doAssert setWindowVisible(window, true), "Could not show the fixture"
  doAssert IsWindowVisible(window) != 0

  doAssert setWindowTopmost(window, true), "Could not set the fixture topmost"
  doAssert (GetWindowLongW(window, GWL_EXSTYLE) and WS_EX_TOPMOST) != 0
  doAssert setWindowTopmost(window, false), "Could not clear the fixture topmost state"
  doAssert (GetWindowLongW(window, GWL_EXSTYLE) and WS_EX_TOPMOST) == 0

proc checkFixture(executable: string) =
  let child = startProcess(absolutePath(executable), options = {poParentStreams})
  defer:
    if child.running:
      child.terminate()
      discard child.waitForExit(timeout = 1000)
    child.close()

  let pid = child.processID
  let className = newWideCString(fixtureClass)
  let title = newWideCString("NimAHK native fixture " & $pid)
  var window: HWND
  let ready = waitUntil(proc(): bool =
    let status = child.peekExitCode()
    if status != -1:
      raise newException(IOError, "Fixture exited during startup with status " & $status)
    let candidate = FindWindowW(className, title)
    if candidate == 0 or windowProcess(candidate) != DWORD(pid) or
        IsWindowVisible(candidate) == 0:
      return false
    window = candidate
    true
  , startupTimeout)
  if not ready:
    raise newException(IOError, "Timed out waiting for the visible fixture window")
  if GetAncestor(window, GA_ROOT) != window or IsWindowUnicode(window) == 0:
    raise newException(IOError, "Fixture window is not a top-level Unicode window")

  let edit = GetDlgItem(window, editId)
  let editClass = newWideCString("EDIT")
  if edit == 0 or windowProcess(edit) != DWORD(pid) or GetParent(edit) != window or
      IsWindowVisible(edit) == 0 or IsWindowUnicode(edit) == 0 or
      FindWindowExW(window, 0, editClass, nil) != edit:
    raise newException(IOError, "Fixture's owned Unicode EDIT control is missing")

  if not child.running or windowProcess(window) != DWORD(pid):
    raise newException(IOError, "Fixture window disappeared before window control checks")
  checkWindowControls(window, pid)

  if not child.running or windowProcess(window) != DWORD(pid):
    raise newException(IOError, "Fixture window disappeared before shutdown")
  if PostMessageW(window, WM_CLOSE, 0, 0) == 0:
    raiseOSError(osLastError(), "PostMessageW(WM_CLOSE)")

  var status = -1
  let stopped = waitUntil(proc(): bool =
    status = child.peekExitCode()
    status != -1
  , shutdownTimeout)
  if not stopped:
    raise newException(IOError, "Fixture did not exit after WM_CLOSE")
  if status != 0:
    raise newException(IOError, "Fixture exited with status " & $status)
  echo "Verified fixture readiness, Unicode edit control, window controls, and WM_CLOSE shutdown"

when isMainModule:
  if paramCount() != 1:
    quit("Usage: check_native_window <native-fixture.exe>")
  try:
    checkFixture(paramStr(1))
  except CatchableError as error:
    quit(error.msg)
