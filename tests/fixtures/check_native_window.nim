## Run with the separately built fixture executable on an isolated desktop.
import std/[os, osproc]
import winim/lean
import nimahk/controls
import nimahk/mouse
import nimahk/waits
import nimahk/windows

const
  editId = 101'i32
  buttonId = 201'i32
  checkboxId = 202'i32
  triStateCheckboxId = 203'i32
  fixtureClass = "NimAHK.NativeFixture"
  startupTimeout = initDuration(seconds = 5)
  shutdownTimeout = initDuration(seconds = 3)

proc windowProcess(window: HWND): DWORD =
  discard GetWindowThreadProcessId(window, addr result)

proc checkEditText(window, edit: HWND; pid: int) =
  let discovered = findChildControl(window, "Edit", some(editId))
  doAssert discovered.isSome, "Expected to discover the fixture Edit by class and ID"
  let control = discovered.get
  doAssert control.handle == edit and windowProcess(control.handle) == DWORD(pid)
  doAssert findChildControl(window, "Edit", some(high(int32))).isNone
  doAssert getControlText(control) == "", "Fixture edit should start empty"

  const text = "Fixture: \u03A9 \u{1F98A}"
  setControlText(control, text)
  doAssert getControlText(control) == text, "Fixture Edit should round-trip Unicode text"
  setControlText(control, "")
  doAssert getControlText(control) == "", "Fixture Edit should be empty after clearing"

proc ownedButton(window: HWND; pid: int; id: int32): ControlInfo =
  let button = findChildControl(window, "Button", some(id))
  doAssert button.isSome, "Expected a fixture Button with ID " & $id
  result = button.get
  doAssert result.handle == GetDlgItem(window, id) and
    windowProcess(result.handle) == DWORD(pid) and GetParent(result.handle) == window

proc checkCheckboxes(window: HWND; pid: int) =
  let twoState = ownedButton(window, pid, checkboxId)
  let threeState = ownedButton(window, pid, triStateCheckboxId)
  let pushButton = ownedButton(window, pid, buttonId)
  doAssert getControlCheckState(twoState) == controlUnchecked
  doAssert getControlCheckState(threeState) == controlUnchecked

  setControlCheckState(twoState, controlChecked)
  doAssert getControlCheckState(twoState) == controlChecked
  var rejected = false
  try:
    setControlCheckState(twoState, controlIndeterminate)
  except ValueError:
    rejected = true
  doAssert rejected, "Two-state checkbox must reject indeterminate state"
  doAssert getControlCheckState(twoState) == controlChecked
  setControlCheckState(twoState, controlUnchecked)
  doAssert getControlCheckState(twoState) == controlUnchecked

  for state in [controlChecked, controlIndeterminate, controlUnchecked]:
    setControlCheckState(threeState, state)
    doAssert getControlCheckState(threeState) == state

  rejected = false
  try:
    discard getControlCheckState(pushButton)
  except ValueError:
    rejected = true
  doAssert rejected, "Checkbox read must reject a push button"
  rejected = false
  try:
    setControlCheckState(pushButton, controlChecked)
  except ValueError:
    rejected = true
  doAssert rejected, "Checkbox write must reject a push button"

proc checkMouseCoordinates(window, edit: HWND) =
  let origin: MousePoint = (0, 0)
  let sample: MousePoint = (3, 5)
  var bounds: RECT
  doAssert GetWindowRect(window, addr bounds) != 0
  let windowOrigin: MousePoint = (int(bounds.left), int(bounds.top))
  doAssert mapMousePoint(origin, mouseWindow, mouseScreen, window) == windowOrigin
  doAssert mapMousePoint(windowOrigin, mouseScreen, mouseWindow,
                         destinationWindow = window) == origin

  var parentOrigin, editOrigin: POINT
  doAssert ClientToScreen(window, addr parentOrigin) != 0
  doAssert ClientToScreen(edit, addr editOrigin) != 0
  doAssert mapMousePoint(origin, mouseClient, mouseScreen, window) ==
    (int(parentOrigin.x), int(parentOrigin.y))
  doAssert mapMousePoint(origin, mouseClient, mouseScreen, edit) ==
    (int(editOrigin.x), int(editOrigin.y))

  let screen = mapMousePoint(sample, mouseClient, mouseScreen, edit)
  let client = mapMousePoint(sample, mouseClient, mouseClient, edit, window)
  doAssert screen == (int(editOrigin.x) + sample.x, int(editOrigin.y) + sample.y)
  doAssert client == (screen.x - int(parentOrigin.x), screen.y - int(parentOrigin.y))
  doAssert mapMousePoint(screen, mouseScreen, mouseClient, destinationWindow = edit) == sample
  doAssert mapMousePoint(client, mouseClient, mouseClient, window, edit) == sample
  doAssert mapMousePoint((-10, -20), mouseScreen, mouseScreen) == (-10, -20)

  if editOrigin.x != 0 or editOrigin.y != 0:
    var limit: MousePoint
    if editOrigin.y != 0:
      limit.y = if editOrigin.y > 0: int(high(int32)) else: int(low(int32))
    else:
      limit.x = if editOrigin.x > 0: int(high(int32)) else: int(low(int32))
    var overflowRejected = false
    try:
      discard mapMousePoint(limit, mouseClient, mouseScreen, edit)
    except ValueError:
      overflowRejected = true
    doAssert overflowRejected, "Client mapping must reject coordinate overflow"

  var rejected = false
  try:
    discard mapMousePoint(origin, mouseScreen, mouseClient)
  except ValueError:
    rejected = true
  doAssert rejected, "Client mapping must reject an invalid target window"

proc checkWindowControls(window: HWND; pid: int; title: string) =
  let owned = findWindowByProcessId(pid)
  doAssert owned.isSome and owned.get.handle == window, "PID lookup must return the fixture"
  let foundByTitle = findWindowByTitle(title)
  doAssert foundByTitle.isSome and foundByTitle.get.handle == window
  doAssert findWindowByTitle(title & '\0').isNone, "Title lookup must match the full title"
  let waited = winWait(title, startupTimeout)
  doAssert waited.isSome and waited.get.handle == window, "Title wait must return the fixture"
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
  doAssert winWait(title, initDuration()).isNone, "A zero-timeout title wait must miss the hidden fixture"
  doAssert setWindowVisible(window, true), "Could not show the fixture"
  doAssert IsWindowVisible(window) != 0

  doAssert setWindowTopmost(window, true), "Could not set the fixture topmost"
  doAssert (GetWindowLongW(window, GWL_EXSTYLE) and WS_EX_TOPMOST) != 0
  doAssert setWindowTopmost(window, false), "Could not clear the fixture topmost state"
  doAssert (GetWindowLongW(window, GWL_EXSTYLE) and WS_EX_TOPMOST) == 0

proc checkWindowGeometry(window: HWND; pid: int) =
  doAssert windowProcess(window) == DWORD(pid), "Geometry checks require the owned fixture"
  doAssert setWindowVisible(window, false) and IsWindowVisible(window) == 0,
    "Geometry checks must hide the owned fixture before moving it"
  var original: RECT
  doAssert GetWindowRect(window, addr original) != 0, "Could not read the fixture's initial geometry"
  let x = int(original.left) + 16
  let y = int(original.top) + 12
  let width = int(original.right) - int(original.left) + 24
  let height = int(original.bottom) - int(original.top) + 16
  doAssert moveResizeWindow(window, x, y, width, height), "Could not move and resize the fixture"

  var actual: RECT
  doAssert GetWindowRect(window, addr actual) != 0, "Could not read the updated fixture geometry"
  doAssert int(actual.left) == x and int(actual.top) == y and
    int(actual.right) - int(actual.left) == width and int(actual.bottom) - int(actual.top) == height,
    "Native window geometry must match the requested position and dimensions"
  doAssert IsWindowVisible(window) == 0, "Moving and resizing must leave the fixture hidden"

proc checkWindowOpacity(window: HWND) =
  var rejected = false
  try:
    discard setWindowOpacity(0, 100)
  except ValueError:
    rejected = true
  doAssert rejected, "Opacity must reject an invalid window handle"
  doAssert not restoreWindowOpacity(nil)

  let originalStyle = GetWindowLongPtrW(window, GWL_EXSTYLE)
  doAssert (originalStyle and WS_EX_LAYERED) == 0
  discard SetWindowLongPtrW(window, GWL_EXSTYLE, originalStyle or WS_EX_LAYERED)
  doAssert (GetWindowLongPtrW(window, GWL_EXSTYLE) and WS_EX_LAYERED) != 0
  var before, after: tuple[key: COLORREF, alpha: BYTE, flags: DWORD]
  let readableBefore = GetLayeredWindowAttributes(window, addr before.key,
                                                   addr before.alpha, addr before.flags) != 0
  doAssert not readableBefore or before.flags == 0 or
    (before.flags and not DWORD(LWA_ALPHA or LWA_COLORKEY)) != 0
  rejected = false
  try:
    discard setWindowOpacity(window, 100)
  except OSError:
    rejected = true
  doAssert rejected, "Uninitialized layered state must be rejected"
  doAssert GetWindowLongPtrW(window, GWL_EXSTYLE) == (originalStyle or WS_EX_LAYERED)
  let readableAfter = GetLayeredWindowAttributes(window, addr after.key,
                                                  addr after.alpha, addr after.flags) != 0
  doAssert readableAfter == readableBefore
  if readableBefore:
    doAssert after.flags == before.flags
    if (before.flags and LWA_COLORKEY) != 0:
      doAssert after.key == before.key
    if (before.flags and LWA_ALPHA) != 0:
      doAssert after.alpha == before.alpha
  discard SetWindowLongPtrW(window, GWL_EXSTYLE, originalStyle)
  doAssert GetWindowLongPtrW(window, GWL_EXSTYLE) == originalStyle

  let base = setWindowOpacity(window, 180)
  var key: COLORREF
  var alpha: BYTE
  var flags: DWORD
  doAssert GetLayeredWindowAttributes(window, addr key, addr alpha, addr flags) != 0
  doAssert alpha == 180 and flags == LWA_ALPHA

  const colorKey = COLORREF(0x00010203)
  doAssert SetLayeredWindowAttributes(window, colorKey, 180, LWA_COLORKEY or LWA_ALPHA) != 0
  doAssert not restoreWindowOpacity(base), "Restoration must reject changed attributes"
  let change = setWindowOpacity(window, 96)
  doAssert GetLayeredWindowAttributes(window, addr key, addr alpha, addr flags) != 0
  doAssert key == colorKey and alpha == 96 and flags == (LWA_COLORKEY or LWA_ALPHA)
  doAssert restoreWindowOpacity(change)
  doAssert not restoreWindowOpacity(change)
  doAssert GetLayeredWindowAttributes(window, addr key, addr alpha, addr flags) != 0
  doAssert key == colorKey and alpha == 180 and flags == (LWA_COLORKEY or LWA_ALPHA)
  doAssert SetLayeredWindowAttributes(window, 0, 180, LWA_ALPHA) != 0
  doAssert restoreWindowOpacity(base)
  doAssert GetWindowLongPtrW(window, GWL_EXSTYLE) == originalStyle

proc checkFixture(executable: string) =
  let child = startProcess(absolutePath(executable), options = {poParentStreams})
  defer:
    if child.running:
      child.terminate()
      discard child.waitForExit(timeout = 1000)
    child.close()

  let pid = child.processID
  let className = newWideCString(fixtureClass)
  let title = "NimAHK native fixture " & $pid
  let wideTitle = newWideCString(title)
  var window: HWND
  let ready = waitUntil(proc(): bool =
    let status = child.peekExitCode()
    if status != -1:
      raise newException(IOError, "Fixture exited during startup with status " & $status)
    let candidate = FindWindowW(className, wideTitle)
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
  checkEditText(window, edit, pid)
  checkCheckboxes(window, pid)
  checkMouseCoordinates(window, edit)
  checkWindowControls(window, pid, title)
  checkWindowOpacity(window)
  checkWindowGeometry(window, pid)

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
  echo "Verified fixture discovery, Unicode edit text, checkbox states, coordinates, window controls, opacity, move and resize, and WM_CLOSE shutdown"

when isMainModule:
  if paramCount() != 1:
    quit("Usage: check_native_window <native-fixture.exe>")
  try:
    checkFixture(paramStr(1))
  except CatchableError as error:
    quit(error.msg)
