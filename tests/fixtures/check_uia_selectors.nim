## Starts one owned native fixture and queries only its UI Automation tree.

import std/[os, strutils]
import winim/lean
import nimahk/[controls, processes, uia, waits]

const
  fixtureClass = "NimAHK.NativeFixture"
  editId = 101'i32
  readOnlyEditId = 102'i32
  passwordEditId = 103'i32
  editControlType = 50004'i32
  buttonId = 201'i32
  buttonControlType = 50000'i32
  invokedText = "fixture button invoked"
  startupTimeout = initDuration(seconds = 5)
  shutdownTimeout = initDuration(seconds = 2)
  poll = initDuration()

proc windowPid(hwnd: HWND): DWORD =
  discard GetWindowThreadProcessId(hwnd, addr result)

proc checkFixture(executable: string) =
  let child = launchProcess(executable)
  defer:
    try:
      if child.waitForExit(poll).isNone:
        discard child.terminate(1)
        discard child.waitForExit(shutdownTimeout)
    finally:
      child.close()

  let pid = child.processId()
  let title = newWideCString("NimAHK native fixture " & $pid)
  let className = newWideCString(fixtureClass)
  var window: HWND
  if not waitUntil(proc(): bool =
    if child.waitForExit(poll).isSome:
      raise newException(IOError, "Fixture exited before its window became ready")
    let candidate = FindWindowW(className, title)
    if candidate == 0 or windowPid(candidate) != cast[DWORD](uint32(pid)) or
        IsWindowVisible(candidate) == 0:
      return false
    window = candidate
    true
  , startupTimeout):
    raise newException(IOError, "Timed out waiting for the owned fixture window")

  let edit = GetDlgItem(window, editId)
  if edit == 0 or GetParent(edit) != window or IsWindowUnicode(edit) == 0 or
      windowPid(edit) != cast[DWORD](uint32(pid)):
    raise newException(IOError, "Fixture has no owned Unicode EDIT control")
  let editControl = findChildControl(window, "Edit", some(editId))
  doAssert editControl.isSome and editControl.get.handle == edit
  let button = GetDlgItem(window, buttonId)
  if button == 0 or GetParent(button) != window or IsWindowUnicode(button) == 0 or
      windowPid(button) != cast[DWORD](uint32(pid)):
    raise newException(IOError, "Fixture has no owned Unicode BUTTON control")

  block:
    let session = openUia()
    defer: session.close()
    let byId = session.findControl(window, UiaSelector(automationId: $editId))
    doAssert byId.isSome, "Expected the fixture's AutomationId"
    let matched = byId.get()
    doAssert matched.automationId == $editId
    doAssert cmpIgnoreCase(matched.className, "Edit") == 0
    doAssert matched.controlType == editControlType
    let byClassAndType = session.findControl(window,
      UiaSelector(className: matched.className, controlType: editControlType))
    doAssert byClassAndType.isSome and byClassAndType.get.automationId == $editId
    doAssert session.findControl(window, UiaSelector(
      automationId: $editId, className: matched.className, controlType: editControlType)).isSome
    let missing = UiaSelector(
      automationId: "NimAHK missing fixture selector", controlType: editControlType)
    doAssert session.findControl(window, missing).isNone
    doAssert session.invokeControl(window, missing) == uiaNotFound
    doAssert session.invokeControl(window, UiaSelector(
      automationId: $editId, controlType: editControlType)) == uiaInvokeUnsupported

    let buttonSelector = UiaSelector(automationId: $buttonId, controlType: buttonControlType)
    let matchedButton = session.findControl(window, buttonSelector)
    doAssert matchedButton.isSome and matchedButton.get.canInvoke
    doAssert cmpIgnoreCase(matchedButton.get.className, "Button") == 0

    let editSelector = UiaSelector(automationId: $editId, controlType: editControlType)
    let initial = session.readControlValue(window, editSelector)
    doAssert initial.status == uiaValueOk and initial.value == ""
    const unicodeValue = "Fixture: \u03A9 \u{1F98A}"
    doAssert session.setControlValue(window, editSelector, unicodeValue) == uiaValueOk
    let updated = session.readControlValue(window, editSelector)
    doAssert updated.status == uiaValueOk and updated.value == unicodeValue
    doAssert getControlText(editControl.get) == unicodeValue
    doAssert session.setControlValue(window, editSelector, "") == uiaValueOk
    doAssert getControlText(editControl.get) == ""

    doAssert session.readControlValue(window, missing).status == uiaValueNotFound
    doAssert session.setControlValue(window, missing, "unused") == uiaValueNotFound
    doAssert session.readControlValue(window, buttonSelector).status == uiaValueUnsupported
    doAssert session.setControlValue(window, buttonSelector, "unused") == uiaValueUnsupported

    let readOnlySelector = UiaSelector(automationId: $readOnlyEditId, controlType: editControlType)
    let readOnly = session.readControlValue(window, readOnlySelector)
    doAssert readOnly.status == uiaValueOk and readOnly.value == "Fixture read-only"
    doAssert session.setControlValue(window, readOnlySelector, "unused") == uiaValueReadOnly
    let unchanged = session.readControlValue(window, readOnlySelector)
    doAssert unchanged.status == uiaValueOk and unchanged.value == readOnly.value

    let passwordSelector = UiaSelector(automationId: $passwordEditId, controlType: editControlType)
    let protected = session.readControlValue(window, passwordSelector)
    doAssert protected.status == uiaValueProtected and protected.value == ""
    doAssert session.setControlValue(window, passwordSelector, "unused") == uiaValueProtected

    doAssert getControlText(editControl.get) != invokedText
    doAssert session.invokeControl(window, buttonSelector) == uiaInvoked
    doAssert waitUntil(proc(): bool = getControlText(editControl.get) == invokedText,
      shutdownTimeout), "Fixture button did not change the owned Edit control"

  if child.waitForExit(poll).isSome or windowPid(window) != cast[DWORD](uint32(pid)):
    raise newException(IOError, "Fixture window disappeared before shutdown")
  if PostMessageW(window, WM_CLOSE, 0, 0) == 0:
    raiseOSError(osLastError(), "PostMessageW(WM_CLOSE)")
  let status = child.waitForExit(shutdownTimeout)
  if status.isNone or status.get() != 0:
    raise newException(IOError, "Fixture did not shut down cleanly")
  echo "Verified UI Automation selectors, Invoke and Value against the owned fixture"

when isMainModule:
  if paramCount() != 1:
    quit("Usage: check_uia_selectors <native-fixture.exe>")
  try:
    checkFixture(paramStr(1))
  except CatchableError as error:
    quit(error.msg)
