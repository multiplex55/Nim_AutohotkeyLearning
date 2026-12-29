## Owns every HWND used below. No real mouse or keyboard events are sent.

import std/os
import winim/lean
import nimahk/gui

proc postNotification(window: GuiWindow; control: GuiControl; notification: int) =
  let id = GetDlgCtrlID(control.handle)
  let command = WPARAM(uint32(id) or (uint32(notification) shl 16))
  if PostMessageW(window.handle, WM_COMMAND, command, LPARAM(control.handle)) == 0:
    raiseOSError(osLastError(), "PostMessageW(owned GUI notification)")

proc exerciseGui() =
  let window = newGuiWindow("NimAHK GUI integration fixture", 340, 240)
  defer: window.close()
  let edit = window.addEdit((12, 12, 260, 25), "Start")
  let button = window.addButton((12, 48, 110, 24), "Apply")
  let checkbox = window.addCheckbox((132, 48, 140, 24), "Selection")
  let list = window.addList((12, 86, 170, 65))
  for control in [edit, button, checkbox, list]:
    doAssert GetParent(control.handle) == window.handle
    doAssert IsWindowUnicode(control.handle) != 0
  doAssert edit.text == "Start"
  edit.setText("Fixture \u03A9 \u{1F98A}")
  doAssert edit.text == "Fixture \u03A9 \u{1F98A}"
  doAssert not checkbox.checked
  checkbox.setChecked(true)
  doAssert checkbox.checked
  doAssert list.addItem("First") == 0
  doAssert list.addItem("Second") == 1
  doAssert list.selectedIndex == -1
  list.selectIndex(1)
  doAssert list.selectedIndex == 1
  list.selectIndex(-1)
  doAssert list.selectedIndex == -1

  var events: seq[GuiEventKind]
  button.onEvent(proc(event: GuiEventKind) =
    events.add(event)
    edit.setText("Button handler reached the owned Edit")
  )
  checkbox.onEvent(proc(event: GuiEventKind) = events.add(event))
  list.onEvent(proc(event: GuiEventKind) = events.add(event))
  edit.onEvent(proc(event: GuiEventKind) = events.add(event))
  window.postNotification(button, BN_CLICKED)
  window.postNotification(checkbox, BN_CLICKED)
  window.postNotification(list, LBN_SELCHANGE)
  var processed = 0
  for _ in 0 ..< 32:
    let dispatched = window.pollGui(1)
    doAssert dispatched <= 1
    processed += dispatched
    if processed == 4:
      break
  doAssert events == @[guiClicked, guiTextChanged, guiCheckedChanged, guiSelectionChanged]
  doAssert edit.text == "Button handler reached the owned Edit"

  let ownedWindow = window.handle
  let ownedEdit = edit.handle
  if PostMessageW(ownedWindow, WM_CLOSE, 0, 0) == 0:
    raiseOSError(osLastError(), "PostMessageW(owned GUI close)")
  for _ in 0 ..< 32:
    if not window.isOpen:
      break
    discard window.pollGui(1)
  doAssert not window.isOpen
  doAssert IsWindow(ownedWindow) == 0 and IsWindow(ownedEdit) == 0
  window.close() # Release the window class after native close.
  window.close()
  echo "Verified owned Win32 GUI controls, typed events, and cleanup"

when isMainModule:
  exerciseGui()
