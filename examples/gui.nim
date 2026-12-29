import std/os
import nimahk/gui
import nimahk/waits

proc runExample() =
  let window = newGuiWindow("NimAHK GUI example", 360, 230)
  defer: window.close()
  let edit = window.addEdit((16, 16, 300, 26))
  let checkbox = window.addCheckbox((16, 50, 150, 26), "Use a greeting")
  let list = window.addList((16, 86, 170, 64))
  let button = window.addButton((198, 86, 118, 28), "Apply")
  discard list.addItem("Hello")
  discard list.addItem("Welcome")
  list.selectIndex(0)
  button.onEvent(proc(event: GuiEventKind) =
    if event == guiClicked:
      edit.setText(
        if not checkbox.checked: ""
        elif list.selectedIndex == 1: "Welcome"
        else: "Hello")
  )
  window.show()
  discard waitUntil(proc(): bool =
    if window.isOpen:
      discard window.pollGui()
    not window.isOpen
  , initDuration(seconds = 15))

if commandLineParams() == @["--show"]:
  runExample()
else:
  echo "Usage: gui --show"
