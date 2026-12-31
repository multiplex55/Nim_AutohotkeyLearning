import std/os
import nimahk/dialogs

let arguments = commandLineParams()
let textFilters = [
  FileDialogFilter(name: "Text files", pattern: "*.txt"),
  FileDialogFilter(name: "All files", pattern: "*.*")]
if arguments == @["--message"]:
  let choice = messageBox(noDialogOwner, "Continue with the example?", "NimAHK",
                          messageOkCancel, messageInformation)
  echo choice
elif arguments == @["--input"]:
  let value = inputBox(noDialogOwner, "Enter a label for this example.", "NimAHK",
    "Sample label")
  echo (if value.isSome: "Label accepted." else: "Canceled.")
elif arguments == @["--open"]:
  let selection = openFileDialog(noDialogOwner, "Choose a text file", textFilters)
  echo (if selection.isSome: "File selected." else: "Canceled.")
elif arguments.len == 2 and arguments[0] == "--open-in":
  let selection = openFileDialogInFolder(noDialogOwner, arguments[1],
    "Choose a text file", textFilters)
  echo (if selection.isSome: "File selected." else: "Canceled.")
elif arguments == @["--save"]:
  let selection = saveFileDialog(noDialogOwner, "Choose an output path", "example.txt")
  echo (if selection.isSome: "Path selected." else: "Canceled.")
else:
  echo "Usage: dialogs --message | --input | --open | --open-in DIRECTORY | --save"
