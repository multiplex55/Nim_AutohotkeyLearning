import std/os
import nimahk/dialogs

let arguments = commandLineParams()
if arguments == @["--message"]:
  let choice = messageBox(noDialogOwner, "Continue with the example?", "NimAHK",
                          messageOkCancel, messageInformation)
  echo choice
elif arguments == @["--input"]:
  let value = inputBox(noDialogOwner, "Enter a label for this example.", "NimAHK",
    "Sample label")
  echo (if value.isSome: "Label accepted." else: "Canceled.")
elif arguments == @["--open"]:
  let selection = openFileDialog(noDialogOwner, "Choose a text file",
    [FileDialogFilter(name: "Text files", pattern: "*.txt"),
     FileDialogFilter(name: "All files", pattern: "*.*")])
  echo (if selection.isSome: "File selected." else: "Canceled.")
elif arguments == @["--save"]:
  let selection = saveFileDialog(noDialogOwner, "Choose an output path", "example.txt")
  echo (if selection.isSome: "Path selected." else: "Canceled.")
else:
  echo "Usage: dialogs --message | --input | --open | --save"
