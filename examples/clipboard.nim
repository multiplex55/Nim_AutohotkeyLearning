import std/[os, unicode]
import nimahk/clipboard as clipboardApi

let args = commandLineParams()
if args == @["--has-text"]:
  echo "Clipboard text available: ", clipboardApi.getText().isSome
elif args == @["--wait-change"]:
  let baseline = clipboardApi.clipboardSequence()
  let change = clipboardApi.waitForChange(baseline, initDuration(seconds = 5))
  echo "Clipboard changed within five seconds: ", change.isSome
elif args == @["--clear"]:
  clipboardApi.clear()
  echo "Cleared all clipboard formats."
elif args == @["--trim-text"]:
  let snapshot = clipboardApi.snapshotText()
  if snapshot.text.isNone:
    echo "No clipboard text is available."
  else:
    let original = snapshot.text.get()
    let trimmed = unicode.strip(original)
    if trimmed == original:
      echo "Clipboard text is already trimmed."
    elif clipboardApi.replaceTextIfUnchanged(trimmed, snapshot.sequence).isSome:
      echo "Replaced clipboard formats with trimmed text."
    else:
      echo "Clipboard changed during trimming. The newer contents were preserved."
elif args.len == 2 and args[0] == "--set":
  clipboardApi.setText(args[1])
  echo "Replaced clipboard contents with text."
else:
  echo "Usage: clipboard --has-text | --wait-change | --clear | --trim-text | --set \"new clipboard text\""
  echo "--trim-text replaces all clipboard formats with the trimmed Unicode text if it changes."
