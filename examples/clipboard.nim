import std/os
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
elif args.len == 2 and args[0] == "--set":
  clipboardApi.setText(args[1])
  echo "Replaced clipboard contents with text."
else:
  echo "Usage: clipboard --has-text | --wait-change | --clear | --set \"new clipboard text\""
