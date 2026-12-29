import std/os
import nimahk/clipboard as clipboardApi

let args = commandLineParams()
if args == @["--has-text"]:
  echo "Clipboard text available: ", clipboardApi.getText().isSome
elif args.len == 2 and args[0] == "--set":
  clipboardApi.setText(args[1])
  echo "Replaced clipboard contents with text."
else:
  echo "Usage: clipboard --has-text | --set \"new clipboard text\""
