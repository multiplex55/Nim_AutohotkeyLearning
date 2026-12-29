import std/os
import winim/lean
import nimahk/keyboard

let args = commandLineParams()
if args.len != 3 or args[0] != "--send-text" or args[1].len == 0:
  echo "Usage: keyboard --send-text \"exact foreground window title\" \"literal text\""
else:
  let target = FindWindowW(nil, newWideCString(args[1]))
  if target == 0 or GetForegroundWindow() != target:
    quit("The named window is not in the foreground.")
  sendText(args[2])
