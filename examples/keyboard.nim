import std/[os, strutils]
import winim/lean
import nimahk/keyboard

let args = commandLineParams()
let typing = args.len == 3 and args[0] == "--send-text"
let holding = args.len == 3 and args[0] == "--hold-f24"
if not (typing or holding):
  echo "Usage: keyboard --send-text \"exact foreground window title\" \"literal text\""
  echo "       keyboard --hold-f24 \"exact foreground window title\" milliseconds"
else:
  if args[1].len == 0:
    quit("Provide the exact title of the intended foreground window.")
  let target = FindWindowW(nil, newWideCString(args[1]))
  if target == 0 or GetForegroundWindow() != target:
    quit("The named window is not in the foreground.")
  try:
    if typing:
      sendText(args[2])
    else:
      let duration = initDuration(milliseconds = parseInt(args[2]))
      holdKey(virtualKey(VK_F24), duration)
  except CatchableError as error:
    quit(error.msg)
