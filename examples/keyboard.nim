import std/[os, strutils]
import winim/lean
import nimahk/keyboard

let args = commandLineParams()
let parsing = args.len == 2 and args[0] == "--parse-chord"
let typing = args.len == 3 and args[0] == "--send-text"
let holding = args.len == 3 and args[0] == "--hold-f24"
let chording = args.len == 3 and args[0] == "--send-chord"
if parsing:
  try:
    echo "Chord contains ", parseChord(args[1]).len, " keys."
  except CatchableError as error:
    quit(error.msg, 1)
elif not (typing or holding or chording):
  echo "Usage: keyboard --parse-chord Ctrl+Alt+NumpadEnter"
  echo "       keyboard --send-chord \"exact foreground window title\" Ctrl+Alt+NumpadEnter"
  echo "       keyboard --send-text \"exact foreground window title\" \"literal text\""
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
    elif chording:
      sendChord(args[2])
    else:
      let duration = initDuration(milliseconds = parseInt(args[2]))
      holdKey(virtualKey(VK_F24), duration)
  except CatchableError as error:
    quit(error.msg)
