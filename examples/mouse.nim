import std/os
import nimahk/mouse

if commandLineParams() != @["--position"]:
  echo "Usage: mouse --position"
else:
  try:
    let cursor = cursorPosition()
    echo "Screen cursor (", cursor.x, ", ", cursor.y, ")"
  except OSError as error:
    quit("Could not read the cursor on the current input desktop: " & error.msg)
