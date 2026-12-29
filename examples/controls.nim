import std/[os, strutils]
import nimahk/[controls, windows]

if paramCount() != 3 or paramStr(1) != "--find-edit":
  echo "Usage: controls --find-edit EXACT_WINDOW_TITLE CONTROL_ID"
else:
  let id = try:
    parseInt(paramStr(3))
  except ValueError:
    quit("Expected a numeric control ID")
  if id < int(low(int32)) or id > int(high(int32)):
    quit("Control ID is outside the Win32 range")
  let window = findWindowByTitle(paramStr(2))
  if window.isNone:
    quit("No visible matching window")
  let control = findChildControl(window.get.handle, "Edit", some(int32(id)))
  if control.isNone:
    quit("No matching direct child Edit control")
  echo "Matching edit control handle: ", control.get.handle
