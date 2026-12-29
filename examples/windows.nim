import std/[os, strutils]
import nimahk/windows

if paramCount() != 2 or paramStr(1) notin ["--class", "--pid"]:
  echo "Usage: windows --class CLASS_NAME | --pid PROCESS_ID"
else:
  let query = paramStr(2)
  let found =
    if paramStr(1) == "--class":
      findWindowByClass(query)
    else:
      try:
        findWindowByProcessId(parseInt(query))
      except ValueError:
        quit("Expected a numeric process ID")
  if found.isSome:
    echo "Matching window handle: ", found.get.handle
  else:
    echo "No visible matching window"
