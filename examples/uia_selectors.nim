import std/[os, strutils]
import nimahk/uia

if paramCount() != 3 or paramStr(1) != "--find-id":
  echo "Usage: uia_selectors --find-id DECIMAL_HWND AUTOMATION_ID"
else:
  try:
    let window = cast[UiaWindow](parseBiggestUInt(paramStr(2)))
    let session = openUia()
    defer: session.close()
    let matched = session.findControl(window, UiaSelector(automationId: paramStr(3)))
    if matched.isSome:
      echo "Matched child. Control type: ", matched.get.controlType,
        ", supports Invoke: ", matched.get.canInvoke
    else:
      echo "No matching child"
  except CatchableError as error:
    quit(error.msg)
