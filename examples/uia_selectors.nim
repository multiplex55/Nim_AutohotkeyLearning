import std/[os, strutils]
import nimahk/uia

if paramCount() != 3 or paramStr(1) notin ["--find-id", "--read-value"]:
  echo "Usage: uia_selectors --find-id|--read-value DECIMAL_HWND AUTOMATION_ID"
else:
  try:
    let window = cast[UiaWindow](parseBiggestUInt(paramStr(2)))
    let session = openUia()
    defer: session.close()
    let selector = UiaSelector(automationId: paramStr(3))
    if paramStr(1) == "--read-value":
      let reading = session.readControlValue(window, selector)
      if reading.status == uiaValueOk:
        echo "Read value (", reading.value.len, " UTF-8 bytes)"
      else:
        echo reading.status
    else:
      let matched = session.findControl(window, selector)
      if matched.isSome:
        echo "Matched child. Control type: ", matched.get.controlType,
          ", supports Invoke: ", matched.get.canInvoke
      else:
        echo "No matching child"
  except CatchableError as error:
    quit(error.msg)
