import std/os
import nimahk/com

proc checkDictionary() =
  let session = openComSession()
  defer: session.close()
  let dictionary = session.createAutomation("Scripting.Dictionary")
  defer: dictionary.close()

  let mode = dictionary.getProperty("CompareMode")
  doAssert mode.kind == comInteger and mode.integer == 0
  dictionary.setProperty("CompareMode", comValue(1))
  let updatedMode = dictionary.getProperty("CompareMode")
  doAssert updatedMode.kind == comInteger and updatedMode.integer == 1

  let value = "fixture ĕ 🐙"
  discard dictionary.call("Add", [comValue("NimAHK"), comValue(value)])
  let count = dictionary.getProperty("Count")
  doAssert count.kind == comInteger and count.integer == 1
  let exists = dictionary.call("Exists", [comValue("NIMAHK")])
  doAssert exists.kind == comBoolean and exists.boolean
  let readback = dictionary.getProperty("Item", [comValue("nimahk")])
  doAssert readback.kind == comText and readback.text == value

  var missing = false
  try:
    discard dictionary.getProperty("NimAHKMissingFixtureMember")
  except ComError as error:
    missing = error.hresult < 0
  doAssert missing

  dictionary.close()
  var rejected = false
  try:
    discard dictionary.getProperty("Count")
  except ValueError:
    rejected = true
  doAssert rejected
  echo "Verified COM Automation property, method, Unicode and cleanup behavior"

proc checkXmlObjects() =
  let session = openComSession()
  defer: session.close()
  let document = session.createAutomation("Msxml2.DOMDocument.6.0")
  document.setProperty("async", comValue(false))
  let element = document.callObject("createElement", [comValue("detached")])
  let elementName = element.getProperty("nodeName")
  doAssert elementName.kind == comText and elementName.text == "detached"
  let loaded = document.call("loadXML", [comValue("<fixture>local test</fixture>")])
  doAssert loaded.kind == comBoolean and loaded.boolean
  let root = document.getObject("documentElement")
  let contents = root.getProperty("text")
  doAssert contents.kind == comText and contents.text == "local test"
  session.close()
  var rejected = false
  try:
    discard root.getProperty("text")
  except ValueError:
    rejected = true
  doAssert rejected
  echo "Verified COM Automation object results and session-owned release"

when isMainModule:
  checkDictionary()
  if commandLineParams() == @["--xml"]:
    checkXmlObjects()
