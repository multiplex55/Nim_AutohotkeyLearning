when isMainModule:
  import std/os
import nimahk/com

proc runExcelScratch*() =
  let session = openComSession()
  defer: session.close()
  let excel = session.createAutomation("Excel.Application")
  let visible = excel.getProperty("Visible")
  if visible.kind != comBoolean or visible.boolean:
    raise newException(ValueError, "Expected a hidden Excel automation instance")
  let books = excel.getObject("Workbooks")
  let count = books.getProperty("Count")
  if count.kind != comInteger or count.integer != 0:
    raise newException(ValueError, "Expected an Excel automation instance with no open workbooks")
  defer:
    let remaining = books.getProperty("Count")
    if remaining.kind == comInteger and remaining.integer == 0:
      let stillVisible = excel.getProperty("Visible")
      if stillVisible.kind == comBoolean and not stillVisible.boolean:
        discard excel.call("Quit")

  let events = excel.getProperty("EnableEvents")
  if events.kind != comBoolean:
    raise newException(ValueError, "Excel did not return its expected event setting")
  defer: excel.setProperty("EnableEvents", events)
  excel.setProperty("EnableEvents", comValue(false))
  const xlWBATWorksheet = -4167
  let book = books.callObject("Add", [comValue(xlWBATWorksheet)])
  defer: discard book.call("Close", [comValue(false)])
  let sheets = book.getObject("Worksheets")
  let sheet = sheets.getObject("Item", [comValue(1)])
  const sampleText = "NimAHK scratch \u96EA \u{1F98A}"
  const sampleNumber = 42.5
  let textCell = sheet.getObject("Range", [comValue("A1")])
  let numberCell = sheet.getObject("Range", [comValue("B1")])
  textCell.setProperty("Value2", comValue(sampleText))
  numberCell.setProperty("Value2", comValue(sampleNumber))
  let textReadback = textCell.getProperty("Value2")
  if textReadback.kind != comText or textReadback.text != sampleText:
    raise newException(ValueError, "The Excel scratch text cell did not round-trip")
  let numberReadback = numberCell.getProperty("Value2")
  if numberReadback.kind != comFloat or numberReadback.number != sampleNumber:
    raise newException(ValueError, "The Excel scratch numeric cell did not round-trip")

when isMainModule:
  if commandLineParams() != @["--excel-scratch"]:
    echo "Usage: com_office --excel-scratch (requires Excel; creates an unsaved workbook)"
  else:
    runExcelScratch()
    echo "Verified Unicode and numeric cells in an unsaved Excel workbook"
