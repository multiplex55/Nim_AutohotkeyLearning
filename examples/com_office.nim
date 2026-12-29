import std/os
import nimahk/com

proc runExcelScratch() =
  let session = openComSession()
  defer: session.close()
  let excel = session.createAutomation("Excel.Application")
  let books = excel.getObject("Workbooks")
  let count = books.getProperty("Count")
  if count.kind != comInteger or count.integer != 0:
    raise newException(ValueError, "Expected an Excel automation instance with no open workbooks")
  defer:
    let remaining = books.getProperty("Count")
    if remaining.kind == comInteger and remaining.integer == 0:
      discard excel.call("Quit")

  let events = excel.getProperty("EnableEvents")
  if events.kind != comBoolean:
    raise newException(ValueError, "Excel did not return its expected event setting")
  excel.setProperty("EnableEvents", comValue(false))
  defer: excel.setProperty("EnableEvents", events)
  const xlWBATWorksheet = -4167
  let book = books.callObject("Add", [comValue(xlWBATWorksheet)])
  defer: discard book.call("Close", [comValue(false)])
  let sheets = book.getObject("Worksheets")
  let sheet = sheets.getObject("Item", [comValue(1)])
  let cell = sheet.getObject("Range", [comValue("A1")])
  cell.setProperty("Value2", comValue("NimAHK scratch"))
  let readback = cell.getProperty("Value2")
  if readback.kind != comText or readback.text != "NimAHK scratch":
    raise newException(ValueError, "The scratch cell did not return its expected value")
  echo "Verified an unsaved Excel scratch cell"

if commandLineParams() != @["--excel-scratch"]:
  echo "Usage: com_office --excel-scratch (requires Excel; creates an unsaved workbook)"
else:
  runExcelScratch()
