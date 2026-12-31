## Live verification requires an independently approved disposable profile
## with Excel installed. The no-argument path does not activate Office.

import std/os
import ./disposable_shell_profile
import ../../examples/com_office

when isMainModule:
  try:
    let args = commandLineParams()
    if args.len == 2 and args[0] == "--verify-isolated-excel":
      discard requireDisposableProfile(args[1])
      runExcelScratch()
      echo "Verified Unicode and numeric cells in an unsaved Excel workbook"
    else:
      echo "Usage: check_office_excel --verify-isolated-excel <exact approved disposable profile path>"
  except CatchableError as error:
    quit(error.msg, 1)
