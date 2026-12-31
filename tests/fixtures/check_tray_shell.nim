## Live checks require an independently approved disposable Shell profile.
## Run without arguments to print usage without registering a tray icon.

import std/os
import nimahk/[tray, waits]
import ./disposable_shell_profile

const
  gestureTimeout = initDuration(seconds = 20)
  tooltip = "NimAHK tray fixture"
  actionLabel = "Confirm tray fixture"

proc prompt(instruction: string) =
  echo instruction
  flushFile(stdout)

proc verifyTray(expectedProfile: string) =
  discard requireDisposableProfile(expectedProfile)

  var icon: TrayIcon
  var activated, menuExpected, actionSelected: bool
  icon = openTrayIcon(tooltip, proc(event: TrayEvent) =
    case event.kind
    of trayActivate:
      activated = true
    of trayContextMenu:
      if menuExpected and not actionSelected:
        discard icon.showTrayMenu(event, [
          TrayMenuItem(label: actionLabel, action: proc() = actionSelected = true)
        ]))
  defer: icon.close()

  prompt("Watch for the synthetic NimAHK tray fixture notification. Record whether Windows displays it.")
  icon.notify(tooltip, "Synthetic notification area test")
  prompt("Windows accepted the notification request.")

  prompt("Activate the NimAHK tray fixture icon within 20 seconds.")
  if not waitUntil(proc(): bool =
    discard icon.pollTrayEvents()
    activated
  , gestureTimeout):
    raise newException(IOError, "Tray activation did not reach the fixture")

  menuExpected = true
  prompt("Open the fixture icon's context menu within 20 seconds and select Confirm tray fixture.")
  prompt("The menu is modal. Select the item or press Escape to close it.")
  if not waitUntil(proc(): bool =
    discard icon.pollTrayEvents()
    actionSelected
  , gestureTimeout):
    raise newException(IOError, "Tray menu selection did not reach the fixture")

  icon.close()
  echo "Verified tray activation, context menu action, and icon cleanup"

when isMainModule:
  try:
    let args = commandLineParams()
    if args.len == 2 and args[0] == "--verify-isolated-tray":
      verifyTray(args[1])
    else:
      echo "Usage: check_tray_shell --verify-isolated-tray <exact approved disposable profile path>"
  except CatchableError as error:
    quit(error.msg, 1)
