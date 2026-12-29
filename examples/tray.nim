import std/os
import nimahk/[tray, waits]

proc listen() =
  var activated = false
  let icon = openTrayIcon("NimAHK tray example", proc(event: TrayEvent) =
    if event.kind == trayActivate:
      activated = true)
  defer: icon.close()
  echo "Activate the NimAHK tray icon within 15 seconds."
  if waitUntil(proc(): bool =
    discard icon.pollTrayEvents()
    activated
  , initDuration(seconds = 15)):
    echo "Tray icon activated."

if commandLineParams() == @["--listen"]:
  listen()
else:
  echo "Usage: tray --listen"
