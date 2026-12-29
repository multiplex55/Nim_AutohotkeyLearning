import std/os
import nimahk/monitors

if commandLineParams() != @["--list"]:
  echo "Usage: monitors --list"
else:
  for monitor in listMonitors():
    echo (if monitor.primary: "Primary monitor " else: "Monitor "), monitor.bounds,
      " work area ", monitor.workArea
