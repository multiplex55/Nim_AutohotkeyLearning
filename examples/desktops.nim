import std/[os, strutils]
import nimahk/desktops

when isMainModule:
  let args = commandLineParams()
  if args.len == 2 and args[0] == "--query":
    let window = VirtualDesktopWindow(parseBiggestInt(args[1]))
    echo "Virtual desktop: ", windowDesktopId(window)
    echo "On current desktop: ", isWindowOnCurrentDesktop(window)
  else:
    echo "Usage: desktops --query DECIMAL_HWND"
