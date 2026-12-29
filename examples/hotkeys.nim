import std/os
import nimahk/[hotkeys, waits]

proc listen() =
  let runtime = newHotkeyRuntime()
  defer: runtime.close()
  var pressed = false
  discard runtime.registerHotkey({hotkeyControl, hotkeyAlt, hotkeyShift}, 0x79,
    proc() = pressed = true)

  echo "Press Ctrl+Alt+Shift+F10 within 15 seconds."
  if waitUntil(proc(): bool =
    discard runtime.pollHotkeys()
    pressed
  , initDuration(seconds = 15)):
    echo "Hotkey received."

if commandLineParams() == @["--listen"]:
  listen()
else:
  echo "Usage: hotkeys --listen"
