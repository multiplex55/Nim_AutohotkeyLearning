import std/os
import nimahk/[hotkeys, waits]
import winim/lean

proc listen(title = "") =
  let runtime = newHotkeyRuntime()
  defer: runtime.close()
  var pressed = false
  let markPressed = proc() = pressed = true
  let modifiers = {hotkeyControl, hotkeyAlt, hotkeyShift}
  if title.len == 0:
    discard runtime.registerHotkey(modifiers, VK_F10, markPressed)
  else:
    let wideTitle = newWideCString(title)
    let matchesForeground = proc(): bool =
      let target = FindWindowW(nil, wideTitle)
      target != 0 and GetForegroundWindow() == target
    discard runtime.registerContextHotkey(modifiers, VK_F10,
      matchesForeground, markPressed)

  echo "Press Ctrl+Alt+Shift+F10 within 15 seconds."
  if waitUntil(proc(): bool =
    if title.len != 0:
      runtime.refreshHotkeyContexts()
    discard runtime.pollHotkeys()
    pressed
  , initDuration(seconds = 15)):
    echo "Hotkey received."

let args = commandLineParams()
if args == @["--listen"]:
  listen()
elif args.len == 2 and args[0] == "--listen-when" and args[1].len != 0:
  listen(args[1])
else:
  echo "Usage: hotkeys --listen | --listen-when \"exact foreground title\""
