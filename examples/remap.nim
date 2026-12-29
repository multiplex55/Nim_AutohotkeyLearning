import std/os
import nimahk/[remap, waits]
import winim/lean

proc runExample() =
  let runtime = startRemapper([(source: VK_F23, destination: VK_F24)])
  defer: runtime.close()
  echo "Remapping F23 to F24 on this input desktop for up to 10 seconds."
  discard waitUntil(proc(): bool =
    var message: MSG
    # PeekMessage also delivers the nonqueued low-level hook notifications.
    # Leave queued messages with the owner loop.
    let pending = PeekMessageW(addr message, 0, WM_NULL, WM_NULL, PM_NOREMOVE)
    runtime.checkRemapError()
    pending != 0 and message.message == WM_QUIT
  , initDuration(seconds = 10))

if commandLineParams() == @["--remap-f23"]:
  try:
    runExample()
  except CatchableError as error:
    quit(error.msg)
else:
  echo "Usage: remap --remap-f23"
