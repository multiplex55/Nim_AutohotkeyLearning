## Build with -d:nimahkHotkeyTestSeam and run with --verify-timer-dispatch
## on a disposable desktop. Briefly reserves Ctrl+Alt+Shift+F23. No input is
## sent. The seam posts messages only to this fixture's private runtime.

when not defined(nimahkHotkeyTestSeam):
  {.error: "Build this fixture with -d:nimahkHotkeyTestSeam".}

import std/os
import winim/lean
import nimahk/[hotkeys, timers, waits]

const
  modifiers = {hotkeyControl, hotkeyAlt, hotkeyShift}
  rawModifiers = uint16(MOD_CONTROL or MOD_ALT or MOD_SHIFT)
  key = VK_F23
  pollBudget = 3
  queueDepth = 12

proc checkTimerDispatch() =
  let runtime = newHotkeyRuntime()
  defer: runtime.close()
  let scheduler = newScheduler()
  var hotkeyCalls, onceCalls, repeatCalls: int
  let registration = runtime.registerHotkey(modifiers, key,
    proc() = inc hotkeyCalls)

  var posted: int
  proc postTraffic(count: int) =
    for _ in 0 ..< count:
      runtime.postHotkeyTestMessage(registration, rawModifiers, uint16(key))
      inc posted

  postTraffic(queueDepth)
  discard scheduler.scheduleOnce(initDuration(milliseconds = 20),
    proc() = inc onceCalls)
  let repeating = scheduler.scheduleRepeat(initDuration(milliseconds = 15),
    proc() = inc repeatCalls)

  proc pumpBusySlice() =
    let previousCalls = hotkeyCalls
    let previousRepeats = repeatCalls
    let dispatched = runtime.pollHotkeys(pollBudget)
    doAssert dispatched == pollBudget and hotkeyCalls == previousCalls + pollBudget,
      "A poll must process only its budget while queued work remains"
    doAssert posted - hotkeyCalls == queueDepth - pollBudget,
      "The queue must remain busy when the scheduler ticks"
    scheduler.tick()
    doAssert repeatCalls <= previousRepeats + 1,
      "A repeating timer may run at most once per tick"
    doAssert onceCalls <= 1, "A one-shot timer must not run twice"
    postTraffic(dispatched)

  let timersRan = waitUntil(proc(): bool =
    pumpBusySlice()
    onceCalls == 1 and repeatCalls >= 3
  , initDuration(seconds = 3))
  doAssert timersRan, "One-shot and repeating timers did not progress under queued traffic"

  scheduler.cancel(repeating)
  doAssert repeating.cancelled
  let cancelledAt = repeatCalls
  var checkpointReached = false
  discard scheduler.scheduleOnce(initDuration(milliseconds = 60),
    proc() = checkpointReached = true)
  let checkpointRan = waitUntil(proc(): bool =
    pumpBusySlice()
    doAssert repeatCalls == cancelledAt, "Cancelled timer ran during queued traffic"
    checkpointReached
  , initDuration(seconds = 3))
  doAssert checkpointRan, "A later timer did not run after cancellation"

  for _ in 0 ..< queueDepth div pollBudget:
    doAssert runtime.pollHotkeys(pollBudget) == pollBudget
  doAssert hotkeyCalls == posted and runtime.pollHotkeys(pollBudget) == 0,
    "Controlled hotkey callbacks were lost or delivered more than once"
  scheduler.tick()
  doAssert onceCalls == 1 and repeatCalls == cancelledAt
  doAssert runtime.unregisterHotkey(registration)

when isMainModule:
  if commandLineParams() != @["--verify-timer-dispatch"]:
    quit("Usage: check_timers_hotkeys --verify-timer-dispatch " &
      "(briefly reserves Ctrl+Alt+Shift+F23)")
  try:
    checkTimerDispatch()
    echo "Verified timer progress and cancellation under bounded hotkey queue traffic"
  except CatchableError as error:
    quit(error.msg)
