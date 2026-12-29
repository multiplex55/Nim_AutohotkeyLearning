import nimahk
import nimahk/timers

let tasks = newScheduler()
var count = 0
let timer = tasks.every(initDuration(milliseconds = 20)):
  inc count
let finished = waitUntil(proc(): bool =
  tasks.tick()
  count == 3
, initDuration(seconds = 2))
tasks.cancel(timer)
if not finished: quit("Timer timed out")
echo count
