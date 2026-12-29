## Synchronous condition polling with a monotonic timeout.
import std/[monotimes, os, times]
export times.Duration, times.initDuration

proc waitUntil*(condition: proc(): bool {.closure.}, timeout: Duration,
                interval = initDuration(milliseconds = 10)): bool =
  ## Check immediately, even with a zero timeout. Exceptions propagate.
  ## The condition must return promptly. This does not pump Windows messages.
  if condition == nil or timeout < initDuration() or interval <= initDuration():
    raise newException(ValueError, "Expected a condition, nonnegative timeout and positive interval")
  let start = getMonoTime()
  while true:
    if condition(): return true
    let remaining = timeout - (getMonoTime() - start)
    if remaining <= initDuration(): return false
    let delay = min(interval, remaining).inMilliseconds
    sleep(int(clamp(delay, 1'i64, high(int32).int64)))
    if getMonoTime() - start >= timeout: return false
