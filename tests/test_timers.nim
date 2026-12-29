import std/[unittest, options]
import nimahk/timers

const zero = initDuration()

suite "cooperative timers":
  test "defer additions and ignore nested ticks":
    let s = newScheduler()
    var seen: seq[int]
    discard s.after(zero):
      seen.add 1
      discard s.after(zero): seen.add 2
      s.tick()
    s.tick()
    check seen == @[1]
    s.tick()
    s.tick()
    check seen == @[1, 2]

  test "handle identity and cancellation during dispatch":
    let s = newScheduler()
    let other = newScheduler()
    var count = 0
    var later: TaskHandle
    let first = s.after(zero): s.cancel(later)
    later = s.after(zero): inc count
    let foreign = other.after(zero): inc count
    s.cancel(foreign)
    check not first.cancelled
    s.tick()
    check count == 0
    check later.cancelled
    check not first.cancelled
    other.tick()
    check count == 1

  test "repeating callback cancels itself":
    let s = newScheduler()
    var count = 0
    var h: TaskHandle
    proc stop() =
      inc count
      s.cancel(h)
    h = s.scheduleRepeat(zero, stop, some(zero))
    s.tick()
    s.tick()
    check count == 1

  test "failure retires only its own task":
    let s = newScheduler()
    var count = 0
    discard s.after(zero): raise newException(IOError, "fixture")
    discard s.after(zero): inc count
    expect IOError: s.tick()
    s.tick()
    check count == 1

  test "sequence advances one step per tick":
    let s = newScheduler()
    var count = 0
    proc step() = inc count
    discard s.scheduleSequence(@[ScheduledStep(action: step), ScheduledStep(action: step)])
    s.tick()
    check count == 1
    s.tick()
    s.tick()
    check count == 2
