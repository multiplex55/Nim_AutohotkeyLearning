import std/unittest
import nimahk/waits

suite "condition waits":
  test "zero timeout checks once":
    var calls = 0
    proc absent(): bool =
      inc calls
      false
    check not waitUntil(absent, initDuration())
    check calls == 1
    check waitUntil(proc(): bool = true, initDuration())

  test "polls until success":
    var calls = 0
    proc ready(): bool =
      inc calls
      calls == 2
    check waitUntil(ready, initDuration(seconds = 2))
    check calls == 2

  test "invalid arguments and predicate failures propagate":
    expect ValueError:
      discard waitUntil(nil, initDuration())
    expect ValueError:
      discard waitUntil(proc(): bool = true, initDuration(seconds = -1))
    expect ValueError:
      discard waitUntil(proc(): bool = true, initDuration(), initDuration())
    proc failCheck(): bool = raise newException(IOError, "fixture")
    expect IOError:
      discard waitUntil(failCheck, initDuration())
