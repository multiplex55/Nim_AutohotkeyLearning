# Public API

Use `import nimahk` or `import nimahk/waits` for bounded polling. Both export Duration and initDuration. The umbrella has no WinIM, COM, GUI or runner imports.

- `waitUntil(condition, timeout, interval = initDuration(milliseconds = 10)): bool` calls a closure immediately and retries while time remains. Zero timeout allows one check. A nil predicate, negative timeout or nonpositive interval raises ValueError. Predicate exceptions propagate. The monotonic deadline limits polling, and cannot interrupt a blocking predicate. This synchronous call does not dispatch GUI messages.

Use `import nimahk/windows` for visible top-level windows. The module exports std/options. Use std/times or the umbrella for Duration constructors.

- `listWindows(includeUntitled = false)` returns a sequence of WindowInfo snapshots with handle, title and rect (x, y, width, height). Titles use a 512 UTF-16 unit buffer. Counts may change during enumeration. Failures can yield partial results.
- `findWindowByTitle(title)` selects the first exact, case-sensitive title, including empty titles. `winWait(title, timeout, options)` polls for that title and returns Option[WindowInfo]. The default timeout is three seconds. The larger of WindowPollingOptions.pollInterval and debounce controls spacing, with a one millisecond floor. Nonpositive timeouts check once.
- `windowInfo(hwnd)` and `findWindowByHandle(hwnd)` return none for invalid handles. Handles are borrowed, may be recycled, and do not establish process identity.
- `activateWindow(hwnd)` and `moveResizeWindow(hwnd, x, y, width, height, repaint = true)` return Windows success as a bool. Windows may deny foreground changes. Coordinates follow the calling process DPI context. Check ownership and use only intended targets.

Legacy modules remain available from this checkout. New opt-in APIs should keep resource ownership explicit, release on exceptions and distinguish literal text from key sequences.

## Cooperative timers and logging

Import `nimahk/timers` and create a scheduler with `newScheduler()`. Call `tick()` regularly on the same thread. See [the bounded example](../examples/timers.nim). No worker thread or message pump starts automatically.

- `scheduleOnce(delay, action)` and `scheduleRepeat(interval, action, initialDelay)` return TaskHandle. The optional initialDelay is an Option[Duration] and defaults to the interval. The equivalent block forms are `tasks.after(delay)` and `tasks.every(interval)`.
- `scheduleSequence(steps)` takes ScheduledStep values with delay and action. An empty sequence returns nil. One step at most runs per tick. Nonpositive delays are due on the next tick.
- `cancel(handle)` affects only that scheduler's matching handle. The cancelled flag records explicit cancellation. Keep callbacks short. A nested tick is ignored and additions run on a later tick. A CatchableError retires the failing task and propagates. Other tasks remain scheduled.
- `nimahk/logging` exposes newLogger, setLogLevel and trace/debug/info/warn/error with optional string pairs. Set structured to true for JSON lines. The logger writes supplied fields verbatim, so omit secrets and clipboard contents.
