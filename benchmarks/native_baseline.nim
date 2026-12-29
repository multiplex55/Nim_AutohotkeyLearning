## Build a release executable for comparable measurements. Run with no
## arguments for local enumeration, scheduler, process and idle baselines.
## Optional --posted-hotkeys additionally requires -d:nimahkHotkeyTestSeam
## and a disposable desktop. It briefly reserves Ctrl+Alt+Shift+F22.
## No input is sent. These measurements are local observations, with no
## comparison against AutoHotkey or extrapolation to an interactive desktop.

import std/[algorithm, monotimes, options, os, times]
import winim/lean
import winim/inc/psapi
import nimahk/[processes, timers, windows]

when defined(nimahkHotkeyTestSeam):
  import nimahk/hotkeys

const
  warmups = 3
  samples = 11
  childTimeout = initDuration(seconds = 5)
  idleIntervalMs = 250
  idleSamples = 3

proc collect(name: string; operations: int; batch: proc()) =
  var results: array[samples, int64]
  for i in 0 ..< warmups + samples:
    let start = getMonoTime()
    batch()
    let elapsed = (getMonoTime() - start).inNanoseconds
    if i >= warmups:
      results[i - warmups] = elapsed div operations.int64
  results.sort()
  echo name, " samples=", samples, " warmups=", warmups,
    " operations_per_sample=", operations, " unit=ns/op min=", results[0],
    " median=", results[samples div 2], " max=", results[^1]

proc runChild(mode: string) =
  let child = launchProcess(getAppFilename(), [mode])
  defer: child.close()
  let childExit = child.waitForExit(childTimeout)
  if childExit.isNone:
    discard child.terminate()
    discard child.waitForExit(childTimeout)
    raise newException(IOError, "Benchmark child exceeded its deadline")
  if childExit.get() != 0:
    raise newException(IOError, "Benchmark child failed with status " & $childExit.get())

proc childCpuTime(): uint64 =
  var created, exited, kernel, user: FILETIME
  if GetProcessTimes(GetCurrentProcess(), addr created, addr exited,
                     addr kernel, addr user) == 0:
    raiseOSError(osLastError(), "GetProcessTimes(benchmark child)")
  let kernelTicks = (uint64(cast[uint32](kernel.dwHighDateTime)) shl 32) or
                    uint64(cast[uint32](kernel.dwLowDateTime))
  let userTicks = (uint64(cast[uint32](user.dwHighDateTime)) shl 32) or
                  uint64(cast[uint32](user.dwLowDateTime))
  kernelTicks + userTicks

proc measureChildIdle() =
  var counters = PROCESS_MEMORY_COUNTERS(cb: DWORD(sizeof(PROCESS_MEMORY_COUNTERS)))
  for i in 1 .. idleSamples:
    let start = getMonoTime()
    let cpuStart = childCpuTime()
    sleep(idleIntervalMs)
    let cpuTicks = childCpuTime() - cpuStart
    let elapsed = (getMonoTime() - start).inNanoseconds
    if GetProcessMemoryInfo(GetCurrentProcess(), addr counters, counters.cb) == 0:
      raiseOSError(osLastError(), "GetProcessMemoryInfo(benchmark child)")
    echo "owned_child_idle sample=", i, " wall_ns=", elapsed,
      " cpu_100ns_ticks=", cpuTicks, " working_set_bytes=", counters.WorkingSetSize

proc measureWindows() =
  const iterations = 32
  var observed: int
  collect("visible_window_enumeration", iterations, proc() =
    for _ in 0 ..< iterations:
      observed += listWindows().len
  )
  echo "visible_window_enumeration total_entries_observed=", observed

proc measureTimers() =
  const iterations = 1_000
  var callbacks: int
  let scheduler = newScheduler()
  let task = scheduler.scheduleRepeat(initDuration(), proc() = inc callbacks)
  defer: scheduler.cancel(task)
  collect("cooperative_due_timer_tick", iterations, proc() =
    let previous = callbacks
    for _ in 0 ..< iterations:
      scheduler.tick()
    if callbacks - previous != iterations:
      raise newException(IOError, "Unexpected benchmark timer callback count")
  )

when defined(nimahkHotkeyTestSeam):
  proc measurePostedHotkeys() =
    const
      iterations = 256
      modifiers = {hotkeyControl, hotkeyAlt, hotkeyShift}
      rawModifiers = uint16(MOD_CONTROL or MOD_ALT or MOD_SHIFT)
      key = VK_F22
    let runtime = newHotkeyRuntime()
    defer: runtime.close()
    var callbacks: int
    let registration = runtime.registerHotkey(modifiers, key, proc() = inc callbacks)
    collect("controlled_posted_hotkey_round_trip", iterations, proc() =
      let previous = callbacks
      for _ in 0 ..< iterations:
        runtime.postHotkeyTestMessage(registration, rawModifiers, uint16(key))
        if runtime.pollHotkeys(1) != 1:
          raise newException(IOError, "Unexpected benchmark hotkey dispatch count")
      if callbacks - previous != iterations:
        raise newException(IOError, "Unexpected benchmark hotkey callback count")
    )

when isMainModule:
  try:
    let args = commandLineParams()
    if args == @["--startup-child"]:
      discard
    elif args == @["--idle-child"]:
      measureChildIdle()
    elif args.len == 0 or args == @["--posted-hotkeys"]:
      let withHotkeys = args.len == 1
      when not defined(nimahkHotkeyTestSeam):
        if withHotkeys:
          quit("Rebuild with -d:nimahkHotkeyTestSeam for --posted-hotkeys.")
      echo "native_baseline pointer_bits=", sizeof(pointer) * 8,
        " release=", defined(release)
      measureWindows()
      measureTimers()
      collect("owned_child_launch_to_exit", 1, proc() = runChild("--startup-child"))
      runChild("--idle-child")
      when defined(nimahkHotkeyTestSeam):
        if withHotkeys:
          measurePostedHotkeys()
    else:
      quit("Usage: native_baseline [--posted-hotkeys]")
  except CatchableError as error:
    quit(error.msg)
