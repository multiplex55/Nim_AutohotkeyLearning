import std/[monotimes, options, times]

import ./logging
export times.initDuration, times.Duration

type
  TaskId* = int

  TaskAction* = proc() {.closure.}

  TaskKind = enum
    tkOnce, tkRepeat, tkSequence

  ScheduledStep* = object
    delay*: Duration
    action*: TaskAction

  ScheduledTask = ref object
    id: TaskId
    kind: TaskKind
    nextRun: MonoTime
    interval: Duration
    action: TaskAction
    steps: seq[ScheduledStep]
    stepIndex: int
    handle: TaskHandle
    finished: bool

  TaskHandle* = ref object
    id*: TaskId
    cancelled*: bool

  Scheduler* = ref object
    tasks: seq[ScheduledTask]
    ticking: bool
    nextId: TaskId
    logger*: Logger

proc newScheduler*(logger: Logger = nil): Scheduler =
  Scheduler(tasks: @[], nextId: 1, logger: logger)

proc cancel*(scheduler: Scheduler, handle: TaskHandle) =
  if scheduler == nil or handle == nil:
    return
  for task in scheduler.tasks.mitems:
    if task.handle == handle:
      handle.cancelled = true
      if scheduler.logger != nil:
        scheduler.logger.debug("Cancelled scheduled task", [("id", $handle.id)])
      break

proc scheduleOnce*(scheduler: Scheduler, delay: Duration,
    action: TaskAction): TaskHandle =
  if scheduler == nil:
    return nil
  scheduler.nextId.inc
  let task = ScheduledTask(
    id: scheduler.nextId - 1,
    kind: tkOnce,
    nextRun: getMonoTime() + delay,
    interval: delay,
    action: action,
    steps: @[]
  )
  task.handle = TaskHandle(id: task.id)
  scheduler.tasks.add(task)
  if scheduler.logger != nil:
    scheduler.logger.debug("Scheduled one-shot task", [("id", $task.id), (
        "delay", $delay.inMilliseconds)])
  task.handle

proc scheduleRepeat*(scheduler: Scheduler, interval: Duration,
    action: TaskAction, initialDelay: Option[Duration] = none(
    Duration)): TaskHandle =
  if scheduler == nil:
    return nil
  scheduler.nextId.inc
  let startAfter = initialDelay.get(interval)
  let task = ScheduledTask(
    id: scheduler.nextId - 1,
    kind: tkRepeat,
    nextRun: getMonoTime() + startAfter,
    interval: interval,
    action: action,
    steps: @[]
  )
  task.handle = TaskHandle(id: task.id)
  scheduler.tasks.add(task)
  if scheduler.logger != nil:
    scheduler.logger.debug("Scheduled repeating task", [("id", $task.id), (
        "interval", $interval.inMilliseconds)])
  task.handle

proc scheduleSequence*(scheduler: Scheduler, steps: seq[
    ScheduledStep]): TaskHandle =
  if scheduler == nil or steps.len == 0:
    return nil
  scheduler.nextId.inc
  let firstDelay = steps[0].delay
  let task = ScheduledTask(
    id: scheduler.nextId - 1,
    kind: tkSequence,
    nextRun: getMonoTime() + firstDelay,
    steps: steps,
    stepIndex: 0
  )
  task.handle = TaskHandle(id: task.id)
  scheduler.tasks.add(task)
  if scheduler.logger != nil:
    scheduler.logger.debug("Scheduled sequence", [("id", $task.id), ("steps", $steps.len)])
  task.handle

proc tick*(scheduler: Scheduler) =
  ## Run each due task at most once. New timers start on the next tick.
  ## A failing callback ends its own task and propagates the exception.
  if scheduler == nil or scheduler.ticking or scheduler.tasks.len == 0: return
  scheduler.ticking = true
  defer:
    scheduler.ticking = false
    var kept = 0
    for i in 0 ..< scheduler.tasks.len:
      if not scheduler.tasks[i].finished and not scheduler.tasks[i].handle.cancelled:
        if kept != i: scheduler.tasks[kept] = scheduler.tasks[i]
        inc kept
    scheduler.tasks.setLen(kept)

  let now = getMonoTime()
  let count = scheduler.tasks.len
  for i in 0 ..< count:
    let task = scheduler.tasks[i]
    if task.handle.cancelled or now < task.nextRun: continue
    try:
      case task.kind
      of tkOnce:
        if task.action != nil: task.action()
        task.finished = true
      of tkRepeat:
        if task.action != nil: task.action()
        task.nextRun = now + task.interval
      of tkSequence:
        let step = task.steps[task.stepIndex]
        if step.action != nil: step.action()
        inc task.stepIndex
        if task.stepIndex == task.steps.len:
          task.finished = true
        else:
          task.nextRun = now + task.steps[task.stepIndex].delay
    except CatchableError:
      task.finished = true
      raise

template after*(scheduler: Scheduler, delay: Duration, body: untyped): TaskHandle =
  scheduler.scheduleOnce(delay, proc() = body)

template every*(scheduler: Scheduler, interval: Duration, body: untyped): TaskHandle =
  scheduler.scheduleRepeat(interval, proc() = body)
