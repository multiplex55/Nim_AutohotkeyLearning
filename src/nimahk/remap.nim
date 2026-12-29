## Explicit, owner-thread virtual-key remapping for the Windows input desktop.

import std/[atomics, os]
import winim/lean
import ./keyboard

type
  KeyRemap* = tuple[source, destination: int]
  RemapInputError* = object of OSError
  SourceState = enum
    sourceIdle, sourcePassThrough, sourceSuppressed, sourceReleasePending
  RemapEntry = object
    destination: VirtualKey
    destinationCode: int32
    sourceState: SourceState
    ownsDown: bool
  KeyboardRemapper* = ref object
    hook: HHOOK
    ownerThread: DWORD
    enabled: bool
    entries: array[256, RemapEntry]
    sourceCodes: seq[uint8]
    destinationSources: array[256, int16]
    hasError: bool
    errorCode: int32

var remapInUse: Atomic[bool]
var threadRemapper {.threadvar.}: KeyboardRemapper

proc recordError(runtime: KeyboardRemapper; error: ref KeyboardInputError) =
  if not runtime.hasError:
    runtime.hasError = true
    runtime.errorCode = error.errorCode

proc sendDown(runtime: KeyboardRemapper; entry: var RemapEntry): bool =
  try:
    keyDown(entry.destination)
    entry.ownsDown = true
    true
  except KeyboardInputError as error:
    runtime.recordError(error)
    false

proc sendUp(runtime: KeyboardRemapper; entry: var RemapEntry): bool =
  try:
    keyUp(entry.destination)
    entry.ownsDown = false
    true
  except KeyboardInputError as error:
    runtime.recordError(error)
    false

proc remapHook(code: int32; message: WPARAM; data: LPARAM): LRESULT {.stdcall.} =
  let runtime = threadRemapper
  if code != HC_ACTION or runtime == nil or not runtime.enabled:
    return CallNextHookEx(0, code, message, data)

  let event = cast[ptr KBDLLHOOKSTRUCT](data)
  if event == nil or event.vkCode > 255 or
      (event.flags and DWORD(LLKHF_INJECTED)) != 0 or
      event.dwExtraInfo == syntheticKeyboardMarker:
    return CallNextHookEx(0, code, message, data)
  let down = message == WPARAM(WM_KEYDOWN) or message == WPARAM(WM_SYSKEYDOWN)
  let up = message == WPARAM(WM_KEYUP) or message == WPARAM(WM_SYSKEYUP)
  if not (down or up):
    return CallNextHookEx(0, code, message, data)

  let index = int(event.vkCode)
  let source = runtime.destinationSources[index]
  if source >= 0 and down:
    let downstream = CallNextHookEx(0, code, message, data)
    if downstream == 0:
      # Transfer the release only if the physical down reaches the input queue.
      runtime.entries[source].ownsDown = false
      if runtime.entries[source].sourceState == sourceReleasePending:
        runtime.entries[source].sourceState = sourceIdle
    return downstream

  template entry: untyped = runtime.entries[index]
  if entry.destinationCode != 0:
    if down:
      case entry.sourceState
      of sourceIdle:
        if GetAsyncKeyState(entry.destinationCode) < 0 or
            not runtime.sendDown(entry):
          entry.sourceState = sourcePassThrough
        else:
          entry.sourceState = sourceSuppressed
          return 1
      of sourceSuppressed:
        if entry.ownsDown:
          discard runtime.sendDown(entry)
        return 1
      of sourceReleasePending:
        # Continue withholding this source while its prior release is unresolved.
        return 1
      of sourcePassThrough:
        discard
    else:
      case entry.sourceState
      of sourceSuppressed, sourceReleasePending:
        if entry.ownsDown and not runtime.sendUp(entry):
          entry.sourceState = sourceReleasePending
        else:
          entry.sourceState = sourceIdle
        return 1
      of sourcePassThrough:
        entry.sourceState = sourceIdle
      of sourceIdle:
        discard
  CallNextHookEx(0, code, message, data)

proc requireOwner(runtime: KeyboardRemapper) =
  if runtime == nil or runtime.ownerThread != GetCurrentThreadId():
    raise newException(ValueError, "Expected the owner thread of the keyboard remapper")

proc resolveCode(code: int): int =
  case code
  of VK_SHIFT, VK_CONTROL, VK_MENU:
    raise newException(ValueError, "Use a specific left or right modifier virtual key")
  else:
    discard virtualKey(code)
    code

proc startRemapper*(mappings: openArray[KeyRemap]): KeyboardRemapper =
  ## Install one low-level hook on the calling thread. The caller must pump
  ## messages and close the remapper on this same thread. Each virtual-key
  ## number may appear only once across all source and destination keys.
  ## Extended variants that share a VK (such as both Enter keys) are not
  ## distinguished. Sources already held at startup are sampled after installing
  ## the hook, and are passed through until released. Windows does not make
  ## this snapshot and hook activation atomic. Input from other applications
  ## and Windows may be blocked by OS boundaries. Windows can remove a stalled
  ## low-level hook.
  if mappings.len == 0 or mappings.len > 127:
    raise newException(ValueError, "Expected 1 to 127 keyboard remappings")

  let runtime = KeyboardRemapper(ownerThread: GetCurrentThreadId())
  var used: set[uint8]
  for index in 0 ..< runtime.destinationSources.len:
    runtime.destinationSources[index] = -1
  for mapping in mappings:
    let source = resolveCode(mapping.source)
    let destination = resolveCode(mapping.destination)
    if source == destination or uint8(source) in used or uint8(destination) in used:
      raise newException(ValueError, "Remapping source and destination keys must be distinct")
    used.incl(uint8(source))
    used.incl(uint8(destination))
    runtime.sourceCodes.add(uint8(source))
    runtime.entries[source].destination = virtualKey(destination)
    runtime.entries[source].destinationCode = int32(destination)
    runtime.destinationSources[destination] = int16(source)
  var available = false
  if not remapInUse.compareExchange(available, true):
    raise newException(ValueError, "Only one keyboard remapper may be open in this process")
  threadRemapper = runtime
  runtime.hook = SetWindowsHookExW(int32(WH_KEYBOARD_LL), remapHook, GetModuleHandleW(nil), 0)
  if runtime.hook == 0:
    let error = osLastError()
    threadRemapper = nil
    remapInUse.store(false)
    raiseOSError(error, "SetWindowsHookExW(keyboard remapper)")
  for source in runtime.sourceCodes:
    if GetAsyncKeyState(int32(source)) < 0:
      runtime.entries[source].sourceState = sourcePassThrough
  runtime.enabled = true
  runtime

proc checkRemapError*(runtime: KeyboardRemapper) =
  ## Raise the first remapping send failure since the last check. An initial
  ## failed down passes the source press through. A failed owned release is
  ## retained for a later source release or close retry.
  runtime.requireOwner()
  if runtime.hasError:
    runtime.hasError = false
    var error = newException(RemapInputError, "SendInput failed during keyboard remapping")
    error.errorCode = runtime.errorCode
    raise error

proc close*(runtime: KeyboardRemapper) =
  ## Unhook and release every destination still owned by the runtime. On
  ## cleanup failure the runtime retains unresolved ownership, and close may
  ## be retried on the same thread. Nil and fully closed handles are no-ops.
  ## Closing while a remapped source is held can pass its later physical up
  ## without a matching source down. Simultaneous input and close are not
  ## atomic, so prefer closing with the configured keys released.
  if runtime == nil:
    return
  runtime.requireOwner()
  if threadRemapper != runtime:
    return

  if runtime.hook != 0:
    if UnhookWindowsHookEx(runtime.hook) == 0:
      let error = osLastError()
      if error.int != ERROR_INVALID_HOOK_HANDLE:
        raiseOSError(error, "UnhookWindowsHookEx(keyboard remapper)")
    runtime.hook = 0
  runtime.enabled = false

  var failed = false
  runtime.hasError = false
  for code in runtime.sourceCodes:
    if runtime.entries[code].ownsDown and not runtime.sendUp(runtime.entries[code]):
      failed = true
  if failed:
    runtime.checkRemapError()

  threadRemapper = nil
  remapInUse.store(false)
