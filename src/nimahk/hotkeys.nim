## Owner-thread global hotkey registration and polling for Windows.

import std/[os, sequtils, tables]
import winim/lean

type
  HotkeyModifier* = enum
    hotkeyAlt, hotkeyControl, hotkeyShift, hotkeyWin
  HotkeyModifiers* = set[HotkeyModifier]
  HotkeyCallback* = proc() {.closure.}
  HotkeyContext* = proc(): bool {.closure.}
  HotkeyRegistration* = ref object
    id: int32
  ContextHotkeyRegistration* = ref object
    modifiers: HotkeyModifiers
    key: int
    context: HotkeyContext
    callback: HotkeyCallback
    noRepeat: bool
    active: HotkeyRegistration
  HotkeyEntry = object
    registration: HotkeyRegistration
    modifiers, key: UINT
    callback: HotkeyCallback
    context: HotkeyContext
  HotkeyRuntime* = ref object
    window: HWND
    ownerThread: DWORD
    nextId: int32
    entries: Table[int32, HotkeyEntry]
    contexts: seq[ContextHotkeyRegistration]
    polling: bool
    evaluatingContext: bool

const
  maxHotkeyId = 0xBFFF'i32
  maxHotkeyContexts = 256
  modifierFlags: array[HotkeyModifier, UINT] =
    [UINT(MOD_ALT), UINT(MOD_CONTROL), UINT(MOD_SHIFT), UINT(MOD_WIN)]
  chordModifierMask = UINT(MOD_ALT or MOD_CONTROL or MOD_SHIFT or MOD_WIN)

proc requireOwner(runtime: HotkeyRuntime) =
  if runtime.ownerThread != GetCurrentThreadId():
    raise newException(ValueError, "Hotkey runtime belongs to another thread")
  if GetWindowThreadProcessId(runtime.window, nil) != runtime.ownerThread:
    raise newException(ValueError, "Hotkey runtime window is no longer available")

proc requireOpen(runtime: HotkeyRuntime) =
  if runtime == nil or runtime.window == 0:
    raise newException(ValueError, "Hotkey runtime is closed")
  runtime.requireOwner()
  if runtime.evaluatingContext:
    raise newException(ValueError, "A hotkey context cannot call its runtime")

proc contextMatches(runtime: HotkeyRuntime; context: HotkeyContext): bool =
  if context == nil:
    return true
  runtime.evaluatingContext = true
  defer: runtime.evaluatingContext = false
  context()

proc newHotkeyRuntime*(): HotkeyRuntime =
  ## Create a private message-only window on the calling thread. Call close
  ## on this thread before it exits. The runtime needs no worker or hook.
  let runtime = HotkeyRuntime(ownerThread: GetCurrentThreadId(), nextId: 1)
  let windowClass = newWideCString("STATIC")
  runtime.window = CreateWindowExW(0, windowClass, nil, 0, 0, 0, 0, 0,
                                    HWND_MESSAGE, 0, GetModuleHandleW(nil), nil)
  if runtime.window == 0:
    raiseOSError(osLastError(), "CreateWindowExW(global hotkeys)")
  runtime

proc validateBinding(key: int; callback: HotkeyCallback) =
  if callback == nil or key < 1 or key > 254 or key == VK_F12:
    raise newException(ValueError, "Expected a callback and a valid non-F12 virtual key")

proc registerBinding(runtime: HotkeyRuntime; modifiers: HotkeyModifiers;
                     key: int; callback: HotkeyCallback; noRepeat: bool;
                     context: HotkeyContext = nil): HotkeyRegistration =
  if runtime.nextId > maxHotkeyId:
    raise newException(ValueError, "Hotkey registration IDs exhausted for this runtime")

  var chordFlags: UINT
  for modifier in modifiers:
    chordFlags = chordFlags or modifierFlags[modifier]
  let flags = if noRepeat: chordFlags or UINT(MOD_NOREPEAT) else: chordFlags
  let registration = HotkeyRegistration(id: runtime.nextId)
  if RegisterHotKey(runtime.window, registration.id, flags, UINT(key)) == 0:
    raiseOSError(osLastError(), "RegisterHotKey")
  runtime.entries[registration.id] = HotkeyEntry(registration: registration,
    modifiers: chordFlags, key: UINT(key), callback: callback, context: context)
  # Reusing an ID could deliver a queued event to a replacement callback.
  inc runtime.nextId
  registration

proc registerHotkey*(runtime: HotkeyRuntime; modifiers: HotkeyModifiers;
                     key: int; callback: HotkeyCallback;
                     noRepeat = true): HotkeyRegistration =
  ## Register a Windows virtual-key code. Windows rejection raises OSError.
  ## Registration is available while polling, including within callbacks.
  runtime.requireOpen()
  validateBinding(key, callback)
  runtime.registerBinding(modifiers, key, callback, noRepeat)

proc unregisterHotkey*(runtime: HotkeyRuntime;
                       registration: HotkeyRegistration): bool =
  ## Return false for an absent registration or one from a different runtime.
  ## On a Windows failure the registration stays tracked for cleanup.
  runtime.requireOpen()
  if registration == nil or registration.id notin runtime.entries or
      runtime.entries[registration.id].registration != registration:
    return false
  if UnregisterHotKey(runtime.window, registration.id) == 0:
    raiseOSError(osLastError(), "UnregisterHotKey")
  runtime.entries.del(registration.id)
  true

proc activateContext(runtime: HotkeyRuntime; binding: ContextHotkeyRegistration) =
  binding.active = runtime.registerBinding(binding.modifiers, binding.key,
    binding.callback, binding.noRepeat, binding.context)

proc registerContextHotkey*(runtime: HotkeyRuntime; modifiers: HotkeyModifiers;
                            key: int; context: HotkeyContext;
                            callback: HotkeyCallback;
                            noRepeat = true): ContextHotkeyRegistration =
  ## Keep a binding registered only while its context matches at refresh.
  ## Evaluate immediately, and raise OSError if initial registration conflicts.
  ## Keep predicates short and avoid calls into this runtime from a predicate.
  runtime.requireOpen()
  validateBinding(key, callback)
  if context == nil or runtime.contexts.len == maxHotkeyContexts:
    raise newException(ValueError, "Expected a context and capacity for a hotkey binding")
  let binding = ContextHotkeyRegistration(modifiers: modifiers, key: key,
    context: context, callback: callback, noRepeat: noRepeat)
  if runtime.contextMatches(context):
    runtime.activateContext(binding)
  runtime.contexts.add(binding)
  binding

proc unregisterContextHotkey*(runtime: HotkeyRuntime;
                              binding: ContextHotkeyRegistration): bool =
  ## Remove a tracked binding and release its active chord, if any.
  runtime.requireOpen()
  let index = runtime.contexts.find(binding)
  if index < 0:
    return false
  if binding.active != nil:
    discard runtime.unregisterHotkey(binding.active)
    binding.active = nil
  runtime.contexts.delete(index)
  true

proc refreshHotkeyContexts*(runtime: HotkeyRuntime) =
  ## Evaluate contexts once, release inactive chords, then register newly
  ## active chords in insertion order. Call periodically on the owner thread.
  ## Native errors raise OSError and earlier successful changes stay applied.
  ## A context change can leave a chord reserved until the next refresh, or
  ## leave a newly active chord unreserved until then. Each activation uses
  ## a fresh native ID, so close and recreate a runtime if IDs are exhausted.
  runtime.requireOpen()
  var matches: array[maxHotkeyContexts, bool]
  for index, binding in runtime.contexts:
    matches[index] = runtime.contextMatches(binding.context)
  for index, binding in runtime.contexts:
    if not matches[index] and binding.active != nil:
      discard runtime.unregisterHotkey(binding.active)
      binding.active = nil
  for index, binding in runtime.contexts:
    if matches[index] and binding.active == nil:
      runtime.activateContext(binding)

proc close*(runtime: HotkeyRuntime) =
  ## Unregister all hotkeys and destroy the private window on its owner thread.
  ## Closing an already closed runtime has no effect.
  if runtime == nil or runtime.window == 0:
    return
  runtime.requireOpen()
  var failed = false
  var firstError: OSErrorCode
  for id in toSeq(runtime.entries.keys):
    if UnregisterHotKey(runtime.window, id) != 0:
      runtime.entries.del(id)
    elif not failed:
      firstError = osLastError()
      failed = true
  if DestroyWindow(runtime.window) == 0:
    raiseOSError(osLastError(), "DestroyWindow(global hotkeys)")
  runtime.window = 0
  runtime.entries.clear()
  for binding in runtime.contexts:
    binding.active = nil
  runtime.contexts.setLen(0)
  if failed:
    raiseOSError(firstError, "UnregisterHotKey during close")

proc pollHotkeys*(runtime: HotkeyRuntime; maxMessages = 32): int =
  ## Process up to maxMessages of this runtime's queued WM_HOTKEY messages.
  ## Return the number of callbacks called. Callback exceptions propagate.
  ## A nested poll of the same runtime returns zero. Keep callbacks short.
  ## Use this poll as the consumer of the runtime's hotkey messages.
  ## Contextual callbacks recheck their condition immediately before dispatch.
  ## A discarded queued message is not replayed to the foreground application.
  runtime.requireOpen()
  if maxMessages <= 0:
    raise newException(ValueError, "Expected a positive hotkey message limit")
  if runtime.polling:
    return 0
  runtime.polling = true
  defer: runtime.polling = false

  var message: MSG
  for _ in 0 ..< maxMessages:
    let window = runtime.window
    # PeekMessage can return WM_QUIT even with an exact message filter.
    if window == 0 or PeekMessageW(addr message, window, WM_HOTKEY, WM_HOTKEY,
                                  PM_NOREMOVE or PM_QS_POSTMESSAGE) == 0 or
        message.message != WM_HOTKEY:
      break
    if PeekMessageW(addr message, window, WM_HOTKEY, WM_HOTKEY,
                    PM_REMOVE or PM_QS_POSTMESSAGE) == 0:
      break
    if message.message == WM_QUIT:
      # Preserve a quit that became visible between the two peeks.
      PostQuitMessage(cast[int32](uint32(message.wParam and WPARAM(high(uint32)))))
      break
    if message.hwnd != window or message.wParam > WPARAM(maxHotkeyId):
      continue
    let id = int32(message.wParam)
    if id in runtime.entries:
      let entry = runtime.entries[id]
      if (UINT(LOWORD(message.lParam)) and chordModifierMask) == entry.modifiers and
          UINT(HIWORD(message.lParam)) == entry.key and
          runtime.contextMatches(entry.context):
        entry.callback()
        inc result

when defined(nimahkHotkeyTestSeam):
  proc postHotkeyTestMessage*(runtime: HotkeyRuntime;
                             registration: HotkeyRegistration;
                             modifiers, key: uint16) =
    ## Post a controlled payload to the private runtime window for fixture tests.
    runtime.requireOpen()
    let payload = LPARAM((uint32(key) shl 16) or uint32(modifiers))
    if PostMessageW(runtime.window, WM_HOTKEY, WPARAM(registration.id), payload) == 0:
      raiseOSError(osLastError(), "PostMessageW(test WM_HOTKEY)")

  proc postHotkeyTestMessage*(runtime: HotkeyRuntime;
                             binding: ContextHotkeyRegistration;
                             modifiers, key: uint16) =
    runtime.requireOpen()
    if binding == nil or runtime.contexts.find(binding) < 0 or binding.active == nil:
      raise newException(ValueError, "Expected an active contextual hotkey")
    runtime.postHotkeyTestMessage(binding.active, modifiers, key)
