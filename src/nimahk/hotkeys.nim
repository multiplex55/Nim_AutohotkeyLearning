## Owner-thread global hotkey registration and polling for Windows.

import std/[os, sequtils, tables]
import winim/lean

type
  HotkeyModifier* = enum
    hotkeyAlt, hotkeyControl, hotkeyShift, hotkeyWin
  HotkeyModifiers* = set[HotkeyModifier]
  HotkeyCallback* = proc() {.closure.}
  HotkeyRegistration* = ref object
    id: int32
  HotkeyEntry = object
    registration: HotkeyRegistration
    modifiers, key: UINT
    callback: HotkeyCallback
  HotkeyRuntime* = ref object
    window: HWND
    ownerThread: DWORD
    nextId: int32
    entries: Table[int32, HotkeyEntry]
    polling: bool

const
  maxHotkeyId = 0xBFFF'i32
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

proc registerHotkey*(runtime: HotkeyRuntime; modifiers: HotkeyModifiers;
                     key: int; callback: HotkeyCallback;
                     noRepeat = true): HotkeyRegistration =
  ## Register a Windows virtual-key code. Windows rejection raises OSError.
  ## Registration is available while polling, including within callbacks.
  runtime.requireOpen()
  if callback == nil or key < 1 or key > 254 or key == VK_F12:
    raise newException(ValueError, "Expected a callback and a valid non-F12 virtual key")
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
    modifiers: chordFlags, key: UINT(key), callback: callback)
  # Reusing an ID could deliver a queued event to a replacement callback.
  inc runtime.nextId
  registration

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

proc close*(runtime: HotkeyRuntime) =
  ## Unregister all hotkeys and destroy the private window on its owner thread.
  ## Closing an already closed runtime has no effect.
  if runtime == nil or runtime.window == 0:
    return
  runtime.requireOwner()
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
  if failed:
    raiseOSError(firstError, "UnregisterHotKey during close")

proc pollHotkeys*(runtime: HotkeyRuntime; maxMessages = 32): int =
  ## Process up to maxMessages of this runtime's queued WM_HOTKEY messages.
  ## Return the number of callbacks called. Callback exceptions propagate.
  ## A nested poll of the same runtime returns zero. Keep callbacks short.
  ## Use this poll as the consumer of the runtime's hotkey messages.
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
          UINT(HIWORD(message.lParam)) == entry.key:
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
