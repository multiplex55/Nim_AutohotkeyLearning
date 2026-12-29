## Run on a disposable desktop with --verify-registration.
## Briefly reserves Ctrl+Alt+Shift+F24. Sends no input.
## Build with -d:nimahkHotkeyTestSeam to also test controlled dispatch.

import std/os
import winim/lean
import nimahk/hotkeys

const
  modifiers = {hotkeyControl, hotkeyAlt, hotkeyShift}

proc noAction() =
  discard

proc registerAndRelease() =
  let runtime = newHotkeyRuntime()
  defer: runtime.close()

  let first = runtime.registerHotkey(modifiers, VK_F24, noAction)
  block:
    let challenger = newHotkeyRuntime()
    defer: challenger.close()
    var rejected = false
    try:
      discard challenger.registerHotkey(modifiers, VK_F24, noAction)
    except OSError as error:
      if error.errorCode != int32(ERROR_HOTKEY_ALREADY_REGISTERED):
        raise
      rejected = true
    if not rejected:
      raise newException(IOError, "Conflicting hotkey registration was accepted")

  if not runtime.unregisterHotkey(first):
    raise newException(IOError, "Explicit hotkey removal failed")

  # Keep the replacement registered until runtime cleanup.
  discard runtime.registerHotkey(modifiers, VK_F24, noAction)
  if runtime.unregisterHotkey(first):
    raise newException(IOError, "Removed token matched a replacement registration")

proc checkRegistration() =
  registerAndRelease()
  let runtime = newHotkeyRuntime()
  defer: runtime.close()
  let registration = runtime.registerHotkey(modifiers, VK_F24, noAction)
  if not runtime.unregisterHotkey(registration):
    raise newException(IOError, "Hotkey removal after runtime cleanup failed")

when defined(nimahkHotkeyTestSeam):
  proc checkDispatch() =
    const
      rawModifiers = uint16(MOD_CONTROL or MOD_ALT or MOD_SHIFT)
      rawKey = uint16(VK_F24)
      sentinel = UINT(WM_APP + 1)
      quitCode = 73'i32

    let runtime = newHotkeyRuntime()
    defer: runtime.close()
    var first: HotkeyRegistration
    var firstCalls, replacementCalls: int
    first = runtime.registerHotkey(modifiers, VK_F24, proc() =
      inc firstCalls
      doAssert runtime.unregisterHotkey(first)
      let replacement = runtime.registerHotkey(modifiers, VK_F24, proc() =
        inc replacementCalls)
      runtime.postHotkeyTestMessage(replacement, rawModifiers, rawKey)
      doAssert runtime.pollHotkeys() == 0, "Nested poll dispatched a callback"
    )

    if PostThreadMessageW(GetCurrentThreadId(), sentinel, 1, 2) == 0:
      raiseOSError(osLastError(), "PostThreadMessageW(test sentinel)")
    runtime.postHotkeyTestMessage(first, rawModifiers, uint16(VK_F23))
    runtime.postHotkeyTestMessage(first, uint16(MOD_CONTROL), rawKey)
    runtime.postHotkeyTestMessage(first, rawModifiers, rawKey)
    runtime.postHotkeyTestMessage(first, rawModifiers, rawKey)

    doAssert runtime.pollHotkeys(1) == 0, "Wrong key matched"
    doAssert runtime.pollHotkeys(1) == 0, "Wrong modifiers matched"
    doAssert runtime.pollHotkeys(1) == 1
    doAssert firstCalls == 1 and replacementCalls == 0
    doAssert runtime.pollHotkeys(1) == 0, "Stale message matched replacement"
    doAssert runtime.pollHotkeys(1) == 1
    doAssert firstCalls == 1 and replacementCalls == 1
    doAssert runtime.pollHotkeys() == 0

    var message: MSG
    doAssert PeekMessageW(addr message, HWND(-1), sentinel, sentinel, PM_REMOVE) != 0
    doAssert message.message == sentinel and message.wParam == 1 and message.lParam == 2

    PostQuitMessage(quitCode)
    doAssert runtime.pollHotkeys() == 0
    # PostQuitMessage generates WM_QUIT only after real queued messages are
    # drained. Emulate the owning message loop on this disposable test thread.
    var sawQuit = false
    for _ in 0 ..< 64:
      if PeekMessageW(addr message, 0, 0, 0, PM_REMOVE) == 0:
        break
      if message.message == WM_QUIT:
        doAssert message.wParam == WPARAM(quitCode)
        sawQuit = true
        break
    doAssert sawQuit, "Hotkey polling lost the owner's pending WM_QUIT"

  proc checkContextualRegistration() =
    const
      rawModifiers = uint16(MOD_CONTROL or MOD_ALT or MOD_SHIFT)
      rawKey = uint16(VK_F24)
    let runtime = newHotkeyRuntime()
    defer: runtime.close()
    let challenger = newHotkeyRuntime()
    defer: challenger.close()

    var firstMatches, secondMatches: bool
    var firstCalls, secondCalls: int
    let first = runtime.registerContextHotkey(modifiers, VK_F24,
      proc(): bool = firstMatches, proc() = inc firstCalls)
    let second = runtime.registerContextHotkey(modifiers, VK_F24,
      proc(): bool = secondMatches, proc() = inc secondCalls)

    let external = challenger.registerHotkey(modifiers, VK_F24, noAction)
    firstMatches = true
    var rejected = false
    try:
      runtime.refreshHotkeyContexts()
    except OSError as error:
      if error.errorCode != int32(ERROR_HOTKEY_ALREADY_REGISTERED):
        raise
      rejected = true
    doAssert rejected, "An activating context must report a native conflict"
    doAssert challenger.unregisterHotkey(external)
    runtime.refreshHotkeyContexts()

    runtime.postHotkeyTestMessage(first, rawModifiers, rawKey)
    doAssert runtime.pollHotkeys() == 1 and firstCalls == 1
    runtime.postHotkeyTestMessage(first, rawModifiers, rawKey)
    firstMatches = false
    doAssert runtime.pollHotkeys() == 0 and firstCalls == 1,
      "Dispatch should recheck a context before the next refresh"

    runtime.postHotkeyTestMessage(first, rawModifiers, rawKey)
    secondMatches = true
    runtime.refreshHotkeyContexts()
    runtime.postHotkeyTestMessage(second, rawModifiers, rawKey)
    doAssert runtime.pollHotkeys() == 1 and firstCalls == 1 and secondCalls == 1,
      "Switching contexts must release the chord and ignore the stale message"

    doAssert runtime.unregisterContextHotkey(second)
    doAssert not runtime.unregisterContextHotkey(second)
    let afterRemoval = challenger.registerHotkey(modifiers, VK_F24, noAction)
    doAssert challenger.unregisterHotkey(afterRemoval)
    doAssert runtime.unregisterContextHotkey(first)

when isMainModule:
  if paramCount() != 1 or paramStr(1) != "--verify-registration":
    quit("Usage: check_hotkeys --verify-registration (reserves Ctrl+Alt+Shift+F24 briefly)")
  try:
    checkRegistration()
    echo "Verified native hotkey registration, conflict rejection, removal, and cleanup"
    when defined(nimahkHotkeyTestSeam):
      checkDispatch()
      echo "Verified bounded hotkey dispatch, replacement, and queue isolation"
      checkContextualRegistration()
      echo "Verified contextual registration, conflicts, and dispatch rechecks"
  except CatchableError as error:
    quit(error.msg)
