## Windows keyboard input for the current foreground target.

import std/[os, times]
import winim/lean

export times.Duration, times.initDuration

type
  VirtualKey* = object
    code: WORD
    extended: bool

  KeyboardInputError* = object of OSError
    requestedEvents*, insertedEvents*, failedReleases*: int

const
  maxTimedDelayMs = 60_000
  maxKeyRepeats = 1_000
  syntheticKeyboardMarker* = ULONG_PTR(0x4E41484B)
  leftShift* = VirtualKey(code: VK_LSHIFT)
  leftControl* = VirtualKey(code: VK_LCONTROL)
  leftAlt* = VirtualKey(code: VK_LMENU)
  rightShift* = VirtualKey(code: VK_RSHIFT)
  rightControl* = VirtualKey(code: VK_RCONTROL, extended: true)
  rightAlt* = VirtualKey(code: VK_RMENU, extended: true)

proc isKeyboardCode(code: int): bool =
  (code == VK_CANCEL or code in 0x08..0xFE) and
    code notin [VK_PROCESSKEY, VK_PACKET]

proc virtualKey*(code: int; extended = false): VirtualKey =
  ## Construct a virtual key from its Windows code. Generic modifiers use
  ## their left-hand variant. Pass extended for variants such as keypad Enter.
  if not isKeyboardCode(code):
    raise newException(ValueError, "Expected a Windows keyboard virtual-key code")
  case code
  of VK_SHIFT: return leftShift
  of VK_CONTROL: return leftControl
  of VK_MENU: return leftAlt
  else: discard
  result.code = WORD(code)
  result.extended = extended or code in [VK_RCONTROL, VK_RMENU, VK_LWIN,
    VK_RWIN, VK_APPS, VK_PRIOR, VK_NEXT, VK_END, VK_HOME, VK_LEFT, VK_UP,
    VK_RIGHT, VK_DOWN, VK_INSERT, VK_DELETE, VK_DIVIDE, VK_NUMLOCK, VK_SNAPSHOT]

proc keyEvent(key: VirtualKey; released: bool): INPUT =
  if not isKeyboardCode(int(key.code)):
    raise newException(ValueError, "Expected an initialized keyboard virtual key")
  result.type = INPUT_KEYBOARD
  result.ki.wVk = key.code
  result.ki.dwExtraInfo = syntheticKeyboardMarker
  if key.extended:
    result.ki.dwFlags = KEYEVENTF_EXTENDEDKEY
  if released:
    result.ki.dwFlags = result.ki.dwFlags or KEYEVENTF_KEYUP

when defined(nimahkKeyboardTestSeam):
  type
    KeyboardTestSender* = proc(events: openArray[INPUT]): int {.closure.}
    KeyboardTestKeyState* = proc(code: int32): bool {.closure.}
    KeyboardTestPause* = proc(milliseconds: int) {.closure.}

  var keyboardTestSender: KeyboardTestSender
  var keyboardTestKeyState: KeyboardTestKeyState
  var keyboardTestPause: KeyboardTestPause

  proc configureKeyboardTest*(sender: KeyboardTestSender;
                              keyState: KeyboardTestKeyState = nil;
                              pause: KeyboardTestPause = nil) =
    keyboardTestSender = sender
    keyboardTestKeyState = keyState
    keyboardTestPause = pause

  proc insert(events: var openArray[INPUT]): int =
    if keyboardTestSender == nil:
      raise newException(ValueError, "No keyboard test sender configured")
    keyboardTestSender(events)

  proc isHeld(code: WORD): bool =
    keyboardTestKeyState != nil and keyboardTestKeyState(int32(code))

  proc pauseKeyTiming(milliseconds: int) =
    if milliseconds > 0 and keyboardTestPause != nil:
      keyboardTestPause(milliseconds)
else:
  proc insert(events: var openArray[INPUT]): int =
    int(SendInput(UINT(events.len), addr events[0], int32(sizeof(INPUT))))

  template isHeld(code: WORD): bool =
    GetAsyncKeyState(int32(code)) < 0

  proc pauseKeyTiming(milliseconds: int) =
    if milliseconds > 0:
      sleep(milliseconds)

proc raiseInputError(osCode: OSErrorCode; requested, inserted, failedReleases: int) =
  var error = newException(KeyboardInputError,
    "SendInput inserted " & $inserted & " of " & $requested & " keyboard events")
  error.errorCode = int32(osCode)
  error.requestedEvents = requested
  error.insertedEvents = inserted
  error.failedReleases = failedReleases
  if failedReleases != 0:
    error.msg.add(" (" & $failedReleases & " cleanup releases also failed)")
  raise error

proc sendSingle(key: VirtualKey; released: bool) =
  var events = [keyEvent(key, released)]
  SetLastError(0)
  let inserted = insert(events)
  if inserted != 1:
    raiseInputError(osLastError(), 1, inserted, 0)

proc keyDown*(key: VirtualKey) =
  ## Press a key. The caller must release a successfully pressed key.
  sendSingle(key, false)

proc keyUp*(key: VirtualKey) =
  ## Release a key previously pressed by the caller.
  sendSingle(key, true)

proc sendChord*(keys: openArray[VirtualKey]) =
  ## Press each key in order, then release in reverse order. An empty chord
  ## does nothing. Duplicate and currently held keys are refused.
  if keys.len == 0:
    return
  if keys.len > 254:
    raise newException(ValueError, "Too many keys in a chord")

  var seen: set[uint8]
  var events = newSeq[INPUT](2 * keys.len)
  for i, key in keys:
    events[i] = keyEvent(key, false)
    let code = uint8(key.code)
    if code in seen:
      raise newException(ValueError, "Duplicate keyboard key in chord")
    seen.incl(code)
    events[events.high - i] = keyEvent(key, true)
  for key in keys:
    if isHeld(key.code):
      raise newException(KeyboardInputError, "A chord key is already down")

  SetLastError(0)
  let inserted = insert(events)
  if inserted == events.len:
    return
  let osCode = osLastError()
  # For a partial ordered batch, the final `held` releases correspond exactly
  # to keys whose down event succeeded and whose up event did not.
  let held = min(inserted, events.len - inserted)
  var failedReleases = 0
  for i in events.len - held ..< events.len:
    var release = [events[i]]
    if insert(release) != 1:
      inc failedReleases
  raiseInputError(osCode, events.len, inserted, failedReleases)

proc tapKey*(key: VirtualKey) =
  sendChord([key])

proc timingMilliseconds(duration: Duration): int =
  if duration < initDuration() or duration > initDuration(milliseconds = maxTimedDelayMs):
    raise newException(ValueError, "Keyboard timing must be between zero and 60 seconds")
  let milliseconds = duration.inMilliseconds
  # Round sub-millisecond requests up to the sleep API's resolution.
  int(milliseconds) + ord(duration > initDuration(milliseconds = milliseconds))

proc finishHold(key: VirtualKey; prior: ref Exception = nil) =
  try:
    keyUp(key)
  except KeyboardInputError as releaseError:
    var repairDetails: string
    try:
      keyUp(key)
    except KeyboardInputError as error:
      repairDetails = "OS code " & $error.errorCode
    except CatchableError as error:
      repairDetails = "an exception (" & error.msg & ")"
    if repairDetails.len != 0:
      releaseError.failedReleases = 1
      releaseError.msg.add(" (retrying key release also failed with " & repairDetails & ")")
    else:
      releaseError.msg.add(" (retrying key release succeeded)")
    if prior != nil:
      prior.msg.add(". Key release reported OS code " & $releaseError.errorCode &
                    ". " & releaseError.msg)
    else:
      raise releaseError
  except CatchableError as releaseError:
    if prior == nil:
      raise
    prior.msg.add(". Key release failed. " & releaseError.msg)

proc holdKey*(key: VirtualKey; duration: Duration) =
  ## Press for a requested zero-to-60-second delay and release. Refuses a key
  ## already down and retries a failed release once. The calling thread blocks
  ## without pumping messages. Keep the intended window in the foreground.
  let milliseconds = timingMilliseconds(duration)
  discard keyEvent(key, false)
  if isHeld(key.code):
    raise newException(KeyboardInputError, "The hold key is already down")
  keyDown(key)
  try:
    pauseKeyTiming(milliseconds)
  except:
    finishHold(key, getCurrentException())
    raise
  finishHold(key)

proc repeatKey*(key: VirtualKey; count: int; interval = initDuration()) =
  ## Send 1 to 1000 complete taps, with the requested interval between taps.
  ## Total requested sleep is limited to 60 seconds. The calling thread
  ## blocks without pumping messages. Keep the intended window in the foreground.
  let milliseconds = timingMilliseconds(interval)
  if count < 1 or count > maxKeyRepeats or
      (count > 1 and milliseconds > maxTimedDelayMs div (count - 1)):
    raise newException(ValueError, "Expected 1 to 1000 taps with at most 60 seconds of delay")
  for i in 0 ..< count:
    if i != 0:
      pauseKeyTiming(milliseconds)
    tapKey(key)

proc sendText*(text: string) =
  ## Insert literal UTF-8 as UTF-16 keyboard packets into the foreground
  ## target. The target must support Unicode packets. Invalid UTF-8 and
  ## embedded NUL raise ValueError before any events are sent.
  if text.len == 0:
    return
  if '\0' in text or text.len > int(high(int32)):
    raise newException(ValueError, "Expected text without NUL within the Win32 length limit")
  let length = MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS,
    cast[LPCCH](text.cstring), int32(text.len), nil, 0)
  if length == 0:
    raise newException(ValueError, "Expected valid UTF-8 keyboard text")
  if length > high(int32) div 2:
    raise newException(ValueError, "Too many UTF-16 units for keyboard input")
  var units = newSeq[WCHAR](length)
  if MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, cast[LPCCH](text.cstring),
      int32(text.len), addr units[0], length) != length:
    raiseOSError(osLastError(), "MultiByteToWideChar")

  var events = newSeq[INPUT](2 * int(length))
  for i, unit in units:
    var down: INPUT
    down.type = INPUT_KEYBOARD
    down.ki = KEYBDINPUT(wScan: unit, dwFlags: KEYEVENTF_UNICODE,
                        dwExtraInfo: syntheticKeyboardMarker)
    events[2 * i] = down
    down.ki.dwFlags = KEYEVENTF_UNICODE or KEYEVENTF_KEYUP
    events[2 * i + 1] = down

  SetLastError(0)
  let inserted = insert(events)
  if inserted != events.len:
    let osCode = osLastError()
    var failedReleases = 0
    if inserted mod 2 != 0:
      var release = [events[inserted]]
      if insert(release) != 1:
        failedReleases = 1
    raiseInputError(osCode, events.len, inserted, failedReleases)
