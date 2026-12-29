import std/unittest
import nimahk/keyboard

suite "keyboard input preflight":
  test "virtual key bounds exclude mouse and packet codes":
    for code in [-1, 0, 1, 2, 4, 5, 6, 0xE5, 0xE7, 0xFF, 0x100]:
      expect ValueError:
        discard virtualKey(code)
    check virtualKey(0x08) != virtualKey(0xFE)

  test "generic modifiers map to their left variants":
    check virtualKey(0x10) == leftShift
    check virtualKey(0x11) == leftControl
    check virtualKey(0x12) == leftAlt
    check virtualKey(0xA3) == rightControl
    check virtualKey(0xA5) == rightAlt
    check leftControl != rightControl

  test "an extended Enter differs from standard Enter":
    check virtualKey(0x0D, extended = true) != virtualKey(0x0D)

  test "invalid keys and duplicate chords fail before input":
    expect ValueError:
      keyDown(default(VirtualKey))
    expect ValueError:
      keyUp(default(VirtualKey))
    expect ValueError:
      tapKey(default(VirtualKey))
    expect ValueError:
      sendChord([virtualKey(0x11), leftControl])

  test "invalid UTF-8 and embedded NUL fail before input":
    expect ValueError:
      sendText("invalid\xC0\xAF")
    expect ValueError:
      sendText("some\0text")

  test "empty text and chords are no-ops":
    sendText("")
    sendChord([])

when defined(nimahkKeyboardTestSeam):
  import winim/lean

  type
    RecordedEvent = tuple[kind: DWORD, key, scan: WORD, flags: DWORD,
                          marker: ULONG_PTR]
    SendTrace = ref object
      replies: seq[int]
      calls: seq[seq[RecordedEvent]]

  proc recordSends(replies: openArray[int];
                   keyState: KeyboardTestKeyState = nil): SendTrace =
    let trace = SendTrace(replies: @replies)
    configureKeyboardTest(proc(events: openArray[INPUT]): int =
      let index = trace.calls.len
      doAssert index < trace.replies.len, "Unexpected keyboard input attempt"
      var packet: seq[RecordedEvent]
      for event in events:
        packet.add (event.type, event.ki.wVk, event.ki.wScan,
                    event.ki.dwFlags, event.ki.dwExtraInfo)
      trace.calls.add packet
      result = trace.replies[index]
      if result < events.len:
        if index == 0:
          SetLastError(ERROR_ACCESS_DENIED)
        else:
          SetLastError(ERROR_INVALID_PARAMETER)
    , keyState)
    trace

  proc packet(key, scan: int; flags = 0): RecordedEvent =
    (DWORD(INPUT_KEYBOARD), WORD(key), WORD(scan), DWORD(flags),
     syntheticKeyboardMarker)

  suite "keyboard packet delivery and recovery":
    teardown:
      configureKeyboardTest(nil)

    test "a held key is rejected before sending":
      let trace = recordSends([], proc(code: int32): bool = code == VK_RCONTROL)
      expect KeyboardInputError:
        sendChord([virtualKey(0x41), rightControl])
      check trace.calls.len == 0

    test "each partial chord prefix releases only remaining pressed keys":
      let keys = [leftShift, rightControl, virtualKey(0x41)]
      let original = @[
        packet(VK_LSHIFT, 0),
        packet(VK_RCONTROL, 0, KEYEVENTF_EXTENDEDKEY),
        packet(0x41, 0),
        packet(0x41, 0, KEYEVENTF_KEYUP),
        packet(VK_RCONTROL, 0, KEYEVENTF_EXTENDEDKEY or KEYEVENTF_KEYUP),
        packet(VK_LSHIFT, 0, KEYEVENTF_KEYUP)]
      let upA = original[3]
      let upControl = original[4]
      let upShift = original[5]
      let expected = [
        newSeq[RecordedEvent](), @[upShift], @[upControl, upShift],
        @[upA, upControl, upShift], @[upControl, upShift], @[upShift]]
      for prefix, cleanup in expected:
        var replies = @[int(prefix)]
        for _ in cleanup:
          replies.add 1
        let trace = recordSends(replies)
        var caught = false
        try:
          sendChord(keys)
        except KeyboardInputError as error:
          caught = true
          check error.requestedEvents == original.len
          check error.insertedEvents == prefix
          check error.failedReleases == 0
          check error.errorCode == ERROR_ACCESS_DENIED
        check caught
        check trace.calls.len == cleanup.len + 1
        check trace.calls[0] == original
        for i, release in cleanup:
          check trace.calls[i + 1] == @[release]

    test "a failed cleanup does not skip later releases or replace the send error":
      let trace = recordSends([2, 0, 1])
      var caught = false
      try:
        sendChord([leftShift, rightControl])
      except KeyboardInputError as error:
        caught = true
        check error.requestedEvents == 4
        check error.insertedEvents == 2
        check error.failedReleases == 1
        check error.errorCode == ERROR_ACCESS_DENIED
      check caught
      check trace.calls.len == 3
      check trace.calls[1] ==
        @[packet(VK_RCONTROL, 0, KEYEVENTF_EXTENDEDKEY or KEYEVENTF_KEYUP)]
      check trace.calls[2] == @[packet(VK_LSHIFT, 0, KEYEVENTF_KEYUP)]

    let unicodePacket = @[
      packet(0, 0x41, KEYEVENTF_UNICODE),
      packet(0, 0x41, KEYEVENTF_UNICODE or KEYEVENTF_KEYUP),
      packet(0, 0xD83E, KEYEVENTF_UNICODE),
      packet(0, 0xD83E, KEYEVENTF_UNICODE or KEYEVENTF_KEYUP),
      packet(0, 0xDD8A, KEYEVENTF_UNICODE),
      packet(0, 0xDD8A, KEYEVENTF_UNICODE or KEYEVENTF_KEYUP)]

    test "literal UTF-16 uses ordered surrogate packets with the synthetic marker":
      let trace = recordSends([unicodePacket.len])
      sendText("A\xF0\x9F\xA6\x8A")
      check trace.calls == @[unicodePacket]

    test "an odd Unicode prefix releases only the last pressed UTF-16 unit":
      let release = unicodePacket[3]
      for releaseResult in 0..1:
        let trace = recordSends([3, releaseResult])
        var caught = false
        try:
          sendText("A\xF0\x9F\xA6\x8A")
        except KeyboardInputError as error:
          caught = true
          check error.requestedEvents == unicodePacket.len
          check error.insertedEvents == 3
          check error.failedReleases == 1 - releaseResult
          check error.errorCode == ERROR_ACCESS_DENIED
        check caught
        check trace.calls == @[unicodePacket, @[release]]
