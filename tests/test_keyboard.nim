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
