## Run as a standalone executable. Mutating checks require a newly created
## noninteractive window station, which has its own clipboard. Pass
## --benchmark-private-clipboard to measure synthetic operations there.

import std/[algorithm, monotimes, os, strutils, sysrand, times]
import winim/lean
import nimahk/clipboard

type ClipboardLock = tuple[desktop: HDESK, ready, release: HANDLE]

proc isAttachedToPrivateDesktop(expected: HDESK): bool =
  let actual = GetThreadDesktop(GetCurrentThreadId())
  if actual == 0 or expected == 0:
    return false
  var expectedName, actualName: array[80, WCHAR]
  var expectedSize, actualSize, needed: DWORD
  var isInput: WINBOOL
  GetUserObjectInformationW(expected, UOI_NAME, addr expectedName[0],
    DWORD(sizeof(expectedName)), addr expectedSize) != 0 and
    GetUserObjectInformationW(actual, UOI_NAME, addr actualName[0],
      DWORD(sizeof(actualName)), addr actualSize) != 0 and
    actualSize == expectedSize and actualSize > 0 and
    actualSize <= DWORD(sizeof(actualName)) and
    equalMem(addr expectedName[0], addr actualName[0], int(actualSize)) and
    GetUserObjectInformationW(actual, UOI_IO, addr isInput,
      DWORD(sizeof(isInput)), addr needed) != 0 and isInput == 0

proc holdClipboard(lock: ClipboardLock) {.thread.} =
  if SetThreadDesktop(lock.desktop) == 0 or
      not isAttachedToPrivateDesktop(lock.desktop) or OpenClipboard(0) == 0:
    return
  defer: discard CloseClipboard()
  if SetEvent(lock.ready) != 0:
    discard WaitForSingleObject(lock.release, 5000)

proc checkContention(desktop: HDESK) =
  let ready = CreateEventW(nil, 0, 0, nil)
  if ready == 0:
    raiseOSError(osLastError(), "CreateEventW(clipboard locked)")
  defer: discard CloseHandle(ready)
  let release = CreateEventW(nil, 0, 0, nil)
  if release == 0:
    raiseOSError(osLastError(), "CreateEventW(release clipboard)")
  defer: discard CloseHandle(release)

  var holder: Thread[ClipboardLock]
  createThread(holder, holdClipboard, (desktop, ready, release))
  defer:
    discard SetEvent(release)
    joinThread(holder)
  if WaitForSingleObject(ready, 2000) != WAIT_OBJECT_0:
    raise newException(IOError, "Clipboard contention helper did not acquire the clipboard")
  var timedOut = false
  try:
    discard getText(initDuration(milliseconds = 40))
  except ClipboardTimeoutError:
    timedOut = true
  doAssert timedOut, "Reading a locked clipboard should time out"

proc checkText(desktop: HDESK) =
  const sample = "NimAHK clipboard 🦊 漢字"
  let noWait = initDuration()
  doAssert getText().isNone
  let initiallyEmpty = clipboardSequence()
  doAssert waitForChange(initiallyEmpty, noWait).isNone
  setText(sample)
  doAssert waitForChange(initiallyEmpty, noWait) == some(clipboardSequence())
  doAssert getText() == some(sample)

  let staticClass = newWideCString("STATIC")
  let owner = CreateWindowExW(0, staticClass, nil, 0, 0, 0, 0, 0,
                              HWND_MESSAGE, 0, GetModuleHandleW(nil), nil)
  if owner == 0:
    raiseOSError(osLastError(), "CreateWindowExW(test clipboard owner)")
  defer: discard DestroyWindow(owner)

  var rejectedOwner = false
  try:
    setText("invalid owner", ClipboardOwner(0))
  except ValueError:
    rejectedOwner = true
  doAssert rejectedOwner, "Expected invalid owner rejection"
  rejectedOwner = false
  try:
    clear(ClipboardOwner(0))
  except ValueError:
    rejectedOwner = true
  doAssert rejectedOwner, "Expected invalid clear owner rejection"
  var rejectedNul = false
  try:
    setText("invalid\0text", owner)
  except ValueError:
    rejectedNul = true
  doAssert rejectedNul, "Expected embedded NUL rejection"
  doAssert getText() == some(sample)

  setText("", owner)
  doAssert getText() == some("")
  checkContention(desktop)
  doAssert getText() == some("")

  let withEmptyText = clipboardSequence()
  clear(owner)
  doAssert waitForChange(withEmptyText, noWait) == some(clipboardSequence())
  doAssert getText().isNone

  setText(sample, owner)
  let withText = clipboardSequence()
  clear()
  doAssert waitForChange(withText, noWait) == some(clipboardSequence())
  doAssert getText().isNone

proc checkTransactions() =
  let absent = snapshotText()
  doAssert absent.text.isNone
  var called = false
  doAssert transformTextIfUnchanged(proc(text: string): string =
    called = true
    text
  ).isNone
  doAssert not called
  let emptySequence = replaceTextIfUnchanged("", absent.sequence)
  doAssert emptySequence.isSome
  doAssert snapshotText().text == some("")
  doAssert restoreTextIfUnchanged(absent, emptySequence.get())
  doAssert getText().isNone

  setText("original 🦊")
  let original = snapshotText()
  doAssert original.text == some("original 🦊")
  let transformed = transformTextIfUnchanged(proc(text: string): string =
    # A nested read exercises that the callback runs outside the open.
    doAssert getText(initDuration()) == some(text)
    text & " 漢字"
  )
  doAssert transformed.isSome
  doAssert getText() == some("original 🦊 漢字")
  doAssert restoreTextIfUnchanged(original, transformed.get())
  doAssert getText() == original.text

  let beforeConcurrent = snapshotText()
  let conflicted = transformTextIfUnchanged(proc(text: string): string =
    setText("new clipboard contents")
    text & " should not replace the newer text"
  )
  doAssert conflicted.isNone
  doAssert replaceTextIfUnchanged("stale", beforeConcurrent.sequence).isNone
  doAssert not restoreTextIfUnchanged(original, beforeConcurrent.sequence)
  doAssert getText() == some("new clipboard contents")

proc benchmarkClipboard() =
  const
    samples = 11
    warmups = 3
    iterations = 256
    values = ["NimAHK sample \u{1F98A}", "NimAHK sample \u6F22"]

  proc measure(name: string; operation: proc(index: int);
               expectedText: string) =
    var durations: array[samples, int64]
    for batch in 0 ..< warmups + samples:
      let started = getMonoTime()
      for index in 0 ..< iterations:
        operation(index)
      let elapsed = (getMonoTime() - started).inNanoseconds
      if getText() != some(expectedText):
        raise newException(IOError, "Unexpected clipboard benchmark result")
      if batch >= warmups:
        durations[batch - warmups] = elapsed div iterations
    durations.sort()
    echo name, " unit=ns/op samples=", samples, " warmups=", warmups,
      " operations_per_sample=", iterations, " min=", durations[0],
      " median=", durations[samples div 2], " max=", durations[^1]

  if getText().isSome:
    raise newException(IOError, "Fresh private clipboard unexpectedly contains text")
  setText(values[0])
  defer: clear()
  measure("clipboard_read", proc(index: int) =
    if getText() != some(values[0]):
      raise newException(IOError, "Unexpected benchmark read result")
  , values[0])
  measure("clipboard_write", proc(index: int) =
    setText(values[index mod values.len])
  , values[^1])
  measure("clipboard_transform", proc(index: int) =
    let next = transformTextIfUnchanged(proc(text: string): string =
      if text != values[(index + 1) mod values.len]:
        raise newException(IOError, "Unexpected benchmark transform input")
      values[index mod values.len]
    )
    if next.isNone:
      raise newException(IOError, "Clipboard benchmark transform did not apply")
  , values[^1])

proc runIsolated(benchmark: bool) =
  let originalStation = GetProcessWindowStation()
  let originalDesktop = GetThreadDesktop(GetCurrentThreadId())
  if originalStation == 0 or originalDesktop == 0:
    raise newException(IOError, "Cannot preserve the original station and desktop")

  var nonce: array[16, byte]
  if not urandom(nonce):
    raise newException(IOError, "Cannot generate a private window station name")
  var name = "NimAHKClipboardTest"
  for value in nonce:
    name.add(toHex(value, 2))
  let station = CreateWindowStationW(newWideCString(name), CWF_CREATE_ONLY,
    WINSTA_ACCESSCLIPBOARD or WINSTA_CREATEDESKTOP or WINSTA_READATTRIBUTES, nil)
  if station == 0:
    raiseOSError(osLastError(), "CreateWindowStationW(private clipboard)")
  var desktop: HDESK
  defer:
    discard SetProcessWindowStation(originalStation)
    discard SetThreadDesktop(originalDesktop)
    if desktop != 0:
      discard CloseDesktop(desktop)
    discard CloseWindowStation(station)

  if SetProcessWindowStation(station) == 0:
    raiseOSError(osLastError(), "SetProcessWindowStation(private clipboard)")
  var actualName: array[80, WCHAR]
  var bytesNeeded: DWORD
  if GetUserObjectInformationW(GetProcessWindowStation(), UOI_NAME, addr actualName[0],
                               DWORD(sizeof(actualName)), addr bytesNeeded) == 0:
    raiseOSError(osLastError(), "GetUserObjectInformationW(private clipboard)")
  if $cast[WideCString](addr actualName[0]) != name:
    raise newException(IOError, "Process did not attach to the private window station")

  desktop = CreateDesktopW(newWideCString(name), nil, nil, 0,
    DESKTOP_CREATEWINDOW or DESKTOP_READOBJECTS or DESKTOP_WRITEOBJECTS, nil)
  if desktop == 0:
    raiseOSError(osLastError(), "CreateDesktopW(private clipboard)")
  if SetThreadDesktop(desktop) == 0:
    raiseOSError(osLastError(), "SetThreadDesktop(private clipboard)")
  if not isAttachedToPrivateDesktop(desktop):
    raise newException(IOError, "Thread is not attached to the private non-input desktop")
  if benchmark:
    benchmarkClipboard()
  else:
    checkText(desktop)
    checkTransactions()

when isMainModule:
  try:
    let args = commandLineParams()
    if args.len == 0:
      runIsolated(false)
      echo "Verified clipboard text, sequence transactions, clearing, owner guards, and contention in a private window station"
    elif args == @["--benchmark-private-clipboard"]:
      runIsolated(true)
    else:
      quit("Usage: check_clipboard [--benchmark-private-clipboard]", 1)
  except CatchableError as error:
    quit(error.msg)
