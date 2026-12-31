## Run messages.exe --verify to exercise the public API against a hidden child.

import std/os
import winim/lean
import nimahk/[messages, processes, waits]

const
  fixtureClass = "NimAHK.MessageFixture"
  childArgument = "--message-fixture-child"
  echoMessage = uint32(WM_APP)
  slowMessage = echoMessage + 1
  finishMessage = 0xBFFF'u32
  sampleWParam = high(uint) - 17
  sampleLParam = low(int) + 42
  childDeadline = initDuration(seconds = 5)
  lifetimeTimer = UINT_PTR(1)

proc fixtureTitle(pid: int): string =
  fixtureClass & " " & $pid

proc fixtureProc(window: HWND; message: UINT; wParam: WPARAM;
                 lParam: LPARAM): LRESULT {.stdcall.} =
  case message
  of UINT(echoMessage):
    return cast[LRESULT](cast[uint](wParam) xor cast[uint](lParam))
  of UINT(slowMessage):
    os.sleep(150)
    return 0
  of UINT(finishMessage):
    let valid = cast[uint](wParam) == sampleWParam and int(lParam) == sampleLParam
    PostQuitMessage(if valid: 0 else: 1)
    return 0
  of WM_TIMER:
    if wParam == lifetimeTimer:
      PostQuitMessage(2)
      return 0
  else:
    discard
  DefWindowProcW(window, message, wParam, lParam)

proc runFixture(): int =
  let instance = GetModuleHandleW(nil)
  if instance == 0:
    raiseOSError(osLastError(), "GetModuleHandleW(message fixture)")
  let className = newWideCString(fixtureClass)
  var windowClass = WNDCLASSEXW(cbSize: UINT(sizeof(WNDCLASSEXW)),
    lpfnWndProc: fixtureProc, hInstance: instance, lpszClassName: className)
  if RegisterClassExW(addr windowClass) == 0:
    raiseOSError(osLastError(), "RegisterClassExW(message fixture)")
  defer: discard UnregisterClassW(className, instance)

  let title = newWideCString(fixtureTitle(int(cast[uint32](GetCurrentProcessId()))))
  let window = CreateWindowExW(0, className, title, 0, 0, 0, 0, 0,
    HWND_MESSAGE, 0, instance, nil)
  if window == 0:
    raiseOSError(osLastError(), "CreateWindowExW(message fixture)")
  defer: discard DestroyWindow(window)

  if SetTimer(window, lifetimeTimer, 10_000, nil) == 0:
    raiseOSError(osLastError(), "SetTimer(message fixture)")
  defer: discard KillTimer(window, lifetimeTimer)

  var message: MSG
  while true:
    case GetMessageW(addr message, 0, 0, 0)
    of -1:
      raiseOSError(osLastError(), "GetMessageW(message fixture)")
    of 0:
      return int(message.wParam)
    else:
      discard DispatchMessageW(addr message)

template expectError(exceptionType: typedesc; operation: untyped) =
  block:
    var caught = false
    try:
      operation
    except exceptionType:
      caught = true
    doAssert caught, "Expected rejection for " & astToStr(operation)

proc verify() =
  let child = launchProcess(getAppFilename(), [childArgument])
  let poll = initDuration()
  defer:
    try:
      if child.waitForExit(poll).isNone:
        discard child.terminate()
        discard child.waitForExit(childDeadline)
    finally:
      child.close()

  let process = child.processId()
  let className = newWideCString(fixtureClass)
  let title = newWideCString(fixtureTitle(process))
  var window: HWND
  let ready = waitUntil(proc(): bool =
    if child.waitForExit(poll).isSome:
      raise newException(IOError, "Message fixture exited before discovery")
    let candidate = FindWindowExW(HWND_MESSAGE, 0, className, title)
    var owner: DWORD
    if candidate == 0 or GetWindowThreadProcessId(candidate, addr owner) == 0 or
        owner != cast[DWORD](uint32(process)):
      return false
    window = candidate
    true
  , childDeadline)
  doAssert ready, "Timed out waiting for the owned message fixture"

  expectError(ValueError, postWindowMessage(HWND(0), echoMessage))
  expectError(ValueError, postWindowMessage(HWND_BROADCAST, echoMessage))
  expectError(ValueError, postWindowMessage(window, uint32(WM_APP - 1)))
  expectError(ValueError, postWindowMessage(window, 0xC000'u32))
  expectError(ValueError):
    discard sendWindowMessage(window, echoMessage, timeout = poll)
  expectError(ValueError):
    discard sendWindowMessage(window, echoMessage, timeout = initDuration(seconds = 61))

  doAssert sendWindowMessage(window, echoMessage) == 0
  # Exercise each pointer-width scalar separately so truncation cannot cancel out.
  doAssert sendWindowMessage(window, echoMessage, wParam = sampleWParam) ==
    cast[int](sampleWParam)
  doAssert sendWindowMessage(window, echoMessage, lParam = sampleLParam) == sampleLParam
  expectError(WindowMessageTimeoutError):
    discard sendWindowMessage(window, slowMessage, timeout = initDuration(milliseconds = 10))

  postWindowMessage(window, finishMessage, sampleWParam, sampleLParam)
  doAssert child.waitForExit(childDeadline) == some(0'u32),
    "Message fixture did not acknowledge the posted payload and exit cleanly"
  echo "Verified scalar replies, timeout, argument validation and posted delivery"

when isMainModule:
  try:
    let args = commandLineParams()
    if args == @[childArgument]:
      quit(runFixture())
    elif args == @["--verify"]:
      verify()
    else:
      echo "Usage: messages.exe --verify"
  except CatchableError as error:
    quit(error.msg, 1)
