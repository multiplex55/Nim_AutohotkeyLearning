## Mouse coordinates and checked pointer operations on the Windows input desktop.

import std/os
import winim/lean

type
  MousePoint* = tuple[x, y: int]
  MouseCoordinates* = enum
    mouseScreen, mouseWindow, mouseClient
  MouseButton* = enum
    mouseLeft, mouseRight, mouseMiddle, mouseX1, mouseX2
  MouseInputError* = object of OSError
    requestedEvents*, insertedEvents*: int
    releaseFailed*: bool

const
  syntheticMouseMarker* = ULONG_PTR(0x4E41484B)
  mouseWheelDelta* = 120
  downFlags = [MOUSEEVENTF_LEFTDOWN, MOUSEEVENTF_RIGHTDOWN,
               MOUSEEVENTF_MIDDLEDOWN, MOUSEEVENTF_XDOWN, MOUSEEVENTF_XDOWN]
  upFlags = [MOUSEEVENTF_LEFTUP, MOUSEEVENTF_RIGHTUP, MOUSEEVENTF_MIDDLEUP,
             MOUSEEVENTF_XUP, MOUSEEVENTF_XUP]
  buttonKeys = [VK_LBUTTON, VK_RBUTTON, VK_MBUTTON, VK_XBUTTON1, VK_XBUTTON2]
  buttonData = [0, 0, 0, XBUTTON1, XBUTTON2]

proc coordinate(value: int64): int32 =
  if value < int64(low(int32)) or value > int64(high(int32)):
    raise newException(ValueError, "Mouse value exceeds the signed Win32 range")
  int32(value)

proc toWinPoint(point: MousePoint): POINT =
  POINT(x: coordinate(int64(point.x)), y: coordinate(int64(point.y)))

proc toMousePoint(point: POINT): MousePoint =
  (int(point.x), int(point.y))

proc requireWindow(hwnd: HWND) =
  if hwnd == 0 or IsWindow(hwnd) == 0:
    raise newException(ValueError, "Mouse coordinate space requires a live window handle")

proc windowOrigin(hwnd: HWND): MousePoint =
  requireWindow(hwnd)
  var rect: RECT
  if GetWindowRect(hwnd, addr rect) == 0:
    raiseOSError(osLastError(), "GetWindowRect")
  (int(rect.left), int(rect.top))

proc mapClientPoint(point: MousePoint; fromWindow, toWindow: HWND): MousePoint =
  # Map three basis points in one call. Exactly two points can be interpreted
  # as a RECT and have their x-coordinates reordered by Win32 for RTL.
  var basis = [POINT(), POINT(x: 1), POINT(y: 1)]
  # A zero translation is valid. Use last error only after clearing it.
  SetLastError(0)
  if MapWindowPoints(fromWindow, toWindow, addr basis[0], UINT(basis.len)) == 0:
    let error = osLastError()
    if int(error) != 0:
      raiseOSError(error, "MapWindowPoints")
  let (origin, unitX, unitY) = (basis[0], basis[1], basis[2])
  let direction = int64(unitX.x) - int64(origin.x)
  if direction notin [-1'i64, 1'i64] or unitX.y != origin.y or
      unitY.x != origin.x or int64(unitY.y) - int64(origin.y) != 1:
    raise newException(OSError, "Unexpected client coordinate basis")
  let x = coordinate(int64(origin.x) + direction * int64(point.x))
  let y = coordinate(int64(origin.y) + int64(point.y))
  (int(x), int(y))

proc screenPoint(point: MousePoint; space: MouseCoordinates; hwnd: HWND): MousePoint =
  discard toWinPoint(point)
  case space
  of mouseScreen:
    result = point
  of mouseWindow:
    let origin = windowOrigin(hwnd)
    result = (point.x + origin.x, point.y + origin.y)
    discard toWinPoint(result)
  of mouseClient:
    requireWindow(hwnd)
    result = mapClientPoint(point, hwnd, 0)

proc pointFromScreen(point: MousePoint; space: MouseCoordinates; hwnd: HWND): MousePoint =
  case space
  of mouseScreen:
    result = point
  of mouseWindow:
    let origin = windowOrigin(hwnd)
    result = (point.x - origin.x, point.y - origin.y)
    discard toWinPoint(result)
  of mouseClient:
    requireWindow(hwnd)
    result = mapClientPoint(point, 0, hwnd)

proc mapMousePoint*(point: MousePoint; source, destination: MouseCoordinates;
                    sourceWindow: HWND = 0; destinationWindow: HWND = 0): MousePoint =
  ## Screen positions are signed pixels in the calling thread's DPI context.
  ## Window positions use the GetWindowRect origin, including invisible borders.
  ## Client positions follow Win32 client mapping, including mirrored windows.
  ## Mapping does not change DPI awareness or keep a borrowed HWND alive.
  pointFromScreen(screenPoint(point, source, sourceWindow), destination, destinationWindow)

proc cursorPosition*(space = mouseScreen; hwnd: HWND = 0): MousePoint =
  ## Read the global cursor and optionally map it to the requested window.
  var point: POINT
  if GetCursorPos(addr point) == 0:
    raiseOSError(osLastError(), "GetCursorPos")
  pointFromScreen(toMousePoint(point), space, hwnd)

proc moveMouse*(point: MousePoint; space = mouseScreen; hwnd: HWND = 0) =
  ## Move the global cursor. Windows can constrain the position with ClipCursor.
  ## The HWND supplies coordinates and does not direct input to that window.
  let target = toWinPoint(screenPoint(point, space, hwnd))
  if SetCursorPos(target.x, target.y) == 0:
    raiseOSError(osLastError(), "SetCursorPos")

proc moveMouseRelative*(delta: MousePoint) =
  ## Add a signed screen-pixel displacement to the cursor's current position.
  discard toWinPoint(delta)
  let position = cursorPosition()
  moveMouse((position.x + delta.x, position.y + delta.y))

proc event(flags, data: DWORD): INPUT =
  result.type = INPUT_MOUSE
  result.mi = MOUSEINPUT(mouseData: data, dwFlags: flags,
                         dwExtraInfo: syntheticMouseMarker)

proc buttonEvent(button: MouseButton; release: bool): INPUT =
  let flags = if release: upFlags[ord(button)] else: downFlags[ord(button)]
  event(DWORD(flags), DWORD(buttonData[ord(button)]))

proc insert(events: var openArray[INPUT]): int =
  int(SendInput(UINT(events.len), addr events[0], int32(sizeof(INPUT))))

proc sendEvents(events: var openArray[INPUT]; releaseOnPartial = false) =
  SetLastError(0)
  let inserted = insert(events)
  if inserted == events.len:
    return
  let code = osLastError()
  var error = newException(MouseInputError,
    "SendInput inserted " & $inserted & " of " & $events.len & " mouse events")
  error.errorCode = int32(code)
  error.requestedEvents = events.len
  error.insertedEvents = inserted
  if releaseOnPartial and inserted == 1:
    var release = [events[1]]
    error.releaseFailed = insert(release) != 1
    if error.releaseFailed:
      error.msg.add(" (button cleanup also failed)")
  raise error

proc requireReleased(button: MouseButton) =
  if GetAsyncKeyState(int32(buttonKeys[ord(button)])) < 0:
    raise newException(MouseInputError, "Mouse button is already down")

proc mouseDown*(button = mouseLeft) =
  ## Press a physical button. The caller must release a successful press.
  requireReleased(button)
  var events = [buttonEvent(button, false)]
  sendEvents(events)

proc mouseUp*(button = mouseLeft) =
  ## Release a button previously pressed by the caller.
  var events = [buttonEvent(button, true)]
  sendEvents(events)

proc clickMouse*(button = mouseLeft) =
  ## Press and release a physical button at the current cursor position.
  requireReleased(button)
  var events = [buttonEvent(button, false), buttonEvent(button, true)]
  sendEvents(events, releaseOnPartial = true)

proc scrollMouse*(vertical = 0; horizontal = 0) =
  ## Wheel deltas use Win32 units (120 per detent). Positive is up or right.
  ## When both axes are requested, vertical input is inserted first.
  var events: array[2, INPUT]
  var count = 0
  if vertical != 0:
    events[count] = event(MOUSEEVENTF_WHEEL, coordinate(int64(vertical)))
    inc count
  if horizontal != 0:
    events[count] = event(MOUSEEVENTF_HWHEEL, coordinate(int64(horizontal)))
    inc count
  if count != 0:
    sendEvents(events.toOpenArray(0, count - 1))

proc moveExactly(point: MousePoint) =
  moveMouse(point)
  if cursorPosition() != point:
    raise newException(OSError, "Cursor did not reach the requested drag position")

proc dragMouse*(start, finish: MousePoint; button = mouseLeft;
                space = mouseScreen; hwnd: HWND = 0) =
  ## Move to start, press, move once to finish, and release. Both endpoints
  ## are mapped before pressing. Competing input can still change the cursor.
  let beginPoint = screenPoint(start, space, hwnd)
  let endPoint = screenPoint(finish, space, hwnd)
  requireReleased(button)
  moveExactly(beginPoint)
  mouseDown(button)
  try:
    moveExactly(endPoint)
    mouseUp(button)
  except OSError as error:
    try:
      mouseUp(button)
    except MouseInputError:
      error.msg.add(" (button cleanup also failed)")
      if error of MouseInputError:
        cast[ref MouseInputError](error).releaseFailed = true
    raise error
