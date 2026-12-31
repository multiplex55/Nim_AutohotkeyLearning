## Live sampling requires an independently approved disposable input desktop
## and profile. Ownership and hit tests are snapshots, not isolation.

import std/os
import winim/lean
import winim/inc/dwmapi
import nimahk/[images, pixels, waits]
import ./disposable_shell_profile

const
  title = "NimAHK synthetic screen fixture"
  markerLeft = 24'i32
  markerTop = 24'i32
  tileSize = 24'i32
  sampleSize = 8
  halfSample = sampleSize div 2
  sampleLeft = markerLeft + tileSize - int32(halfSample)
  sampleTop = markerTop + tileSize - int32(halfSample)
  colors: array[4, PixelColor] = [
    (255'u8, 0'u8, 0'u8), (0'u8, 255'u8, 0'u8),
    (0'u8, 0'u8, 255'u8), (255'u8, 255'u8, 255'u8)
  ]

var painted: bool

proc paintMarker(window: HWND): bool =
  var paint: PAINTSTRUCT
  let dc = BeginPaint(window, addr paint)
  if dc == 0:
    return false
  defer: discard EndPaint(window, addr paint)
  for index, color in colors:
    let nativeColor = COLORREF(int32(color.red) or (int32(color.green) shl 8) or
                              (int32(color.blue) shl 16))
    let brush = CreateSolidBrush(nativeColor)
    if brush == 0:
      return false
    let x = markerLeft + int32(index mod 2) * tileSize
    let y = markerTop + int32(index div 2) * tileSize
    var tile = RECT(left: x, top: y, right: x + tileSize, bottom: y + tileSize)
    let filled = FillRect(dc, addr tile, brush)
    let released = DeleteObject(brush)
    if filled == 0 or released == 0:
      return false
  GdiFlush() != 0

proc windowProc(window: HWND; message: UINT; wParam: WPARAM;
                lParam: LPARAM): LRESULT {.stdcall.} =
  if message == WM_PAINT:
    painted = paintMarker(window)
    return 0
  DefWindowProcW(window, message, wParam, lParam)

proc requireDesktop(desktop: HDESK) =
  var inputDesktop: WINBOOL
  var needed: DWORD
  if desktop == 0 or GetThreadDesktop(GetCurrentThreadId()) != desktop or
      GetUserObjectInformationW(desktop, UOI_IO, addr inputDesktop,
                               DWORD(sizeof(inputDesktop)), addr needed) == 0 or
      inputDesktop == 0:
    raise newException(IOError, "The approved input desktop is no longer current")

proc requireOwned(window: HWND) =
  var pid: DWORD
  if GetWindowThreadProcessId(window, addr pid) != GetCurrentThreadId() or
      pid != GetCurrentProcessId() or GetAncestor(window, GA_ROOT) != window:
    raise newException(IOError, "The owned screen fixture is unavailable")

proc pump(window: HWND) =
  var message: MSG
  for _ in 0 ..< 32:
    if PeekMessageW(addr message, window, 0, 0, PM_REMOVE) == 0:
      break
    if message.message == WM_QUIT:
      raise newException(IOError, "The screen fixture was closed")
    discard TranslateMessage(addr message)
    discard DispatchMessageW(addr message)
  requireOwned(window)

proc ownedSample(window: HWND; desktop: HDESK): ScreenRect =
  requireDesktop(desktop)
  requireOwned(window)
  if GetForegroundWindow() != window or IsWindowVisible(window) == 0 or
      IsIconic(window) != 0 or not painted:
    raise newException(IOError, "Keep the painted screen fixture in the foreground")
  var client: RECT
  if GetClientRect(window, addr client) == 0 or
      client.left > sampleLeft or client.top > sampleTop or
      int64(client.right) < int64(sampleLeft) + sampleSize or
      int64(client.bottom) < int64(sampleTop) + sampleSize:
    raise newException(IOError, "The sample must fit inside the fixture client")
  var first = POINT(x: sampleLeft, y: sampleTop)
  var last = POINT(x: sampleLeft + int32(sampleSize - 1),
                   y: sampleTop + int32(sampleSize - 1))
  if ClientToScreen(window, addr first) == 0 or ClientToScreen(window, addr last) == 0 or
      int64(last.x) - int64(first.x) != sampleSize - 1 or
      int64(last.y) - int64(first.y) != sampleSize - 1:
    raise newException(IOError, "Unexpected fixture client-to-screen mapping")
  for y in first.y .. last.y:
    for x in first.x .. last.x:
      if WindowFromPoint(POINT(x: x, y: y)) != window:
        raise newException(IOError, "The sample is obstructed or outside the fixture")
  result = (x: int(first.x), y: int(first.y), width: sampleSize, height: sampleSize)

proc requireSample(window: HWND; desktop: HDESK; bounds: ScreenRect) =
  if ownedSample(window, desktop) != bounds:
    raise newException(IOError, "The fixture moved during verification")

proc verifyScreen(profile: string) =
  discard requireDisposableProfile(profile)
  let desktop = GetThreadDesktop(GetCurrentThreadId())
  requireDesktop(desktop)
  let instance = GetModuleHandleW(nil)
  let className = newWideCString("NimAHK.IsolatedScreenFixture")
  var windowClass = WNDCLASSW(lpfnWndProc: windowProc, hInstance: instance,
    lpszClassName: className, hbrBackground: HBRUSH(COLOR_WINDOW + 1))
  if RegisterClassW(addr windowClass) == 0:
    raiseOSError(osLastError(), "RegisterClassW(screen fixture)")
  defer:
    if UnregisterClassW(className, instance) == 0:
      raiseOSError(osLastError(), "UnregisterClassW(screen fixture)")

  let window = CreateWindowExW(0, className, newWideCString(title),
    WS_CAPTION or WS_SYSMENU, CW_USEDEFAULT, CW_USEDEFAULT, 280, 140,
    0, 0, instance, nil)
  if window == 0:
    raiseOSError(osLastError(), "CreateWindowExW(screen fixture)")
  defer:
    if IsWindow(window) != 0:
      requireOwned(window)
      if DestroyWindow(window) == 0:
        raiseOSError(osLastError(), "DestroyWindow(screen fixture)")
  discard ShowWindow(window, SW_SHOWNOACTIVATE)
  echo "Bring ", title, " to the foreground within 20 seconds and keep it unobstructed."
  flushFile(stdout)
  if not waitUntil(proc(): bool =
    requireDesktop(desktop)
    pump(window)
    GetForegroundWindow() == window and painted
  , initDuration(seconds = 20)):
    raise newException(IOError, "The painted screen fixture did not become foreground")
  if DwmFlush() < 0:
    raise newException(IOError, "Could not synchronize the fixture with desktop composition")

  let bounds = ownedSample(window, desktop)
  let first = (x: bounds.x, y: bounds.y)
  if pixelColor(first) != some(colors[0]):
    raise newException(IOError, "The owned red sample did not match")

  let firstWhite = (x: bounds.x + halfSample, y: bounds.y + halfSample)
  requireSample(window, desktop, bounds)
  if findPixel(bounds, colors[3]) != some(firstWhite):
    raise newException(IOError, "The first white pixel did not match")

  requireSample(window, desktop, bounds)
  let captured = captureScreenRegion(bounds)
  requireSample(window, desktop, bounds)
  if captured.imageBounds != bounds:
    raise newException(IOError, "The captured image did not retain the screen bounds")
  for y in 0 ..< sampleSize:
    for x in 0 ..< sampleSize:
      let point = (x: bounds.x + x, y: bounds.y + y)
      if captured.pixelAt(point) != colors[(y div halfSample) * 2 + x div halfSample]:
        raise newException(IOError, "A captured marker pixel did not match")
  let pattern = newRgbImage((x: 0, y: 0, width: 2, height: 2), colors)
  let intersection = (x: firstWhite.x - 1, y: firstWhite.y - 1)
  if findImage(captured, pattern) != some(intersection):
    raise newException(IOError, "The image search did not find the marker intersection")
  echo "Verified live pixel reads, pixel search, region capture, and image match on the owned marker"

when isMainModule:
  try:
    let args = commandLineParams()
    if args.len == 2 and args[0] == "--verify-isolated-screen":
      verifyScreen(args[1])
    else:
      echo "Usage: check_live_screen --verify-isolated-screen <exact approved disposable profile path>"
  except CatchableError as error:
    quit(error.msg, 1)
