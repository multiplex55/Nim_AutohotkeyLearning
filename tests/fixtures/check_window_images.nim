## Captures only the PID-owned native fixture's client area.

import std/os
import winim/lean
import nimahk/[images, processes, waits]

const
  fixtureClass = "NimAHK.NativeFixture"
  startupTimeout = initDuration(seconds = 5)
  shutdownTimeout = initDuration(seconds = 2)
  poll = initDuration()

proc windowPid(window: HWND): DWORD =
  discard GetWindowThreadProcessId(window, addr result)

proc checkImage(window: HWND) =
  const
    red: PixelColor = (255'u8, 0'u8, 0'u8)
    blue: PixelColor = (0'u8, 0'u8, 255'u8)
    green: PixelColor = (0'u8, 255'u8, 0'u8)
    yellow: PixelColor = (255'u8, 255'u8, 0'u8)
  let image = captureWindowClient(window)
  var client: RECT
  if GetClientRect(window, addr client) == 0:
    raiseOSError(osLastError(), "GetClientRect for owned fixture")
  doAssert image.imageBounds == (x: 0, y: 0, width: int(client.right),
                                  height: int(client.bottom))
  doAssert image.pixelAt((225, 53)) == red
  doAssert image.pixelAt((233, 53)) == blue
  doAssert image.pixelAt((225, 57)) == green
  doAssert image.pixelAt((233, 57)) == yellow
  let marker = newRgbImage((0, 0, 2, 2), [red, blue, green, yellow])
  doAssert image.findImage(marker, (224, 52, 16, 8)) == some((x: 231, y: 55))

proc checkFixture(executable: string) =
  let child = launchProcess(executable)
  defer:
    try:
      if child.waitForExit(poll).isNone:
        discard child.terminate(1)
        discard child.waitForExit(shutdownTimeout)
    finally:
      child.close()

  let pid = child.processId()
  let nativePid = cast[DWORD](uint32(pid))
  let className = newWideCString(fixtureClass)
  let title = newWideCString("NimAHK native fixture " & $pid)
  var window: HWND
  if not waitUntil(proc(): bool =
    if child.waitForExit(poll).isSome:
      raise newException(IOError, "Fixture exited before its window became ready")
    let candidate = FindWindowW(className, title)
    if candidate == 0 or windowPid(candidate) != nativePid or
        IsWindowVisible(candidate) == 0:
      return false
    window = candidate
    true
  , startupTimeout):
    raise newException(IOError, "Timed out waiting for the owned image fixture")

  if child.waitForExit(poll).isSome or windowPid(window) != nativePid:
    raise newException(IOError, "Fixture window disappeared before capture")
  checkImage(window)

  if child.waitForExit(poll).isSome or windowPid(window) != nativePid:
    raise newException(IOError, "Fixture window disappeared before shutdown")
  if PostMessageW(window, WM_CLOSE, 0, 0) == 0:
    raiseOSError(osLastError(), "PostMessageW(WM_CLOSE) for owned image fixture")
  let status = child.waitForExit(shutdownTimeout)
  if status.isNone or status.get() != 0:
    raise newException(IOError, "Image fixture did not shut down cleanly")
  echo "Verified owned client capture, four RGB pixels and a template match"

when isMainModule:
  if paramCount() != 1:
    quit("Usage: check_window_images <native-fixture.exe>")
  try:
    checkFixture(paramStr(1))
  except CatchableError as error:
    quit(error.msg)
