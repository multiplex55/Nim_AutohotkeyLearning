## Explicit pixel reads and bounded color searches on the Windows desktop.

import std/options
when not defined(nimahkPixelTestSeam):
  import std/os
import winim/lean
import ./monitors

export options, monitors.ScreenPoint, monitors.ScreenRect

type PixelColor* = tuple[red, green, blue: uint8]

const maxPixelSearchSamples* = 65_536

proc openScreenDc(): HDC =
  when defined(nimahkPixelTestSeam):
    raise newException(AssertionDefect, "Pixel tests must use a memory DC")
  else:
    SetLastError(0)
    result = GetDC(0)
    if result == 0:
      let error = osLastError()
      if int(error) != 0:
        raiseOSError(error, "GetDC for screen pixels")
      raise newException(OSError, "GetDC failed for screen pixels")

proc validatePoint(point: ScreenPoint) =
  if point.x notin int(low(int32)) .. int(high(int32)) or
      point.y notin int(low(int32)) .. int(high(int32)):
    raise newException(ValueError, "Pixel point exceeds signed Win32 coordinates")

proc decodeColor(raw: COLORREF): PixelColor =
  let bits = cast[uint32](raw)
  (uint8(bits and 0xff), uint8((bits shr 8) and 0xff), uint8((bits shr 16) and 0xff))

proc readPixel(dc: HDC; x, y: int): Option[PixelColor] =
  let raw = GetPixel(dc, int32(x), int32(y))
  if raw == CLR_INVALID:
    return none(PixelColor)
  some(decodeColor(raw))

proc pixelColor*(point: ScreenPoint): Option[PixelColor] =
  ## Read one pixel in the caller's DPI context on the current desktop.
  ## An unavailable point returns none. Failure to acquire the screen DC
  ## raises OSError. The result is the color GDI can read, including occlusion.
  validatePoint(point)
  let dc = openScreenDc()
  defer: discard ReleaseDC(0, dc)
  readPixel(dc, point.x, point.y)

proc matches(actual, target: PixelColor; tolerance: int): bool =
  abs(int(actual.red) - int(target.red)) <= tolerance and
    abs(int(actual.green) - int(target.green)) <= tolerance and
    abs(int(actual.blue) - int(target.blue)) <= tolerance

proc lastPixel(region: ScreenRect; tolerance: int): ScreenPoint =
  if tolerance notin 0 .. 255:
    raise newException(ValueError, "Pixel tolerance must be between 0 and 255")
  validatePoint((region.x, region.y))
  if region.width <= 0 or region.height <= 0 or
      region.width > maxPixelSearchSamples div region.height:
    raise newException(ValueError, "Expected a positive pixel region within the sample limit")
  let lastX = int64(region.x) + int64(region.width) - 1
  let lastY = int64(region.y) + int64(region.height) - 1
  if lastX > high(int32) or lastY > high(int32):
    raise newException(ValueError, "Pixel region exceeds signed Win32 coordinates")
  (int(lastX), int(lastY))

proc searchPixels(dc: HDC; first, last: ScreenPoint; target: PixelColor;
                  tolerance: int): Option[ScreenPoint] =
  for y in first.y .. last.y:
    for x in first.x .. last.x:
      let color = readPixel(dc, x, y)
      if color.isSome and matches(color.get, target, tolerance):
        return some((x: x, y: y))
  none(ScreenPoint)

proc findPixel*(region: ScreenRect; target: PixelColor;
                tolerance = 0): Option[ScreenPoint] =
  ## Search an explicit positive-sized rectangle in top-to-bottom, left-to-right
  ## order, accepting per-channel differences up to tolerance. The rectangle
  ## must fit signed Win32 coordinates and maxPixelSearchSamples. Unavailable
  ## pixels, including gaps between monitors, are skipped. Live pixels can
  ## change during the search. This call does not retain a screen snapshot.
  let last = lastPixel(region, tolerance)
  let dc = openScreenDc()
  defer: discard ReleaseDC(0, dc)
  searchPixels(dc, (region.x, region.y), last, target, tolerance)

when defined(nimahkPixelTestSeam):
  proc pixelColorInDcForTest*(dc: HDC; point: ScreenPoint): Option[PixelColor] =
    validatePoint(point)
    readPixel(dc, point.x, point.y)

  proc findPixelInDcForTest*(dc: HDC; region: ScreenRect; target: PixelColor;
                             tolerance = 0): Option[ScreenPoint] =
    searchPixels(dc, (region.x, region.y), lastPixel(region, tolerance),
                 target, tolerance)
