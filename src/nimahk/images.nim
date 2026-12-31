## Bounded RGB image searches and explicit Windows image capture.

import std/[options, os]
import winim/lean
import ./pixels
when not defined(nimahkImageTestSeam):
  import ./monitors

export options, pixels.PixelColor, pixels.ScreenPoint, pixels.ScreenRect

type
  RgbImage* = object
    bounds: ScreenRect
    colors: seq[PixelColor]
  ImageSearchLimitError* = object of CatchableError

const
  maxImagePixels* = 8_388_608
  maxImageSearchComparisons* = 16_777_216

static:
  doAssert sizeof(PixelColor) == 3

proc checkedArea(bounds: ScreenRect): int =
  if bounds.width <= 0 or bounds.height <= 0 or
      bounds.width > maxImagePixels div bounds.height:
    raise newException(ValueError, "Expected a positive image within maxImagePixels")
  if bounds.x notin int(low(int32)) .. int(high(int32)) or
      bounds.y notin int(low(int32)) .. int(high(int32)) or
      bounds.x.int64 + bounds.width.int64 - 1 > high(int32).int64 or
      bounds.y.int64 + bounds.height.int64 - 1 > high(int32).int64:
    raise newException(ValueError, "Image bounds exceed signed Win32 coordinates")
  bounds.width * bounds.height

proc newRgbImage*(bounds: ScreenRect; colors: openArray[PixelColor]): RgbImage =
  ## Copy packed RGB pixels in top-to-bottom, left-to-right order.
  if colors.len != checkedArea(bounds):
    raise newException(ValueError, "Pixel count does not match the image dimensions")
  RgbImage(bounds: bounds, colors: @colors)

proc imageBounds*(image: RgbImage): ScreenRect =
  ## The origin uses the image's coordinate space. Window captures start at
  ## the client origin, and screen captures retain the supplied screen origin.
  image.bounds

proc pixelAt*(image: RgbImage; point: ScreenPoint): PixelColor =
  ## Return one pixel, or raise ValueError if the point is outside the image.
  let bounds = image.bounds
  if point.x < bounds.x or point.y < bounds.y or
      point.x.int64 >= bounds.x.int64 + bounds.width.int64 or
      point.y.int64 >= bounds.y.int64 + bounds.height.int64:
    raise newException(ValueError, "Pixel is outside the image")
  image.colors[(point.y - bounds.y) * bounds.width + (point.x - bounds.x)]

proc withinTolerance(actual, expected: PixelColor; tolerance: int): bool =
  abs(int(actual.red) - int(expected.red)) <= tolerance and
    abs(int(actual.green) - int(expected.green)) <= tolerance and
    abs(int(actual.blue) - int(expected.blue)) <= tolerance

proc findImage*(image, templateImage: RgbImage; region: ScreenRect;
                tolerance = 0): Option[ScreenPoint] =
  ## Return the first row-major template origin whose RGB channels differ by
  ## at most tolerance. The region must be inside the image. The template
  ## pixels must fit wholly within that region. Its own origin is ignored.
  ## A search exceeding maxImageSearchComparisons raises ImageSearchLimitError.
  if image.colors.len == 0 or templateImage.colors.len == 0:
    raise newException(ValueError, "Expected initialized images")
  if tolerance notin 0 .. 255:
    raise newException(ValueError, "Image tolerance must be between 0 and 255")
  discard checkedArea(region)
  let bounds = image.bounds
  if region.x < bounds.x or region.y < bounds.y or
      region.x.int64 + region.width.int64 > bounds.x.int64 + bounds.width.int64 or
      region.y.int64 + region.height.int64 > bounds.y.int64 + bounds.height.int64:
    raise newException(ValueError, "Search region is outside the image")
  let
    width = templateImage.bounds.width
    height = templateImage.bounds.height
    left = region.x - bounds.x
    top = region.y - bounds.y
  if width > region.width or height > region.height:
    return none(ScreenPoint)

  var comparisons = 0
  for y in top .. top + region.height - height:
    for x in left .. left + region.width - width:
      block candidate:
        for row in 0 ..< height:
          let imageRow = (y + row) * bounds.width + x
          let templateRow = row * width
          for col in 0 ..< width:
            if comparisons == maxImageSearchComparisons:
              raise newException(ImageSearchLimitError, "Image search comparison limit exceeded")
            inc comparisons
            if not withinTolerance(image.colors[imageRow + col],
                                   templateImage.colors[templateRow + col], tolerance):
              break candidate
        return some((x: bounds.x + x, y: bounds.y + y))
  none(ScreenPoint)

proc findImage*(image, templateImage: RgbImage; tolerance = 0): Option[ScreenPoint] =
  ## Search the whole image under the same comparison limit.
  findImage(image, templateImage, image.bounds, tolerance)

proc captureBitmap(bounds: ScreenRect; pixelCount: int; source: HDC;
                   draw: proc(destination: HDC)): RgbImage =
  var info: BITMAPINFO
  info.bmiHeader.biSize = DWORD(sizeof(BITMAPINFOHEADER))
  info.bmiHeader.biWidth = int32(bounds.width)
  info.bmiHeader.biHeight = -int32(bounds.height)  # Top-down BGRX pixels.
  info.bmiHeader.biPlanes = 1
  info.bmiHeader.biBitCount = 32
  info.bmiHeader.biCompression = BI_RGB
  var bits: pointer
  let bitmap = CreateDIBSection(0, addr info, DIB_RGB_COLORS, addr bits, 0, 0)
  if bitmap == 0:
    raiseOSError(osLastError(), "CreateDIBSection for image capture")
  defer: discard DeleteObject(bitmap)
  if bits == nil:
    raise newException(OSError, "CreateDIBSection returned no pixel buffer")
  zeroMem(bits, pixelCount * 4)

  let dc = CreateCompatibleDC(source)
  if dc == 0:
    raiseOSError(osLastError(), "CreateCompatibleDC for image capture")
  defer: discard DeleteDC(dc)
  let previous = SelectObject(dc, bitmap)
  if previous == 0 or previous == HGDI_ERROR:
    raiseOSError(osLastError(), "SelectObject for image capture")
  defer: discard SelectObject(dc, previous)

  draw(dc)
  if GdiFlush() == 0:
    raiseOSError(osLastError(), "GdiFlush for image capture")
  # The live DIB owns exactly four bytes per pixel in this 32-bit format.
  let raw = cast[ptr UncheckedArray[uint8]](bits)
  result = RgbImage(bounds: bounds, colors: newSeq[PixelColor](pixelCount))
  for index in 0 ..< pixelCount:
    let byteOffset = index * 4
    result.colors[index] = (raw[byteOffset + 2], raw[byteOffset + 1], raw[byteOffset])

proc captureWindowClient*(window: HWND): RgbImage =
  ## Request the client pixels from an explicitly supplied, borrowed HWND.
  ## The caller should verify the window identity before calling. PrintWindow
  ## is synchronous and can block on the target. There is no caller-supplied
  ## timeout. Unsupported, minimized, resized or hardware-rendered windows
  ## can fail or return incomplete pixels. A native failure raises OSError.
  if window == 0 or IsWindow(window) == 0:
    raise newException(ValueError, "Expected a live window handle")
  var rect: RECT
  if GetClientRect(window, addr rect) == 0:
    raiseOSError(osLastError(), "GetClientRect for image capture")
  let bounds: ScreenRect = (0, 0, int(rect.right) - int(rect.left),
                            int(rect.bottom) - int(rect.top))
  captureBitmap(bounds, checkedArea(bounds), 0, proc(destination: HDC) =
    SetLastError(0)
    if PrintWindow(window, destination, PW_CLIENTONLY) == 0:
      raiseOSError(osLastError(), "PrintWindow for client image capture")
  )

proc captureRegion(source: HDC; sourceX, sourceY: int32; bounds: ScreenRect;
                   pixelCount: int): RgbImage =
  captureBitmap(bounds, pixelCount, source, proc(destination: HDC) =
    SetLastError(0)
    if BitBlt(destination, 0, 0, int32(bounds.width), int32(bounds.height),
              source, sourceX, sourceY, SRCCOPY) == 0:
      let code = osLastError()
      if int(code) != 0:
        raiseOSError(code, "BitBlt for region image capture")
      raise newException(OSError, "BitBlt failed for region image capture")
  )

proc captureScreenRegion*(bounds: ScreenRect): RgbImage =
  ## Capture an explicit rectangle contained within a single reported monitor.
  ## Coordinates follow the calling thread's DPI context. The image keeps the
  ## signed screen origin. GDI copies visible pixels, including occlusion.
  ## Layered and protected content may be missing or incomplete, and display
  ## geometry can change during capture. Invalid bounds raise ValueError.
  ## Capture operations can raise OSError.
  let pixelCount = checkedArea(bounds)
  when defined(nimahkImageTestSeam):
    discard pixelCount
    raise newException(AssertionDefect, "Image tests must use a memory DC")
  else:
    let right = bounds.x.int64 + bounds.width.int64
    let bottom = bounds.y.int64 + bounds.height.int64
    var contained = false
    for monitor in listMonitors():
      let rect = monitor.bounds
      if bounds.x >= rect.x and bounds.y >= rect.y and
          right <= rect.x.int64 + rect.width.int64 and
          bottom <= rect.y.int64 + rect.height.int64:
        contained = true
        break
    if not contained:
      raise newException(ValueError, "Screen region must fit within one monitor")

    SetLastError(0)
    let screen = GetDC(0)
    if screen == 0:
      let code = osLastError()
      if int(code) != 0:
        raiseOSError(code, "GetDC for screen image capture")
      raise newException(OSError, "GetDC failed for screen image capture")
    defer: discard ReleaseDC(0, screen)
    captureRegion(screen, int32(bounds.x), int32(bounds.y), bounds, pixelCount)

when defined(nimahkImageTestSeam):
  proc captureImageRegionInDcForTest*(source: HDC; sourceX, sourceY: int32;
                                      bounds: ScreenRect): RgbImage =
    captureRegion(source, sourceX, sourceY, bounds, checkedArea(bounds))
