## Exercise the region transfer on a memory DC containing only synthetic data.

when not defined(nimahkImageTestSeam):
  {.error: "Build with -d:nimahkImageTestSeam for memory-only image capture.".}

import std/unittest
import winim/lean
import nimahk/images

const
  capturedBounds: ScreenRect = (-8, -12, 2, 2)
  red: PixelColor = (255'u8, 0'u8, 0'u8)
  green: PixelColor = (0'u8, 255'u8, 0'u8)
  blue: PixelColor = (0'u8, 0'u8, 255'u8)
  sample: PixelColor = (17'u8, 84'u8, 229'u8)

proc captureMemoryRegion(): RgbImage =
  var info: BITMAPINFO
  info.bmiHeader.biSize = DWORD(sizeof(BITMAPINFOHEADER))
  info.bmiHeader.biWidth = 4
  info.bmiHeader.biHeight = -3
  info.bmiHeader.biPlanes = 1
  info.bmiHeader.biBitCount = 32
  info.bmiHeader.biCompression = BI_RGB
  var bits: pointer
  let bitmap = CreateDIBSection(0, addr info, DIB_RGB_COLORS, addr bits, 0, 0)
  doAssert bitmap != 0
  defer: discard DeleteObject(bitmap)
  doAssert bits != nil
  zeroMem(bits, 4 * 3 * 4)

  let source = CreateCompatibleDC(0)
  doAssert source != 0
  defer: discard DeleteDC(source)
  let previous = SelectObject(source, bitmap)
  doAssert previous != 0 and previous != HGDI_ERROR
  defer: discard SelectObject(source, previous)

  doAssert SetPixelV(source, 1, 1, COLORREF(0x000000FF)) != 0
  doAssert SetPixelV(source, 2, 1, COLORREF(0x0000FF00)) != 0
  doAssert SetPixelV(source, 1, 2, COLORREF(0x00FF0000)) != 0
  doAssert SetPixelV(source, 2, 2, COLORREF(0x00E55411)) != 0
  doAssert GdiFlush() != 0

  expect ValueError:
    discard captureImageRegionInDcForTest(source, 1, 1, (0, 0, 0, 2))
  expect ValueError:
    discard captureImageRegionInDcForTest(source, 1, 1, (high(int32).int, 0, 2, 2))
  expect ValueError:
    discard captureImageRegionInDcForTest(source, 1, 1, (0, 0, maxImagePixels + 1, 1))

  captureImageRegionInDcForTest(source, 1, 1, capturedBounds)

suite "off-screen image region transfer":
  test "copies a source subrectangle to an image with a signed origin":
    let image = captureMemoryRegion()
    check image.imageBounds == capturedBounds
    check image.pixelAt((-8, -12)) == red
    check image.pixelAt((-7, -12)) == green
    check image.pixelAt((-8, -11)) == blue
    check image.pixelAt((-7, -11)) == sample
    let bottomRow = newRgbImage((0, 0, 2, 1), [blue, sample])
    check image.findImage(bottomRow) == some((x: -8, y: -11))
