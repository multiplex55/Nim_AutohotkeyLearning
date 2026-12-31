## Run with -d:nimahkPixelTestSeam. The fixture never reads the desktop.

import std/unittest
import winim/lean
import nimahk/pixels

const
  exact: PixelColor = (17'u8, 84'u8, 229'u8)
  exactRaw = COLORREF(0x00E55411)
  nearRaw = COLORREF(0x00E45313)
  absent: PixelColor = (255'u8, 255'u8, 255'u8)

proc checkMemoryPixels() =
  var info: BITMAPINFO
  info.bmiHeader.biSize = DWORD(sizeof(BITMAPINFOHEADER))
  info.bmiHeader.biWidth = 2
  info.bmiHeader.biHeight = -2
  info.bmiHeader.biPlanes = 1
  info.bmiHeader.biBitCount = 32
  info.bmiHeader.biCompression = BI_RGB
  var bits: pointer
  let bitmap = CreateDIBSection(0, addr info, DIB_RGB_COLORS, addr bits, 0, 0)
  doAssert bitmap != 0
  defer: discard DeleteObject(bitmap)
  doAssert bits != nil

  let dc = CreateCompatibleDC(0)
  doAssert dc != 0
  defer: discard DeleteDC(dc)
  let previous = SelectObject(dc, bitmap)
  doAssert previous != 0 and previous != HGDI_ERROR
  defer: discard SelectObject(dc, previous)
  doAssert SetWindowOrgEx(dc, -4, -3, nil) != 0

  doAssert SetPixelV(dc, -4, -3, nearRaw) != 0
  doAssert SetPixelV(dc, -3, -3, exactRaw) != 0
  doAssert SetPixelV(dc, -4, -2, exactRaw) != 0
  doAssert SetPixelV(dc, -3, -2, COLORREF(0)) != 0
  doAssert GdiFlush() != 0

  check pixelColorInDcForTest(dc, (-3, -3)) == some(exact)
  check pixelColorInDcForTest(dc, (-5, -3)).isNone
  let region: ScreenRect = (-5, -3, 3, 2)
  check findPixelInDcForTest(dc, region, exact) == some((x: -3, y: -3))
  check findPixelInDcForTest(dc, region, exact, 1) == some((x: -3, y: -3))
  check findPixelInDcForTest(dc, region, exact, 2) == some((x: -4, y: -3))
  check findPixelInDcForTest(dc, region, absent).isNone
  check findPixelInDcForTest(dc, (-5, -3, 1, 1), absent, 255).isNone
  check findPixelInDcForTest(dc, (-3, -3, maxPixelSearchSamples, 1), exact) ==
    some((x: -3, y: -3))

suite "bounded Windows pixel reads and search":
  test "discard unavailable samples and match colors in row-major order":
    checkMemoryPixels()

  test "invalid input is rejected before acquiring a desktop DC":
    expect ValueError:
      discard pixelColor((int(high(int32)) + 1, 0))
    expect ValueError:
      discard pixelColor((0, int(low(int32)) - 1))
    expect ValueError:
      discard findPixel((0, 0, 1, 1), exact, -1)
    expect ValueError:
      discard findPixel((0, 0, 1, 1), exact, 256)
    expect ValueError:
      discard findPixel((0, 0, 1, 0), exact)
    expect ValueError:
      discard findPixel((0, 0, -1, 1), exact)
    expect ValueError:
      discard findPixel((0, 0, high(int), high(int)), exact)
    expect ValueError:
      discard findPixel((0, 0, maxPixelSearchSamples + 1, 1), exact)
    expect ValueError:
      discard findPixel((int(high(int32)), 0, 2, 1), exact)
    expect ValueError:
      discard findPixel((0, int(high(int32)), 1, 2), exact)
