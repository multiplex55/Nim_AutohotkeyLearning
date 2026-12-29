import std/unittest
import nimahk/images

const
  black: PixelColor = (0'u8, 0'u8, 0'u8)
  red: PixelColor = (255'u8, 0'u8, 0'u8)
  green: PixelColor = (0'u8, 255'u8, 0'u8)
  nearRed: PixelColor = (253'u8, 1'u8, 2'u8)

suite "packed RGB image search":
  test "pixel lookup uses signed origins and copies the input":
    var colors = [red, green, black, red]
    let source = newRgbImage((-8, -12, 2, 2), colors)
    colors[0] = black
    check source.imageBounds == (x: -8, y: -12, width: 2, height: 2)
    check source.pixelAt((-8, -12)) == red
    check source.pixelAt((-7, -12)) == green
    check source.pixelAt((-8, -11)) == black
    expect ValueError:
      discard source.pixelAt((-6, -11))

  test "search scans row-major and uses the supplied region":
    let source = newRgbImage((-2, -1, 3, 3), [
      black, red, green,
      red, green, black,
      green, black, red
    ])
    let sample = newRgbImage((100, 200, 2, 2), [red, green, green, black])
    check source.findImage(sample) == some((x: -1, y: -1))
    check source.findImage(sample, (-2, 0, 2, 2)) == some((x: -2, y: 0))
    check source.findImage(sample, (-1, 0, 1, 1)).isNone

  test "tolerance is inclusive per RGB channel":
    let source = newRgbImage((0, 0, 1, 1), [nearRed])
    let sample = newRgbImage((0, 0, 1, 1), [red])
    check source.findImage(sample, tolerance = 1).isNone
    check source.findImage(sample, tolerance = 2) == some((x: 0, y: 0))
    expect ValueError:
      discard source.findImage(sample, tolerance = 256)

  test "bounds validation rejects malformed sizes and coordinates":
    expect ValueError:
      discard newRgbImage((0, 0, high(int), high(int)), [])
    expect ValueError:
      discard newRgbImage((high(int32).int, 0, 2, 1), [red, red])
    expect ValueError:
      discard newRgbImage((0, 0, 2, 2), [red])
    let source = newRgbImage((high(int32).int, 0, 1, 1), [red])
    check source.findImage(source) == some((x: high(int32).int, y: 0))
    expect ValueError:
      discard source.findImage(source, (high(int32).int - 1, 0, 2, 1))

  test "comparison ceiling fails explicitly for repetitive near-matches":
    let source = newRgbImage((0, 0, 136, 136), newSeq[PixelColor](136 * 136))
    var samplePixels = newSeq[PixelColor](68 * 68)
    samplePixels[^1] = red
    let sample = newRgbImage((0, 0, 68, 68), samplePixels)
    expect ImageSearchLimitError:
      discard source.findImage(sample)
