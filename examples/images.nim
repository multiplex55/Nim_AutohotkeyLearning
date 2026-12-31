import std/[os, strutils]
import nimahk/images

let args = commandLineParams()
if args.len == 0:
  let red: PixelColor = (255'u8, 0'u8, 0'u8)
  let blue: PixelColor = (0'u8, 0'u8, 255'u8)
  let image = newRgbImage((-2, -1, 3, 1), [blue, red, blue])
  let sample = newRgbImage((0, 0, 1, 1), [red])
  let found = image.findImage(sample)
  if found.isSome:
    echo "Synthetic match at ", found.get()
elif args.len == 5 and args[0] == "--capture-region":
  try:
    let bounds = (x: parseInt(args[1]), y: parseInt(args[2]),
                  width: parseInt(args[3]), height: parseInt(args[4]))
    let image = captureScreenRegion(bounds)
    echo "Captured screen region ", image.imageBounds
  except CatchableError as error:
    quit(error.msg, 1)
else:
  echo "Usage: images [--capture-region x y width height]"
