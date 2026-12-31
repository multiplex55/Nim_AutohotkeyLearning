import std/[os, strutils]
import nimahk/pixels

proc channel(value: string): uint8 =
  let number = parseInt(value)
  if number notin 0 .. 255:
    raise newException(ValueError, "RGB channels must be between 0 and 255")
  uint8(number)

when isMainModule:
  let args = commandLineParams()
  try:
    if args.len == 3 and args[0] == "--read":
      let color = pixelColor((x: parseInt(args[1]), y: parseInt(args[2])))
      echo color
    elif args.len == 8 and args[0] == "--find":
      let region = (x: parseInt(args[1]), y: parseInt(args[2]),
        width: parseInt(args[3]), height: parseInt(args[4]))
      let color = (red: channel(args[5]), green: channel(args[6]), blue: channel(args[7]))
      echo findPixel(region, color)
    else:
      echo "Usage: pixels --read x y | --find x y width height red green blue"
  except CatchableError as error:
    quit(error.msg, 1)
