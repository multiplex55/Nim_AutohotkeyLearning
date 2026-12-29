import nimahk/images

let red: PixelColor = (255'u8, 0'u8, 0'u8)
let blue: PixelColor = (0'u8, 0'u8, 255'u8)
let image = newRgbImage((-2, -1, 3, 1), [blue, red, blue])
let sample = newRgbImage((0, 0, 1, 1), [red])
let found = image.findImage(sample)
if found.isSome:
  echo "Synthetic match at ", found.get()
