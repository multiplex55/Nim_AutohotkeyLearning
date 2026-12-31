import os, strutils

# Package

version = "0.1.0"
author = "multiplex55"
description = "Native Windows automation for Nim"
license = "MIT"
srcDir = "src"
installDirs = @["nimahk"]
installFiles = @["nimahk.nim"]


# Dependencies

requires "nim >= 2.2.6"
requires "parsetoml >= 0.7.0"
requires "winim >= 3.10.0"
# Only the historical inspector in features/uia/uia_inspector requires wNim.

task lint, "Check the public modules and legacy runner":
  exec "nim check src/nimahk.nim"
  exec "nim check src/nimahk/windows.nim"
  exec "nim check src/main.nim"

task test, "Run non-injecting tests on Windows":
  for name in ["cli_args", "waits", "timers", "window_target_state", "win_integration",
               "window_handles", "hotkey_setup", "uia", "hotstrings", "images"]:
    exec "nim c -r --path:src --nimcache:nimcache/test_" & name &
      " --out:nimcache/test_" & name & ".exe tests/test_" & name & ".nim"
  exec "nim c -r -d:nimahkKeyboardTestSeam --path:src --nimcache:nimcache/test_keyboard_seam" &
    " --out:nimcache/test_keyboard_seam.exe tests/test_keyboard.nim"
  exec "nim c -r -d:nimahkPixelTestSeam --path:src --nimcache:nimcache/test_pixels_seam" &
    " --out:nimcache/test_pixels_seam.exe tests/test_pixels.nim"
  exec "nim c -r -d:nimahkImageTestSeam --path:src --nimcache:nimcache/test_screen_image_seam" &
    " --out:nimcache/test_screen_image_seam.exe tests/test_screen_image.nim"

task runner, "Build the existing TOML runner":
  exec "nim c --nimcache:nimcache/runner_gcc_debug --out:nimcache/main.exe src/main.nim"

task fmt, "Format all Nim source files with nimpretty":
  var failures = 0
  for path in walkDirRec("."):
    if not path.endsWith(".nim"):
      continue
    if path.startsWith("nimcache" & DirSep) or path.startsWith("." & DirSep & "nimcache" & DirSep):
      continue        # skip nimcache
    echo "Formatting ", path
    try:
      exec "nimpretty --out:\"" & path & "\" \"" & path & "\""
    except CatchableError as e:
      inc failures
      echo "  -> nimpretty FAILED for ", path, ": ", e.msg

  if failures == 0:
    echo "Formatting complete: all files succeeded."
  else:
    echo "Formatting complete with ", failures, " failure(s)."
