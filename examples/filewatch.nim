import std/os
import nimahk/filewatch

let args = commandLineParams()
if args.len != 2 or args[0] != "--watch":
  echo "Usage: filewatch --watch DIRECTORY"
  quit(0)

let watch = watchDirectory(args[1])
try:
  let batch = watch.waitForChanges(initDuration(seconds = 5))
  if batch.isNone:
    echo "No changes within five seconds."
  elif batch.get.rescanRequired:
    echo "Directory notifications overflowed. Refresh the directory listing."
  else:
    for change in batch.get.changes:
      echo change.kind, " ", change.relativePath
finally:
  watch.close()
