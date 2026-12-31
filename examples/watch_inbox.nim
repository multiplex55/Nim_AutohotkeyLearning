## Wait for a report producer to rename its temporary output to the expected name.

import std/[monotimes, os, tempfiles, times, unicode]
import nimahk/filewatch
import winim/lean

proc validateFilename(name: string) =
  if name.len == 0 or validateUtf8(name) != -1 or name[^1] in {' ', '.'}:
    raise newException(ValueError, "Provide one final filename without a directory.")
  for ch in name:
    if ch in {'\x00'..'\x1f', '<', '>', ':', '"', '/', '\\', '|', '?', '*'}:
      raise newException(ValueError, "Provide one final filename without a directory.")

proc waitForReport(watch: DirectoryWatch; directory, filename: string): bool =
  let report = directory / filename
  let deadline = getMonoTime() + initDuration(seconds = 5)
  while true:
    let remaining = deadline - getMonoTime()
    if remaining <= initDuration():
      return false
    let received = watch.waitForChanges(remaining)
    if received.isNone:
      return false
    let batch = received.get()
    if batch.rescanRequired:
      # The notification was lost. Only check the expected file.
      if fileExists(report):
        return true
    else:
      for change in batch.changes:
        if change.kind == fileRenamedTo and change.relativePath == filename and
            fileExists(report):
          return true

proc selfTest() =
  let directory = createTempDir("nimahk-inbox-", "")
  defer:
    # Remove only an empty directory. Never recurse through unexpected files.
    if RemoveDirectoryW(newWideCString(directory)) == 0:
      raiseOSError(osLastError(), "Could not remove the disposable inbox")
  const filename = "report \u96EA.csv"
  let temporary = directory / "report.tmp"
  let report = directory / filename
  defer: removeFile(temporary)
  defer: removeFile(report)
  let watch = watchDirectory(directory)
  defer: watch.close()

  writeFile(temporary, "item,count\nfixture,1\n")
  moveFile(temporary, report)
  if not waitForReport(watch, directory, filename):
    raise newException(IOError, "The disposable report did not arrive.")

proc main(args: seq[string]): int =
  if args == @["--self-test"]:
    selfTest()
    echo "Verified report readiness after a Unicode rename in a disposable inbox."
  elif args.len == 3 and args[0] == "--wait":
    let directory = args[1]
    let filename = args[2]
    validateFilename(filename)
    let watch = watchDirectory(directory)
    defer: watch.close()
    if fileExists(directory / filename):
      echo "The final filename already exists. Use a fresh report name."
      return 1
    echo "Watching for a final report rename."
    flushFile(stdout)
    if waitForReport(watch, directory, filename):
      echo "Report ready."
    else:
      echo "No report became ready within five seconds."
      return 1
  else:
    echo "Usage: watch_inbox --wait DIRECTORY FINAL_FILENAME | --self-test"

when isMainModule:
  try:
    quit(main(commandLineParams()))
  except ValueError:
    quit("Expected a valid inbox directory and a single final filename.", 1)
  except CatchableError:
    quit("The inbox workflow failed.", 1)
