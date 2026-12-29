import std/[monotimes, os, tempfiles, times]
import nimahk/filewatch

proc requireChanges(watch: DirectoryWatch; expected: openArray[FileChange]) =
  var remaining = @expected
  let deadline = getMonoTime() + initDuration(seconds = 3)
  while remaining.len > 0:
    let timeLeft = deadline - getMonoTime()
    doAssert timeLeft > initDuration(), "Timed out waiting for fixture changes"
    let batch = watch.waitForChanges(timeLeft)
    doAssert batch.isSome, "Timed out waiting for fixture changes"
    doAssert not batch.get.rescanRequired, "Fixture change stream overflowed"
    for change in batch.get.changes:
      for index, target in remaining:
        if change == target:
          remaining.delete(index)
          break

proc verifyWatch() =
  let directory = createTempDir("nimahk-filewatch-", "")
  defer: removeDir(directory)
  let nested = directory / "owned"
  createDir(nested)
  const
    source = "café 🦊.txt"
    destination = "renamed 你好.txt"
    existing = "existing 🐙.txt"
    sourceRelative = "owned\\" & source
    destinationRelative = "owned\\" & destination
    existingRelative = "owned\\" & existing
  writeFile(nested / existing, "first fixture content")
  let watch = watchDirectory(directory, recursive = true)
  defer: watch.close()

  doAssert watch.waitForChanges(initDuration()).isNone
  doAssert watch.waitForChanges(initDuration(milliseconds = 25)).isNone

  writeFile(nested / source, "first fixture content")
  watch.requireChanges([FileChange(kind: fileAdded, relativePath: sourceRelative)])

  writeFile(nested / existing, "second fixture content")
  watch.requireChanges([FileChange(kind: fileModified, relativePath: existingRelative)])

  moveFile(nested / source, nested / destination)
  watch.requireChanges([
    FileChange(kind: fileRenamedFrom, relativePath: sourceRelative),
    FileChange(kind: fileRenamedTo, relativePath: destinationRelative)
  ])

  removeFile(nested / destination)
  watch.requireChanges([
    FileChange(kind: fileRemoved, relativePath: destinationRelative)
  ])

  discard watch.waitForChanges(initDuration())
  watch.close()
  watch.close()
  var rejectedClosed = false
  try:
    discard watch.waitForChanges(initDuration())
  except ValueError:
    rejectedClosed = true
  doAssert rejectedClosed

when isMainModule:
  verifyWatch()
  echo "Verified owned directory notifications, Unicode paths, rename, timeout and cleanup"
