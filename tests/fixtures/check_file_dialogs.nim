## Live checks require an independently approved disposable Shell profile.
## The profile and desktop checks catch local mistakes, not authorization.
## Run without arguments for usage or use --verify-folder-preflight for
## malformed folder checks without opening the Windows Shell.

import std/[os, strutils, tempfiles]
import winim/lean
import nimahk/dialogs

proc GetUserProfileDirectoryW(token: HANDLE; directory: LPWSTR;
                              size: ptr DWORD): WINBOOL {.stdcall,
  dynlib: "userenv.dll", importc.}

proc verifyFolderPreflight() =
  for invalid in ["", "relative-folder", r"C:drive-relative",
                  r"\\.\C:\device", r"\\?\GLOBALROOT\Device",
                  "shell:Downloads", r"C:\with" & '\0' & "suffix"]:
    var openRejected = false
    try:
      discard openFileDialogInFolder(noDialogOwner, invalid)
    except ValueError:
      openRejected = true
    doAssert openRejected, "Malformed open folder was not rejected"
    var saveRejected = false
    try:
      discard saveFileDialogInFolder(noDialogOwner, invalid)
    except ValueError:
      saveRejected = true
    doAssert saveRejected, "Malformed save folder was not rejected"
  echo "Verified malformed file dialog folders are rejected"

proc requireDisposableProfile(expected: string): string =
  if expected.len == 0:
    raise newException(ValueError, "Supply the exact approved disposable profile path")
  var token: HANDLE
  if OpenProcessToken(GetCurrentProcess(), TOKEN_QUERY, addr token) == 0:
    raiseOSError(osLastError(), "OpenProcessToken(file dialog fixture)")
  defer: discard CloseHandle(token)
  var profile: array[32768, WCHAR]
  var units = DWORD(profile.len)
  if GetUserProfileDirectoryW(token, addr profile[0], addr units) == 0:
    raiseOSError(osLastError(), "GetUserProfileDirectoryW(file dialog fixture)")
  result = $cast[WideCString](addr profile[0])
  if result.len == 0 or result.cmpIgnoreCase(expected) != 0:
    raise newException(IOError, "Current process profile does not match the approved profile")
  let desktop = GetThreadDesktop(GetCurrentThreadId())
  var inputDesktop: WINBOOL
  var needed: DWORD
  if desktop == 0 or GetUserObjectInformationW(desktop, UOI_IO,
      addr inputDesktop, DWORD(sizeof(inputDesktop)), addr needed) == 0:
    raiseOSError(osLastError(), "GetUserObjectInformationW(file dialog input desktop)")
  if inputDesktop == 0:
    raise newException(IOError, "The fixture thread desktop is not receiving input")

proc prompt(instruction: string) =
  echo instruction
  flushFile(stdout)

proc expectSelection(selection: Option[string]; expected: string) =
  if selection.isNone or selection.get().cmpIgnoreCase(expected) != 0:
    raise newException(IOError, "The selected path was not the expected fixture path")

proc verifyFileDialogs(expectedProfile: string) =
  let profile = requireDisposableProfile(expectedProfile)
  let directory = createTempDir("nimahk-file-dialog-", "", profile)
  defer:
    if RemoveDirectoryW(newWideCString(directory)) == 0:
      raiseOSError(osLastError(), "Could not remove the empty file dialog fixture directory")
  const inputName = "NimAHK sample 雪.txt"
  const outputName = "NimAHK output Ω.txt"
  let inputPath = directory / inputName
  let outputPath = directory / outputName
  writeFile(inputPath, "Synthetic NimAHK file dialog fixture\n")
  defer: removeFile(inputPath)
  let filters = [FileDialogFilter(name: "Text files", pattern: "*.txt")]

  let folderName = directory.extractFilename()
  prompt("Confirm the Open dialog starts in " & folderName &
    " and open " & inputName & ". Cancel if it starts elsewhere.")
  expectSelection(openFileDialogInFolder(noDialogOwner, directory,
    title = "NimAHK fixture open", filters = filters), inputPath)

  prompt("Cancel the next Open dialog.")
  if openFileDialogInFolder(noDialogOwner, directory,
      title = "NimAHK fixture cancel open", filters = filters).isSome:
    raise newException(IOError, "Expected the Open dialog to return cancellation")

  prompt("Confirm the Save dialog starts in " & folderName &
    " and accept " & outputName & ". Cancel if it starts elsewhere.")
  expectSelection(saveFileDialogInFolder(noDialogOwner, directory,
    title = "NimAHK fixture save path", suggestedName = outputName,
    filters = filters), outputPath)
  if fileExists(outputPath):
    raise newException(IOError, "The Save dialog unexpectedly created the fixture file")

  prompt("Cancel the next Save dialog.")
  if saveFileDialogInFolder(noDialogOwner, directory,
      title = "NimAHK fixture cancel save", suggestedName = outputName,
      filters = filters).isSome:
    raise newException(IOError, "Expected the Save dialog to return cancellation")
  if fileExists(outputPath):
    raise newException(IOError, "The fixture output file unexpectedly exists")
  echo "Verified Unicode Open and Save paths and cancellation in the disposable profile"

when isMainModule:
  try:
    let args = commandLineParams()
    if args == @["--verify-folder-preflight"]:
      verifyFolderPreflight()
    elif args.len == 2 and args[0] == "--verify-isolated-file-dialog":
      verifyFileDialogs(args[1])
    else:
      echo "Usage: check_file_dialogs --verify-folder-preflight"
      echo "       check_file_dialogs --verify-isolated-file-dialog <exact approved disposable profile path>"
  except CatchableError as error:
    quit(error.msg, 1)
