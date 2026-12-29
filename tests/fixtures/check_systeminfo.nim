## The environment mutation checks run in a short-lived owned child.

import std/[os, strutils, sysrand, widestrs]
import winim/lean
import nimahk/[processes, systeminfo]

proc verifyEnvironment() =
  var nonce: array[16, byte]
  if not urandom(nonce):
    raise newException(IOError, "Cannot generate a disposable environment variable name")
  var name = "NIMAHK_SYSTEMINFO_FIXTURE_"
  for value in nonce:
    name.add(toHex(value, 2))
  let nativeName = newWideCString(name)
  doAssert readEnvironmentVariable(name).isNone
  defer: discard SetEnvironmentVariableW(nativeName, nil)

  let empty = newWideCString("")
  if SetEnvironmentVariableW(nativeName, empty) == 0:
    raiseOSError(osLastError(), "SetEnvironmentVariableW(empty fixture)")
  doAssert readEnvironmentVariable(name) == some("")

  let synthetic = "Windows fixture 名 🦊 ".repeat(40)
  let nativeValue = newWideCString(synthetic)
  if SetEnvironmentVariableW(nativeName, nativeValue) == 0:
    raiseOSError(osLastError(), "SetEnvironmentVariableW(Unicode fixture)")
  doAssert readEnvironmentVariable(name) == some(synthetic)

  if SetEnvironmentVariableW(nativeName, nil) == 0:
    raiseOSError(osLastError(), "SetEnvironmentVariableW(remove fixture)")
  doAssert readEnvironmentVariable(name).isNone

  for invalid in ["", "bad=name", "bad\0name", "\xFF"]:
    var rejected = false
    try:
      discard readEnvironmentVariable(invalid)
    except ValueError:
      rejected = true
    doAssert rejected

proc verifySystemInfo() =
  let info = readSystemInfo()
  when defined(amd64):
    doAssert info.processArchitecture == architectureX64
  doAssert info.nativeArchitecture != architectureUnknown
  doAssert info.logicalProcessorCount > 0
  doAssert info.totalPhysicalBytes > 0
  doAssert info.availablePhysicalBytes <= info.totalPhysicalBytes

  let child = launchProcess(getAppFilename(), ["--environment-child"])
  defer: child.close()
  let status = child.waitForExit(initDuration(seconds = 5))
  if status.isNone:
    discard child.terminate()
    discard child.waitForExit(initDuration(seconds = 2))
    raise newException(IOError, "Environment fixture child timed out")
  if status.get() != 0'u32:
    raise newException(IOError, "Environment fixture child failed")

when isMainModule:
  try:
    if commandLineParams() == @["--environment-child"]:
      verifyEnvironment()
    else:
      verifySystemInfo()
      echo "Verified native system facts and owned child environment lookup"
  except CatchableError as error:
    quit(error.msg)
