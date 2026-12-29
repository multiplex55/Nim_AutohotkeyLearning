import std/[os, strutils, sysrand]
import nimahk/[lifecycle, processes]

const
  childMode = "--example-instance-child"
  testPrefix = "NimAHK.Guard.雪."
  alreadyHeld = 23'u32

proc checkChild(name: string; expected: uint32) =
  let child = launchProcess(getAppFilename(), [childMode, name])
  defer: child.close()
  let status = child.waitForExit(initDuration(seconds = 5))
  if status.isNone:
    discard child.terminate()
    discard child.waitForExit(initDuration(seconds = 2))
    quit("Instance guard example child timed out")
  doAssert status.get == expected

proc runSelfTest() =
  for invalid in ["", "Global\\invalid", "embedded\0nul", "\xED\xA0\x80", repeat("雪", 261)]:
    var rejected = false
    try:
      discard tryAcquireSingleInstance(invalid)
    except ValueError:
      rejected = true
    doAssert rejected

  var nonce: array[16, byte]
  if not urandom(nonce):
    quit("Cannot create a disposable instance name")
  var name = testPrefix
  for value in nonce:
    name.add(toHex(value, 2))
  let guard = tryAcquireSingleInstance(name).get
  defer: guard.close()
  doAssert tryAcquireSingleInstance(name).isNone
  checkChild(name, alreadyHeld)
  guard.close()
  guard.close()
  checkChild(name, 0'u32)
  echo "Verified named instance exclusion and release across processes"

let args = commandLineParams()
if args == @["--self-test"]:
  runSelfTest()
elif args.len == 2 and args[0] == childMode and args[1].startsWith(testPrefix) and
    args[1].len == testPrefix.len + 32:
  let guard = tryAcquireSingleInstance(args[1])
  if guard.isNone:
    quit(int(alreadyHeld))
  guard.get.close()
else:
  echo "Usage: lifecycle --self-test"
