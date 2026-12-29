import std/os
import nimahk/processes

const childArgs = ["--example-child", "literal spaces and \"quotes\"", "雪 🦊", ""]

proc runSelfTest() =
  var foundSelf = false
  for process in listProcesses():
    if process.pid == getCurrentProcessId():
      foundSelf = process.executableName.len != 0
      break
  doAssert foundSelf
  let child = launchProcess(getAppFilename(), childArgs)
  defer: child.close()
  doAssert child.processId() > 0
  doAssert child.waitForExit(initDuration(seconds = 5)) == some(23'u32)
  doAssert not child.terminate()
  let sleeping = launchProcess(getAppFilename(), ["--example-sleeper"])
  defer: sleeping.close()
  doAssert sleeping.waitForExit(initDuration()).isNone
  doAssert sleeping.terminate(259'u32)
  doAssert sleeping.waitForExit(initDuration(seconds = 5)) == some(259'u32)
  echo "Verified process snapshots, child arguments, bounded waits, and owned termination"

let args = commandLineParams()
if args == @["--self-test"]:
  runSelfTest()
elif args == @childArgs:
  quit(23)
elif args == @["--example-sleeper"]:
  sleep(5000)
else:
  echo "Usage: processes --self-test"
