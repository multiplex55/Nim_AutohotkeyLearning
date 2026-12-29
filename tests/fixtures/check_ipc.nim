## Exercise only a newly reserved local endpoint and this executable's child.

import std/[os, strutils, sysrand]
import nimahk/[ipc, processes]

const
  message = "NimAHK fixture 漢字 🦊\0payload"
  timeout = initDuration(seconds = 4)

proc freshEndpoint(): string =
  var nonce: array[16, byte]
  if not urandom(nonce):
    raise newException(IOError, "Cannot create a disposable local endpoint name")
  result = "fixture-"
  for value in nonce:
    result.add(toHex(value, 2))

proc checkEndpoint() =
  let name = freshEndpoint()
  let inbox = openLocalInbox(name)
  defer: inbox.close()

  var duplicateRejected = false
  try:
    let duplicate = openLocalInbox(name)
    duplicate.close()
  except OSError:
    duplicateRejected = true
  doAssert duplicateRejected
  doAssert inbox.receiveLocalMessage(initDuration()).isNone
  doAssert inbox.receiveLocalMessage(initDuration(milliseconds = 30)).isNone

  let child = launchProcess(getAppFilename(), ["--send-fixture", name])
  defer:
    if child.waitForExit(initDuration()).isNone:
      discard child.terminate()
      discard child.waitForExit(timeout)
    child.close()

  # The receiver is already armed. Prove a short-lived sender may exit with
  # its message queued before any public receive call needs to process it.
  doAssert child.waitForExit(timeout) == some(0'u32)
  doAssert inbox.receiveLocalMessage(timeout) == some(message)
  inbox.close()
  inbox.close()

  let reopened = openLocalInbox(name)
  reopened.close()

when isMainModule:
  let args = commandLineParams()
  if args == @["--verify-local-ipc"]:
    checkEndpoint()
    echo "Verified local endpoint exclusivity, timeout, owned child message and reopen"
  elif args.len == 2 and args[0] == "--send-fixture":
    if not sendLocalMessage(args[1], message, timeout):
      quit("Local fixture send timed out.", 1)
  else:
    quit("Usage: check_ipc --verify-local-ipc")
