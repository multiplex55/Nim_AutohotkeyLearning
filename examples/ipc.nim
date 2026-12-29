import std/os
import nimahk/ipc

let args = commandLineParams()
let timeout = initDuration(seconds = 5)
if args.len == 2 and args[0] == "--receive":
  let inbox = openLocalInbox(args[1])
  defer: inbox.close()
  let message = inbox.receiveLocalMessage(timeout)
  if message.isSome:
    echo "Received ", message.get.len, " bytes."
  else:
    echo "No local message within five seconds."
elif args.len == 3 and args[0] == "--send":
  if not sendLocalMessage(args[1], args[2], timeout):
    quit("The local send timed out.", 1)
else:
  echo "Usage: ipc --receive ENDPOINT | --send ENDPOINT MESSAGE"
