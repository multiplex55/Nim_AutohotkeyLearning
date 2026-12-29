## One-way messages between local Windows processes.

import std/[monotimes, options, os, times]
import winim/lean

export options, times.Duration, times.initDuration

type
  InboxState = object
    pipe, event: HANDLE
    connection: OVERLAPPED
    connecting: bool
  LocalInbox* = ref InboxState

const
  maxLocalMessageBytes* = 4096
  maxWait = initDuration(seconds = 60)

proc release(state: var InboxState): OSErrorCode =
  if state.connecting:
    discard CancelIoEx(state.pipe, addr state.connection)
    var transferred: DWORD
    discard GetOverlappedResult(state.pipe, addr state.connection, addr transferred, TRUE)
    state.connecting = false
  if state.pipe != 0:
    if CloseHandle(state.pipe) == 0:
      result = osLastError()
    state.pipe = 0
  if state.event != 0:
    if CloseHandle(state.event) == 0 and result.int == 0:
      result = osLastError()
    state.event = 0

proc `=destroy`(state: var InboxState) =
  discard state.release()

proc `=copy`(dest: var InboxState; source: InboxState) {.error.}

proc close*(inbox: LocalInbox) =
  ## Release this endpoint. Serialize receive and close on the same inbox.
  if inbox != nil:
    let error = inbox[].release()
    if error.int != 0:
      raiseOSError(error, "Close local inbox")

proc pipeName(name: string): WideCStringObj =
  if name.len notin 1 .. 120:
    raise newException(ValueError, "Expected a local endpoint name of 1 to 120 characters")
  for ch in name:
    if ch notin {'a'..'z', 'A'..'Z', '0'..'9', '-', '_', '.'}:
      raise newException(ValueError, "Local endpoint names use ASCII letters, digits, hyphens, underscores and dots")
  newWideCString("\\\\.\\pipe\\NimAHK." & name)

proc deadlineFor(timeout: Duration): MonoTime =
  if timeout < initDuration() or timeout > maxWait:
    raise newException(ValueError, "Expected a local IPC timeout between zero and 60 seconds")
  getMonoTime() + timeout

proc waitMilliseconds(deadline: MonoTime): DWORD =
  let remaining = deadline - getMonoTime()
  if remaining <= initDuration():
    return 0
  var milliseconds = remaining.inMilliseconds
  if remaining > initDuration(milliseconds = milliseconds):
    inc milliseconds
  DWORD(milliseconds)

proc createEvent(): HANDLE =
  result = CreateEventW(nil, TRUE, FALSE, nil)
  if result == 0:
    raiseOSError(osLastError(), "CreateEventW(local IPC)")

proc armConnection(inbox: LocalInbox) =
  if ResetEvent(inbox.event) == 0:
    raiseOSError(osLastError(), "ResetEvent(local connection)")
  inbox.connection = OVERLAPPED(hEvent: inbox.event)
  if ConnectNamedPipe(inbox.pipe, addr inbox.connection) == 0:
    let error = osLastError()
    case error.int
    of ERROR_PIPE_CONNECTED, ERROR_NO_DATA:
      # A client can connect before the call. If it closed in that gap,
      # the subsequent read reports whether a message remains available.
      discard
    of ERROR_IO_PENDING: inbox.connecting = true
    else: raiseOSError(error, "ConnectNamedPipe")

proc openLocalInbox*(name: string): LocalInbox =
  ## Reserve and arm a single, local-only endpoint before returning. Existing
  ## endpoints are rejected. Uses Windows default pipe access control for the
  ## process. Use a name shared with trusted peers and authenticate separately
  ## before using messages for sensitive actions.
  let path = pipeName(name)
  let inbox = LocalInbox()
  inbox.event = createEvent()
  let pipe = CreateNamedPipeW(path,
    DWORD(PIPE_ACCESS_INBOUND or FILE_FLAG_OVERLAPPED or FILE_FLAG_FIRST_PIPE_INSTANCE),
    DWORD(PIPE_TYPE_MESSAGE or PIPE_READMODE_MESSAGE or PIPE_REJECT_REMOTE_CLIENTS),
    1, 0, DWORD(maxLocalMessageBytes), 1000, nil)
  if pipe == INVALID_HANDLE_VALUE:
    raiseOSError(osLastError(), "CreateNamedPipeW(local inbox)")
  inbox.pipe = pipe
  inbox.armConnection()
  inbox

proc awaitIo(pipe: HANDLE; operation: var OVERLAPPED; deadline: MonoTime;
             action: string; pending = true): Option[int] =
  let status =
    if pending: WaitForSingleObject(operation.hEvent, waitMilliseconds(deadline))
    else: WAIT_OBJECT_0
  var transferred: DWORD
  if status == WAIT_OBJECT_0:
    if GetOverlappedResult(pipe, addr operation, addr transferred, TRUE) == 0:
      raiseOSError(osLastError(), action)
    return some(int(transferred))

  let waitError = if status == WAIT_FAILED: osLastError() else: OSErrorCode(0)
  # Cancellation is a request. Keep the buffer and OVERLAPPED alive until the
  # driver acknowledges completion, including when completion wins the race.
  discard CancelIoEx(pipe, addr operation)
  let completed = GetOverlappedResult(pipe, addr operation, addr transferred, TRUE)
  let completionError = osLastError()
  if status != WAIT_TIMEOUT:
    raiseOSError(waitError, "WaitForSingleObject(local IPC)")
  if completed != 0:
    return some(int(transferred))
  if completionError.int != ERROR_OPERATION_ABORTED:
    raiseOSError(completionError, action)
  none(int)

proc receiveLocalMessage*(inbox: LocalInbox; timeout: Duration): Option[string] =
  ## Read one nonempty message or return none on timeout. A connection wait
  ## timeout leaves the inbox armed. Each connected read disconnects and rearms
  ## the inbox. Canceling a read waits for the Windows driver to acknowledge it.
  if inbox == nil or inbox.pipe == 0:
    raise newException(ValueError, "Expected an open local inbox")
  let deadline = deadlineFor(timeout)
  if inbox.connecting:
    let status = WaitForSingleObject(inbox.event, waitMilliseconds(deadline))
    case status
    of WAIT_TIMEOUT: return none(string)
    of WAIT_FAILED: raiseOSError(osLastError(), "WaitForSingleObject(local connection)")
    of WAIT_OBJECT_0: discard
    else: raise newException(OSError, "Unexpected local connection wait status")
    var transferred: DWORD
    let completed = GetOverlappedResult(inbox.pipe, addr inbox.connection,
                                        addr transferred, TRUE)
    inbox.connecting = false
    if completed == 0:
      let error = osLastError()
      discard inbox[].release()
      raiseOSError(error, "ConnectNamedPipe")

  defer:
    discard DisconnectNamedPipe(inbox.pipe)
    try:
      inbox.armConnection()
    except OSError:
      discard inbox[].release()
      raise
  let event = createEvent()
  defer: discard CloseHandle(event)
  var operation = OVERLAPPED(hEvent: event)
  var message = newString(maxLocalMessageBytes)
  let pending = ReadFile(inbox.pipe, addr message[0], DWORD(message.len), nil,
                         addr operation) == 0
  if pending:
    let error = osLastError()
    if error.int != ERROR_IO_PENDING:
      raiseOSError(error, "ReadFile(local message)")
  let completed = awaitIo(inbox.pipe, operation, deadline, "ReadFile(local message)", pending)
  if completed.isNone:
    return none(string)
  let transferred = completed.get
  if transferred <= 0 or transferred > maxLocalMessageBytes:
    raise newException(IOError, "Expected a nonempty bounded local message")
  message.setLen(transferred)
  some(message)

proc sendLocalMessage*(name, message: string; timeout: Duration): bool =
  ## Send 1 to maxLocalMessageBytes bytes to a local inbox. False means a
  ## timeout. Success only confirms the OS write, not peer processing.
  ## The endpoint must exist. Do not blindly retry after a timeout.
  if message.len notin 1 .. maxLocalMessageBytes:
    raise newException(ValueError, "Local messages must contain 1 to 4096 bytes")
  let path = pipeName(name)
  let deadline = deadlineFor(timeout)
  var pipe: HANDLE
  while true:
    pipe = CreateFileW(path, DWORD(GENERIC_WRITE), 0, nil, OPEN_EXISTING,
      DWORD(FILE_FLAG_OVERLAPPED or SECURITY_SQOS_PRESENT or SECURITY_IDENTIFICATION), 0)
    if pipe != INVALID_HANDLE_VALUE:
      break
    let error = osLastError()
    if error.int != ERROR_PIPE_BUSY:
      raiseOSError(error, "CreateFileW(local inbox)")
    let remaining = waitMilliseconds(deadline)
    if remaining == 0:
      return false
    if WaitNamedPipeW(path, remaining) == 0:
      let waitError = osLastError()
      if waitError.int == ERROR_SEM_TIMEOUT:
        return false
      raiseOSError(waitError, "WaitNamedPipeW(local inbox)")
  defer: discard CloseHandle(pipe)

  let event = createEvent()
  defer: discard CloseHandle(event)
  var operation = OVERLAPPED(hEvent: event)
  let pending = WriteFile(pipe, unsafeAddr message[0], DWORD(message.len), nil,
                          addr operation) == 0
  if pending:
    let error = osLastError()
    if error.int != ERROR_IO_PENDING:
      raiseOSError(error, "WriteFile(local message)")
  let completed = awaitIo(pipe, operation, deadline, "WriteFile(local message)", pending)
  if completed.isNone:
    return false
  if completed.get != message.len:
    raise newException(IOError, "Windows accepted only part of the local message")
  true
