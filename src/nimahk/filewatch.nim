## Selective Windows directory change notifications.

import std/[options, os, times, unicode, widestrs]
import winim/lean

export options, times.Duration, times.initDuration

type
  FileChangeKind* = enum
    fileAdded, fileRemoved, fileModified, fileRenamedFrom, fileRenamedTo
  FileChange* = object
    kind*: FileChangeKind
    relativePath*: string
  FileChangeBatch* = object
    changes*: seq[FileChange]
    rescanRequired*: bool
  DirectoryWatchState = object
    directory, event: HANDLE
    operation: OVERLAPPED
    buffer: array[4096, DWORD]
    recursive, pending: bool
  DirectoryWatch* = ref DirectoryWatchState

const
  maxWaitMilliseconds = high(uint32).int64 - 1
  notificationHeaderSize = 3 * sizeof(DWORD)

proc release(state: var DirectoryWatchState): OSErrorCode =
  if state.pending:
    if CancelIoEx(state.directory, addr state.operation) == 0:
      let error = osLastError()
      if error.int != ERROR_NOT_FOUND:
        result = error
    # CancelIoEx only requests cancellation. Never free the OVERLAPPED or
    # its buffer until Windows reports that the request has completed.
    var transferred: DWORD
    discard GetOverlappedResult(state.directory, addr state.operation,
                                addr transferred, TRUE)
    state.pending = false
  if state.directory != 0:
    if CloseHandle(state.directory) == 0 and result.int == 0:
      result = osLastError()
    state.directory = 0
  if state.event != 0:
    if CloseHandle(state.event) == 0 and result.int == 0:
      result = osLastError()
    state.event = 0

proc `=destroy`(state: var DirectoryWatchState) =
  discard state.release()

proc `=copy`(destination: var DirectoryWatchState;
             source: DirectoryWatchState) {.error.}

proc close*(watch: DirectoryWatch) =
  ## Cancel and drain any outstanding request, then close both handles.
  ## Draining waits for the filesystem to acknowledge cancellation.
  ## Nil and repeated close calls are allowed. Serialize operations.
  if watch != nil:
    let error = watch[].release()
    if error.int != 0:
      raiseOSError(error, "Close directory watch")

proc queueRequest(watch: DirectoryWatch) =
  if ResetEvent(watch.event) == 0:
    raiseOSError(osLastError(), "ResetEvent(directory watch)")
  watch.operation = OVERLAPPED(hEvent: watch.event)
  let filter = FILE_NOTIFY_CHANGE_FILE_NAME or FILE_NOTIFY_CHANGE_DIR_NAME or
               FILE_NOTIFY_CHANGE_LAST_WRITE
  if ReadDirectoryChangesW(watch.directory, addr watch.buffer[0],
      DWORD(sizeof(watch.buffer)), WINBOOL(ord(watch.recursive)), DWORD(filter),
      nil, addr watch.operation, nil) == 0:
    let error = osLastError()
    if error.int != ERROR_IO_PENDING:
      raiseOSError(error, "ReadDirectoryChangesW")
  watch.pending = true

proc watchDirectory*(path: string; recursive = false): DirectoryWatch =
  ## Begin watching an explicit directory for name and last-write changes.
  ## Results use paths relative to that directory. Each watch holds one
  ## overlapped request and requires no worker thread or message pump.
  if path.len == 0 or '\0' in path or validateUtf8(path) != -1:
    raise newException(ValueError, "Expected a nonempty UTF-8 directory path")
  let widePath = newWideCString(absolutePath(path))
  let watch = DirectoryWatch(recursive: recursive)
  let directory = CreateFileW(widePath, DWORD(FILE_LIST_DIRECTORY),
    DWORD(FILE_SHARE_READ or FILE_SHARE_WRITE or FILE_SHARE_DELETE), nil,
    OPEN_EXISTING, DWORD(FILE_FLAG_BACKUP_SEMANTICS or FILE_FLAG_OVERLAPPED), 0)
  if directory == INVALID_HANDLE_VALUE:
    raiseOSError(osLastError(), "CreateFileW(directory watch)")
  watch.directory = directory
  watch.event = CreateEventW(nil, TRUE, FALSE, nil)
  if watch.event == 0:
    raiseOSError(osLastError(), "CreateEventW(directory watch)")
  watch.queueRequest()
  watch

proc readName(name: LPCWCH; units: int): string =
  let size = WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, name,
    int32(units), nil, 0, nil, nil)
  if size == 0:
    raiseOSError(osLastError(), "WideCharToMultiByte(directory change)")
  result = newString(size)
  if WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, name, int32(units),
      cast[LPSTR](addr result[0]), size, nil, nil) != size:
    raiseOSError(osLastError(), "WideCharToMultiByte(directory change)")

proc malformedBatch(): ref IOError =
  newException(IOError, "Malformed Windows directory notification")

proc parseBatch(watch: DirectoryWatch; transferred: int): FileChangeBatch =
  if transferred == 0:
    return FileChangeBatch(rescanRequired: true)
  if transferred < 0 or transferred > sizeof(watch.buffer):
    raise malformedBatch()
  var offset = 0
  while true:
    let remaining = transferred - offset
    if remaining < notificationHeaderSize:
      raise malformedBatch()
    let record = cast[ptr FILE_NOTIFY_INFORMATION](
      addr watch.buffer[offset div sizeof(DWORD)])
    let nameBytes = int(record.FileNameLength)
    let next = int(record.NextEntryOffset)
    if nameBytes <= 0 or nameBytes mod sizeof(WCHAR) != 0 or
        nameBytes > remaining - notificationHeaderSize:
      raise malformedBatch()
    if next != 0 and (next < notificationHeaderSize + nameBytes or
        next mod sizeof(DWORD) != 0 or next > remaining - notificationHeaderSize):
      raise malformedBatch()
    let kind = case record.Action
      of FILE_ACTION_ADDED: fileAdded
      of FILE_ACTION_REMOVED: fileRemoved
      of FILE_ACTION_MODIFIED: fileModified
      of FILE_ACTION_RENAMED_OLD_NAME: fileRenamedFrom
      of FILE_ACTION_RENAMED_NEW_NAME: fileRenamedTo
      else: raise malformedBatch()
    let name = readName(cast[LPCWCH](addr record.FileName[0]),
                        nameBytes div sizeof(WCHAR))
    result.changes.add FileChange(kind: kind, relativePath: name)
    if next == 0:
      break
    offset += next

proc waitForChanges*(watch: DirectoryWatch;
                     timeout: Duration): Option[FileChangeBatch] =
  ## Return one notification batch, or none on timeout. A zero timeout polls.
  ## Timeout leaves the request armed. Rename records are separate and may
  ## span batches. Windows may coalesce changes or report overflow; when
  ## rescanRequired is true rebuild your snapshot from the directory.
  if watch == nil or watch.directory == 0:
    raise newException(ValueError, "Expected an open directory watch")
  if timeout < initDuration() or
      timeout > initDuration(milliseconds = maxWaitMilliseconds):
    raise newException(ValueError, "Directory watch timeout is outside the supported range")
  if not watch.pending:
    watch.queueRequest()
  var milliseconds = timeout.inMilliseconds
  if timeout > initDuration(milliseconds = milliseconds):
    inc milliseconds
  let status = WaitForSingleObject(watch.event, cast[DWORD](uint32(milliseconds)))
  case status
  of WAIT_TIMEOUT: return none(FileChangeBatch)
  of WAIT_FAILED: raiseOSError(osLastError(), "WaitForSingleObject(directory watch)")
  of WAIT_OBJECT_0: discard
  else: raise newException(OSError, "Unexpected directory watch wait status")

  var transferred: DWORD
  if GetOverlappedResult(watch.directory, addr watch.operation,
      addr transferred, FALSE) == 0:
    let error = osLastError()
    if error.int == ERROR_IO_INCOMPLETE:
      raiseOSError(error, "Directory watch event signaled before completion")
    watch.pending = false
    if error.int == ERROR_NOTIFY_ENUM_DIR:
      return some(FileChangeBatch(rescanRequired: true))
    raiseOSError(error, "GetOverlappedResult(directory watch)")
  watch.pending = false
  some(watch.parseBatch(int(transferred)))
