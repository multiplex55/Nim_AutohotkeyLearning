## Windows process snapshots and owned child handles.
import std/[options, os, strutils, times, unicode, widestrs]
import winim/lean
import winim/inc/tlhelp32

export options, times.Duration, times.initDuration

type
  ProcessInfo* = object
    pid*: int
    executableName*: string
  ChildProcessState = object
    handle: HANDLE
    pid: int
  ChildProcess* = ref ChildProcessState

const maxProcessWaitMs = high(uint32).int64 - 1

proc `=destroy`(child: ChildProcessState) =
  if child.handle != 0:
    discard CloseHandle(child.handle)

proc `=copy`(dest: var ChildProcessState; source: ChildProcessState) {.error.}

proc listProcesses*(): seq[ProcessInfo] =
  ## Return a snapshot of process IDs and UTF-8 executable filenames.
  ## A snapshot PID can be recycled. Windows errors raise OSError.
  let snapshot = CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0)
  if snapshot == INVALID_HANDLE_VALUE:
    raiseOSError(osLastError(), "CreateToolhelp32Snapshot")
  defer: discard CloseHandle(snapshot)
  var entry = PROCESSENTRY32W(dwSize: DWORD(sizeof(PROCESSENTRY32W)))
  var available = Process32FirstW(snapshot, addr entry)
  while available != 0:
    entry.szExeFile[^1] = WCHAR(0)
    let name = $cast[WideCString](addr entry.szExeFile[0])
    result.add ProcessInfo(pid: int(cast[uint32](entry.th32ProcessID)), executableName: name)
    available = Process32NextW(snapshot, addr entry)
  let error = osLastError()
  if error.int != ERROR_NO_MORE_FILES:
    raiseOSError(error, "Read process snapshot")

proc validateText(text, kind: string) =
  if '\0' in text or validateUtf8(text) != -1:
    raise newException(ValueError, kind & " must be UTF-8 without embedded NUL")

proc launchProcess*(executable: string; args: openArray[string] = [];
                    workingDir = ""): ChildProcess =
  ## Launch an explicit .exe path with Windows CRT argument quoting.
  ## Relative paths resolve against the caller's working directory.
  validateText(executable, "Executable path")
  validateText(workingDir, "Working directory")
  if not executable.toLowerAscii.endsWith(".exe"):
    raise newException(ValueError, "Expected an explicit .exe path")
  let path = absolutePath(executable)
  let application = newWideCString(path)
  var command = quoteShellWindows(path)
  for arg in args:
    validateText(arg, "Process argument")
    command.add(' ')
    command.add(quoteShellWindows(arg))
  var commandLine = newWideCString(command)
  var directory: WideCStringObj
  var directoryPtr: LPCWSTR
  if workingDir.len != 0:
    directory = newWideCString(absolutePath(workingDir))
    directoryPtr = directory
  var startup = STARTUPINFOW(cb: DWORD(sizeof(STARTUPINFOW)))
  var child: PROCESS_INFORMATION
  new(result)
  # Use explicit application identity and keep inheritable handles in the parent.
  if CreateProcessW(application, commandLine, nil, nil, FALSE, 0, nil,
                    directoryPtr, addr startup, addr child) == 0:
    raiseOSError(osLastError(), "CreateProcessW")
  result.handle = child.hProcess
  result.pid = int(cast[uint32](child.dwProcessId))
  discard CloseHandle(child.hThread)

proc ownedHandle(child: ChildProcess): HANDLE =
  if child == nil or child.handle == 0:
    raise newException(ValueError, "Expected an open child process handle")
  child.handle

proc processId*(child: ChildProcess): int =
  ## Numeric ID of the owned child. Its identity comes from the open handle.
  discard ownedHandle(child)
  child.pid

proc close*(child: ChildProcess) =
  ## Release the shared ownership handle without terminating the child.
  ## Nil and repeated close calls are allowed. Keep operations on one thread.
  if child != nil and child.handle != 0:
    if CloseHandle(child.handle) == 0:
      raiseOSError(osLastError(), "CloseHandle(process)")
    child.handle = 0

proc waitForExit*(child: ChildProcess; timeout: Duration): Option[uint32] =
  ## Return the full Windows exit status, or none when the wait expires.
  ## A zero timeout polls once. The maximum is 2^32 - 2 milliseconds.
  if timeout < initDuration() or timeout > initDuration(milliseconds = maxProcessWaitMs):
    raise newException(ValueError, "Process timeout is outside the supported range")
  let handle = ownedHandle(child)
  var milliseconds = timeout.inMilliseconds
  if timeout > initDuration(milliseconds = milliseconds):
    inc milliseconds
  let status = WaitForSingleObject(handle, cast[DWORD](uint32(milliseconds)))
  if status == WAIT_TIMEOUT:
    return none(uint32)
  if status == WAIT_FAILED:
    raiseOSError(osLastError(), "WaitForSingleObject(process)")
  if status != WAIT_OBJECT_0:
    raise newException(OSError, "Unexpected wait status for the child process")
  var exitCode: DWORD
  if GetExitCodeProcess(handle, addr exitCode) == 0:
    raiseOSError(osLastError(), "GetExitCodeProcess")
  some(cast[uint32](exitCode))

proc terminate*(child: ChildProcess; exitCode = 1'u32): bool =
  ## Request termination of the owned child. Return false if it already exited.
  ## Windows may still be completing shutdown. Use waitForExit to observe it.
  let handle = ownedHandle(child)
  if child.waitForExit(initDuration()).isSome:
    return false
  if TerminateProcess(handle, cast[UINT](exitCode)) != 0:
    return true
  let error = osLastError()
  if error.int == ERROR_ACCESS_DENIED and child.waitForExit(initDuration()).isSome:
    return false
  raiseOSError(error, "TerminateProcess")
