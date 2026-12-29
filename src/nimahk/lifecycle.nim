## Windows application lifecycle guards.

import std/[options, os]
import winim/lean

export options

type
  SingleInstanceState = object
    handle: HANDLE
  SingleInstanceGuard* = ref SingleInstanceState

const
  sessionPrefix = "Local\\"
  maxNameUnits = 260

proc `=destroy`(state: SingleInstanceState) =
  if state.handle != 0:
    discard CloseHandle(state.handle)

proc `=copy`(dest: var SingleInstanceState; source: SingleInstanceState) {.error.}

proc tryAcquireSingleInstance*(name: string): Option[SingleInstanceGuard] =
  ## Reserve a case-sensitive name in the current Windows session. Keep the
  ## guard alive for the lifetime of the instance and close it when done.
  ## An existing mutex returns none. Windows failures, including access
  ## denial or a name occupied by another object type, raise OSError.
  ## Names must be nonempty UTF-8 without NUL or a backslash.
  if name.len == 0 or name.len > maxNameUnits * 3 or '\0' in name or '\\' in name:
    raise newException(ValueError, "Expected a nonempty Windows instance name without NUL or backslash")

  let qualifiedName = sessionPrefix & name
  var wideName: array[maxNameUnits + 1, WCHAR]
  if MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, cast[LPCCH](qualifiedName.cstring),
                        -1, addr wideName[0], int32(wideName.len)) == 0:
    let error = osLastError()
    if error.int in [ERROR_NO_UNICODE_TRANSLATION, ERROR_INSUFFICIENT_BUFFER]:
      raise newException(ValueError, "Instance name must fit the Windows name limit as valid UTF-8")
    raiseOSError(error, "MultiByteToWideChar(instance name)")

  let guard = SingleInstanceGuard()
  SetLastError(0)
  # Reserve the name using handle lifetime. There is no thread-owned lock.
  let handle = CreateMutexW(nil, FALSE, addr wideName[0])
  let error = osLastError()
  if handle == 0:
    raiseOSError(error, "CreateMutexW(single instance)")
  if error.int == ERROR_ALREADY_EXISTS:
    if CloseHandle(handle) == 0:
      raiseOSError(osLastError(), "CloseHandle(existing single instance)")
    return none(SingleInstanceGuard)
  guard.handle = handle
  some(guard)

proc close*(guard: SingleInstanceGuard) =
  ## Release the reservation handle. All aliases refer to the same guard.
  ## Calling close with nil or on an already closed guard has no effect.
  ## Synchronize access externally if sharing the guard across threads.
  if guard != nil and guard.handle != 0:
    if CloseHandle(guard.handle) == 0:
      raiseOSError(osLastError(), "CloseHandle(single instance)")
    guard.handle = 0
