## Shared preflight for manual Shell fixtures. Matching the process profile
## does not establish that the profile was independently approved for testing.

import std/[os, strutils]
import winim/lean

proc GetUserProfileDirectoryW(token: HANDLE; directory: LPWSTR;
                              size: ptr DWORD): WINBOOL {.stdcall,
  dynlib: "userenv.dll", importc.}

proc requireDisposableProfile*(expected: string): string =
  if expected.len == 0:
    raise newException(ValueError, "Supply the exact approved disposable profile path")
  var token: HANDLE
  if OpenProcessToken(GetCurrentProcess(), TOKEN_QUERY, addr token) == 0:
    raiseOSError(osLastError(), "OpenProcessToken(disposable Shell fixture)")
  defer: discard CloseHandle(token)
  var profile: array[32768, WCHAR]
  var units = DWORD(profile.len)
  if GetUserProfileDirectoryW(token, addr profile[0], addr units) == 0:
    raiseOSError(osLastError(), "GetUserProfileDirectoryW(disposable Shell fixture)")
  result = $cast[WideCString](addr profile[0])
  if result.len == 0 or result.cmpIgnoreCase(expected) != 0:
    raise newException(IOError, "Current process profile does not match the approved profile")
  let desktop = GetThreadDesktop(GetCurrentThreadId())
  var inputDesktop: WINBOOL
  var needed: DWORD
  if desktop == 0 or GetUserObjectInformationW(desktop, UOI_IO,
      addr inputDesktop, DWORD(sizeof(inputDesktop)), addr needed) == 0:
    raiseOSError(osLastError(), "GetUserObjectInformationW(disposable Shell input desktop)")
  if inputDesktop == 0:
    raise newException(IOError, "The fixture thread desktop is not receiving input")
