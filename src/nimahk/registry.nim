## Typed operations on existing keys beneath the current user's registry hive.

import std/[options, os, widestrs]
import winim/lean
import winim/inc/winreg

export options

const
  maxValueBytes = 1_048_576
  maxReadAttempts = 3

type
  RegistryValueKind* = enum
    registryString, registryDword
  RegistryValue* = object
    case kind*: RegistryValueKind
    of registryString:
      text*: string
    of registryDword:
      number*: uint32

proc registryValue*(text: string): RegistryValue =
  RegistryValue(kind: registryString, text: text)

proc registryValue*(number: uint32): RegistryValue =
  RegistryValue(kind: registryDword, number: number)

proc textUnits(text, field: string): int =
  if '\0' in text:
    raise newException(ValueError, field & " must be UTF-8 without embedded NUL")
  let units = MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS,
    cast[LPCCH](text.cstring), -1, nil, 0)
  if units == 0:
    let error = osLastError()
    if error.int == ERROR_NO_UNICODE_TRANSLATION:
      raise newException(ValueError, field & " must be valid UTF-8")
    raiseOSError(error, "MultiByteToWideChar(" & field & ")")
  int(units)

proc openUserKey(path: string; access: REGSAM; missingOk: bool): HKEY =
  if path.len == 0 or path[0] == '\\':
    raise newException(ValueError, "Expected a nonempty subkey path relative to HKCU")
  discard textUnits(path, "Registry key path")
  let nativePath = newWideCString(path)
  let status = RegOpenKeyExW(HKEY_CURRENT_USER, nativePath, 0, access, addr result)
  if status == ERROR_SUCCESS:
    return
  if missingOk and status in [ERROR_FILE_NOT_FOUND, ERROR_PATH_NOT_FOUND]:
    return 0
  raiseOSError(OSErrorCode(status), "RegOpenKeyExW(HKCU)")

proc decodeValue(nativeKind: DWORD; data: var seq[WCHAR]; bytes: int): RegistryValue =
  case nativeKind
  of REG_DWORD:
    if bytes != sizeof(uint32):
      raise newException(IOError, "Malformed REG_DWORD value")
    var number: uint32
    copyMem(addr number, addr data[0], sizeof(number))
    result = registryValue(number)
  of REG_SZ:
    let units = bytes div sizeof(WCHAR)
    if units == 0 or bytes mod sizeof(WCHAR) != 0 or data[units - 1] != 0:
      raise newException(IOError, "REG_SZ value must have a UTF-16 terminator")
    for index in 0 ..< units - 1:
      if data[index] == 0:
        raise newException(IOError, "REG_SZ value contains an embedded NUL")
    if units == 1:
      return registryValue("")
    let size = WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, addr data[0],
      int32(units - 1), nil, 0, nil, nil)
    if size == 0:
      raiseOSError(osLastError(), "WideCharToMultiByte(REG_SZ)")
    var text = newString(size)
    if WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, addr data[0],
        int32(units - 1), cast[LPSTR](addr text[0]), size, nil, nil) != size:
      raiseOSError(osLastError(), "WideCharToMultiByte(REG_SZ)")
    result = registryValue(text)
  else:
    raise newException(IOError, "Expected REG_SZ or REG_DWORD registry data")

proc readUserRegistryValue*(path, name: string): Option[RegistryValue] =
  ## Read from an existing HKCU subkey in the caller's normal registry view.
  ## An empty name selects the default value. Absent keys or values return none.
  ## Other Windows failures, unsupported data types, and malformed values raise.
  ## Reads refuse values above one MiB and retry boundedly if data grows.
  discard textUnits(name, "Registry value name")
  let nativeName = newWideCString(name)
  let key = openUserKey(path, KEY_QUERY_VALUE, missingOk = true)
  if key == 0:
    return none(RegistryValue)
  defer: discard RegCloseKey(key)

  for _ in 0 ..< maxReadAttempts:
    var bytes, nativeKind: DWORD
    var status = RegQueryValueExW(key, nativeName, nil, nil, nil, addr bytes)
    if status == ERROR_FILE_NOT_FOUND:
      return none(RegistryValue)
    if status != ERROR_SUCCESS:
      raiseOSError(OSErrorCode(status), "RegQueryValueExW(value size)")
    if cast[uint32](bytes) > uint32(maxValueBytes):
      raise newException(IOError, "Registry value exceeds the one MiB read limit")

    var data = newSeq[WCHAR](max(1, (int(bytes) + 1) div sizeof(WCHAR)))
    status = RegQueryValueExW(key, nativeName, nil, addr nativeKind,
      cast[LPBYTE](addr data[0]), addr bytes)
    case status
    of ERROR_SUCCESS:
      return some(decodeValue(nativeKind, data, int(bytes)))
    of ERROR_FILE_NOT_FOUND:
      return none(RegistryValue)
    of ERROR_MORE_DATA:
      discard
    else:
      raiseOSError(OSErrorCode(status), "RegQueryValueExW(value)")
  raiseOSError(OSErrorCode(ERROR_MORE_DATA), "Registry value repeatedly grew during read")

proc writeUserRegistryValue*(path, name: string; value: RegistryValue) =
  ## Replace one named value in an existing HKCU subkey. No key is created.
  ## The current view and Windows access rules apply. An empty name writes the
  ## default value. REG_SZ data must be valid UTF-8 within the one MiB limit.
  discard textUnits(name, "Registry value name")
  let nativeName = newWideCString(name)
  var textBytes: int
  if value.kind == registryString:
    # No valid UTF-8 encoding takes more than three bytes per UTF-16 unit.
    if value.text.len >= maxValueBytes div sizeof(WCHAR) * 3:
      raise newException(ValueError, "Registry text exceeds the one MiB limit")
    textBytes = textUnits(value.text, "Registry text") * sizeof(WCHAR)
    if textBytes > maxValueBytes:
      raise newException(ValueError, "UTF-16 registry text exceeds the one MiB limit")

  let key = openUserKey(path, KEY_SET_VALUE, missingOk = false)
  defer: discard RegCloseKey(key)
  var status: LONG
  case value.kind
  of registryString:
    let nativeText = newWideCString(value.text)
    status = RegSetValueExW(key, nativeName, 0, REG_SZ,
      cast[LPBYTE](toWideCString(nativeText)), DWORD(textBytes))
  of registryDword:
    var number = value.number
    status = RegSetValueExW(key, nativeName, 0, REG_DWORD,
      cast[LPBYTE](addr number), DWORD(sizeof(number)))
  if status != ERROR_SUCCESS:
    raiseOSError(OSErrorCode(status), "RegSetValueExW(value)")
