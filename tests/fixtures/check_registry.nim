## Use a newly created volatile key, then delete only that exact child key.

import std/[os, strutils, sysrand]
import winim/lean
import winim/inc/winreg
import nimahk/registry

proc check(status: LONG; operation: string) =
  if status != ERROR_SUCCESS:
    raiseOSError(OSErrorCode(status), operation)

proc verifyRegistry() =
  var nonce: array[16, byte]
  if not urandom(nonce):
    raise newException(IOError, "Cannot generate a disposable registry key name")
  var childName = "NimAHKRegistryFixture"
  for value in nonce:
    childName.add(toHex(value, 2))
  let path = "Software\\" & childName
  let nativeChild = newWideCString(childName)
  let softwareName = newWideCString("Software")
  var software: HKEY
  check RegOpenKeyExW(HKEY_CURRENT_USER, softwareName, 0,
    KEY_CREATE_SUB_KEY, addr software), "RegOpenKeyExW(fixture parent)"
  defer: discard RegCloseKey(software)
  var key: HKEY
  var disposition: DWORD
  check RegCreateKeyExW(software, nativeChild, 0, nil, REG_OPTION_VOLATILE,
    KEY_QUERY_VALUE or KEY_SET_VALUE, nil, addr key, addr disposition), "RegCreateKeyExW(fixture)"
  if disposition != REG_CREATED_NEW_KEY:
    discard RegCloseKey(key)
    raise newException(IOError, "Disposable registry key unexpectedly existed")
  defer:
    let deleteStatus = RegDeleteKeyW(software, nativeChild)
    let closeStatus = RegCloseKey(key)
    check(deleteStatus, "RegDeleteKeyW(fixture)")
    check(closeStatus, "RegCloseKey(fixture)")

  const name = "fixture 名 🦊"
  const text = "Unicode value 漢字 🦊"
  doAssert readUserRegistryValue(path, name).isNone
  writeUserRegistryValue(path, name, registryValue(text))
  let recovered = readUserRegistryValue(path, name).get()
  doAssert recovered.kind == registryString and recovered.text == text

  writeUserRegistryValue(path, name, registryValue(high(uint32)))
  let number = readUserRegistryValue(path, name).get()
  doAssert number.kind == registryDword and number.number == high(uint32)

  writeUserRegistryValue(path, "", registryValue(""))
  let empty = readUserRegistryValue(path, "").get()
  doAssert empty.kind == registryString and empty.text.len == 0

  var rejected = false
  try:
    writeUserRegistryValue(path, name, registryValue("bad\0value"))
  except ValueError:
    rejected = true
  doAssert rejected
  doAssert readUserRegistryValue(path, name).get().number == high(uint32)

when isMainModule:
  if commandLineParams() != @["--verify-volatile-key"]:
    quit("Usage: check_registry --verify-volatile-key")
  try:
    verifyRegistry()
    echo "Verified owned ephemeral HKCU key, Unicode, DWORD and default value"
  except CatchableError as error:
    quit(error.msg)
