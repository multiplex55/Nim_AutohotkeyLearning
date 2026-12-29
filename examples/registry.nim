import std/os
import nimahk/registry

let args = commandLineParams()
if args.len != 3 or args[0] != "--read":
  echo "Usage: registry --read HKCU_RELATIVE_PATH VALUE_NAME"
else:
  let value = readUserRegistryValue(args[1], args[2])
  if value.isNone:
    echo "Registry value is absent"
  else:
    case value.get.kind
    of registryString: echo "REG_SZ: ", value.get.text
    of registryDword: echo "REG_DWORD: ", value.get.number
