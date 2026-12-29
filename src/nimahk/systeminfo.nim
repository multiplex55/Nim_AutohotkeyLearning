## Read selected Windows system and process-environment facts.

import std/[options, os, widestrs]
import winim/lean

export options

type
  SystemArchitecture* = enum
    architectureUnknown, architectureX86, architectureX64, architectureArm,
    architectureArm64, architectureItanium
  SystemSnapshot* = object
    processArchitecture*, nativeArchitecture*: SystemArchitecture
    logicalProcessorCount*: uint32
    totalPhysicalBytes*, availablePhysicalBytes*: uint64
  QueryProcessMachines = proc(process: HANDLE; processMachine, nativeMachine: ptr WORD):
    WINBOOL {.stdcall.}

const
  imageMachineArm64 = 0xaa64
  processorArchitectureArm64 = 12
  maxEnvironmentUnits = 32_768
  maxEnvironmentReadAttempts = 4

proc imageArchitecture(machine: WORD): SystemArchitecture =
  case machine
  of IMAGE_FILE_MACHINE_I386: architectureX86
  of IMAGE_FILE_MACHINE_AMD64: architectureX64
  of IMAGE_FILE_MACHINE_ARMNT: architectureArm
  of imageMachineArm64: architectureArm64
  of IMAGE_FILE_MACHINE_IA64: architectureItanium
  else: architectureUnknown

proc compiledArchitecture(): SystemArchitecture =
  when defined(i386): architectureX86
  elif defined(amd64): architectureX64
  elif defined(arm): architectureArm
  elif defined(arm64): architectureArm64
  else: architectureUnknown

proc architectures(): tuple[process, native: SystemArchitecture] =
  let kernel = GetModuleHandleW(newWideCString("kernel32.dll"))
  if kernel == 0:
    raiseOSError(osLastError(), "GetModuleHandleW(kernel32)")
  let symbol = GetProcAddress(kernel, cast[LPCSTR](cstring("IsWow64Process2")))
  if symbol != nil:
    # This is the exported kernel32 procedure with the exact Win32 signature.
    let query = cast[QueryProcessMachines](symbol)
    var processMachine, nativeMachine: WORD
    if query(GetCurrentProcess(), addr processMachine, addr nativeMachine) == 0:
      raiseOSError(osLastError(), "IsWow64Process2")
    result.native = imageArchitecture(nativeMachine)
    result.process = if processMachine == IMAGE_FILE_MACHINE_UNKNOWN:
      compiledArchitecture()
    else:
      imageArchitecture(processMachine)
  else:
    # Older Windows builds omit IsWow64Process2. Use the target architecture
    # and the host architecture those builds report through GetNativeSystemInfo.
    var native: lean.SYSTEM_INFO
    GetNativeSystemInfo(addr native)
    result.process = compiledArchitecture()
    result.native = case native.union1.struct1.wProcessorArchitecture
      of PROCESSOR_ARCHITECTURE_INTEL: architectureX86
      of PROCESSOR_ARCHITECTURE_AMD64: architectureX64
      of PROCESSOR_ARCHITECTURE_ARM: architectureArm
      of processorArchitectureArm64: architectureArm64
      of PROCESSOR_ARCHITECTURE_IA64: architectureItanium
      else: architectureUnknown

proc readSystemInfo*(): SystemSnapshot =
  ## Return a snapshot of the current process and Windows host architectures,
  ## active logical processors across all processor groups, and physical bytes.
  ## Available memory changes over time. Unknown architectures are explicit.
  let machine = architectures()
  let count = GetActiveProcessorCount(WORD(ALL_PROCESSOR_GROUPS))
  if count == 0:
    raiseOSError(osLastError(), "GetActiveProcessorCount")
  var memory = MEMORYSTATUSEX(dwLength: DWORD(sizeof(MEMORYSTATUSEX)))
  if GlobalMemoryStatusEx(addr memory) == 0:
    raiseOSError(osLastError(), "GlobalMemoryStatusEx")
  result = SystemSnapshot(processArchitecture: machine.process,
    nativeArchitecture: machine.native, logicalProcessorCount: cast[uint32](count),
    totalPhysicalBytes: cast[uint64](memory.ullTotalPhys),
    availablePhysicalBytes: cast[uint64](memory.ullAvailPhys))

proc readEnvironmentVariable*(name: string): Option[string] =
  ## Read one variable from the current process. Absent returns none, while a
  ## present empty value returns some(""). Values and names use strict UTF-8.
  ## The result is a snapshot, with bounded retries if the value grows.
  if name.len == 0 or name.len > maxEnvironmentUnits * 3 or
      '\0' in name or '=' in name:
    raise newException(ValueError, "Expected a nonempty environment variable name without NUL or '='")
  let units = MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS,
    cast[LPCCH](name.cstring), -1, nil, 0)
  if units == 0:
    let error = osLastError()
    if error.int == ERROR_NO_UNICODE_TRANSLATION:
      raise newException(ValueError, "Environment variable name must be valid UTF-8")
    raiseOSError(error, "MultiByteToWideChar(environment name)")
  if units > maxEnvironmentUnits:
    raise newException(ValueError, "Environment variable name exceeds the Windows size limit")
  let nativeName = newWideCString(name)
  var buffer = newSeq[WCHAR](256)
  for _ in 0 ..< maxEnvironmentReadAttempts:
    SetLastError(0)
    let count = GetEnvironmentVariableW(nativeName, addr buffer[0], DWORD(buffer.len))
    if count == 0:
      let error = osLastError()
      case error.int
      of ERROR_ENVVAR_NOT_FOUND: return none(string)
      of ERROR_SUCCESS: return some("")
      else: raiseOSError(error, "GetEnvironmentVariableW")
    if int(count) >= buffer.len:
      if int(count) > maxEnvironmentUnits or int(count) == buffer.len:
        raise newException(IOError, "Invalid environment variable size from Windows")
      buffer.setLen(int(count))
      continue

    let size = WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, addr buffer[0],
      int32(count), nil, 0, nil, nil)
    if size == 0:
      raiseOSError(osLastError(), "WideCharToMultiByte(environment value)")
    var value = newString(int(size))
    if WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, addr buffer[0], int32(count),
        cast[LPSTR](addr value[0]), size, nil, nil) != size:
      raiseOSError(osLastError(), "WideCharToMultiByte(environment value)")
    return some(value)
  raise newException(IOError, "Environment variable grew during repeated reads")
