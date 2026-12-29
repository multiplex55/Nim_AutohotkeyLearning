## Selective Windows COM Automation with explicit apartment ownership.

import std/[strutils, widestrs]
import winim/lean
import winim/inc/[objbase, winreg]

type
  ComError* = object of CatchableError
    hresult*: int32
    serverCode*: int32
    argumentIndex*: int  ## Zero-based caller order, or -1 when unavailable.
  ComValueKind* = enum
    comEmpty, comNull, comBoolean, comInteger, comFloat, comText
  ComValue* = object
    case kind*: ComValueKind
    of comEmpty, comNull:
      discard
    of comBoolean:
      boolean*: bool
    of comInteger:
      integer*: int64
    of comFloat:
      number*: float64
    of comText:
      text*: string
  AutomationSlot = ref object
    native: ptr IDispatch
  ComSession* = ref object
    ownerThread: DWORD
    isOpen: bool
    busy: bool
    slots: seq[AutomationSlot]
  AutomationObject* = ref object
    session: ComSession
    slot: AutomationSlot

const maxTextUnits = 1_048_576

proc comValue*(value: bool): ComValue = ComValue(kind: comBoolean, boolean: value)
proc comValue*(value: SomeSignedInt): ComValue =
  ComValue(kind: comInteger, integer: int64(value))
proc comValue*(value: SomeFloat): ComValue =
  ComValue(kind: comFloat, number: float64(value))
proc comValue*(value: string): ComValue = ComValue(kind: comText, text: value)

proc raiseCom(hr: HRESULT; operation: string; serverCode = 0'i32;
              argumentIndex = -1) {.noreturn.} =
  var error = newException(ComError, operation & " failed (0x" &
    toHex(cast[uint32](hr), 8) & ")")
  error.hresult = int32(hr)
  error.serverCode = serverCode
  error.argumentIndex = argumentIndex
  raise error

proc checkCom(hr: HRESULT; operation: string) =
  if FAILED(hr):
    raiseCom(hr, operation)

proc openComSession*(): ComSession =
  ## Enter the calling thread's STA. An existing MTA raises ComError.
  ## Explicitly close the session before leaving this thread.
  let session = ComSession(ownerThread: GetCurrentThreadId())
  checkCom(CoInitializeEx(nil, DWORD(COINIT_APARTMENTTHREADED or COINIT_DISABLE_OLE1DDE)),
    "CoInitializeEx(Automation STA)")
  session.isOpen = true
  session

proc requireOwner(session: ComSession) =
  if session.ownerThread != GetCurrentThreadId():
    raise newException(ValueError, "COM Automation session belongs to another thread")

proc requireOpen(session: ComSession) =
  if session == nil:
    raise newException(ValueError, "Expected an open COM Automation session")
  session.requireOwner()
  if not session.isOpen:
    raise newException(ValueError, "Expected an open COM Automation session")

proc beginOperation(session: ComSession) =
  session.requireOpen()
  if session.busy:
    raise newException(ValueError, "Reentrant operations on a COM Automation session are not supported")
  session.busy = true

proc close*(session: ComSession) =
  ## Release remaining object interfaces in reverse creation order, then
  ## balance the STA entry. This does not call any server-specific Quit method.
  if session == nil:
    return
  session.requireOwner()
  if session.busy:
    raise newException(ValueError, "Cannot close a COM Automation session during an operation")
  if not session.isOpen:
    return
  session.busy = true
  defer: session.busy = false
  session.isOpen = false
  for i in countdown(session.slots.high, 0):
    let slot = session.slots[i]
    let native = slot.native
    slot.native = nil
    discard native.Release()
  session.slots.setLen(0)
  CoUninitialize()

proc close*(target: AutomationObject) =
  ## Release this interface. Aliases to the same object are closed as well.
  if target == nil:
    return
  let session = target.session
  session.requireOwner()
  let native = target.slot.native
  if native == nil:
    return
  session.beginOperation()
  defer: session.busy = false
  target.slot.native = nil
  for i, slot in session.slots:
    if slot == target.slot:
      session.slots.delete(i)
      break
  discard native.Release()

proc registeredClass(progId: string): GUID =
  if progId.len == 0 or progId.len > 128:
    raise newException(ValueError, "Expected a registered COM ProgID")
  for character in progId:
    if character notin {'A'..'Z', 'a'..'z', '0'..'9', '.', '_'}:
      raise newException(ValueError, "Expected a registered COM ProgID")

  # Read the exact registration without the OLE 1 registration fallback of
  # CLSIDFromProgID. This lookup never modifies the registry.
  let key = newWideCString(progId & "\\CLSID")
  var classId: array[39, WCHAR]
  var bytes = DWORD(sizeof(classId))
  let status = RegGetValueW(HKEY_CLASSES_ROOT, key, nil, DWORD(RRF_RT_REG_SZ),
    nil, addr classId[0], addr bytes)
  if status != ERROR_SUCCESS:
    raiseCom(HRESULT_FROM_WIN32(status), "Read registered CLSID for " & progId)
  if bytes != DWORD(sizeof(classId)) or classId[0] != WCHAR(ord('{')) or
      classId[37] != WCHAR(ord('}')) or classId[38] != 0:
    raiseCom(E_INVALIDARG, "Read registered CLSID for " & progId)
  checkCom(CLSIDFromString(addr classId[0], addr result), "Parse registered CLSID")

proc keep(session: ComSession; native: ptr IDispatch): AutomationObject =
  let slot = AutomationSlot(native: native)
  let target = AutomationObject(session: session, slot: slot)
  session.slots.add(slot)
  target

proc createAutomation*(session: ComSession; progId: string): AutomationObject =
  ## Create a registered in-process or local Automation server. Script calls
  ## are synchronous and may block inside that server.
  session.beginOperation()
  defer: session.busy = false
  var classId = registeredClass(progId)
  var dispatchId = IID_IDispatch
  var native: ptr IDispatch
  let hr = CoCreateInstance(addr classId, nil, DWORD(CLSCTX_INPROC_SERVER or CLSCTX_LOCAL_SERVER),
    addr dispatchId, cast[ptr LPVOID](addr native))
  if FAILED(hr):
    if native != nil:
      discard native.Release()
    raiseCom(hr, "CoCreateInstance(" & progId & ")")
  if native == nil:
    raiseCom(E_NOINTERFACE, "CoCreateInstance(" & progId & ")")
  try:
    result = session.keep(native)
  except:
    discard native.Release()
    raise

proc requireDispatch(target: AutomationObject): ptr IDispatch =
  if target == nil:
    raise newException(ValueError, "Expected an open Automation object")
  target.session.requireOpen()
  if target.slot.native == nil:
    raise newException(ValueError, "Expected an open Automation object")
  target.slot.native

proc beginOperation(target: AutomationObject): ComSession =
  discard target.requireDispatch()
  result = target.session
  result.beginOperation()

proc encodeBstr(text: string): BSTR =
  if text.len > maxTextUnits * 4:
    raise newException(ValueError, "COM text exceeds the supported length")
  if text.len == 0:
    result = SysAllocStringLen(nil, 0)
  else:
    let length = MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, cast[LPCCH](text.cstring),
      int32(text.len), nil, 0)
    if length == 0 or length > maxTextUnits:
      raise newException(ValueError, "COM text must be valid UTF-8 and fit the supported length")
    var units = newSeq[WCHAR](length)
    if MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, cast[LPCCH](text.cstring),
        int32(text.len), addr units[0], length) != length:
      raiseCom(HRESULT_FROM_WIN32(GetLastError()), "Encode COM text")
    result = SysAllocStringLen(addr units[0], UINT(length))
  if result == nil:
    raiseCom(E_OUTOFMEMORY, "Allocate COM text")

proc decodeBstr(text: BSTR): string =
  let units = SysStringLen(text)
  if units == 0:
    return ""
  if units > UINT(maxTextUnits):
    raiseCom(E_INVALIDARG, "Decode oversized COM text")
  let size = WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, text, int32(units),
    nil, 0, nil, nil)
  if size == 0:
    raiseCom(HRESULT_FROM_WIN32(GetLastError()), "Decode COM text")
  result = newString(size)
  if WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, text, int32(units),
      cast[LPSTR](addr result[0]), size, nil, nil) != size:
    raiseCom(HRESULT_FROM_WIN32(GetLastError()), "Decode COM text")

proc marshal(value: ComValue): VARIANT =
  case value.kind
  of comEmpty:
    result.vt = VT_EMPTY
  of comNull:
    result.vt = VT_NULL
  of comBoolean:
    result.vt = VT_BOOL
    result.boolVal = if value.boolean: VARIANT_TRUE else: VARIANT_FALSE
  of comInteger:
    if value.integer in int64(low(int32)) .. int64(high(int32)):
      result.vt = VT_I4
      result.lVal = int32(value.integer)
    else:
      result.vt = VT_I8
      result.llVal = value.integer
  of comFloat:
    result.vt = VT_R8
    result.dblVal = value.number
  of comText:
    result.vt = VT_BSTR
    result.bstrVal = encodeBstr(value.text)

proc primitive(value: VARIANT): ComValue =
  case value.vt
  of VT_EMPTY: ComValue(kind: comEmpty)
  of VT_NULL: ComValue(kind: comNull)
  of VT_BOOL: comValue(value.boolVal != VARIANT_FALSE)
  of VT_I2: comValue(value.iVal)
  of VT_I4: comValue(value.lVal)
  of VT_I8: comValue(value.llVal)
  of VT_INT: comValue(value.intVal)
  of VT_UI1: comValue(int64(value.bVal))
  of VT_UI2: comValue(int64(value.uiVal))
  of VT_UI4: comValue(int64(cast[uint32](value.ulVal)))
  of VT_UINT: comValue(int64(cast[uint32](value.uintVal)))
  of VT_R4: comValue(value.fltVal)
  of VT_R8: comValue(value.dblVal)
  of VT_BSTR: comValue(decodeBstr(value.bstrVal))
  else:
    raiseCom(DISP_E_BADVARTYPE, "Read unsupported COM result type " & $value.vt)

proc dispatch(target: AutomationObject; member: string; flags: WORD;
              args: openArray[ComValue]; output: ptr VARIANT) =
  let native = target.requireDispatch()
  if member.len == 0 or '\0' in member or member.len > maxTextUnits or args.len > 64:
    raise newException(ValueError, "Expected a member name and at most 64 Automation arguments")
  if MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, cast[LPCCH](member.cstring),
      int32(member.len), nil, 0) == 0:
    raise newException(ValueError, "COM member names must be valid UTF-8")
  let name = newWideCString(member)
  var namePtr: LPOLESTR = name
  var nullId = IID_NULL
  var memberId: DISPID
  let lcid = LCID(LOCALE_USER_DEFAULT)
  checkCom(native.GetIDsOfNames(addr nullId, addr namePtr, 1, lcid, addr memberId),
    "GetIDsOfNames(" & member & ")")

  var arguments = newSeq[VARIANT](args.len)
  defer:
    for value in arguments.mitems:
      discard VariantClear(addr value)
  for i, arg in args:
    arguments[args.high - i] = marshal(arg)
  var parameters = DISPPARAMS(cArgs: UINT(args.len))
  if arguments.len > 0:
    parameters.rgvarg = addr arguments[0]
  var putId = DISPID(DISPID_PROPERTYPUT)
  if flags == WORD(DISPATCH_PROPERTYPUT):
    parameters.cNamedArgs = 1
    parameters.rgdispidNamedArgs = addr putId

  var exception: EXCEPINFO
  defer:
    SysFreeString(exception.bstrSource)
    SysFreeString(exception.bstrDescription)
    SysFreeString(exception.bstrHelpFile)
  var argumentError: UINT
  let hr = native.Invoke(memberId, addr nullId, lcid, flags, addr parameters, output,
    addr exception, addr argumentError)
  if FAILED(hr):
    let index = if hr in [DISP_E_TYPEMISMATCH, DISP_E_PARAMNOTFOUND] and argumentError < UINT(args.len):
      args.high - int(argumentError)
    else:
      -1
    let serverCode = if exception.scode != 0: int32(exception.scode) else: int32(exception.wCode)
    raiseCom(hr, "IDispatch.Invoke(" & member & ")", serverCode, index)

proc call*(target: AutomationObject; member: string;
           args: openArray[ComValue] = []): ComValue =
  ## Invoke a method and return a primitive Automation result.
  let session = target.beginOperation()
  defer: session.busy = false
  var output: VARIANT
  defer: discard VariantClear(addr output)
  target.dispatch(member, WORD(DISPATCH_METHOD), args, addr output)
  primitive(output)

proc getProperty*(target: AutomationObject; member: string;
                  args: openArray[ComValue] = []): ComValue =
  ## Read a primitive property, with optional positional index arguments.
  let session = target.beginOperation()
  defer: session.busy = false
  var output: VARIANT
  defer: discard VariantClear(addr output)
  target.dispatch(member, WORD(DISPATCH_PROPERTYGET), args, addr output)
  primitive(output)

proc setProperty*(target: AutomationObject; member: string; value: ComValue) =
  ## Write an unindexed primitive property.
  let session = target.beginOperation()
  defer: session.busy = false
  target.dispatch(member, WORD(DISPATCH_PROPERTYPUT), [value], nil)

proc objectResult(target: AutomationObject; member: string; flags: WORD;
                  args: openArray[ComValue]): AutomationObject =
  let session = target.beginOperation()
  defer: session.busy = false
  var output: VARIANT
  defer: discard VariantClear(addr output)
  target.dispatch(member, flags, args, addr output)
  if output.vt != VT_DISPATCH or output.pdispVal == nil:
    raiseCom(E_NOINTERFACE, "Read IDispatch result from " & member)
  result = target.session.keep(output.pdispVal)
  output.vt = VT_EMPTY

proc callObject*(target: AutomationObject; member: string;
                 args: openArray[ComValue] = []): AutomationObject =
  ## Invoke a method returning another Automation object in this session.
  target.objectResult(member, WORD(DISPATCH_METHOD), args)

proc getObject*(target: AutomationObject; member: string;
                args: openArray[ComValue] = []): AutomationObject =
  ## Read a property returning another Automation object in this session.
  target.objectResult(member, WORD(DISPATCH_PROPERTYGET), args)
