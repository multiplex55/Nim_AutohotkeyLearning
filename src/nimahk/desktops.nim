## Supported virtual desktop operations for explicit top-level Windows HWNDs.

import std/[strutils, widestrs]
import winim/lean
import winim/inc/objbase

type
  VirtualDesktopWindow* = HWND
  VirtualDesktopError* = object of CatchableError
    hresult*: int32
  VirtualDesktopId* = object
    value: GUID

  # WinIM 4.0.0 does not include this public interface. The layout and IDs
  # come from the Windows SDK ShObjIdl_core.h and ShObjIdl.idl.
  DesktopManager = object
    vtable: ptr DesktopManagerVtable
  DesktopManagerVtable {.pure.} = object of IUnknownVtbl
    isCurrent: proc(self: ptr DesktopManager; window: HWND;
                    current: ptr WINBOOL): HRESULT {.stdcall.}
    getId: proc(self: ptr DesktopManager; window: HWND;
                desktop: ptr GUID): HRESULT {.stdcall.}
    move: proc(self: ptr DesktopManager; window: HWND;
               desktop: REFGUID): HRESULT {.stdcall.}

const
  managerClsid = GUID(Data1: cast[int32](0xaa509086'u32), Data2: 0x5ca9,
    Data3: 0x4c25, Data4: [0x8f'u8, 0x95, 0x58, 0x9d, 0x3c, 0x07, 0xb4, 0x8a])
  managerIid = GUID(Data1: cast[int32](0xa5cd92ff'u32), Data2: 0x29be,
    Data3: 0x454c, Data4: [0x8d'u8, 0x04, 0xd8, 0x28, 0x79, 0xfb, 0x3f, 0x1b])

proc checkDesktopHr(status: HRESULT; operation: string) =
  if FAILED(status):
    var error = newException(VirtualDesktopError,
      operation & " failed (0x" & toHex(cast[uint32](status), 8) & ")")
    error.hresult = int32(status)
    raise error

proc release(manager: ptr DesktopManager) =
  discard manager.vtable.Release(cast[ptr IUnknown](manager))

proc openManager(): ptr DesktopManager =
  var clsid = managerClsid
  var iid = managerIid
  var instance: pointer
  # The public class is a local Shell service. No remote activation.
  let status = CoCreateInstance(addr clsid, nil,
    DWORD(CLSCTX_INPROC_SERVER or CLSCTX_LOCAL_SERVER), addr iid, addr instance)
  if FAILED(status):
    if instance != nil:
      release(cast[ptr DesktopManager](instance))
    checkDesktopHr(status, "CoCreateInstance(VirtualDesktopManager)")
  if instance == nil:
    raise newException(VirtualDesktopError, "The Shell returned no virtual desktop manager")
  cast[ptr DesktopManager](instance)

proc requireTopLevel(window: VirtualDesktopWindow) =
  if window == 0 or GetAncestor(window, GA_ROOT) != window:
    raise newException(ValueError, "Expected a live top-level window handle")

template withManager(manager, body: untyped) =
  # S_OK and S_FALSE both require a corresponding CoUninitialize.
  checkDesktopHr(CoInitializeEx(nil, COINIT_APARTMENTTHREADED),
    "CoInitializeEx(virtual desktop manager requires an STA)")
  defer: CoUninitialize()
  let manager = openManager()
  defer: release(manager)
  body

proc windowDesktopId*(window: VirtualDesktopWindow): VirtualDesktopId =
  ## Query Windows for the virtual desktop hosting the supplied window.
  ## The HWND is borrowed. This synchronous call enters and balances STA COM
  ## on the calling thread. An incompatible apartment raises VirtualDesktopError.
  requireTopLevel(window)
  withManager(manager):
    checkDesktopHr(manager.vtable.getId(manager, window, addr result.value),
      "GetWindowDesktopId")

proc isWindowOnCurrentDesktop*(window: VirtualDesktopWindow): bool =
  ## Query membership on the active virtual desktop, without changing it.
  ## A false result differs from failure, which raises VirtualDesktopError.
  requireTopLevel(window)
  withManager(manager):
    var current: WINBOOL
    checkDesktopHr(manager.vtable.isCurrent(manager, window, addr current),
      "IsWindowOnCurrentVirtualDesktop")
    result = current != 0

proc moveWindowToDesktop*(window: VirtualDesktopWindow; destination: VirtualDesktopId) =
  ## Request a move of the caller's own top-level window to a known desktop
  ## ID. This operation does not activate that desktop or change focus.
  requireTopLevel(window)
  var pid: DWORD
  if GetWindowThreadProcessId(window, addr pid) == 0 or pid != GetCurrentProcessId():
    raise newException(ValueError, "Expected a top-level window owned by this process")
  var desktop = destination.value
  if desktop == default(GUID):
    raise newException(ValueError, "Expected a virtual desktop identifier")
  withManager(manager):
    checkDesktopHr(manager.vtable.move(manager, window, addr desktop),
      "MoveWindowToDesktop")

proc `$`*(desktop: VirtualDesktopId): string =
  ## Format the opaque desktop ID as a Windows GUID.
  var value = desktop.value
  var buffer: array[39, WCHAR]
  if StringFromGUID2(addr value, addr buffer[0], int32(buffer.len)) == 0:
    raise newException(VirtualDesktopError, "Unable to format the virtual desktop identifier")
  $cast[WideCString](addr buffer[0])
