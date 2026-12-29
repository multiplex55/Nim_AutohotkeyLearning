## Monitor geometry in signed Windows virtual-screen coordinates.

import std/[options, os]
import winim/lean

export options

type
  ScreenPoint* = tuple[x, y: int]
  ScreenRect* = tuple[x, y, width, height: int]
  MonitorHandle* = HMONITOR
  MonitorInfo* = object
    handle*: MonitorHandle
    bounds*, workArea*: ScreenRect
    primary*: bool
  MonitorList = object
    monitors: seq[MonitorInfo]
    error: OSErrorCode
    incomplete: bool

proc screenRect(rect: RECT): ScreenRect =
  (int(rect.left), int(rect.top), int(rect.right) - int(rect.left),
    int(rect.bottom) - int(rect.top))

proc readMonitor(handle: MonitorHandle; snapshot: var MonitorInfo): bool =
  var info = lean.MONITORINFO(cbSize: DWORD(sizeof(lean.MONITORINFO)))
  if GetMonitorInfoW(handle, addr info) == 0:
    return false
  snapshot = MonitorInfo(handle: handle, bounds: screenRect(info.rcMonitor),
    workArea: screenRect(info.rcWork), primary: (info.dwFlags and MONITORINFOF_PRIMARY) != 0)
  true

proc monitorCallback(handle: HMONITOR; dc: HDC; rect: LPRECT;
                     data: LPARAM): WINBOOL {.stdcall.} =
  # EnumDisplayMonitors calls synchronously while this stack context is alive.
  let context = cast[ptr MonitorList](data)
  var snapshot: MonitorInfo
  SetLastError(0)
  if not readMonitor(handle, snapshot):
    context.error = osLastError()
    context.incomplete = true
    return 0
  context.monitors.add(snapshot)
  1

proc listMonitors*(): seq[MonitorInfo] =
  ## Enumerate monitors Windows reports on the caller's desktop. Coordinates
  ## follow the caller's DPI-awareness context. Handles are borrowed snapshots
  ## and can become invalid when the display configuration changes.
  var context: MonitorList
  SetLastError(0)
  if EnumDisplayMonitors(0, nil, monitorCallback, cast[LPARAM](addr context)) == 0:
    if context.incomplete:
      if int(context.error) != 0:
        raiseOSError(context.error, "GetMonitorInfoW during enumeration")
      raise newException(OSError, "GetMonitorInfoW failed during enumeration")
    let error = osLastError()
    if int(error) != 0:
      raiseOSError(error, "EnumDisplayMonitors")
    raise newException(OSError, "EnumDisplayMonitors failed")
  context.monitors

proc primaryMonitor*(): Option[MonitorInfo] =
  ## Return the primary monitor when one is present in the enumeration.
  for monitor in listMonitors():
    if monitor.primary:
      return some(monitor)
  none(MonitorInfo)

proc nearestMonitor*(point: ScreenPoint): Option[MonitorInfo] =
  ## Return the containing monitor, or the nearest one for an off-screen point.
  ## Out-of-range coordinates raise ValueError. A missing monitor returns none.
  if point.x notin int(low(int32)) .. int(high(int32)) or
      point.y notin int(low(int32)) .. int(high(int32)):
    raise newException(ValueError, "Monitor point exceeds signed Win32 coordinates")
  let handle = MonitorFromPoint(POINT(x: int32(point.x), y: int32(point.y)),
    MONITOR_DEFAULTTONEAREST)
  if handle == 0:
    return none(MonitorInfo)
  var snapshot: MonitorInfo
  SetLastError(0)
  if not readMonitor(handle, snapshot):
    let error = osLastError()
    if int(error) != 0:
      raiseOSError(error, "GetMonitorInfoW")
    raise newException(OSError, "GetMonitorInfoW failed")
  some(snapshot)

proc virtualDesktopBounds*(): Option[ScreenRect] =
  ## Return the bounding rectangle of all reported monitors. The rectangle
  ## may contain gaps, and coordinates follow the caller's DPI context.
  let monitors = listMonitors()
  if monitors.len == 0:
    return none(ScreenRect)
  var bounds = monitors[0].bounds
  var right = bounds.x + bounds.width
  var bottom = bounds.y + bounds.height
  for monitor in monitors:
    let rect = monitor.bounds
    bounds.x = min(bounds.x, rect.x)
    bounds.y = min(bounds.y, rect.y)
    right = max(right, rect.x + rect.width)
    bottom = max(bottom, rect.y + rect.height)
  bounds.width = right - bounds.x
  bounds.height = bottom - bounds.y
  some(bounds)
