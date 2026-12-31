## Selective, window-scoped Windows UI Automation discovery.

import std/[options, strutils, unicode, widestrs]
import winim/lean
import winim/inc/[objbase, uiautomation]

export options

type
  UiaError* = object of CatchableError
    hresult*: int32
  UiaSession* = ref object
    ownerThread: DWORD
    automation: ptr IUIAutomation
  UiaWindow* = HWND
  UiaSearchScope* = enum
    uiaChildren, uiaDescendants
  UiaInvokeResult* = enum
    uiaInvoked, uiaNotFound, uiaInvokeUnsupported
  UiaValueStatus* = enum
    uiaValueNotFound, uiaValueUnsupported, uiaValueProtected, uiaValueReadOnly,
    uiaValueOk
  UiaValueRead* = object
    status*: UiaValueStatus
    value*: string ## Populated on success. An empty value can be successful.
  UiaSelector* = object
    automationId*, className*: string
    controlType*: int32
  UiaMatch* = object
    automationId*, className*: string
    controlType*: int32
    canInvoke*: bool

proc checkHr(hr: HRESULT; operation: string) =
  if FAILED(hr):
    var error = newException(UiaError,
      operation & " failed (0x" & toHex(cast[uint32](hr), 8) & ")")
    error.hresult = int32(hr)
    raise error

proc openUia*(): UiaSession =
  ## Enter the current thread's multithreaded apartment. An existing STA
  ## raises UiaError. Prefer a dedicated worker thread for UI Automation.
  let session = UiaSession(ownerThread: GetCurrentThreadId())
  checkHr(CoInitializeEx(nil, COINIT_MULTITHREADED), "CoInitializeEx")
  try:
    checkHr(CoCreateInstance(addr CLSID_CUIAutomation, nil, CLSCTX_INPROC_SERVER,
      addr IID_IUIAutomation, cast[ptr LPVOID](addr session.automation)),
      "CoCreateInstance(CUIAutomation)")
    if session.automation == nil:
      raise newException(UiaError, "UI Automation returned no client interface")
  except:
    if session.automation != nil:
      discard session.automation.Release()
    CoUninitialize()
    raise
  session

proc requireOpen(session: UiaSession) =
  if session == nil or session.automation == nil:
    raise newException(ValueError, "Expected an open UI Automation session")
  if session.ownerThread != GetCurrentThreadId():
    raise newException(ValueError, "UI Automation session belongs to another thread")

proc close*(session: UiaSession) =
  ## Balance openUia on its owning thread before that thread exits.
  if session == nil or session.automation == nil:
    return
  session.requireOpen()
  discard session.automation.Release()
  session.automation = nil
  CoUninitialize()

proc addCondition(automation: ptr IUIAutomation; condition: var ptr IUIAutomationCondition;
                  property: PROPERTYID; value: VARIANT) =
  var next: ptr IUIAutomationCondition
  checkHr(automation.CreatePropertyCondition(property, value, addr next),
    "CreatePropertyCondition")
  if next == nil:
    raise newException(UiaError, "UI Automation returned no property condition")
  if condition == nil:
    condition = next
    return
  defer: discard next.Release()
  var combined: ptr IUIAutomationCondition
  checkHr(automation.CreateAndCondition(condition, next, addr combined), "CreateAndCondition")
  if combined == nil:
    raise newException(UiaError, "UI Automation returned no combined condition")
  discard condition.Release()
  condition = combined

proc addTextCondition(automation: ptr IUIAutomation; condition: var ptr IUIAutomationCondition;
                      property: PROPERTYID; text: string) =
  if text.len == 0:
    return
  var value: VARIANT
  value.vt = VT_BSTR
  value.bstrVal = SysAllocString(newWideCString(text))
  if value.bstrVal == nil:
    raise newException(UiaError, "Could not allocate a UI Automation selector string")
  defer: discard VariantClear(addr value)
  automation.addCondition(condition, property, value)

proc decodeBstr(text: BSTR): string =
  let units = SysStringLen(text)
  if units == 0:
    return ""
  if uint64(units) > uint64(high(int32)):
    raise newException(UiaError, "UI Automation returned an oversized string")
  let length = WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, cast[LPCWCH](text),
    int32(units), nil, 0, nil, nil)
  if length <= 0:
    raise newException(UiaError, "UI Automation returned invalid UTF-16")
  result = newString(length)
  if WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, cast[LPCWCH](text), int32(units),
      cast[LPSTR](addr result[0]), length, nil, nil) != length:
    raise newException(UiaError, "Could not convert a UI Automation string")

proc snapshot(element: ptr IUIAutomationElement): UiaMatch =
  var automationId, className: BSTR
  defer:
    SysFreeString(automationId)
    SysFreeString(className)
  checkHr(element.get_CurrentAutomationId(addr automationId), "CurrentAutomationId")
  checkHr(element.get_CurrentClassName(addr className), "CurrentClassName")
  checkHr(element.get_CurrentControlType(addr result.controlType), "CurrentControlType")
  result.automationId = decodeBstr(automationId)
  result.className = decodeBstr(className)
  var invokeAvailable: VARIANT
  defer: discard VariantClear(addr invokeAvailable)
  checkHr(element.GetCurrentPropertyValue(UIA_IsInvokePatternAvailablePropertyId,
    addr invokeAvailable), "IsInvokePatternAvailable")
  result.canInvoke = invokeAvailable.vt == VT_BOOL and invokeAvailable.boolVal == VARIANT_TRUE

proc findElement(session: UiaSession; window: UiaWindow; selector: UiaSelector;
                 scope: UiaSearchScope): ptr IUIAutomationElement =
  session.requireOpen()
  if window == 0 or IsWindow(window) == 0:
    raise newException(ValueError, "Expected a live UI Automation target window")
  if selector.controlType < 0 or
      (selector.automationId.len == 0 and selector.className.len == 0 and selector.controlType == 0):
    raise newException(ValueError, "Expected at least one UI Automation selector property")
  if '\0' in selector.automationId or '\0' in selector.className or
      validateUtf8(selector.automationId) >= 0 or validateUtf8(selector.className) >= 0:
    raise newException(ValueError, "Expected valid UTF-8 selector strings without NUL")
  var root: ptr IUIAutomationElement
  var condition: ptr IUIAutomationCondition
  defer:
    if condition != nil: discard condition.Release()
    if root != nil: discard root.Release()
  # UIA declares HWND as a pointer while WinIM declares HWND as a HANDLE.
  checkHr(session.automation.ElementFromHandle(cast[UIA_HWND](window), addr root),
    "ElementFromHandle")
  if root == nil:
    raise newException(UiaError, "UI Automation returned no window element")
  session.automation.addTextCondition(condition, UIA_AutomationIdPropertyId, selector.automationId)
  session.automation.addTextCondition(condition, UIA_ClassNamePropertyId, selector.className)
  if selector.controlType != 0:
    var value: VARIANT
    value.vt = VT_I4
    value.lVal = selector.controlType
    session.automation.addCondition(condition, UIA_ControlTypePropertyId, value)
  let nativeScope = if scope == uiaChildren: TreeScope_Children else: TreeScope_Descendants
  let hr = root.FindFirst(TreeScope(nativeScope), condition, addr result)
  if FAILED(hr) and result != nil:
    discard result.Release()
  checkHr(hr, "FindFirst")

proc findControl*(session: UiaSession; window: UiaWindow; selector: UiaSelector;
                  scope = uiaChildren): Option[UiaMatch] =
  ## Find the first matching child of the supplied live HWND. Specified
  ## properties are combined with AND. A zero control type or an empty string
  ## leaves that property unspecified. Descendant traversal is opt-in.
  ## UIA calls are synchronous and can wait on a provider. HWND identity and
  ## matching metadata may change; results carry no live COM references.
  let element = session.findElement(window, selector, scope)
  if element == nil:
    return none(UiaMatch)
  defer: discard element.Release()
  some(snapshot(element))

proc invokeControl*(session: UiaSession; window: UiaWindow; selector: UiaSelector;
                    scope = uiaChildren): UiaInvokeResult =
  ## Resolve a fresh match using the same scope as findControl and ask the
  ## provider to invoke its default action. uiaInvoked means the provider
  ## accepted the request. The effect can occur asynchronously. Missing and
  ## unsupported targets return distinct results. Provider failures raise
  ## UiaError. Use a selector that identifies the intended control uniquely.
  let element = session.findElement(window, selector, scope)
  if element == nil:
    return uiaNotFound
  defer: discard element.Release()
  var patternObject: pointer
  let hr = element.GetCurrentPatternAs(UIA_InvokePatternId,
    addr IID_IUIAutomationInvokePattern, addr patternObject)
  let pattern = cast[ptr IUIAutomationInvokePattern](patternObject)
  defer:
    if pattern != nil: discard pattern.Release()
  if hr == UIA_E_NOTSUPPORTED:
    return uiaInvokeUnsupported
  checkHr(hr, "GetCurrentPatternAs(Invoke)")
  if pattern == nil:
    return uiaInvokeUnsupported
  checkHr(pattern.Invoke(), "Invoke")
  uiaInvoked

proc requireSOk(hr: HRESULT; operation: string) =
  checkHr(hr, operation)
  if hr != S_OK:
    var error = newException(UiaError, operation & " returned an unexpected success status")
    error.hresult = int32(hr)
    raise error

proc openValuePattern(element: ptr IUIAutomationElement;
                      pattern: var ptr IUIAutomationValuePattern): UiaValueStatus =
  if element == nil:
    return uiaValueNotFound
  var isPassword: BOOL = TRUE
  requireSOk(element.get_CurrentIsPassword(addr isPassword), "CurrentIsPassword")
  if isPassword != FALSE:
    return uiaValueProtected

  var patternObject: pointer
  let hr = element.GetCurrentPatternAs(UIA_ValuePatternId,
    addr IID_IUIAutomationValuePattern, addr patternObject)
  pattern = cast[ptr IUIAutomationValuePattern](patternObject)
  if hr == UIA_E_NOTSUPPORTED:
    return uiaValueUnsupported
  checkHr(hr, "GetCurrentPatternAs(Value)")
  if pattern == nil:
    return uiaValueUnsupported
  uiaValueOk

proc readControlValue*(session: UiaSession; window: UiaWindow;
                       selector: UiaSelector; scope = uiaChildren): UiaValueRead =
  ## Resolve a fresh match below the supplied window and read its Value pattern.
  ## Controls reported as password fields are refused. The value can be empty
  ## on success. Provider calls are synchronous and failures raise UiaError.
  let element = session.findElement(window, selector, scope)
  var pattern: ptr IUIAutomationValuePattern
  var value: BSTR
  defer:
    SysFreeString(value)
    if pattern != nil: discard pattern.Release()
    if element != nil: discard element.Release()
  result.status = openValuePattern(element, pattern)
  if result.status == uiaValueOk:
    requireSOk(pattern.get_CurrentValue(addr value), "CurrentValue")
    result.value = decodeBstr(value)

proc setControlValue*(session: UiaSession; window: UiaWindow;
                      selector: UiaSelector; value: string;
                      scope = uiaChildren): UiaValueStatus =
  ## Resolve a fresh match and ask its Value provider to replace the value.
  ## Use a selector that uniquely identifies the intended control. Password
  ## and read-only fields are refused. Provider calls are synchronous and can
  ## wait on the target. Success reports provider acceptance.
  if '\0' in value or validateUtf8(value) >= 0:
    raise newException(ValueError, "Expected a valid UTF-8 UI Automation value without NUL")
  let element = session.findElement(window, selector, scope)
  var pattern: ptr IUIAutomationValuePattern
  defer:
    if pattern != nil: discard pattern.Release()
    if element != nil: discard element.Release()
  result = openValuePattern(element, pattern)
  if result != uiaValueOk:
    return

  var isReadOnly: BOOL = TRUE
  requireSOk(pattern.get_CurrentIsReadOnly(addr isReadOnly), "CurrentIsReadOnly")
  if isReadOnly != FALSE:
    return uiaValueReadOnly
  let text = SysAllocString(newWideCString(value))
  if text == nil:
    raise newException(UiaError, "Could not allocate a UI Automation value")
  defer: SysFreeString(text)
  requireSOk(pattern.SetValue(text), "SetValue")
