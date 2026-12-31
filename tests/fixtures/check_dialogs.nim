## Verify modal message and input boxes on a private, non-input desktop. This
## standalone fixture never switches the input desktop or sends physical input.

import std/[os, strutils, sysrand]
import winim/lean
import nimahk/[dialogs, waits]

const
  desktopPrefix = "NimAHKDialogFixture"
  readyTimeout = initDuration(seconds = 5)
  exitTimeout = 5000'i32
  sampleText = "NimAHK fixture — 🦊"

type
  DialogCase = enum
    messageYesCase, messageCancelCase, inputUnicodeCase, inputEmptyCase,
    inputCancelCase, inputCloseCase
  DialogSearch = object
    pid, thread: DWORD
    title, ownerTitle: WideCString
    dialog, owner: HWND

proc userObjectName(handle: HANDLE): string =
  var name: array[256, WCHAR]
  var needed: DWORD
  if handle == 0 or GetUserObjectInformationW(handle, UOI_NAME, addr name[0],
      DWORD(sizeof(name)), addr needed) == 0:
    raiseOSError(osLastError(), "GetUserObjectInformationW(name)")
  $cast[WideCString](addr name[0])

proc requirePrivateDesktop(desktop: HDESK; expectedName: string) =
  if userObjectName(desktop) != expectedName:
    raise newException(IOError, "Unexpected dialog fixture desktop")
  var isInput: WINBOOL
  var needed: DWORD
  if GetUserObjectInformationW(desktop, UOI_IO, addr isInput,
      DWORD(sizeof(isInput)), addr needed) == 0:
    raiseOSError(osLastError(), "GetUserObjectInformationW(input desktop)")
  if isInput != 0:
    raise newException(IOError, "Dialog fixture desktop is receiving input")

proc ownerTitle(desktopName: string): string =
  "NimAHK dialog owner " & desktopName

proc runChild(desktopName, stationName: string; scenario: DialogCase) =
  if not desktopName.startsWith(desktopPrefix) or
      desktopName.len != desktopPrefix.len + 32:
    raise newException(ValueError, "Invalid private dialog fixture arguments")
  if userObjectName(GetProcessWindowStation()) != stationName:
    raise newException(IOError, "Unexpected dialog fixture window station")
  requirePrivateDesktop(GetThreadDesktop(GetCurrentThreadId()), desktopName)

  let title = newWideCString(ownerTitle(desktopName))
  let windowClass = newWideCString("STATIC")
  let owner = CreateWindowExW(0, windowClass, title, WS_OVERLAPPEDWINDOW,
    0, 0, 200, 100, 0, 0, GetModuleHandleW(nil), nil)
  if owner == 0:
    raiseOSError(osLastError(), "CreateWindowExW(dialog fixture owner)")
  defer: discard DestroyWindow(owner)

  if scenario in {messageYesCase, messageCancelCase}:
    let expected = if scenario == messageYesCase: messageYes else: messageCancel
    let actual = messageBox(owner, sampleText, desktopName,
      messageYesNoCancel, messageInformation)
    if actual != expected:
      raise newException(IOError, "Unexpected message box result: " & $actual)
    return

  if scenario == inputUnicodeCase:
    for invalidText in ["Embedded\0NUL", "Multiple\nlines"]:
      var rejected = false
      try:
        discard inputBox(owner, "Invalid prefill fixture", desktopName & " validation",
          invalidText)
      except ValueError:
        rejected = true
      if not rejected:
        raise newException(IOError, "Input box accepted an invalid prefill")

  let initial = if scenario == inputEmptyCase: "" else: sampleText
  if scenario == inputCloseCase:
    discard EnableWindow(owner, FALSE)
  let wasEnabled = IsWindowEnabled(owner) != 0
  let expected = if scenario in {inputUnicodeCase, inputEmptyCase}:
    some(initial)
  else:
    none(string)
  let actual = inputBox(owner, "Synthetic input fixture", desktopName, initial)
  if actual != expected:
    raise newException(IOError, "Unexpected input box result for " & $scenario)
  if (IsWindowEnabled(owner) != 0) != wasEnabled:
    raise newException(IOError, "Input box did not restore the owner's enabled state")

proc belongsToChild(window: HWND; search: DialogSearch): bool =
  if window == 0:
    return false
  var pid: DWORD
  GetWindowThreadProcessId(window, addr pid) == search.thread and pid == search.pid

proc hasCaption(window: HWND; expected: WideCString): bool =
  var caption: array[256, WCHAR]
  let length = GetWindowTextW(window, addr caption[0], int32(caption.len))
  if length <= 0:
    return false
  for index in 0 ..< int(length):
    if cast[uint16](caption[index]) != uint16(expected[index]):
      return false
  uint16(expected[int(length)]) == 0

proc findDialog(window: HWND; data: LPARAM): WINBOOL {.stdcall.} =
  # EnumDesktopWindows calls synchronously while the search context is alive.
  let search = cast[ptr DialogSearch](data)
  if not belongsToChild(window, search[]) or not hasCaption(window, search.title):
    return 1
  var windowClass: array[16, WCHAR]
  if GetClassNameW(window, addr windowClass[0], int32(windowClass.len)) != 6 or
      windowClass[0] != WCHAR('#') or windowClass[1] != WCHAR('3') or
      windowClass[2] != WCHAR('2') or windowClass[3] != WCHAR('7') or
      windowClass[4] != WCHAR('7') or windowClass[5] != WCHAR('0'):
    return 1
  let owner = GetWindow(window, GW_OWNER)
  if belongsToChild(owner, search[]) and hasCaption(owner, search.ownerTitle):
    search.dialog = window
    search.owner = owner
  1

proc verifyResponse(desktop: HDESK; desktopName, stationName: string;
                    scenario: DialogCase) =
  let executable = getAppFilename()
  let application = newWideCString(executable)
  let desktopPath = newWideCString(stationName & "\\" & desktopName)
  var command = quoteShellWindows(executable)
  for arg in ["--dialog-child", desktopName, stationName, $scenario]:
    command.add(' ')
    command.add(quoteShellWindows(arg))
  var commandLine = newWideCString(command)
  var startup = STARTUPINFOW(cb: DWORD(sizeof(STARTUPINFOW)), lpDesktop: desktopPath)
  var child: PROCESS_INFORMATION
  if CreateProcessW(application, commandLine, nil, nil, FALSE, 0, nil, nil,
      addr startup, addr child) == 0:
    raiseOSError(osLastError(), "CreateProcessW(private dialog fixture)")
  discard CloseHandle(child.hThread)
  defer:
    if WaitForSingleObject(child.hProcess, 0) != WAIT_OBJECT_0:
      discard TerminateProcess(child.hProcess, 1)
      discard WaitForSingleObject(child.hProcess, exitTimeout)
    discard CloseHandle(child.hProcess)

  let title = newWideCString(desktopName)
  let owner = newWideCString(ownerTitle(desktopName))
  var search = DialogSearch(pid: child.dwProcessId, thread: child.dwThreadId,
    title: title, ownerTitle: owner)
  let buttonId = case scenario
    of messageYesCase: int32(IDYES)
    of messageCancelCase, inputCancelCase: int32(IDCANCEL)
    of inputUnicodeCase, inputEmptyCase: int32(IDOK)
    of inputCloseCase: 0'i32
  var button: HWND
  let ready = waitUntil(proc(): bool =
    let status = WaitForSingleObject(child.hProcess, 0)
    if status == WAIT_OBJECT_0:
      raise newException(IOError, "Private dialog child exited before showing its dialog")
    if status != WAIT_TIMEOUT:
      raiseOSError(osLastError(), "WaitForSingleObject(private dialog child)")
    search.dialog = 0
    SetLastError(0)
    if EnumDesktopWindows(desktop, findDialog, cast[LPARAM](addr search)) == 0:
      let error = osLastError()
      if error.int != 0:
        raiseOSError(error, "EnumDesktopWindows(private dialog fixture)")
      return false
    if search.dialog == 0 or IsWindowVisible(search.dialog) == 0:
      return false
    if scenario == inputCloseCase:
      return true
    button = GetDlgItem(search.dialog, buttonId)
    belongsToChild(button, search) and GetParent(button) == search.dialog
  , readyTimeout)
  if not ready:
    raise newException(IOError, "Timed out waiting for an owned dialog and button")

  requirePrivateDesktop(GetThreadDesktop(GetCurrentThreadId()), desktopName)
  if WaitForSingleObject(child.hProcess, 0) != WAIT_TIMEOUT or
      not belongsToChild(search.dialog, search) or
      not hasCaption(search.dialog, search.title) or
      not belongsToChild(search.owner, search) or
      not hasCaption(search.owner, search.ownerTitle) or
      GetWindow(search.dialog, GW_OWNER) != search.owner:
    raise newException(IOError, "Dialog fixture ownership changed before dismissal")
  if scenario notin {messageYesCase, messageCancelCase} and
      IsWindowEnabled(search.owner) != 0:
    raise newException(IOError, "Modal input box left its owner enabled")
  if scenario == inputCloseCase:
    if PostMessageW(search.dialog, WM_CLOSE, 0, 0) == 0:
      raiseOSError(osLastError(), "PostMessageW(owned dialog close)")
  else:
    if not belongsToChild(button, search) or GetParent(button) != search.dialog or
        GetDlgCtrlID(button) != buttonId:
      raise newException(IOError, "Dialog fixture button changed before dismissal")
    if PostMessageW(search.dialog, WM_COMMAND, WPARAM(buttonId), LPARAM(button)) == 0:
      raiseOSError(osLastError(), "PostMessageW(owned dialog choice)")
  if WaitForSingleObject(child.hProcess, exitTimeout) != WAIT_OBJECT_0:
    raise newException(IOError, "Timed out waiting for private dialog child exit")
  var exitCode: DWORD
  if GetExitCodeProcess(child.hProcess, addr exitCode) == 0:
    raiseOSError(osLastError(), "GetExitCodeProcess(private dialog child)")
  if exitCode != 0:
    raise newException(IOError, "Private dialog child exited with status " & $exitCode)

proc verifyDialogs() =
  let stationName = userObjectName(GetProcessWindowStation())
  let original = GetThreadDesktop(GetCurrentThreadId())
  let originalName = userObjectName(original)
  var nonce: array[16, byte]
  if not urandom(nonce):
    raise newException(IOError, "Cannot generate a private desktop name")
  var desktopName = desktopPrefix
  for value in nonce:
    desktopName.add(toHex(value, 2))
  if desktopName == originalName:
    raise newException(IOError, "Private desktop name conflicts with the original")

  let desktop = CreateDesktopW(newWideCString(desktopName), nil, nil, 0,
    DESKTOP_CREATEWINDOW or DESKTOP_READOBJECTS or DESKTOP_WRITEOBJECTS, nil)
  if desktop == 0:
    raiseOSError(osLastError(), "CreateDesktopW(private dialog fixture)")
  defer: discard CloseDesktop(desktop)
  requirePrivateDesktop(desktop, desktopName)
  if SetThreadDesktop(desktop) == 0:
    raiseOSError(osLastError(), "SetThreadDesktop(private dialog fixture)")
  defer: discard SetThreadDesktop(original)
  requirePrivateDesktop(GetThreadDesktop(GetCurrentThreadId()), desktopName)

  for scenario in DialogCase:
    verifyResponse(desktop, desktopName, stationName, scenario)
  echo "Verified MessageBox Yes/Cancel and inputBox Unicode/empty acceptance, " &
    "Cancel, close, prefill validation, and owner state on a private non-input desktop"

when isMainModule:
  try:
    let args = commandLineParams()
    if args.len == 4 and args[0] == "--dialog-child":
      runChild(args[1], args[2], parseEnum[DialogCase](args[3]))
    elif args == @["--verify-private-dialog"]:
      verifyDialogs()
    else:
      quit("Usage: check_dialogs --verify-private-dialog")
  except CatchableError as error:
    quit(error.msg)
