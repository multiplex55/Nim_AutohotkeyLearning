## Synchronous Windows message boxes, input boxes and single-file dialogs.

import std/[options, os, strutils, unicode, widestrs]
import winim/lean
import winim/inc/[objbase, shellapi]

export options

type
  DialogOwner* = HWND
  DialogError* = object of OSError
  MessageButtons* = enum
    messageOkOnly, messageOkCancel, messageYesNo, messageYesNoCancel,
    messageRetryCancel
  MessageIcon* = enum
    messageNoIcon, messageInformation, messageQuestion, messageWarning,
    messageError
  MessageChoice* = enum
    messageOk, messageCancel, messageYes, messageNo, messageRetry
  FileDialogFilter* = object
    name*, pattern*: string

const
  noDialogOwner* = DialogOwner(0)
  maxPathUnits = 32_767
  maxInputUnits = 4096
  inputEditId = 101'i32
  inputFailed = 3
  buttonFlags: array[MessageButtons, UINT] =
    [UINT(MB_OK), UINT(MB_OKCANCEL), UINT(MB_YESNO), UINT(MB_YESNOCANCEL),
     UINT(MB_RETRYCANCEL)]
  iconFlags: array[MessageIcon, UINT] =
    [UINT(0), UINT(MB_ICONINFORMATION), UINT(MB_ICONQUESTION),
     UINT(MB_ICONWARNING), UINT(MB_ICONERROR)]

proc validateOwner(owner: DialogOwner) =
  if owner != noDialogOwner and
      GetWindowThreadProcessId(owner, nil) != GetCurrentThreadId():
    raise newException(ValueError, "Expected a live dialog owner on the calling thread")

proc validateText(text, field: string) =
  if '\0' in text or validateUtf8(text) != -1:
    raise newException(ValueError, field & " must be UTF-8 without embedded NUL")

proc messageBox*(owner: DialogOwner; text, title: string;
                 buttons = messageOkOnly; icon = messageNoIcon): MessageChoice =
  ## Show a modal message box. A nonzero owner must belong to this thread.
  ## Dismissing a cancelable box returns messageCancel. Win32 errors raise OSError.
  validateOwner(owner)
  validateText(text, "Message text")
  validateText(title, "Message title")
  let wideText = newWideCString(text)
  let wideTitle = newWideCString(title)
  case MessageBoxW(owner, wideText, wideTitle, buttonFlags[buttons] or iconFlags[icon])
  of IDOK: return messageOk
  of IDCANCEL: return messageCancel
  of IDYES: return messageYes
  of IDNO: return messageNo
  of IDRETRY: return messageRetry
  of 0: raiseOSError(osLastError(), "MessageBoxW")
  else: raise newException(DialogError, "MessageBoxW returned an unexpected choice")

type InputBoxState = object
  initialText: LPCWSTR
  # An extra unit beyond the permitted length detects oversized native writes.
  text: array[maxInputUnits + 2, WCHAR]
  length: int32
  error: DWORD

proc appendWide(words: var seq[uint16]; value: WideCString) =
  for index in 0 ..< value.len:
    words.add(uint16(value[index]))
  words.add(0)

proc appendDword(words: var seq[uint16]; value: uint32) =
  words.add(uint16(value and 0xffff))
  words.add(uint16(value shr 16))

proc appendControl(words: var seq[uint16]; style: int32;
                   x, y, width, height, id, classAtom: uint16; caption: WideCString) =
  # Each DLGITEMTEMPLATE starts on a DWORD boundary.
  if (words.len and 1) != 0:
    words.add(0)
  words.appendDword(cast[uint32](WS_CHILD or WS_VISIBLE or style))
  words.appendDword(0) # Extended style.
  words.add([x, y, width, height, id, 0xffff'u16, classAtom])
  words.appendWide(caption)
  words.add(0) # No control creation data.

proc inputBoxTemplate(text, title: string): seq[uint32] =
  let wideText = newWideCString(text)
  let wideTitle = newWideCString(title)
  let font = newWideCString("Segoe UI")
  let empty = newWideCString("")
  let ok = newWideCString("OK")
  let cancel = newWideCString("Cancel")
  var words: seq[uint16]
  words.appendDword(cast[uint32](WS_POPUP or WS_CAPTION or WS_SYSMENU or
                              DS_MODALFRAME or DS_CENTER or DS_SETFONT))
  words.appendDword(0) # Extended style.
  words.add([4'u16, 0, 0, 260, 98, 0, 0]) # Count, bounds, no menu, default class.
  words.appendWide(wideTitle)
  words.add(9'u16) # Point size for DS_SETFONT.
  words.appendWide(font)
  words.appendControl(SS_NOPREFIX, 8, 8, 244, 37, 100, 0x82, wideText)
  words.appendControl(WS_BORDER or WS_TABSTOP or ES_AUTOHSCROLL,
                      8, 48, 244, 14, uint16(inputEditId), 0x81, empty)
  words.appendControl(WS_TABSTOP or BS_DEFPUSHBUTTON, 142, 74, 52, 14, IDOK, 0x80, ok)
  words.appendControl(WS_TABSTOP or BS_PUSHBUTTON, 200, 74, 52, 14, IDCANCEL, 0x80, cancel)
  # Store the packed words in explicitly DWORD-aligned storage for Windows.
  result = newSeq[uint32]((words.len + 1) div 2)
  copyMem(addr result[0], addr words[0], words.len * sizeof(uint16))

proc inputBoxProc(dialog: HWND; message: UINT; wParam: WPARAM;
                  lParam: LPARAM): INT_PTR {.stdcall.} =
  case message
  of WM_INITDIALOG:
    let state = cast[ptr InputBoxState](lParam)
    SetLastError(0)
    if SetWindowLongPtrW(dialog, int32(DWLP_USER), LONG_PTR(lParam)) == 0 and
        GetLastError() != 0:
      state.error = GetLastError()
      discard EndDialog(dialog, inputFailed)
      return 1
    let edit = GetDlgItem(dialog, inputEditId)
    discard SendMessageW(edit, EM_SETLIMITTEXT, WPARAM(maxInputUnits), 0)
    SetLastError(0)
    if SetWindowTextW(edit, state.initialText) == 0:
      state.error = GetLastError()
      discard EndDialog(dialog, inputFailed)
    return 1 # Let Windows set focus to the first tab stop.
  of WM_COMMAND:
    case LOWORD(DWORD(wParam and WPARAM(0xffff)))
    of IDOK:
      let state = cast[ptr InputBoxState](GetWindowLongPtrW(dialog, int32(DWLP_USER)))
      if state == nil:
        discard EndDialog(dialog, inputFailed)
        return 1
      let edit = GetDlgItem(dialog, inputEditId)
      SetLastError(0)
      state.length = GetWindowTextW(edit, addr state.text[0], int32(state.text.len))
      if state.length == 0 and GetLastError() != 0:
        state.error = GetLastError()
        discard EndDialog(dialog, inputFailed)
      else:
        discard EndDialog(dialog, IDOK)
      return 1
    of IDCANCEL:
      discard EndDialog(dialog, IDCANCEL)
      return 1
    else: discard
  of WM_CLOSE:
    discard EndDialog(dialog, IDCANCEL)
    return 1
  else: discard
  return 0

proc raiseInputError(operation: string; code: DWORD) =
  var error = newException(DialogError, operation &
    (if code == 0: " failed without a Windows error code"
     else: " failed with Windows error " & $code))
  error.errorCode = cast[int32](code)
  raise error

proc inputBox*(owner: DialogOwner; text, title: string;
               initialText = ""): Option[string] =
  ## Show a modal single-line input box. A nonzero owner must belong to the
  ## calling thread. Text is limited to 4096 UTF-16 code units. Cancel or close
  ## returns none. Accepting an empty edit returns some(""). Native failures
  ## and invalid UTF-16 returned by the control raise DialogError.
  validateOwner(owner)
  validateText(text, "Input box prompt")
  validateText(title, "Input box title")
  validateText(initialText, "Input box initial text")
  let initial = newWideCString(initialText)
  if '\r' in initialText or '\n' in initialText or initial.len > maxInputUnits:
    raise newException(ValueError, "Input box initial text must be one line within 4096 UTF-16 units")

  var dialogTemplate = inputBoxTemplate(text, title)
  var state = InputBoxState(initialText: initial)
  SetLastError(0)
  let answer = DialogBoxIndirectParamW(0, cast[LPCDLGTEMPLATEW](addr dialogTemplate[0]),
    owner, inputBoxProc, cast[LPARAM](addr state))
  case answer
  of IDCANCEL: return none(string)
  of inputFailed: raiseInputError("Input box control", state.error)
  of 0, -1: raiseInputError("DialogBoxIndirectParamW", GetLastError())
  of IDOK: discard
  else: raise newException(DialogError, "Input box returned an unexpected result")

  if state.length > maxInputUnits:
    raise newException(DialogError, "Input box result exceeds 4096 UTF-16 units")
  if state.length == 0:
    return some("")
  let wideText = cast[LPCWCH](addr state.text[0])
  let size = WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, wideText,
                                 state.length, nil, 0, nil, nil)
  if size == 0:
    raiseInputError("WideCharToMultiByte(input box)", GetLastError())
  var value = newString(size)
  if WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, wideText, state.length,
                         cast[LPSTR](addr value[0]), size, nil, nil) != size:
    raiseInputError("WideCharToMultiByte(input box)", GetLastError())
  return some(value)

proc checkResult(status: HRESULT; operation: string) =
  if status < 0:
    var error = newException(DialogError,
      operation & " failed (HRESULT 0x" & toHex(cast[uint32](status), 8) & ")")
    error.errorCode = status
    raise error

proc shellPath(item: ptr IShellItem): string =
  var path: LPWSTR
  checkResult(item.GetDisplayName(SIGDN_FILESYSPATH, addr path),
              "IShellItem.GetDisplayName")
  if path == nil:
    raise newException(DialogError, "The file dialog returned no file path")
  defer: CoTaskMemFree(path)

  # GetDisplayName supplies a NUL-terminated COM allocation.
  let units = cast[ptr UncheckedArray[WCHAR]](path)
  var length = 0
  while length <= maxPathUnits and units[length] != 0:
    inc length
  if length == 0 or length > maxPathUnits:
    raise newException(DialogError, "The file dialog path is empty or exceeds the supported length")

  let size = WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, path, int32(length),
                                 nil, 0, nil, nil)
  if size == 0:
    raiseOSError(osLastError(), "WideCharToMultiByte(file dialog path)")
  result = newString(size)
  if WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, path, int32(length),
                         cast[LPSTR](addr result[0]), size, nil, nil) != size:
    raiseOSError(osLastError(), "WideCharToMultiByte(file dialog path)")

proc checkedInitialFolder(folder: string): string =
  if folder.len == 0 or folder.len > maxPathUnits * 3 or '\0' in folder:
    raise newException(ValueError, "Expected a bounded initial folder path without NUL")
  let path = folder.replace('/', '\\')
  let driveRooted = path.len >= 3 and path[0] in {'A'..'Z', 'a'..'z'} and
    path[1] == ':' and path[2] == '\\'
  if not driveRooted:
    if not path.startsWith("\\\\"):
      raise newException(ValueError, "Expected an absolute filesystem folder path")
    let components = path[2 .. ^1].split('\\', maxsplit = 2)
    if components.len < 2 or components[0] in ["", ".", ".."] or
        components[1] in ["", ".", ".."]:
      raise newException(ValueError, "Expected a UNC server and share")
  for index, ch in path:
    if ch in {'\x01'..'\x1f', '<', '>', '"', '|', '?', '*'} or
        (ch == ':' and not (driveRooted and index == 1)):
      raise newException(ValueError, "Expected a filesystem folder path")
  let units = MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS,
    cast[LPCCH](path.cstring), int32(path.len), nil, 0)
  if units <= 0 or units > maxPathUnits:
    raise newException(ValueError, "Initial folder must be bounded valid UTF-8")
  if not dirExists(path):
    raise newException(ValueError, "Initial folder must be an existing directory")
  path

proc setInitialFolder(dialog: ptr IFileDialog; folder: string) =
  let wideFolder = newWideCString(folder)
  var iid = IID_IShellItem
  var instance: pointer
  let status = SHCreateItemFromParsingName(wideFolder, nil, addr iid, addr instance)
  let item = cast[ptr IShellItem](instance)
  defer:
    if item != nil:
      discard item.Release()
  checkResult(status, "SHCreateItemFromParsingName(initial folder)")
  if item == nil:
    raise newException(DialogError, "The initial folder returned no shell item")
  checkResult(dialog.SetFolder(item), "IFileDialog.SetFolder")

proc chooseFile(owner: DialogOwner; title, suggestedName: string;
                filters: openArray[FileDialogFilter]; save: bool;
                initialFolder = ""): Option[string] =
  validateOwner(owner)
  validateText(title, "File dialog title")
  validateText(suggestedName, "Suggested file name")
  if filters.len > 256:
    raise newException(ValueError, "Expected at most 256 file dialog filters")
  for filter in filters:
    if filter.name.len == 0 or filter.pattern.len == 0:
      raise newException(ValueError, "A file dialog filter requires a name and pattern")
    validateText(filter.name, "File dialog filter name")
    validateText(filter.pattern, "File dialog filter pattern")

  checkResult(CoInitializeEx(nil, DWORD(COINIT_APARTMENTTHREADED or COINIT_DISABLE_OLE1DDE)),
              "CoInitializeEx(file dialog requires an STA)")
  defer: CoUninitialize()

  var clsid = if save: CLSID_FileSaveDialog else: CLSID_FileOpenDialog
  var iid = IID_IFileDialog
  var instance: pointer
  checkResult(CoCreateInstance(addr clsid, nil, CLSCTX_INPROC_SERVER,
                               addr iid, addr instance), "CoCreateInstance(file dialog)")
  if instance == nil:
    raise newException(DialogError, "CoCreateInstance returned no file dialog")
  let dialog = cast[ptr IFileDialog](instance)
  defer: discard dialog.Release()

  var flags: FILEOPENDIALOGOPTIONS
  checkResult(dialog.GetOptions(addr flags), "IFileDialog.GetOptions")
  flags = flags or DWORD(FOS_FORCEFILESYSTEM or FOS_NOCHANGEDIR or
                         FOS_PATHMUSTEXIST or FOS_DONTADDTORECENT)
  if save:
    flags = flags or DWORD(FOS_OVERWRITEPROMPT or FOS_NOTESTFILECREATE)
  else:
    flags = flags or DWORD(FOS_FILEMUSTEXIST)
  checkResult(dialog.SetOptions(flags), "IFileDialog.SetOptions")

  if initialFolder.len != 0:
    dialog.setInitialFolder(initialFolder)

  if title.len != 0:
    let wideTitle = newWideCString(title)
    checkResult(dialog.SetTitle(wideTitle), "IFileDialog.SetTitle")
  if suggestedName.len != 0:
    let wideName = newWideCString(suggestedName)
    checkResult(dialog.SetFileName(wideName), "IFileDialog.SetFileName")

  var names, patterns: seq[WideCStringObj]
  var specifications: seq[COMDLG_FILTERSPEC]
  if filters.len != 0:
    names = newSeq[WideCStringObj](filters.len)
    patterns = newSeq[WideCStringObj](filters.len)
    specifications = newSeq[COMDLG_FILTERSPEC](filters.len)
    for index, filter in filters:
      names[index] = newWideCString(filter.name)
      patterns[index] = newWideCString(filter.pattern)
      specifications[index] = COMDLG_FILTERSPEC(
        pszName: names[index], pszSpec: patterns[index])
    checkResult(dialog.SetFileTypes(UINT(filters.len), addr specifications[0]),
                "IFileDialog.SetFileTypes")

  let status = dialog.Show(owner)
  if status == HRESULT_FROM_WIN32(ERROR_CANCELLED):
    return none(string)
  checkResult(status, "IFileDialog.Show")

  var item: ptr IShellItem
  checkResult(dialog.GetResult(addr item), "IFileDialog.GetResult")
  if item == nil:
    raise newException(DialogError, "IFileDialog.GetResult returned no shell item")
  defer: discard item.Release()
  return some(shellPath(item))

proc openFileDialog*(owner: DialogOwner; title = "";
                     filters: openArray[FileDialogFilter] = []): Option[string] =
  ## Choose one existing file and return its UTF-8 path. Cancel returns none.
  ## The caller's thread must support STA COM. The modal dialog runs on it.
  ## Failures raise OSError. A nonzero owner must belong to the calling thread.
  return chooseFile(owner, title, "", filters, false)

proc saveFileDialog*(owner: DialogOwner; title = ""; suggestedName = "";
                     filters: openArray[FileDialogFilter] = []): Option[string] =
  ## Choose a file path and prompt before accepting an existing one.
  ## The caller opens or writes the file after success. Cancel returns none.
  ## The caller's thread must support STA COM. Failures raise OSError.
  return chooseFile(owner, title, suggestedName, filters, true)

proc openFileDialogInFolder*(owner: DialogOwner; initialFolder: string; title = "";
                             filters: openArray[FileDialogFilter] = []): Option[string] =
  ## Open the file picker in an existing absolute filesystem directory.
  ## The user can navigate elsewhere. Owner, cancellation and error semantics
  ## are the same as openFileDialog.
  return chooseFile(owner, title, "", filters, false, checkedInitialFolder(initialFolder))

proc saveFileDialogInFolder*(owner: DialogOwner; initialFolder: string; title = "";
                             suggestedName = "";
                             filters: openArray[FileDialogFilter] = []): Option[string] =
  ## Open the save picker in an existing absolute filesystem directory.
  ## The user can navigate elsewhere. This does not create the selected file.
  return chooseFile(owner, title, suggestedName, filters, true, checkedInitialFolder(initialFolder))
