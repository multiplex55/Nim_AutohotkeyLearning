## Synchronous Windows message boxes and single-file selection dialogs.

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

proc chooseFile(owner: DialogOwner; title, suggestedName: string;
                filters: openArray[FileDialogFilter]; save: bool): Option[string] =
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
