## Scalar messages for cooperating Windows applications.

import std/[os, times]
import winim/lean
import ./windows

export windows.WindowHandle, times.Duration, times.initDuration

type WindowMessageTimeoutError* = object of OSError

const defaultMessageTimeout* = initDuration(milliseconds = 250)

proc messageTargetProcess(window: WindowHandle; message: uint32): DWORD =
  if message < uint32(WM_APP) or message > 0xBFFF'u32:
    raise newException(ValueError, "Expected an application message in 0x8000..0xBFFF")
  if window in [HWND_TOP, HWND_BOTTOM, HWND_TOPMOST, HWND_NOTOPMOST,
                HWND_MESSAGE, HWND_BROADCAST] or
      GetWindowThreadProcessId(window, addr result) == 0:
    raise newException(ValueError, "Expected a live window handle")

proc sendWindowMessage*(window: WindowHandle; message: uint32;
                        wParam: uint = 0; lParam: int = 0;
                        timeout = defaultMessageTimeout): int =
  ## Send an application-defined scalar message and return its signed result.
  ## Use a known, stable window in a cooperating process of the same pointer
  ## width with a separate message queue. Pass numbers, never pointer payloads.
  ## The timeout is positive and at most 60 seconds, rounded up to whole
  ## milliseconds. An explicit Windows timeout raises WindowMessageTimeoutError.
  ## Failure can occur after processing has begun. Handles can become stale or
  ## be reused after validation.
  if messageTargetProcess(window, message) == GetCurrentProcessId():
    raise newException(ValueError, "A bounded send requires a window in another process")
  if timeout <= initDuration() or timeout > initDuration(seconds = 60):
    raise newException(ValueError, "Message timeout must be positive and at most 60 seconds")
  var milliseconds = timeout.inMilliseconds
  if timeout > initDuration(milliseconds = milliseconds):
    inc milliseconds

  var response: DWORD_PTR
  SetLastError(0)
  # WinIM represents WPARAM as a signed pointer-width integer. Keep every bit.
  if SendMessageTimeoutW(window, UINT(message), cast[WPARAM](wParam),
      LPARAM(lParam), UINT(SMTO_BLOCK or SMTO_ABORTIFHUNG or SMTO_ERRORONEXIT),
      UINT(milliseconds), addr response) == 0:
    let code = osLastError()
    if code.int == ERROR_TIMEOUT:
      var error = newException(WindowMessageTimeoutError, "Window message timed out")
      error.errorCode = int32(code)
      raise error
    if code.int == 0:
      raise newException(OSError, "SendMessageTimeoutW failed without a Windows error code")
    raiseOSError(code, "SendMessageTimeoutW(window message)")
  int(response)

proc postWindowMessage*(window: WindowHandle; message: uint32;
                        wParam: uint = 0; lParam: int = 0) =
  ## Queue an application-defined scalar message. Success indicates it was
  ## queued. Use a known, stable window in a cooperating application of the
  ## same pointer width and pass numbers only. Handles can become stale or be
  ## reused after validation.
  discard messageTargetProcess(window, message)
  if PostMessageW(window, UINT(message), cast[WPARAM](wParam), LPARAM(lParam)) == 0:
    raiseOSError(osLastError(), "PostMessageW(window message)")
