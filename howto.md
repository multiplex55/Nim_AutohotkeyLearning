# Nim AHK Toolkit – How-to & Recipes

Practical steps for installing, building, and extending the toolkit. Use this alongside the demo in `src/main.nim` to quickly iterate on AutoHotkey-style automations.

## Introduction
- Automate Windows from Nim with global hotkeys, window control, process management, and UI Automation helpers.
- Modules are intentionally small: compose them in your own binaries or copy/paste the snippets below into new files under `examples/`.

## Installation & prerequisites
1) **OS**: Windows 10/11 (64-bit).
2) **Nim**: Install Nim 2.x from [nim-lang.org](https://nim-lang.org/install.html) and ensure `nim --version` works in a new shell.
3) **C compiler**: Make a supported Windows x64 C compiler available to Nim.
4) Install the library and its declared dependencies from this checkout:
   ```powershell
   git clone https://github.com/multiplex55/Nim_AutohotkeyLearning.git
   cd Nim_AutohotkeyLearning
   nimble install
   ```

## Migrating AutoHotkey scripts

Import the capability modules your script uses. See the [public API](docs/API_DESIGN.md) for timeouts, ownership, and error handling.

| AutoHotkey task | NimAHK recipe |
| --- | --- |
| `WinWait` and `WinActivate` | Import `std/times` and `nimahk/windows`. Call `winWait(title, initDuration(seconds = 3))` and check the returned option. Titles are exact and case sensitive. Verify the window belongs to your intended target before calling `activateWindow(found.get.handle)`, and check the returned bool. Start with the read-only [window list](examples/list_windows.nim) and [class/PID lookup](examples/windows.nim). |
| `Hotkey` | Create a runtime with `newHotkeyRuntime()` from `nimahk/hotkeys`, register the chord and a short callback, and call `pollHotkeys()` from the owner thread. Close the runtime on that thread when done. The [hotkey example](examples/hotkeys.nim) includes an opt-in listener with a 15-second limit and a foreground-title variant. |
| `SendText` and key chords | Use `sendText(text)` for literal UTF-8, or `sendChord([leftControl, virtualKey(0x41)])` for Ctrl+A. Check the intended foreground target immediately before sending. Focus can change and the target must accept Unicode keyboard packets. The [keyboard example](examples/keyboard.nim) only sends when explicitly requested. |
| Clipboard text replacement | Take `snapshotText()` and use `replaceTextIfUnchanged(text, snapshot.sequence)` for a guarded replacement. A `none` result means the clipboard changed before the write. If restoring your previous text, pass the sequence returned by your own successful write to `restoreTextIfUnchanged`. These are text-only operations that replace or clear all formats on success. The [clipboard example](examples/clipboard.nim) includes an opt-in trim that leaves newer clipboard contents alone. |
| `RunWait` | Use `launchProcess(exe, args)` and `waitForExit(child, initDuration(seconds = 5))` from `nimahk/processes`. A timeout returns `none` and leaves the child running. Close the owned handle when finished. The [process example](examples/processes.nim) uses its own disposable child. |
| `SetTimer` | Use `newScheduler()` from `nimahk/timers` and schedule a callback with `after` or `every`. Call `tick()` regularly on the same thread and use the returned handle to cancel. The [timer example](examples/timers.nim) runs to completion without a background thread. |

### List monitor work areas

When porting AutoHotkey's `MonitorGetWorkArea`, use `listMonitors()` from `nimahk/monitors`. To see the current layout, build and run the [read-only monitor example](examples/monitors.nim) from the checkout after installation.

```powershell
nim c --path:src --out:nimcache/monitors.exe examples/monitors.nim
./nimcache/monitors.exe --list
```

Each line reports a monitor's full bounds and its usable work area, with the primary monitor labeled. Use the work area to plan window placement around the taskbar. The rectangles contain signed `x` and `y` coordinates plus width and height in the calling thread's DPI context. Read the geometry again after changing the display layout or scaling.

### Build and deploy a script

After installing the library, copy a read-only example such as [list_windows.nim](examples/list_windows.nim) to a script directory. Build from that directory:

```powershell
nim c --out:window-list-debug.exe list_windows.nim
nim c -d:release --out:window-list.exe list_windows.nim
./window-list.exe
```

Copy the release executable and any configuration or assets your script opens to the destination Windows x64 machine. Record the executable's static DLL imports with a PE inspection tool and check which Windows components or runtime libraries it needs. The local release consumer's static import table listed `KERNEL32.dll` and `msvcrt.dll`. Verify startup and intended behavior in a disposable destination session without the Nim toolchain or checkout for clean-host acceptance. The [validation log](docs/VALIDATION_LOG.md) records the local results.

## Legacy runner recipes

## Building & running the demo
From the repo root:
```powershell
nimble runner
./nimcache/main.exe examples/minimal.toml
```
Review the actions and hotkeys in the selected TOML file before running it.

## Configuring & running UIA demos
UI Automation support lives in `src/features/uia/uia.nim` and is wired into the demo via the `--uia-demo` flag.
1) Ensure you are on Windows and the `UIAutomationCore` runtime is available (it ships with Windows).
2) Build and run the demo with UIA enabled:
   ```bash
   cd src
   nim c -r -d:release main.nim --uia-demo
   ```
3) With a target app (e.g., Notepad) in focus, use the UIA hotkeys defined in `main.nim` to invoke or inspect controls. The console prints the element name, control type, AutomationId, and native HWND.
4) If your app already initialized COM differently, call `initUia(coinit = COINIT_MULTITHREADED)` (or your chosen flag) in your own entrypoint.

### UIA capture workflow (tree + selector)
Use the bundled hotkeys in `examples/hotkeys.toml` to quickly map an app's automation surface:
1) **Bind the active window**: Press `Ctrl+Alt+B` (`capture_window_target`) to store the foreground window as your target profile (e.g., `notepad`).
2) **Dump the UIA tree**: Press `Ctrl+Alt+T` (`uia_dump_tree`) to log a structured outline of the active/target window up to four levels deep. Each node now prints a composed selector containing the runtime ID, control type, name, and AutomationId so you can identify the same element across runs.
3) **Capture a specific element**: Hover the mouse over the control you want and press `Ctrl+Alt+C` (`uia_capture_element`). The logger records a ready-to-use selector such as `runtimeId=[42,99,3], automationId="Save", name="Save", controlType=Button`. Use `Ctrl+Alt+Shift+C` to run the same capture and copy the selector directly to the Windows clipboard for pasting into scripts or notes.

#### Using the runtime ID selector in config
The selector string is composable: it always includes `runtimeId=[...]` plus any available AutomationId and name. Practical ways to use it:
- **Repeatable targeting for `invoke`**: paste the captured selector into your notes, then transfer the AutomationId/control type pieces into the `uia_params` block:
  ```toml
  [[hotkeys]]
  name = "Invoke Save"
  keys = "Ctrl+Alt+U"
  uia_action = "invoke"
  target = "notepad"
  uia_params.automation_id = "Save"    # from selector
  uia_params.control_type = "Button"   # from selector
  ```
- **Quick recall from tree dumps**: every `uia_dump_tree` line shows `selector=runtimeId=[...], automationId=..., name=..., controlType=...`. Copy the selector text to the clipboard (or re-run `uia_capture_element` with `copy_selector = true`) and keep it alongside your automation config for reliable cross-run matching.

## Module walk-throughs
These legacy snippets use modules from the checkout. For new scripts, use the selective examples in the migration table.

### 1) Registering hotkeys (`src/platform/windows/hotkeys.nim`)
```nim
import hotkeys
import winim/lean      # MOD_* constants
import mouse_keyboard  # KEY_* constants

# Register Ctrl+Alt+R to print a message
if registerHotkey(MOD_CONTROL or MOD_ALT, KEY_R, proc() = echo "Ctrl+Alt+R pressed!"):
  echo "Hotkey registered. Press ESC to exit."
else:
  quit "Hotkey already in use"

# Exit when ESC is pressed
discard registerHotkey(0, KEY_ESCAPE, proc() = postQuit())
runMessageLoop()
```
Expected output after pressing the hotkey:
```
Hotkey registered. Press ESC to exit.
Ctrl+Alt+R pressed!
```

### 2) Process enumeration & termination (`src/platform/windows/processes.nim`)
```nim
import processes

# List processes
for p in enumProcesses():
  echo p.pid, " -> ", p.exeName

# Find + terminate Notepad (case-insensitive)
let matches = findProcessesByName("notepad.exe")
if matches.len == 0:
  echo "No Notepad found"
else:
  let killed = killProcessesByName("notepad.exe")
  echo "Killed ", killed, " instance(s)"
```
⚠️ **Safety**: `killProcessesByName` terminates *all* matching processes; double-check the name before running.

### 3) Window search, activation, and centering (`src/platform/windows/windows.nim`)
```nim
import windows as win

let hwnd = win.getActiveWindow()
if hwnd == 0: quit "No active window"

# Describe and center the active window
echo win.describeWindow(hwnd)
if win.centerWindowOnPrimaryMonitor(hwnd):
  echo "Centered!"

# Search by exact title and activate
let target = win.findWindowByTitleExact("Untitled - Notepad")
if target != 0 and win.bringToFront(target):
  echo "Notepad activated"
```
Expected description example:
```
HWND=0x0002019C, title="Untitled - Notepad", x=200, y=120, w=800, h=600
Centered!
Notepad activated
```

### 4) Mouse & keyboard actions (`src/platform/windows/mouse_keyboard.nim`)
```nim
import mouse_keyboard

# Move and click
discard setMousePos(600, 400)
leftClick()

# Send keystrokes
sendKeyPress(KEY_F5)
keyDown(KEY_SHIFT)
sendKeyPress(KEY_A)
keyUp(KEY_SHIFT)

# Simple ASCII text send (US keyboard only)
sendText("Hello from Nim!\n123")
```
⚠️ `sendText` is ASCII-only and assumes a US keyboard layout. For Unicode/IME text, use application-specific APIs instead.

### 5) UIA element interactions (`src/features/uia/uia.nim`)
```nim
import std/times
import uia

when defined(windows):
  let automation = initUia()   # STA by default
  defer: automation.shutdown()

  # Wait for a button named "OK" and click it within 3 seconds
  let okButton = automation.waitElement(tsDescendants, automation.nameAndControlType("OK", UIA_ButtonControlTypeId), 3.seconds)
  if okButton != nil:
    okButton.invoke()

  # Find a search box by AutomationId and type into it
  if let elem = automation.findFirstByAutomationId("SearchEdit", tsDescendants):
    elem.setValue("Hello from Nim")
else:
  echo "UI Automation only works on Windows."
```

## Practical scenarios
### Bind a hotkey to center the active window and type text
```nim
import hotkeys, windows as win, mouse_keyboard, winim/lean

discard registerHotkey(MOD_CONTROL or MOD_ALT, KEY_C, proc() =
  let hwnd = win.getActiveWindow()
  if hwnd != 0 and win.centerWindowOnPrimaryMonitor(hwnd):
    echo "Centered active window"
    sendText("Window centered!\n")
)

discard registerHotkey(0, KEY_ESCAPE, proc() = postQuit())
runMessageLoop()
```

### Capture and reuse window targets
```nim
import windows as win

let current = win.getActiveWindow()
if current != 0:
  echo "Captured HWND: ", current
  # Later: bring it back to the foreground
  discard win.bringToFront(current)
```

### Simple automation script template
```nim
# save as examples/auto_demo.nim
import hotkeys, processes, windows as win, mouse_keyboard, winim/lean

discard registerHotkey(MOD_CONTROL or MOD_ALT, KEY_N, proc() =
  if startProcessDetached("notepad.exe"):
    echo "Launched Notepad"
)

discard registerHotkey(MOD_CONTROL or MOD_ALT, KEY_W, proc() =
  let hwnd = win.findWindowByTitleExact("Untitled - Notepad")
  if hwnd != 0:
    discard win.bringToFront(hwnd)
    sendText("Automated hello!\n")
)

discard registerHotkey(0, KEY_ESCAPE, proc() = postQuit())
runMessageLoop()
```
Run it with:
```bash
nim c -r -d:release examples/auto_demo.nim
```
Safety notes: avoid overlapping system hotkeys (Windows uses many Win+* combos). Prefer `Ctrl+Alt+<key>` to reduce conflicts.

## Troubleshooting

- **Focus and activation.** Check the bool returned by `activateWindow(hwnd)`. Windows can deny foreground changes. If activation fails, have the user bring the target forward. Verify the target window and focused control immediately before sending input. Stop the sequence if focus changes.
- **Clipboard contention.** A `ClipboardTimeoutError` from `nimahk/clipboard` means the clipboard could not be opened within the configured time. Start with a bounded timeout. The default is 250 ms, and zero tries once. If a conditional write reports a sequence conflict, reread before deciding whether to try again. Restore prior text only using the sequence returned by your own successful write. Conditional replacement and restoration operate on text and can discard other clipboard formats. [Clipboard API](docs/API_DESIGN.md#clipboard-text) · [Conditional changes](docs/API_DESIGN.md#conditional-clipboard-text-changes)
- **Elevated applications.** If input or window messages fail against a higher-integrity app, check whether the script and target are in the intended Windows session and whether the target is running elevated. Keep the script at its ordinary privilege level. Use an approved non-elevated target when available, or perform that step manually. After a short keyboard send, verify what the target received before retrying.
- **Keyboard layouts.** For literal text, use `nimahk/keyboard.sendText` when the target handles Unicode keyboard packets. For shortcuts, use `sendChord` with the intended virtual keys and verify the shortcut in the target's active layout. Check left and right modifiers and the extended flag for keypad Enter where relevant. The legacy sender assumes a US layout. [Keyboard API](docs/API_DESIGN.md#keyboard-input)
- **DPI and multiple monitors.** Identify whether a point is in screen, window, or client coordinates. Use `mapMousePoint` for conversions in the calling thread's DPI context, and obtain monitor bounds with `listMonitors()`. Keep signed screen coordinates because monitors can extend left or above the primary display. Recalculate positions after moving the window or changing display scaling. [Mouse coordinates](docs/API_DESIGN.md#mouse-input-and-coordinates) · [Monitor bounds](docs/API_DESIGN.md#monitors-and-pixels)
- **UI Automation.** For `nimahk/uia`, an existing single-threaded COM apartment can prevent `openUia()` from opening its multithreaded session. Open and close the session on a dedicated thread with a compatible apartment. When a selector returns no match, verify the HWND and inspect the intended owner's UIA tree. Try `uiaDescendants` if the control sits below an immediate child. If a match lacks Invoke support, check the exposed patterns before choosing an operation. In the legacy runner, `RPC_E_CHANGED_MODE` indicates a COM apartment mismatch. Use the host application's apartment model when calling the legacy `initUia`. [UI Automation API](docs/API_DESIGN.md#ui-automation-selectors)
- **Hotkey registration fails.** Check whether another app or Windows already registered the chord. Choose an available combination.
- **Process lookup is empty.** Check the exact executable name, including its extension, such as `notepad.exe`.
- **Antivirus prompts.** Review the alert and follow the destination machine's software approval process before running the executable.
