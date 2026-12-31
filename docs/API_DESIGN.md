# Public API

Use `import nimahk` or `import nimahk/waits` for bounded polling. Both export Duration and initDuration. The umbrella has no WinIM, COM, GUI or runner imports.

- `waitUntil(condition, timeout, interval = initDuration(milliseconds = 10)): bool` calls a closure immediately and retries while time remains. Zero timeout allows one check. A nil predicate, negative timeout or nonpositive interval raises ValueError. Predicate exceptions propagate. The monotonic deadline limits polling, and cannot interrupt a blocking predicate. This synchronous call does not dispatch GUI messages.

Use `import nimahk/windows` for visible top-level windows. The module exports std/options. Use std/times or the umbrella for Duration constructors.

- `listWindows(includeUntitled = false)` returns a sequence of WindowInfo snapshots with handle, title and rect (x, y, width, height). Titles use a 512 UTF-16 unit buffer. Counts may change during enumeration. Failures can yield partial results.
- `findWindowByTitle(title)` selects the first exact, case-sensitive title, including empty titles. `winWait(title, timeout, options)` polls for that title and returns Option[WindowInfo]. The default timeout is three seconds. The larger of WindowPollingOptions.pollInterval and debounce controls spacing, with a one millisecond floor. Nonpositive timeouts check once.
- `windowInfo(hwnd)` and `findWindowByHandle(hwnd)` return none for invalid handles. Handles are borrowed, may be recycled, and do not establish process identity.
- `activateWindow(hwnd)` and `moveResizeWindow(hwnd, x, y, width, height, repaint = true)` return Windows success as a bool. Windows may deny foreground changes. Coordinates follow the calling process DPI context. Check ownership and use only intended targets.

Legacy modules remain available from this checkout. New opt-in APIs should keep resource ownership explicit, release on exceptions and distinguish literal text from key sequences.

## Cooperative timers and logging

Import `nimahk/timers` and create a scheduler with `newScheduler()`. Call `tick()` regularly on the same thread. See [the bounded example](../examples/timers.nim). No worker thread or message pump starts automatically.

- `scheduleOnce(delay, action)` and `scheduleRepeat(interval, action, initialDelay)` return TaskHandle. The optional initialDelay is an Option[Duration] and defaults to the interval. The equivalent block forms are `tasks.after(delay)` and `tasks.every(interval)`.
- `scheduleSequence(steps)` takes ScheduledStep values with delay and action. An empty sequence returns nil. One step at most runs per tick. Nonpositive delays are due on the next tick.
- `cancel(handle)` affects only that scheduler's matching handle. The cancelled flag records explicit cancellation. Keep callbacks short. A nested tick is ignored and additions run on a later tick. A CatchableError retires the failing task and propagates. Other tasks remain scheduled.
- `nimahk/logging` exposes newLogger, setLogLevel and trace/debug/info/warn/error with optional string pairs. Set structured to true for JSON lines. The logger writes supplied fields verbatim, so omit secrets and clipboard contents. [Structured logging example](../examples/logging.nim)

## Clipboard text

Import `nimahk/clipboard` on Windows for synchronous UTF-8 text access. `getText()` returns `Option[string]`. An unavailable Unicode text format produces `none`, while empty text produces `some("")`. Malformed data and Windows operation failures raise `OSError`.

`setText(text)` replaces the clipboard with validated Unicode text using a temporary message-only window. `setText(text, owner)` uses a live HWND on the calling thread. Embedded NUL and invalid owners raise `ValueError`. The write prepares memory before emptying the clipboard. A failure after emptying can leave it empty.

`clear()` empties all clipboard formats using a temporary message-only window. `clear(owner)` uses a live HWND on the calling thread. Read, write and clear accept a `Duration` timeout for opening a contended clipboard. The default is 250 ms and expiry raises `ClipboardTimeoutError`, an `OSError` subtype. A zero timeout tries once.

`clipboardSequence()` captures an opaque sequence snapshot for the current window station. `waitForChange(since, timeout)` polls for a different sequence and returns `Option[ClipboardSequence]`. The default wait is 250 ms and a zero timeout checks once. Use snapshots from the same station. Polling never opens the clipboard or pumps messages. Windows can return sequence zero if access is unavailable. [Clipboard example](../examples/clipboard.nim)

## Keyboard input

Import `nimahk/keyboard` for input to the current foreground target. `sendText(text)` sends literal UTF-8 through Windows UTF-16 keyboard packets. The target must support those packets. Invalid UTF-8 and embedded NUL raise `ValueError` before sending events.

- `virtualKey(code, extended = false)` constructs a `VirtualKey`. Generic modifier codes select the left variant. Use `extended = true` for keypad Enter or the named left and right modifier constants where appropriate.
- `keyDown(key)` presses a key and requires a matching `keyUp(key)`. `tapKey(key)` sends one press and release. `sendChord(keys)` presses keys in order and releases them in reverse order. Chords reject duplicate keys and keys that are already held.
- `parseChord("Ctrl+Alt+NumpadEnter")` returns typed keys without accessing input state. `sendChord(notation)` parses first, then sends with the same foreground and held-key rules as the typed API. The case-insensitive syntax accepts up to four distinct modifier families (`Ctrl`, `Alt`, `Shift`, `Win`, optionally prefixed by `L` or `R`) before one key. Generic modifiers use the left variant. The final key can be an ASCII letter or digit, `F1` through `F24`, a common navigation or editing key, or `Numpad0` through `Numpad9` and `NumpadAdd`, `NumpadSubtract`, `NumpadMultiply`, `NumpadDivide`, `NumpadDecimal`, or `NumpadEnter`. It accepts ASCII whitespace around tokens. Malformed or oversized notation raises `ValueError`. Use `sendText` for literal plus signs and other text.
- `holdKey(key, duration)` holds a key for a requested delay of zero to 60 seconds. It refuses a key that is already down and retries a failed release once. `repeatKey(key, count, interval = initDuration())` sends one to 1000 complete taps and pauses only between taps. The sum of the rounded delays is limited to 60 seconds. Both operations block the calling thread without pumping messages. Keep the intended window in the foreground throughout.
- `KeyboardInputError` reports a short send with requested and inserted event counts and any failed cleanup releases. A short send may have delivered some input. Events carry `syntheticKeyboardMarker` in their Win32 extra information. Confirm the foreground target before sending and account for focus changes. [Keyboard example](../examples/keyboard.nim)

## Global hotkeys

Import `nimahk/hotkeys`. `newHotkeyRuntime()` creates a message-only window on the calling thread. Keep all runtime operations on that thread and call `close()` there before it exits.

- `registerHotkey(modifiers, key, callback, noRepeat = true)` on the runtime returns a `HotkeyRegistration`. Supply a set of `HotkeyModifier` values and a Windows virtual-key code. Windows registration failures raise `OSError`.
- `unregisterHotkey(registration)` returns false for an absent registration or a token from another runtime. `close()` unregisters all remaining hotkeys and destroys the message-only window.
- `pollHotkeys(maxMessages = 32)` consumes up to that many queued hotkey messages for the runtime and returns the number of callbacks invoked. Use it as the consumer of these messages. Callbacks may change registrations and exceptions propagate. Nested polling of the same runtime returns zero. [Hotkey example](../examples/hotkeys.nim)

## Processes

Import `nimahk/processes`. `listProcesses()` returns a snapshot of numeric PIDs and UTF-8 executable filenames. Snapshot PIDs may be recycled.

- `launchProcess(executable, args = [], workingDir = "")` launches an explicit `.exe` with Windows CRT argument quoting, direct process creation and no handle inheritance. Relative paths resolve against the caller's working directory. The returned `ChildProcess` owns the handle that identifies the child.
- `processId(child)` reads the owned child's PID. `waitForExit(child, timeout)` returns the full `uint32` exit status or `none` on timeout. Zero polls once, and the maximum timeout is 2³² − 2 milliseconds. Timeout leaves the child running.
- `terminate(child, exitCode = 1'u32)` requests termination by owned handle and returns false if the child already exited. Wait to observe shutdown. `close(child)` releases the handle and allows the child to continue running. Keep child operations on one thread. [Process example](../examples/processes.nim)

## Window lookup and state

`nimahk/windows` also offers `findWindowByClass(className)` and `findWindowByProcessId(pid)`. Both return the first matching visible top-level window, including untitled windows. Class matching is exact and case sensitive. A PID lookup is a snapshot, and both PIDs and window handles can be reused.

`setWindowVisible(hwnd, visible)` and `setWindowTopmost(hwnd, topmost)` report Win32 success as a bool. Both leave position and size alone and request no activation. [Window example](../examples/windows.nim)

## Mouse input and coordinates

Import `nimahk/mouse`. `mapMousePoint(point, source, destination, sourceWindow, destinationWindow)` maps signed `MousePoint` values between `mouseScreen`, `mouseWindow` and `mouseClient`. Supply a live HWND for each window or client space. Coordinates follow the calling thread's DPI context. Window space uses the `GetWindowRect` origin, including invisible borders. Client space follows Win32 mirroring.

- `cursorPosition(space = mouseScreen, hwnd = 0)` reads the global cursor. `moveMouse(point, space, hwnd)` and `moveMouseRelative(delta)` move it. Windows can constrain movement with `ClipCursor`. An HWND supplies coordinates only. Input follows the active desktop and cursor position.
- `mouseDown(button)` requires a matching `mouseUp(button)`. `clickMouse(button)` sends a press and release at the cursor. `scrollMouse(vertical, horizontal)` accepts signed Win32 wheel units, with 120 units per detent. Positive deltas scroll up or right.
- `dragMouse(start, finish, button, space, hwnd)` maps both points before pressing and moves once between them. Clicks and drags attempt release after failures. Another source of input can change the cursor while an operation is in progress. [Mouse example](../examples/mouse.nim)

## Application lifecycle

Import `nimahk/lifecycle`. `tryAcquireSingleInstance(name)` reserves a case-sensitive UTF-8 name in the current Windows session and returns `Option[SingleInstanceGuard]`. Keep the guard alive while your application owns the reservation. An existing mutex returns `none`. Windows failures, including permission failures and collisions with other object types, raise `OSError`.

`close(guard)` releases the shared reservation handle. Nil and repeated calls have no effect. Synchronize access externally when sharing the guard across threads. The guard uses the lifetime of a named object for the reservation. It does not acquire a thread-owned mutex lock. [Lifecycle example](../examples/lifecycle.nim)

## Context-sensitive hotkeys

`registerContextHotkey(modifiers, key, context, callback, noRepeat = true)` on a `HotkeyRuntime` evaluates the predicate immediately and returns a `ContextHotkeyRegistration`. `unregisterContextHotkey(binding)` removes the binding and releases its chord if active. Call `refreshHotkeyContexts()` periodically on the owner thread. Each refresh evaluates the predicates, releases inactive chords, then registers newly active chords in insertion order. Native conflicts raise `OSError` and earlier successful changes remain applied. Keep predicates short and avoid calls into the same runtime from a predicate.

A chord can remain reserved or unavailable until the next refresh after a context change. Dispatch rechecks the predicate before calling the action. Each activation uses a fresh native ID, so close and recreate the runtime if IDs are exhausted. [Foreground-title hotkey example](../examples/hotkeys.nim)

## Reversible window opacity

`setWindowOpacity(hwnd, alpha)` applies constant opacity from 0 (transparent) to 255 (opaque) and returns a `WindowOpacityChange`. It retains existing constant alpha and color-key information for restoration. Unsupported layered states, including per-pixel and uninitialized states, raise `OSError` before modification. Invalid handles raise `ValueError`.

`restoreWindowOpacity(change)` restores the preceding attributes or removes the layered style introduced by the change. It returns false for a nil or used token, a stale target, or current attributes that no longer match the applied change. Windows operation failures raise `OSError`. Keep the original window alive, coordinate changes with its owner and restore successive changes in reverse order. The window and attribute checks do not lock out interleaving updates.

## Conditional clipboard text changes

`snapshotText()` captures optional Unicode text and its `ClipboardSequence` under one clipboard open. An absent text format remains distinct from an empty string. `replaceTextIfUnchanged(text, expected)` compares the expected sequence under the clipboard lock and returns the sequence captured after a successful write, or `none` on conflict. `restoreTextIfUnchanged(snapshot, expected)` uses the expected sequence from your own write. It returns false on conflict and clears all formats when the snapshot had no Unicode text.

`transformTextIfUnchanged(transform)` passes present text to the transform at most once, outside the open clipboard. The write goes ahead only if the snapshot sequence still matches. The result is `none` on absent text or conflict. Conditional operations accept an optional explicit clipboard owner and the existing contention timeout. A transform applies that timeout separately to each open.

Every successful conditional write or restore replaces all clipboard formats with Unicode text or clears them. The snapshot carries text only. Use sequences from the current window station and treat them as evidence of observable changes. Windows delayed rendering can postpone sequence advancement. A failure after emptying can leave the clipboard empty.

## Hotstring matching

Import `nimahk/hotstrings` to match committed UTF-8 text supplied by your application. `newHotstringMatcher(rules)` takes literal trigger and replacement strings, a case mode, and an immediate or boundary ending. Ignore-case matching uses Unicode lowercase per scalar. The longest matching suffix wins, with rule order breaking ties.

`feedText(matcher, text)` returns an optional immediate expansion at the end of the chunk. `feedBoundary(matcher)` checks boundary rules and resets the matcher. The caller identifies boundaries and decides how to handle the delimiter. `feedBackspace(matcher)` undoes one recent scalar within the bounded history, and `reset(matcher)` clears matching state. An expansion gives the trigger, replacement, and scalar count to erase. The matcher retains configured rules and recent matching states. Global text capture and applying expansions to other applications are outside this API. [Hotstring example](../examples/hotstrings.nim)

`planHotstringEdit(matcher, committedBeforeCaret, ending = hotstringImmediate)` matches the supplied committed UTF-8 prefix without changing the streaming history. It returns an optional `HotstringEdit` with the zero-based byte offset of the matched suffix, the exact text observed there, and the replacement. For a boundary rule, pass the prefix before the delimiter and preserve the delimiter in the editor. Before applying the edit, verify the document revision, caret, and exact expected text in the editor's own transaction. This supports a cooperating editor. Third-party text sourcing and delivery remain separate work.

## Keyboard remapping

Import `nimahk/remap`. `startRemapper(mappings)` installs one low-level Windows keyboard hook per process for one to 127 explicit source and destination virtual-key pairs. Each code can appear only once across all pairs. Generic Shift, Ctrl and Alt codes require the corresponding left or right code. Keys sharing a virtual-key code, such as the two Enter keys, are indistinguishable.

Pump Windows messages and call `checkRemapError()` and `close()` on the owning thread. The callback tracks configured keys, passes unrelated events through and skips injected events. A failed synthetic send can be reported by `checkRemapError()`. Closing attempts to release destinations still held by the remapper, and cleanup can be retried on the same thread after an error. Prefer closing with configured keys released. Windows can remove a stalled hook, and input can interleave with startup and cleanup. [Remapping example](../examples/remap.nim)

## Classic Windows controls

Import `nimahk/controls`. `findChildControl(parent, className = "", controlId = none(int32))` finds the first matching immediate child of a top-level window. An empty class or absent ID omits that filter. The returned `Option[ControlInfo]` contains a borrowed handle and a snapshot of its parent, class and ID. Use it only while the intended window is alive. Windows can recycle handles.

`getControlText(control)` and `setControlText(control, text)` use system text messages for a standard Unicode Edit in another process. They recheck the target, refuse password controls and support up to 65,536 UTF-16 units. The timeout defaults to 250 milliseconds per message and accepts positive durations up to 60 seconds. A timeout reported by Windows raises `ControlTimeoutError`. A timed-out write may still have changed the target, so verify its state before any retry. [Control discovery example](../examples/controls.nim)

`getControlCheckState(control)` and `setControlCheckState(control, state)` use bounded Win32 messages for standard two-state or three-state checkboxes in another process. The state can be `controlUnchecked`, `controlChecked`, or `controlIndeterminate`. A two-state checkbox rejects an indeterminate write. A setter sends a state change without simulating a click or sending a click notification. Verify the state if the target application can update it concurrently. The same timeout and borrowed-control rules apply. [Win32 checkbox state](https://learn.microsoft.com/en-us/windows/win32/controls/bm-getcheck)

## UI Automation selectors

Import `nimahk/uia`. `openUia()` enters the current thread's multithreaded COM apartment and returns a `UiaSession`. An existing single-threaded apartment raises `UiaError`. Prefer a dedicated UI Automation thread and call `close(session)` on that thread before it exits.

`findControl(session, window, selector, scope = uiaChildren)` searches beneath the supplied HWND. `UiaSelector` combines nonempty `automationId` and `className` and nonzero `controlType` with AND. Use `uiaDescendants` to opt into deeper traversal. The returned `Option[UiaMatch]` carries metadata, including `canInvoke`, without live COM references. Provider calls are synchronous and have no caller-supplied wall-clock timeout. Handles and provider metadata can change between calls. [UI Automation selector example](../examples/uia_selectors.nim)

`invokeControl(session, window, selector, scope = uiaChildren)` resolves the element again and requests its Invoke pattern. It returns `uiaInvoked`, `uiaNotFound`, or `uiaInvokeUnsupported`. COM failures raise `UiaError`. A successful request can complete asynchronously in the target application. Verify the expected effect separately.

`readControlValue(session, window, selector, scope = uiaChildren)` resolves a fresh match and returns a `UiaValueRead`. Its `value` is meaningful when `status` is `uiaValueOk`, including an empty string. `setControlValue(session, window, selector, value, scope = uiaChildren)` takes UTF-8 text without embedded NUL and returns `uiaValueOk` when the provider accepts the replacement. Use a selector that uniquely identifies the intended control.

Both calls distinguish missing controls, unsupported Value patterns, and controls the provider identifies as passwords with `uiaValueNotFound`, `uiaValueUnsupported`, and `uiaValueProtected`. Writes also return `uiaValueReadOnly` for read-only controls. COM and provider failures raise `UiaError`. Calls run synchronously and can wait on the target provider. [UI Automation Value pattern](https://learn.microsoft.com/en-us/windows/win32/api/uiautomationclient/nn-uiautomationclient-iuiautomationvaluepattern)

## Monitors and pixels

Import `nimahk/monitors` for signed virtual-screen coordinates in the caller's DPI context. `listMonitors()` returns monitor bounds, work areas and the primary flag. `primaryMonitor()` returns an optional primary monitor. `nearestMonitor(point)` returns the containing or nearest monitor when available. `virtualDesktopBounds()` returns the optional enclosing rectangle, which can contain gaps. Borrowed monitor handles can become invalid when the display configuration changes. [Monitor example](../examples/monitors.nim)

Import `nimahk/pixels`. `pixelColor(point)` returns an optional RGB tuple for a point on the current desktop. The result reflects what GDI can read, including occlusion. `findPixel(region, target, tolerance = 0)` searches an explicit positive-sized rectangle in row order and returns the first matching point. The search allows at most 65,536 samples and a per-channel tolerance from 0 to 255. It skips unavailable points. Windows can change screen contents during the search. [Pixel read and search example](../examples/pixels.nim)

## Windows dialogs

Import `nimahk/dialogs`. `messageBox(owner, text, title, buttons, icon)` displays a modal message box and returns a typed `MessageChoice`. Supply a live owner HWND on the calling thread or `noDialogOwner` for an unowned dialog. A cancelable box can return `messageCancel`.

`inputBox(owner, text, title, initialText = "")` shows a modal dialog for one line of UTF-8 text. Use a short prompt. The edit accepts up to 4096 UTF-16 units. Accepting returns `some(value)`, including `some("")` for an empty edit. Cancel and close return `none`. Invalid initial text raises `ValueError`, and native or result conversion failures raise `DialogError`. The same owner-thread rule applies. Windows pumps messages and manages the owner's enabled state while the box is active. [Win32 modal dialog behavior](https://learn.microsoft.com/en-us/windows/win32/api/winuser/nf-winuser-dialogboxindirectparamw)

`openFileDialog(owner, title, filters)` and `saveFileDialog(owner, title, suggestedName, filters)` return an optional UTF-8 filesystem path. Cancellation returns `none`, and Windows and COM failures raise `OSError` or its `DialogError` subtype. The file dialogs balance single-threaded COM initialization on the calling thread, preserve the working directory and suppress recent-file entries. The save dialog prompts on existing files and returns a path for the caller to write. [Dialog example](../examples/dialogs.nim)

`openFileDialogInFolder(owner, initialFolder, title, filters)` and `saveFileDialogInFolder(owner, initialFolder, title, suggestedName, filters)` start in an explicitly supplied, existing absolute filesystem directory. The user can navigate elsewhere. Validate the returned path if the caller needs a particular directory. The functions reject invalid folder arguments before showing the dialog. [Win32 initial folder behavior](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/nf-shobjidl_core-ifiledialog-setfolder)

## Lightweight Windows GUI

Import `nimahk/gui`. `newGuiWindow(title, width, height)` creates a hidden window. Add a button, edit field, checkbox, or list with `addButton`, `addEdit`, `addCheckbox`, or `addList`, then call `show(window)` to display it. Control operations include `setText` and `text`, `setChecked` and `checked`, and `addItem`, `selectIndex` and `selectedIndex` for lists.

Attach typed callbacks with `onEvent` and dispatch them with bounded calls to `pollGui(window, maxMessages = 32)`. Callbacks run on the owning thread outside the window procedure. Create, operate and close the window on that thread. `close(window)` destroys the window and its child controls. [GUI example](../examples/gui.nim)

## Window images and template matching

Import `nimahk/images`. `newRgbImage(bounds, colors)` copies row-major RGB data, `imageBounds` reports its coordinate space, and `pixelAt` reads one point. `findImage(image, templateImage, region, tolerance = 0)` returns the first row-major match within an explicit region. Omit the region to search the entire image. Tolerance applies per channel. Images are limited to `maxImagePixels`, and a search beyond `maxImageSearchComparisons` raises `ImageSearchLimitError`.

`captureWindowClient(hwnd)` requests client pixels from the explicitly supplied window using `PrintWindow`. Verify the identity of the borrowed HWND before calling. Capture is synchronous and can block without a caller-supplied timeout. A target may fail to render or return incomplete pixels, including when minimized, resizing, or hardware-rendered. The image origin is the client origin. [Image search example](../examples/images.nim)

`captureScreenRegion(bounds)` captures an explicit positive rectangle within a single reported monitor and the `maxImagePixels` limit. Use signed screen coordinates in the calling thread's DPI context. The image retains that origin, so `findImage(capture, templateImage)` returns a screen point. GDI copies visible pixels, including occlusion. Layered or protected content may be missing, and monitor geometry can change between validation and capture. Invalid bounds raise `ValueError`, and capture failures can raise `OSError`. [Image capture example](../examples/images.nim) · [Win32 BitBlt](https://learn.microsoft.com/en-us/windows/win32/api/wingdi/nf-wingdi-bitblt)

## Notification area

Import `nimahk/tray`. `openTrayIcon(tooltip, onEvent, image)` creates a Unicode notification-area icon. `pollTrayEvents(icon, maxMessages = 32)` dispatches a bounded number of posted tray events on the owner thread. Windows can also dispatch synchronous sent messages for windows on that thread. `showTrayMenu(icon, event, items)` opens a native popup during a context-menu callback and then calls the selected action. `notify(icon, title, text)` requests a transient notification whose visibility is subject to Windows settings and Shell behavior. Call `close(icon)` on the owner thread to remove the icon. [Tray example](../examples/tray.nim)

## Scoped COM Automation

Import `nimahk/com`. `openComSession()` initializes a single-threaded apartment on the calling thread. `createAutomation(session, progId)` activates a registered local Automation server. `call`, `getProperty`, and `setProperty` operate on primitive `ComValue` values. `callObject` and `getObject` return tracked Automation object handles. Perform calls and cleanup on the owner thread. Close individual objects when finished and close the session to release any remaining objects and balance COM initialization. Server calls are synchronous and can block. Reentrant operations on the same session raise `ValueError`, and HRESULT failures raise `ComError`. [Office Automation example](../examples/com_office.nim)

The Excel example checks for a hidden Automation instance with no open workbooks before creating a scratch workbook. It exercises Unicode text and a fractional numeric value, and closes the scratch workbook without saving. Run the Office acceptance fixture only in an independently approved disposable profile with Excel installed. [Office acceptance fixture](../tests/fixtures/check_office_excel.nim)

## Directory change notifications

Import `nimahk/filewatch`. `watchDirectory(path, recursive = false)` watches an explicit directory for name and last-write changes. `waitForChanges(watch, timeout)` returns an optional `FileChangeBatch` with Unicode paths relative to the watched directory. A zero timeout polls once. A timeout returns `none` and leaves the pending request armed. Windows can coalesce notifications. Rename records are separate and may span batches. Rebuild your directory snapshot when `rescanRequired` is true.

Serialize operations on each watch. `close(watch)` cancels and drains pending I/O before releasing handles. Cleanup can block while the filesystem acknowledges cancellation. [Directory watch example](../examples/filewatch.nim)

The report inbox example waits for a producer to rename temporary output to an exact file name. It rejects an existing final file before announcing readiness. Start the producer after the readiness message so the watch can observe the rename. [Report inbox example](../examples/watch_inbox.nim)

## Current-user registry values

Import `nimahk/registry`. `readUserRegistryValue(path, name)` returns an optional `RegistryValue` for an existing path relative to `HKEY_CURRENT_USER`. A missing key or value returns `none`. Use an empty name for the default value. `RegistryValue` supports `REG_SZ` as UTF-8 and `REG_DWORD` as `uint32`. Both have `registryValue(...)` constructors.

`writeUserRegistryValue(path, name, value)` replaces one value in an existing key. The caller's registry view and access permissions apply. Reads reject malformed or unsupported types and values above 1 MiB, and retry at most three times when a value grows. String writes require valid UTF-8 without embedded NUL and must fit the 1 MiB limit. [Registry read example](../examples/registry.nim)

## Local named-pipe messages

Import `nimahk/ipc`. `openLocalInbox(name)` reserves and arms a unique local-only endpoint. `receiveLocalMessage(inbox, timeout)` reads one message or returns `none` on timeout. A connection wait timeout leaves the inbox armed. Serialize operations on each inbox. `close(inbox)` cancels and drains the pending connection before releasing resources. Cancellation may wait for Windows to finish the operation.

`sendLocalMessage(name, message, timeout)` accepts 1 to 4096 bytes, including NUL, and returns false on timeout. Success confirms the OS write. The caller still needs a peer acknowledgment when delivery or processing matters. The pipe uses the process's default Windows access control, rejects remote clients, and provides no peer authentication. [Local IPC example](../examples/ipc.nim)

## Windows system information

Import `nimahk/systeminfo`. `readSystemInfo()` returns process and native architecture, logical processor count across groups, and total and available physical memory as 64-bit byte counts. `readEnvironmentVariable(name)` looks up one variable as UTF-8. Missing values return `none`, and existing empty values return `some("")`. [System information example](../examples/systeminfo.nim)

## Virtual desktops

Import `nimahk/desktops`. `windowDesktopId(window)` and `isWindowOnCurrentDesktop(window)` use the supported Windows virtual desktop manager with a borrowed top-level HWND. Each call balances its single-threaded COM initialization. HRESULT failures, including an incompatible apartment, raise `VirtualDesktopError`.

`moveWindowToDesktop(window, destination)` requires a top-level window owned by the caller's process and a known nonzero desktop ID. It requests a move without activating the destination. [Virtual desktop query example](../examples/desktops.nim)

## Scalar window messages

Import `nimahk/messages`. `sendWindowMessage(window, message, wParam = 0, lParam = 0, timeout = defaultMessageTimeout)` returns the receiver's signed pointer-width result, including zero. The timeout defaults to 250 milliseconds and accepts positive durations up to 60 seconds, rounded up to whole milliseconds. Use a cooperating process with a separate Windows message queue. The calling thread waits without processing incoming sent messages, and Windows ignores the timeout if the queues are shared.

`postWindowMessage(window, message, wParam = 0, lParam = 0)` returns after Windows accepts the message into the target queue. Use a protocol acknowledgment if you need to confirm processing.

Both calls require a live individual HWND and an agreed message ID in `0x8000..0xBFFF`. Use numeric `uint` and `int` payloads with a receiver of the same pointer width. A borrowed HWND can become stale or be recycled after validation, so keep the intended target alive. Invalid arguments raise `ValueError`. Windows failures raise `OSError`, including `WindowMessageTimeoutError` for an explicit Windows timeout. The target may process a message after a failed send, so check the outcome before retrying. Windows integrity and session restrictions apply. [Owned message example](../examples/messages.nim) · [SendMessageTimeoutW](https://learn.microsoft.com/en-us/windows/win32/api/winuser/nf-winuser-sendmessagetimeoutw) · [PostMessageW](https://learn.microsoft.com/en-us/windows/win32/api/winuser/nf-winuser-postmessagew)
