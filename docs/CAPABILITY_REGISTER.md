# NimAHK capability register

## Public API acceptance evidence

Each row describes the strongest recorded evidence for that capability family. A usage run exercises startup and argument handling. An installed consumer establishes local package and executable evidence. Clean-host standalone deployment remains pending. See the [validation log](VALIDATION_LOG.md) for commands and results.

The M2-D offline Nimble task passed all eleven modules. The keyboard suite used the simulated sender.

| Capability | Static build | Automated tests | Public example execution | Owned Windows fixture or other scoped native result | Interactive desktop status | Installed package and deployment |
| --- | --- | --- | --- | --- | --- | --- |
| Condition waits | Built | Three wait cases passed | Functional wait returned true | Windows-host wait and timeout tests | No interactive action required for synchronous wait | Umbrella consumer ran locally |
| Timers and scheduling | Built | Five scheduler cases and posted-message traffic assertions passed | Functional timer example ran to completion | Public timers progressed and cancelled under sustained controlled hotkey queue traffic | OS key delivery was outside the traffic fixture | External installed timer consumer ran |
| Window discovery and state | Built | Enumeration, missing target and invalid handle checks passed | Class/PID example usage ran | Exact-title waits, visibility, topmost, reversible opacity and move/resize of a hidden owned window passed | Activation pending | Installed release consumer exercised enumeration locally |
| Process lifecycle | Built | Example self-test asserts native checks | Functional self-test ran | Owned child launch, Unicode and quoted arguments, timeouts and termination passed | No interactive action required for owned-child checks | Installed release consumer exercised snapshots locally |
| Single instance | Built | Example self-test asserts native checks | Functional self-test ran | Exclusion and release passed across a disposable parent and child | No interactive action required for reservation checks | Selective import and safe close exercised by installed release consumer |
| Global and contextual hotkeys | Built | Controlled queued dispatch, replacement and isolation assertions passed | Global/contextual example usage ran | Registration, conflicts, removal, contextual refresh and controlled dispatch passed | OS-triggered callback delivery pending | Selective import and safe close exercised locally |
| Keyboard input | Built | 18 simulated tests passed, including timed input, Unicode packets and recovery | Example usage ran | Actual SendInput delivery to owned edit pending | Unicode, modifier and hold/repeat delivery pending on isolated desktop | Installed release example usage ran locally |
| Mouse input | Built | Coordinate checks in native harness | Example usage ran. Explicit cursor read passed under desktop account | Owned HWND mapping, signed offsets, round trips and overflow checks passed | Motion, click, drag and scroll delivery pending | Installed release consumer exercised coordinate mapping locally |
| Hotstring matching | Built | Eight application-fed matcher cases passed | Functional proposed expansion ran | Global text source and replacement pending | Global delivery pending | Installed release example ran locally |
| Keyboard remapping | Built | Native hook lifecycle assertions passed | Example usage ran | Hook installation, duplicate rejection, close and reopen passed on a verified private non-input desktop | Event delivery requires an isolated input desktop | Installed release example usage ran locally |
| Clipboard text | Built | Guarded private-station fixture compiled | Example usage ran | Read/write/clear, contention, change detection and transactions pending. Private station creation denied | Isolated clipboard environment required | Installed release example usage ran locally |
| Classic controls | Built | Native harness assertions passed | Example usage ran | Owned cross-process Unicode edit lookup, write/read and clear passed | Synthetic input was unnecessary for tested control messages | External installed release consumer passed. Clean-host deployment pending |
| UI Automation selectors, Invoke and Value | Built | Native harness assertions passed | Example usage ran. Public harness exercised selectors, Invoke and Value | Owned ID, class, type and missing selector checks passed. Invoke updated Edit 101. Value verified Unicode/empty, missing/unsupported, read-only and password guard results | Inspector interactions pending | External installed release consumer completed native fixture. Clean-host deployment pending |
| Monitors | Built | Native geometry probe assertions passed | Monitor-list command ran | Enumeration, primary/nearest lookup and bounds passed | Read-only geometry verified | External installed release monitor list ran. Clean-host deployment pending |
| Pixel access and search | Normal and test builds passed | Memory-DC tests passed for signed coordinates, RGB, unavailable samples, scan order, tolerance and bounds | Example usage ran | Native GDI reads and search logic passed on an owned memory bitmap. Screen DC path pending | Scoped screen sampling pending | External installed release example usage ran. Clean-host deployment pending |
| Dialogs | Built | Private desktop fixture assertions passed for MessageBox and input box | Example usage ran. Private fixture exercised public APIs | MessageBox Yes/Cancel and input box Unicode/empty acceptance, Cancel, close, input validation and owner state passed | Input box keyboard, focus and layout pending. File selection and cancellation require a disposable Shell profile or guest with synthetic folders | External installed release fixture passed. Clean-host deployment pending |
| Lightweight Windows GUI | Built | Native control state, callback and cleanup assertions passed | Example usage ran | Hidden owned windows verified Unicode controls, targeted callbacks and cleanup | Visible layout, user gestures and focus pending | External installed release fixture passed. Clean-host deployment pending |
| Client capture and image search | Built | Five synthetic image cases passed | Functional synthetic matching example ran | Owned window capture returned four expected colors and located the template | No interactive input required for the owned capture check | External installed release consumer passed. Clean-host deployment pending |
| Notification area | Built after poll correction | Pending | Example usage ran | Shell registration, dispatch and cleanup pending | Tray menus and notifications require an isolated Shell desktop | Installed consumer and deployment pending |
| COM Automation | Built | Dictionary and optional in-memory XML fixture assertions passed | Office example usage ran | Dictionary properties, methods, Unicode and cleanup passed. XML verified object results and session release | Office Automation behavior pending | External installed release consumer passed Dictionary and XML. Clean-host deployment pending |
| Directory change notifications | Built | Disposable native directory assertions passed | Example usage ran | Recursive Unicode create, modify, rename and delete notifications, bounded waits and pending I/O cleanup passed in a fresh temp directory | No desktop interaction required | External installed release fixture passed locally. Clean-host deployment pending |
| Current-user registry values | Built | Volatile native key assertions passed | Example usage ran | Fresh owned HKCU key verified Unicode `REG_SZ`, full `REG_DWORD`, default and absent values, and embedded NUL rejection | No desktop interaction required. Fixture passed under the desktop account | External installed release fixture passed locally. Clean-host deployment pending |
| Local named-pipe messages | Built | Disposable child assertions passed | Example usage ran | Endpoint exclusivity, timeout, buffered child message and reopening passed | No desktop interaction required | External installed release fixture passed. Clean-host deployment pending |
| Windows system information | Built | Owned child environment assertions passed | Example reported generic system capabilities | Architecture, processor and memory facts plus Unicode, absent and empty environment values passed | No desktop interaction required | External installed release fixture passed. Clean-host deployment pending |
| Virtual desktops | Built | Owned-window query assertions passed | Example usage ran | Identity and membership queries passed under the desktop account after sandbox access was denied | Virtual desktop move pending | External installed release fixture passed. Clean-host deployment pending |
| Scalar window messages | Type check and builds passed | Example verification assertions passed for invalid arguments, zero and full-width replies, timeout and posted delivery | `messages.exe --verify` ran | Separate child received messages through a PID-verified message-only HWND and acknowledged a post with a clean exit | No interactive action required | External installed release consumer passed with a Windows-only PATH. Clean-host deployment pending |

## Historical source inventory

This source inventory describes the starting point at `de1644b`. Existing code, API surface, examples, tests, and native evidence are distinct. The APIs below are legacy module exports or TOML actions. This revision has no `nimahk` umbrella or selective import namespace. Listed examples and tests have been identified by inspection. See [validation results](VALIDATION_LOG.md) for execution evidence.

| Capability | Implementation and API | Example or automated coverage | Gaps |
| --- | --- | --- | --- |
| Global hotkeys | `platform/windows/hotkeys` wraps `RegisterHotKey`, dispatches `WM_HOTKEY`, and unregisters on loop exit. `features/key_parser` parses modifier combinations for the CLI. | TOML examples exercise registration. `test_hotkey_setup` uses a fake backend to check disabled entries. | Registration is blocked while the loop runs. Context-sensitive triggers, explicit synthetic input filtering, hotstrings, and remapping are missing. The parser lacks named numpad keys and accepts some invalid combinations silently. Native registration and shutdown evidence is pending. |
| Keyboard input | `platform/windows/mouse_keyboard` exposes down, up, tap, and a limited text sender through legacy Win32 event APIs. `features/input/input` provides timed chords and layout-based text via `SendInput`. `features/ahk_dsl` wraps input around a window session. | TOML `send_text` actions use the legacy backend. The existing input integration invokes real desktop input. | The two senders duplicate behavior and both lack a Unicode-safe literal text contract. `SendInput` results are discarded. Hold, repeat, failure cleanup, and controlled native coverage remain open. |
| Mouse input | The legacy platform helper exposes position and left/right clicks. `features/input/input` adds relative and absolute movement, middle clicks, drag, and two-axis scroll. | TOML actions use movement and left click. The integration and benchmark invoke actual mouse operations. | The absolute helper uses primary display metrics. Window/client coordinate conversion, multi-monitor handling, and checked input results remain open. |
| Window discovery and state | `platform/windows/windows` covers foreground window, exact title, rectangle, move, activation, and primary monitor centering. `platform/windows/win` overlaps with enumeration, title/handle lookup, move/resize, activation, and bounded title waits. `core/window_targets` and `features/window_target_state` manage presets and persisted numeric handles. `features/win_automation/windows_helpers` supplies CLI actions. | TOML examples cover stored targets and centering. Tests cover invalid handles, title lookup/wait, and persistence. The hot-path benchmark includes enumeration. | Persisted state checks numeric positivity. Live handle validity and target identity require separate checks. Process/class matching and reusable visibility, opacity, and topmost controls remain open. |
| Processes | `platform/windows/processes` provides enumeration, executable name matching, detached launch, and termination by PID or name. The Windows backend and built-in actions expose a subset. | TOML examples launch and terminate Notepad by name. The handle test exercises invalid PID rejection. | A typed process ownership and timed wait API is missing. Native termination verification requires a disposable process fixture. |
| Clipboard | UIA plugin and native inspector have local text operations for selectors. | Inspector and CLI capture paths exercise the local helpers when invoked. | No selective library API, contention strategy, change detection, format-preserving backup or restoration, or dedicated tests. |
| Timers, waits, and lifecycle | `core/scheduler` implements one-shot, recurring and sequence tasks, cancellation, and tick processing. The hotkey loop ticks when the message queue is empty. `features/ahk_dsl` wraps the window wait. The inspector can focus an existing inspector window. | TOML hotkeys demonstrate delayed actions and sequences. There is no dedicated scheduler suite in this revision. | General condition waits, a supported lifecycle and single-instance API, and scheduler behavior under steady message traffic need coverage. |
| Classic Win32 controls and GUI | The native UIA inspector uses Win32 common controls and a highlight window. The older inspector uses wNim. | Tools provide concrete UI implementations but no reusable GUI examples. | Classic-control discovery and background interaction, typed GUI events, dialogs, notifications, and tray APIs remain open. |
| UI Automation and COM | `features/uia/uia` wraps UIA initialization, element acquisition, properties, Invoke, and Window patterns through WinIM. `uia_plugin` has private selector traversal and CLI actions. `uia_demo` inspects Notepad. | UIA test source checks root, missing search, and point lookup. The public example refers to selector and Value APIs unavailable in this module. | `availablePatterns` is a stub. Reusable selectors and patterns, COM ownership checks, standalone COM helpers, and Office examples remain open. |
| UIA inspectors | `features/uia_inspector/inspector_window` is the native tool used by the plugin. `state` persists preferences and `highlight_overlay` draws element bounds. `features/uia/uia_inspector` is the older wNim tool. | The CLI invokes the native inspector. Neither inspector has a dedicated automated suite in this revision. | Preserve both entry points until their behavior and migration are verified. Verify native UI, selection, highlighting, and hook cleanup in a disposable desktop fixture. |
| Screen and monitors | The Windows backend reports primary screen size and the legacy window helper centers on the primary monitor. | The CLI exposes a `screen_info` action. | Reusable pixel/image search, screen/window capture, monitor enumeration, and DPI-aware coordinate APIs remain open. |
| Extended automation | `core/logging` supports structured logging. `core/scheduler` and `features/actions` implement reusable sequence primitives for configured actions. | The legacy `main` CLI uses both. | Filesystem monitoring, registry, virtual desktops, IPC, generic messages, system information, and desktop testing helpers remain open. Nim_OTR reuse has yet to be evaluated. |
| Package and CLI plumbing | `main` connects CLI arguments, TOML loading, action and plugin registries, runtime context, scheduler, and Windows backend. `core/platform_backend` defines backend contracts. `platform/linux/backend` is an unsupported-operation stub. | `examples/*.toml` cover configuration. `test_cli_args` checks the opt-in UIA demo and config path. | The Nimble binary name points to a missing source file. The current package globally requires wNim for the older inspector. A Windows-first library import surface and opt-in features are pending. |

## Phase A source findings

- The legacy executables are `src/main.nim`, the two inspector entry points, `src/notepad_button_template.nim`, and `src/OpenRunescape.nim`. The last two are byte-identical at the audited revision. Preserve their behavior until their callers are checked.
- The UIA example, UIA test, Windows integration test, and hot-path benchmark use imports absent from the matching source roots. The UIA example also calls selector and Value helpers absent from the current UIA module.
- `nimble test` names three of the six `test_*.nim` modules. The CLI argument, configured hotkey, and target persistence tests are absent from that task.
- The input integration moves, clicks, drags, and types into the active desktop. The UIA example can invoke an arbitrary matching desktop-wide OK button or set a matching Username control. The UIA demo can reuse a pre-existing Notepad process. Route interactive verification through disposable fixtures before running these paths. The benchmark injects mouse movement and needs the same desktop isolation.
- The benchmark source covers mouse dispatch, window enumeration, and UIA root lookup. Clean and incremental compilation, executable size and startup, idle CPU and memory, hotkey latency, and clipboard timings still need recorded baselines.

## M1-A changes since the inventory

| Family | Public implementation | Example | Automated and native evidence |
| --- | --- | --- | --- |
| Condition waits | nimahk and nimahk/waits, monotonic waitUntil | wait_until.nim | test_waits passed on Windows |
| Visible windows | nimahk/windows, legacy win import forwards here | list_windows.nim | Enumeration, missing title, null and invalid guards passed. Real manipulation pending. |
| UIA | Legacy module restored name lookup and owned result cleanup | uia_getting_started.nim reads only | Root, missing name and point tests passed. Interactive patterns pending. |

Nimble now includes all seven test modules. Legacy input tests and the mouse benchmark require an explicit compile flag and an isolated desktop. No fixture-backed injection evidence yet.

## M1-B

The legacy scheduler and logger now live in nimahk/timers and nimahk/logging with compatibility imports. examples/timers.nim ran to completion. Five timer tests cover callback scheduling, cancellation, exceptions and sequences. Logging remains legacy behavior with no new standalone coverage. Message-loop timing and idle CPU remain open.

## M1-C · selective clipboard and native fixture

- `nimahk/clipboard` implements Unicode text read/write, bounded contention, and explicit write ownership. The example supports availability checks and explicit replacement. Static and no-argument example checks passed. Native clipboard acceptance depends on a disposable clipboard environment.
- `tests/fixtures/native_window.nim` provides a disposable Unicode top-level window and edit control. `check_native_window.nim` verified ownership, visibility, the control, and normal shutdown on Windows. Keyboard delivery, hotkey dispatch, and clipboard behavior are separate gates.

## M1-D · selective Windows automation

| Family | Public implementation | Verification |
| --- | --- | --- |
| Keyboard | `nimahk/keyboard` provides literal Unicode input, typed virtual-key presses and chords, and short-send reporting with cleanup. | `examples/keyboard.nim` compiled. Six preflight checks passed without injection. Native keyboard delivery and short-send cleanup remain open. |
| Global hotkeys | `nimahk/hotkeys` provides an owner-thread runtime with registration, removal and bounded polling. | `examples/hotkeys.nim` compiled. `check_hotkeys.nim` verified native registration, duplicate rejection, removal and cleanup. OS-triggered callback dispatch remains open. |
| Processes | `nimahk/processes` provides Unicode snapshots and handle-owned child launch, waits and termination. | `examples/processes.nim` compiled. Its self-test verified snapshots, arguments, wait timeouts and owned-child termination. |
| Windows | `nimahk/windows` adds exact class and PID lookup, visibility and topmost controls. | `examples/windows.nim` compiled. `check_native_window.nim` verified lookup, visibility, topmost changes and shutdown on the disposable window. |

## M1-E · mouse, lifecycle and clipboard changes

| Family | Public implementation | Verification |
| --- | --- | --- |
| Mouse | `nimahk/mouse` maps signed screen, window and client points and exposes checked cursor, button, wheel and drag operations. | The no-argument example compiled. The desktop-account cursor read and owned-window coordinate fixture passed. Native motion and button or wheel delivery remain open. |
| Lifecycle | `nimahk/lifecycle` provides a session-local, handle-owned single-instance reservation with explicit release. | `examples/lifecycle.nim --self-test` passed exclusion and reacquisition across the parent and disposable child. |
| Clipboard | `nimahk/clipboard` adds clear, opaque sequence snapshots and a bounded change wait. | The example and private-station fixture compiled. Native read, write, clear and change detection remain pending because private station creation is denied on this host. |
| Keyboard | Existing Unicode and chord API, with a compile-defined simulated sender for verification. | All eleven cases passed, including UTF-16 surrogate ordering, partial chord and text cleanup, and cleanup error reporting. Actual delivery and cleanup after a Windows short send remain pending. |

## M1-F · contextual hotkeys, opacity and conditional clipboard text

| Family | Public implementation | Verification |
| --- | --- | --- |
| Contextual hotkeys | `nimahk/hotkeys` refreshes context predicates on the owner thread and rechecks the predicate before dispatch. | The native fixture verified conditional registration, conflicts, and dispatch rechecks using queued fixture messages. OS-triggered delivery remains pending. |
| Window opacity | `nimahk/windows` applies constant opacity and conditionally restores the preceding state with a token. | The disposable native window fixture verified unsupported-state refusal, color-key preservation, and reversible changes. |
| Clipboard transactions | `nimahk/clipboard` snapshots optional Unicode text and supports conditional replacement, restoration and transform based on the current station's observed sequence. Replacement discards other formats. | The private-station fixture compiled with conflict, restore and transform cases. Native execution remains pending because private station creation is denied on this host. |

## M1-G · timed keyboard input, hotstring matching and remapping

| Family | Public implementation | Verification |
| --- | --- | --- |
| Timed keyboard input | `nimahk/keyboard` adds bounded holds and repeated taps with release recovery. | All 18 cases passed with the compile-defined simulated sender, including timing bounds, failed sends and cleanup. Native key delivery remains pending. |
| Hotstrings | `nimahk/hotstrings` proposes expansions from application-supplied committed text and boundary events. | All eight matcher cases passed. A global text source and automatic replacement remain open. |
| Keyboard remapping | `nimahk/remap` installs an opt-in, owner-thread keyboard hook for explicit key pairs. The callback keeps state for mapped keys and skips injected events. | Native hook installation, delivery, and cleanup remain pending on a disposable input desktop. |

The [migration guide](../howto.md) maps common AutoHotkey workflows to selective NimAHK APIs and records the current deployment evidence.
