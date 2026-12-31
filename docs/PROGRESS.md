# NimAHK continuation

## M1-A · 2026-12-29

Started on main at de1644b tracking origin/main. See GOAL for the approved scope, CAPABILITY_REGISTER for the audit, API_DESIGN for public contracts and VALIDATION_LOG for commands and evidence. Restore the two process-local environment variables there before compiling. No global PATH changes.

The package now exposes waits and visible window helpers. Legacy runner and inspector sources remain in place. The optional wNim inspector has an open compatibility failure. Only the native inspector compiled successfully. Interactive operations, graphical behavior and clean-host deployment remain unverified.

Next work in order

1. Verify installed package imports, resolve the separate wNim compatibility issue and capture reproducible release baselines.
2. Extend the lightweight API with timers and cancellation, then a controlled fixture for Windows lifecycle, hotkeys, input and clipboard. Keep injection off the user's desktop.
3. Complete the remaining Phase C families before broadening D and E. Maintain examples, reference, migration recipes, performance and deployment evidence throughout.

The environment rejected the explorer and complex implementer model selections. A documentation worker completed the source register. Coordinator performed implementation and serial checks. No weekly allowance delta available.

## M1-B · user-requested pause

[Pause report](stalls/20261229T210217Z.md). M1-A was pushed and verified at 1791f17. Installed imports were verified for M1-A. Timers, sequences, cancellation and logging now have selective imports. The local Nimble install still reflects M1-A. Resume with the package and compatibility checks in the pause report, then the disposable fixture. No interactive injection has been validated.

## M1-B · manual Codex restart checkpoint, 2026-12-29

Paused on main at 5dc18d202aa3490a5af1f60f66b60a2c6a749e26, matching origin/main. Clean checkout, no active workers. Timer and hotkey checks passed as recorded in VALIDATION_LOG. After the fresh-session delegation gate, restore its process-local environment, reinstall M1-B with `nimble install --offline -y`, verify installed timer imports outside the source tree, run `nimble test --offline`, isolate the wNim wResizer failure in the linked pause report, then proceed to the disposable fixture. Native and deployment gates remain open.

Configuration checkpoint only. Codex CLI 0.151.0 config/read under the trusted user account loaded the project layer with gpt-6.2-sol low for root and default workers, agents enabled, max_concurrent_threads_per_session 8 and max_depth 1. All 19 specialist profiles use the same baseline. AGENTS.md now requires proactive batches, bounded fallback and a startup smoke test. The M1-A explorer and complex_implementer identifiers (gpt-6 and gpt-6.2 in the pre-repair profiles) are absent from the current spawn catalog. This likely explains rejection, but historical error text is unavailable here. After manual restart confirm effective settings and run concurrent read-only explorer, planner and verification_worker assignments before resuming. Record actual outcomes, try one compatible configured fallback per justified failure and pause if delegation remains blocked. No smoke test or development work during repair.

## M1-B · fresh-session delegation gate

All three read-only smoke assignments completed. Effective live project settings and the eight-agent ceiling remain unverified. See [fresh-session gate report](stalls/20261229T211451Z.md) for the trust diagnostic, reusable findings and pending checks.

## M1-B · startup gate cleared

The trusted desktop CLI loaded the expected Economy Mode configuration. The user accepted the smoke test and authorized a coordinator-enforced ceiling of eight subagents. Reuse the smoke findings linked above. Repeat startup validation only after configuration changes or an actual spawn failure.

## M1-C · selective clipboard and native lifecycle fixture

The clipboard API and example passed source compilation and external installed-package verification. The disposable Windows fixture passed PID-owned window and Unicode edit control checks and normal shutdown. The separate clipboard harness compiled, then failed closed creating its private window station. Clipboard native acceptance remains open. The optional wNim failure reproduces without NimAHK, and the typed-initialization adjustment in an isolated copy passed static checks. Continue independent Phase C input, hotkey, window, and process work.

## M1-D · essential automation APIs

Selective keyboard, hotkey and process modules landed alongside window class/PID discovery and visibility/topmost controls. Source examples, installed release imports, keyboard preflight, focused window regression and native process, window and hotkey lifecycle checks passed. The controlled hotkey queue fixture also verified dispatch, replacement and queue isolation without sending input. Native keystroke delivery, OS-triggered hotkey dispatch, private clipboard acceptance and clean-host deployment remain open. Continue Phase C with native-safe input work, mouse coordinate modes and application lifecycle, then the remaining hotkey and clipboard capabilities.

## M1-E · mouse, lifecycle and clipboard updates

Added selective mouse coordinate and input APIs, a session-local single-instance guard, and clipboard sequence waits and clear. Verified mouse coordinates against the owned native fixture and instance exclusion with a disposable child. Simulated keyboard recovery tests now cover all partial chord prefixes and Unicode packet ordering. Clipboard clear and change waits compiled in the private station harness. Native input delivery, actual OS hotkey triggers, clipboard checks in an isolated station, and clean-host deployment remain pending.

## M1-F · contextual hotkeys, opacity and clipboard transactions

Added contextual hotkeys with explicit owner-thread refresh, reversible opacity for supported layered states, and sequence-guarded Unicode text snapshot, transform and restore. Context registration and controlled message dispatch passed on Windows, and the disposable window verified opacity restoration and color-key preservation. The private clipboard transaction harness compiled. Native clipboard checks, OS-triggered hotkeys, physical input delivery, hotstrings/remapping, and clean-host deployment remain open. The README now starts with the installed library workflow and preserves the legacy runner guide.

## M1-G · input timing and matching

Added bounded keyboard hold/repeat, an application-fed hotstring matcher, opt-in key remapping and migration recipes. All 18 simulated keyboard tests and eight hotstring matcher tests passed. The remapper compiled and its default usage path ran without installing a hook. Native remapping, global hotstring source and delivery, clipboard private-station tests and clean-host deployment remain open. Continue with bounded native-aware input work and independent advanced capabilities where those desktop gates do not apply.

## M2-A · controls, UI Automation and runtime acceptance

Added selective classic Unicode Edit operations, scoped UIA selection and Invoke, monitor and bounded pixel APIs, and typed Windows dialogs. Extended the disposable window with Button 201 and verified discovery, Unicode Edit round-trip, and actual Invoke side effect through public APIs. The release UIA consumer repeated the same native check against installed imports outside the checkout. The six-level runtime policy and per-capability evidence matrix now distinguish compilation, tests, example execution, native owned fixtures, interactive tests and deployment. Modal dialogs, real desktop input, clipboard in a private station, pixel samples and clean-host deployment remain pending.

## M2-B · native GUI, images, tray, dialogs and COM

Added selective native GUI controls and events, bounded RGB image matching and owned-window capture, notification-area APIs and scoped STA COM Automation. The owned GUI and image harnesses passed, and the independent private desktop verified MessageBox Yes and Cancel. Dictionary and XML Automation passed in both source and installed release consumers. File dialog interaction, Explorer/tray presentation, actual Office Automation, global input delivery, isolated clipboard and clean-host deployment remain pending. VirtualBox inventory found no accessible disposable guest.

## M2-C · runtime coverage and explicit Windows resources

Exact-title lookup, waits and move/resize passed on the owned window. The verified non-input desktop exercised remapper installation and cleanup without sending input. Public timers progressed with controlled hotkey queue traffic. Added and verified selective file watching and explicit HKCU reads/writes using fresh disposable data and external installed release consumers. Actual input delivery, global hotstrings, clipboard isolation, file dialogs under a synthetic profile, Shell tray interactions, Office and clean-host deployment remain open.

## M2-D · installed IPC, system facts and virtual desktop checks

Added selective local named-pipe messaging, Windows system facts and environment lookup, and supported virtual-desktop metadata. Each passed a standalone installed release fixture on this host. The expanded eleven-module offline test task passed, with a simulated sender for keyboard tests. Added repeatable local compile, startup, working set, timer, window and posted-hotkey measurements. Nim OTR's [virtual desktop wrapper](https://github.com/multiplex55/Nim_OTR/blob/main/util/virtualdesktop.nim) uses the same documented interface. NimAHK kept independent ownership, balanced successful COM initialization and explicit errors.

User requested a pause after this checkpoint. [Pause record](stalls/20261229T220544Z.md).

Resumed from M2-D after persisting the [compilation policy](../AGENTS.md#compilation-and-build-performance-policy). The system-info example ran on this host with a Windows-only PATH. Clean-host deployment and the isolated Windows acceptance gates in the pause record remain pending.

## M2-E · scalar window messages and deployment walkthrough

Added selective application-defined scalar sends and posts for cooperating Windows processes. The example passed assertions against a hidden message-only child from the checkout and again as a standalone release executable built with installed imports. The README's external system information consumer workflow passed for debug and release. See the capability register and validation log for the evidence and limits. The isolated desktop and clean-host gates remain pending. Continue independent work on Phase D gaps and the Phase F acceptance audit while isolation is unavailable.

## M2-F · native input box, pixel tests and troubleshooting

Added a Unicode modal input box. The private non-input fixture verified native result handling and owner restoration. The pixel suite exercises real GDI reads on an owned memory bitmap and is wired into the default test task. Added a pixel example and troubleshooting for focus, clipboard contention, integrity, keyboard layouts, DPI and UI Automation. External installed release consumers established local dialog and GUI behavior and pixel example startup. Pending checks include live screen sampling, interactive input and focus, Shell-dependent dialogs and tray, Office Automation, and clean-host deployment. Continue independent Phase C and D gaps and the remaining Phase F acceptance work while an approved isolated Windows session is unavailable.

## M2-G · UI Automation Value and monitor work areas

Added scoped Value pattern reads and writes with distinct missing, unsupported, protected and read-only results. The owned native fixture covers Unicode and empty values, blocked writes and the existing Invoke behavior. Added a read-only value example mode and a monitor work-area migration recipe. The validation log records the external consumer campaign. The isolated input, Shell, Office and clean-host gates remain pending.

## M2-H · named keyboard chords and structured logging

Added bounded named chord parsing and sending, with left/right modifiers and named keypad keys. All 22 keyboard seam tests passed. The keyboard example parsed a keypad chord without accessing input, and an installed release consumer repeated the parse. Added and verified a structured logger example that filters a debug message. Actual key delivery and keypad identity, isolated Windows acceptance and clean-host deployment remain pending.

## M2-I · bounded screen regions and packet-generation measurements

Added explicit single-monitor region capture with signed screen coordinates. The GDI transfer and image search passed against an owned memory bitmap, and the shared window-capture path passed its installed release fixture. The existing twelve-module offline task passed as a set, and the new image seam test passed separately. Recorded simulated keyboard packet-generation benchmarks. Live screen and DPI validation, global hotstring input and replacement, and the existing isolated Windows and clean-host checks remain open.

## M2-J · acceptance preparation

The clipboard fixture now verifies attachment to its private non-input desktop and has an opt-in benchmark for synthetic reads, writes and sequence-guarded transforms. Both modes require a new private window station, which this host previously denied. Native clipboard validation and timings need an approved Windows session that permits the fixture to create its own station.

The historical wNim inspector linked in release mode using the previously adapted disposable dependency copy. The installed wNim package still has the compiler incompatibility, and the inspector was not launched because startup queries the desktop UI Automation tree.

Global hotstring replacement remains open. The existing application-fed matcher works on committed text. A low-level keyboard hook sees events before application dispatch, and synthetic input targets foreground state that may change after validation. An explicit cooperating-client route can apply an expansion on the document owner thread. Third-party application integration needs separate approval for a supported text-service approach, including registration, compatibility and verification in an isolated input session. [Windows low-level hook behavior](https://learn.microsoft.com/en-us/windows/win32/winmsg/lowlevelkeyboardproc)

## M2-K · standalone verification bundle

Added a builder that compiles five public examples with installed imports outside the checkout and packages them with a destination verifier. The complete bundle passed a local rehearsal with a Windows-only child PATH. The verifier checks hashes before launch, then checks bounded workload outcomes for system information, process lifecycle, single-instance guards, scalar messages and synthetic image matching. An independently confirmed toolchain-free Windows x64 host is still needed to establish clean-host acceptance. The other isolated Windows gates and the global hotstring implementation gap remain open.

## M2-L · input delivery fixture and native inspector build

Prepared the installed release fixture for exact Unicode input to its owned Edit and marked mouse delivery to its owned client area. It verifies a separately named input desktop and checks the target immediately before sending. Usage and rejection of system desktop names passed locally. Actual input delivery is still gated on an approved isolated session. The native inspector also linked in release mode and was left unrun.

## M2-M · classic checkbox states and report inbox example

Added bounded read and write operations for two-state and three-state classic checkboxes. The owned Windows fixture passed checkbox transitions, invalid state and target rejection, and the existing Unicode Edit checks from source and installed release imports. The existing UIA and image consumers passed against the updated fixture. Added and verified a report inbox example that waits for a producer's Unicode rename and rejects stale files. Interactive Windows and clean-host acceptance remain pending.

## M2-N · OS hotkey and remap acceptance preflight

Added an operator-triggered mode to the existing guarded input fixture. The installed release executable built, and both modes rejected the three system desktop names locally. No hotkey was registered and no remapper was installed by these preflights. The full offline non-injecting task passed 13 modules and 60 assertions. The open gates index records which requirements need implementation, an approved isolated host, or a clean deployment target.

## M2-O · explicit file dialog folders and Shell preflight

Added Open and Save APIs that accept an explicit initial filesystem folder. The existing dialog APIs preserve their folder behavior. The installed release fixture rejected malformed folders and a mismatched process profile without opening a picker. Its live mode checks the actual token profile and input desktop before asking the operator to verify initial folder, Unicode paths and cancellation using synthetic files. Actual Open and Save acceptance remains pending on an approved disposable Shell profile.

## M2-P · owned virtual desktop call and tray preflight

The installed release virtual-desktop fixture called the documented move API with its owned window's existing desktop ID and verified the assignment stayed the same. The manual two-desktop mode awaits an approved disposable Shell host. Added a tray fixture that shares the token-profile guard with the file-dialog fixture. Both rejected a mismatched profile before opening Shell UI. Live tray behavior, file pickers, cross-desktop movement and clean-host deployment remain pending.

## M2-Q · Excel acceptance preflight and native COM scalar checks

Added a disposable-profile Excel fixture that uses the same scratch workbook procedure as the public example. The example validates Unicode text and a fractional number in an unsaved workbook, restores event settings and closes the workbook without saving. Installed release runs verified fixture usage, the mismatched-profile rejection, and Dictionary scalar and XML object behavior. Neither local COM registry view had an Excel Application CLSID, so Excel activation and readback remain pending on an approved disposable profile with Excel installed.

## M2-R · committed hotstring edit planning

Added a stateless edit planner that matches a caller-supplied committed prefix and returns the exact UTF-8 suffix and replacement. The public example verifies revision, caret and expected text before applying an edit to a synthetic document. Both public example modes passed from installed release imports. Third-party committed-text sourcing, global delivery and the other isolated acceptance gates remain open.

## M2-S · isolated acceptance bundle

The bundle builder can now package six operator-run fixtures for input, clipboard, file dialogs, tray, Excel and virtual desktops. The local bundle includes a hash manifest and a guide with prerequisites, commands and expected evidence. Hashes and safe preflights passed locally. Live modes still require the independently approved environments listed in the guide. The clean-host standalone workflow remains separate, and third-party hotstring integration remains open.

## M2-T · live screen fixture preflight

Added an operator-run fixture for real pixel reads, pixel search and screen-region capture against a synthetic four-color marker. It checks the approved profile, input desktop and owned foreground window before sampling. The new fixture is the seventh executable in the isolated bundle. Live screen sampling, mixed-DPI behavior and the remaining isolated and clean-host acceptance checks are still pending.

User requested a stop at this checkpoint. [Pause record and kickstart prompt](stalls/20261231T174350Z.md).
