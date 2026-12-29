# Validation log

## 2026-12-29 · M1-A · Windows amd64

Initial PATH probes for nim, nimble and gcc failed. choosenim versions failed loading SSL_library_init. Downloaded official Nim 2.4.4 x64 and mingw64.7z to ignored nimcache/tools. Verified SHA-256 against the official .sha256 files before extraction. Windows tar could not decode LZMA, installed 7-Zip extracted the verified MinGW archive.

```powershell
$env:Path="$PWD\nimcache\tools\nim-2.4.4\bin;$PWD\nimcache\tools\mingw64\bin;$env:Path"
$env:NIMBLE_DIR="$PWD\nimcache\packages"
nim --version
nimble --version
gcc --version
nimble install -y winim parsetoml wNim
```

Nim 2.4.4, Nimble 0.28.1, GCC 11.1.0. Dependency install exited 0 with WinIM 4.0.0, parsetoml 0.7.2 and wNim 1.0.0. The refreshed official index had no nimahk entry. No name reservation or publication.

Initial `nim check --hints:off --errorMax:4` with explicit package paths found invalid Duration uses, a missing UIA lookup, invalid test imports and template substitution errors. The historical inspector failed after 27.247 s in wNim wResizer, with HashSet[None]. The native inspector passed.

Debug builds used `nim c --path:src --hints:off --errorMax:3 --nimcache:nimcache/build-NAME --out:nimcache/NAME.exe FILE` with one --path per installed package. Each row below exited 0. Milliseconds include process overhead and any attached -r run. No concurrent compiler campaigns.

| Target | ms | Exercise |
| --- | ---: | --- |
| test_cli_args | 9026 | Separate nim c -r with nimcache/cli, two passed |
| test_waits | 4583 | -r, three passed |
| test_win_integration | 5017 | -r, two passed, no injection |
| test_window_handles | 9155 | -r, four passed |
| test_window_target_state | 6119 | -r, two passed before temporary directory isolation |
| test_hotkey_setup | 29238 | -r, fake backend passed |
| test_uia | 14529 | Separate hidden run with 15 s guard, exit 0, three passed |
| wait_until | 3566 | Ran separately, true. Debug 304355 bytes. objdump -p showed KERNEL32.dll and msvcrt.dll |
| list_windows | 4350 | Compile only |
| bench_hotpaths | 14054 | Debug run, 50 enumerations averaged 3.030 µs, 100 cached-root calls including first lookup averaged 100.530 µs. Desktop population unknown |
| uia_getting_started | 13676 | Compile only |
| main | 28114 | Compile only |
| inspector_window | 23481 | Compile only |
| OpenRunescape | 14870 | Compile only |
| notepad_button_template | 14946 | Compile only |

Nimble initially failed writing its per-user nimblecache even with NIMBLE_DIR set. With cache access, `nimble check --offline` exited 0.
With the same cache access, `nimble test --offline` exited 0. All 17 checks in seven modules passed, including isolated temporary target persistence.

## M1-B · 2026-12-29

M1-A `nimble install --offline -y` exited 0. A consumer under nimcache imported nimahk and nimahk/windows with explicit installed package and WinIM paths only. `nim c -d:release --hints:off --nimcache:consumer-cache consumer.nim` plus those paths exited 0 in 4971 ms clean and 2767 ms incremental. Execution exited 0. Size 263568 bytes. objdump -p listed KERNEL32.dll and msvcrt.dll. This is a local smoke test.

M1-B used the debug command above with --path:src and installed dependency paths excluding the installed nimahk copy. Final runs exited 0. tests/test_timers.nim -r passed five checks in 4233 ms including build. examples/timers.nim built in 3572 ms and ran with output 3. tests/test_hotkey_setup.nim -r passed in 23772 ms including build. The complete suite last ran on M1-A.

## M1-B · installed timer consumer

Verified Nim 2.4.4, Nimble 0.28.1, and MinGW GCC 11.1.0 using the documented process-local paths. The first nimble install --offline -y exited 1 in 205 ms because Nimble could not write its per-user script cache. With cache access the same command exited 0 in 2821 ms. Copied examples/timers.nim to a fresh directory under TEMP and ran nim c -r --hints:off --nimcache:cache --out:consumer.exe with only the installed nimahk-0.1.0-3cc242e560511d5f8fa9b4741104192ca5e1e970 package on the explicit import path. It exited 0 in 4876 ms and printed 3.

The required nimble test --offline task exited 0 in 73564 ms with the same toolchain and cache access. All eight default modules ran. The full local log is nimcache/m1b-offline-test.log.

## M1-C · compatibility isolation and fixture lifecycle

With installed dependencies on explicit paths, nim check --hints:off --errorMax:1 nimcache/wnim_resizer_probe.nim containing only import wNim/wResizer failed (exit 1, 9622 ms) at wResizer.nim:178 with HashSet[None]. In an ignored copy of wNim 1.0.0 only, replacing self.mObjects = initHashSet[wResizable]() with sets.init(self.mObjects) made the same check pass (exit 0, 10200 ms). The check of src/features/uia/uia_inspector.nim against that copy also passed (exit 0, 44045 ms). Installed dependencies and the legacy inspector were untouched. The adapted wNim copy has static evidence only.

With the installed WinIM path, nim check --hints:off --errorMax:3 --path:src src/nimahk/clipboard.nim exited 0 in 2229 ms. The fixture and harness compiled via nim c with separate output and cache paths (exit 0, 4610 ms and 4844 ms respectively). nim c -r for examples/clipboard.nim printed usage with no arguments (exit 0, 4722 ms). Running nimcache/check-native.exe against the coordinator-owned nimcache/native-fixture.exe verified readiness, PID-owned Unicode edit control and WM_CLOSE shutdown (exit 0, 378 ms). This run did not focus the window, inject input or touch the clipboard.

The M1-C nimble install --offline -y exited 0 in 1707 ms. A fresh TEMP consumer compiled and ran the clipboard example with nim c -r --hints:off --nimcache:cache --out:consumer.exe and explicit installed NimAHK and WinIM paths only. It printed usage without opening the clipboard (exit 0, 4725 ms).

The isolated clipboard harness built with nim c --hints:off --errorMax:4 --path:src and the installed WinIM path (exit 0, 5227 ms). nimcache/check-clipboard.exe exited 1 in 95 ms under the sandbox and 19 ms under the desktop account. CreateWindowStationW returned Access is denied before any clipboard access. Native clipboard behavior remains pending on a host or disposable session that permits a private station.

## M1-D · keyboard, hotkey, window and process checks

With --path:src and the installed WinIM path, nim c -r for examples/keyboard.nim (no arguments) exited 0 in 6581 ms and tests/test_keyboard.nim exited 0 in 6917 ms with six preflight cases. Keyboard delivery and partial native SendInput cleanup remain pending.

The hotkeys and windows examples compiled and ran their default usage paths (exit 0 in 5169 ms and 5061 ms). The extended window fixture harness compiled (exit 0, 3167 ms) and verified the disposable window's class and PID lookup, visibility and topmost transitions, owned Unicode control, and shutdown (exit 0, 147 ms).

The hotkey registration harness compiled (exit 0, 4949 ms). nimcache/check-hotkeys.exe --verify-registration reserved the fixture chord briefly, verified conflict rejection, explicit removal, stale tokens, and cleanup (exit 0, 86 ms). No input was sent. OS-triggered callback delivery remains pending.

The process example compiled (exit 0, 4888 ms). nimcache/processes-example.exe --self-test verified native snapshots, Unicode and quoted arguments, bounded wait, and termination of its own child with full exit status (exit 0, 172 ms). The first windows and process compiles found a SetWindowPos flag type mismatch and missing Toolhelp declarations respectively. Both were corrected before the successful builds.

The default non-injecting tests/test_win_integration.nim passed both cases (exit 0, 5413 ms). The controlled hotkey queue harness was compiled with -d:nimahkHotkeyTestSeam. Its first run reached the quit-preservation assertion and failed while retrieving WM_QUIT with a restricted filter. The revised fixture drained the disposable owner queue with bounded unfiltered peeks and still required the original quit code. The unchanged production poll passed registration and all queue assertions (build exit 0, 3019 ms, run exit 0, 124 ms). This is posted-message dispatch evidence, with OS-triggered delivery still pending.

M1-D nimble install --offline -y exited 0 in 1723 ms. An external release consumer using only installed NimAHK and WinIM paths compiled and ran in 5597 ms with exit 0. It imported clipboard, hotkeys, keyboard, processes and windows and exercised non-mutating calls. The first consumer compile needed std/times imported for its Duration accessor. The 278550-byte executable's static import table listed KERNEL32.dll and msvcrt.dll. No clean-host deployment acceptance was attempted.

## M1-E · application lifecycle, clipboard and keyboard recovery

The lifecycle example compiled with nim c --path:src and installed WinIM (exit 0, 4725 ms). nimcache/lifecycle-example.exe --self-test verified session-local instance exclusion and release across a disposable parent and child (exit 0, 166 ms).

The clipboard example compiled and printed usage with no arguments (exit 0, 3295 ms). The expanded private clipboard harness compiled (exit 0, 3285 ms). Its native checks remain pending because the M1-C station creation probe failed under both available accounts.

The keyboard suite was compiled with -d:nimahkKeyboardTestSeam, which replaces the native send and key-state calls. After correcting reply sequence type inference, the build and all eleven tests passed (exit 0, 5991 ms). Evidence includes surrogate packet ordering, partial chord release order, failed cleanup reporting and odd Unicode sends. No real input was sent.

The first mouse example build succeeded but its default cursor read failed in the sandbox with GetCursorPos access denied. The revised example prints usage by default (nim c -r, exit 0, 4134 ms) and supports an explicit --position read. The read passed under the desktop account with coordinates suppressed (exit 0, 15 ms). The extended native window harness compiled (exit 0, 4159 ms) and verified screen, window and client mapping, signed offsets, round trips and checked overflow on its owned window/control (exit 0, 179 ms). It did not move the mouse or inject input.

## M1-F · contextual hotkeys, opacity and clipboard transactions

The contextual hotkey example compiled and ran its usage path (exit 0, 4600 ms). The -d:nimahkHotkeyTestSeam fixture built in 4751 ms and passed in 131 ms. It verified inactive chord availability, activation conflict and retry, predicate rechecks at controlled dispatch, same-chord handover, stale-message rejection and cleanup. The fixture did not inject input.

The opacity fixture initially compiled and failed on its assumption that a query with all optional output pointers nil must fail. The revised check compares actual extended style and meaningful attribute outputs before and after the rejected operation. It built in 4249 ms and passed in 171 ms, verifying opacity restoration and color-key preservation on its own window.

The extended clipboard transaction harness compiled in 4307 ms with exit 0. Its native checks remain pending under the same private station permission failure recorded for M1-C.

The transaction example compiled and printed usage without touching the clipboard (exit 0, 4320 ms). M1-F nimble install --offline -y passed (exit 0, 1735 ms). A release consumer outside the checkout used explicit installed NimAHK and WinIM paths and verified all seven selective imports (exit 0, 5659 ms). Its first compile used object-constructor syntax for the MousePoint tuple and was corrected in the consumer. The executable was 279299 bytes with KERNEL32.dll and msvcrt.dll in its static import table. A clean-host run remains pending.

## M1-G · input timing, hotstrings and remapping

The hotstring matcher suite passed all eight cases via nim c -r --path:src (exit 0, 4856 ms). The example used application-provided text and demonstrated a proposed expansion (exit 0, 3901 ms). Global text sourcing and delivery were outside this check.

The keyboard timing suite passed all 18 cases under -d:nimahkKeyboardTestSeam (exit 0, 6860 ms). Its example compiled and ran the usage-only path (exit 0, 4528 ms). The remap example passed its usage-only path after startup sampling and destination release ownership corrections (exit 0, 3589 ms). No hook was installed and no input was injected. Hook dispatch, hold and repeat delivery remain pending on a disposable interactive desktop.

The original wNim 1.0.0 scratch import also failed under nim c --compileOnly --hints:off --errorMax:1 (exit 1, 10123 ms) with the same HashSet[None] error. This rules out a failure specific to nim check. The isolated source adaptation and installed dependency constraints described above are unchanged.

Follow-up installed-package verification used a git archive of M1-G commit 0e94646, isolated from subsequent changes. nimble install --offline -y exited 0 in 3346 ms. External release builds and default invocations for hotstrings, remap and keyboard used installed paths and separate caches (exit 0 in 4209 ms, 5635 ms and 5705 ms respectively). No hook or real input ran.

## M2-A · public controls, UI Automation, dialogs and monitor geometry

The controls, scoped UIA selector, monitor and dialog examples compiled and ran their usage paths (exit 0 in 5135 ms, 6914 ms, 5466 ms and 5235 ms respectively). Pixel search passed nim check in 2600 ms. The monitor build initially found a naming collision with the native structure, and the dialog build initially found missing explicit return expressions. Both were corrected.

The owned Win32 fixture harness built in 5595 ms and ran in 230 ms with exit 0. It used nimahk/controls to find Edit 101, read empty text, write and read back a Unicode sample including a non-BMP character, clear the control, and verify it empty. The scoped UIA fixture harness built in 6891 ms and ran in 308 ms with exit 0. A separate read-only monitor probe verified nonempty enumeration, combined bounds, primary and nearest lookup (exit 0, 4565 ms). No user desktop pixels were sampled, no dialogs were opened, and no synthetic input was sent.

The revised native fixture added Button 201 and rebuilt at the stable path (exit 0, 4107 ms). The existing window and Edit lifecycle harness passed against it (exit 0, 360 ms). The extended UIA harness built in 6512 ms and passed in 2388 ms, including unsupported and missing matches, an accepted Invoke request, and an exact change to the owned Edit via Button 201.

M2-A nimble install --offline -y exited 0 in 1750 ms. The same public API harness, copied outside the checkout and built with -d:release and only explicit installed NimAHK and WinIM paths, compiled in 7596 ms and passed the owned fixture in 287 ms. The 357040-byte executable's static import table listed KERNEL32.dll and msvcrt.dll. Clean-host execution, modal dialogs and user-input delivery remain pending.

A read-only isolation inventory found VirtualBox 7.1.6 installed. The desktop account inventory returned one registered guest and no running guests. The guest was inaccessible and no guest was opened or started. WindowsSandbox.exe was absent from System32. This does not provide an isolated interactive session or a clean-host deployment fixture.

## M2-B · GUI, screen image, isolated dialog, tray and COM

The five synthetic image tests passed (exit 0, 8353 ms) and the synthetic public example found the expected signed match (exit 0, 5318 ms). The stable native window fixture and capture harness built in 4264 ms and 5347 ms respectively. The public image capture harness checked four known RGB pixels and an exact template against its owned HWND (exit 0, 365 ms). It did not read the user screen.

The owned GUI harness verified Unicode state, typed control callbacks and cleanup (exit 0, 5540 ms). The GUI example ran its usage-only path (exit 0, 5203 ms). The MessageBox harness first encountered an empty desktop enumeration before its child created windows. The revised bounded loop treats an enumeration with no windows and no error as not ready. Its rebuild exited 0 in 5459 ms and the Yes and Cancel checks passed on a verified private non-input desktop (exit 0, 169 ms). No input desktop switch occurred. File dialogs remain pending.

The corrected tray example compiled and ran its usage path (exit 0, 5761 ms). Explorer registration, notifications and menus remain pending on an isolated desktop. The COM Dictionary harness compiled and verified properties, methods, Unicode and cleanup (exit 0, 5925 ms), and the optional in-memory XML check verified object results and release (exit 0, 24 ms). The Office example ran usage only (exit 0, 6171 ms).

M2-B nimble install --offline -y exited 0 in 1944 ms. An external release COM fixture compiled using installed paths only (exit 0, 6335 ms) and reran both native checks (exit 0, 83 ms). The 311046-byte executable listed KERNEL32.dll and msvcrt.dll in the static import table. No Office or clean-host run was attempted.

## M2-C · functional acceptance for geometry, remap and timers

The extended native window harness built in 3441 ms and passed in 157 ms. It verified exact-title lookup, bounded waits, and native move/resize against its hidden PID-owned target while preserving the existing Edit, opacity and coordinate assertions.

The remap harness built in 4631 ms and passed in 82 ms. It checked actual hook installation, duplicate rejection, repeated close and reopening on a verified private non-input desktop. It generated no input. Hook-triggered delivery and source/destination behavior remain pending.

The combined timer/hotkey harness built with -d:nimahkHotkeyTestSeam in 5520 ms and passed in 258 ms. It verified public timer progress, cancellation and exact posted callback count under sustained bounded queue traffic. It did not generate OS hotkey input.

File-dialog cancellation was left pending. Common Item Dialog can choose a persisted folder under the existing Shell profile, which is shared even on a new desktop. No file dialog was opened. The previously verified private MessageBox case is unaffected. A disposable profile or guest with synthetic folders is needed for a safe file-dialog run.

Filewatch and registry fixtures compiled in 5202 ms and 5057 ms. Their usage-only examples compiled in 4991 ms and 4421 ms, then printed usage. The filewatch fixture verified recursive Unicode create, modify, rename and delete, timeout and close (exit 0, 115 ms). The first volatile registry run was denied opening the fixture parent under the sandbox. With the desktop account the fixture verified Unicode REG_SZ, full DWORD, absent and empty default values and exact ephemeral cleanup (exit 0, 16 ms). It did not inspect unrelated keys.

M2-C nimble install --offline -y exited 0 in 1753 ms. Both standalone release fixtures were rebuilt in a fresh TEMP directory using installed-only imports. Filewatch build and run exited 0 in 5802 ms and 137 ms. Registry build and run exited 0 in 5066 ms and 92 ms. Clean-host deployment remains pending.

## M2-D · local IPC, system facts, virtual desktops and benchmark baseline

The default nimble test --offline task now includes all eight prior modules plus hotstrings, images and the seam-only keyboard suite. It exited 0 in 98344 ms with the documented compiler and per-user cache access. The full local log is nimcache/m2d-offline-test.log.

Native IPC built in 5662 ms and ran in 136 ms, verifying endpoint exclusivity, a bounded timeout, early sender exit with the queued message intact, and close/reopen. Native system facts and child-only Unicode environment lookup built in 5706 ms and ran in 87 ms. The virtual desktop query fixture compiled in 6339 ms. The sandbox run failed with GetWindowDesktopId HRESULT 0x80070005 (191 ms). The desktop-account run queried only the owned fixture and passed (115 ms). No desktop switch or move was performed. All three examples compiled and ran their safe default paths.

M2-D nimble install --offline -y exited 0 in 1922 ms. Release fixture builds outside the checkout used explicit installed NimAHK and WinIM paths. IPC, system facts and virtual desktops built in 5935, 5773 and 6667 ms, and passed in 68, 129 and 179 ms respectively. An initial IPC invocation omitted the opt-in flag due to the wrapper's argument handling and printed usage before the corrected run. Clean-host deployment remains pending.

The Windows x64 release benchmark built in 7790 ms with a fresh cache and in 3480 ms incrementally. Its 440421-byte executable reported eleven samples after three warmups. With one owned fixture window visible, medians were 4018 ns for window enumeration, 148 ns for a due cooperative timer tick, 4868 ns for controlled posted-hotkey dispatch, and 8.452 ms for owned self-child launch through exit. The child showed zero measured CPU ticks across three roughly 250 ms idle samples and working set 4427776–4452352 bytes. The initial empty-desktop run is not representative of populated enumeration. These are local baselines, with actual input, clipboard and OS-triggered hotkey latency unmeasured.
