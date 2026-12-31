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

## One-shot Windows compilation benchmark

Measured complete `nim c` invocations on eight logical processors using Nim 2.4.4, Windows amd64, ORC, default debug optimization and `-d:release` for release. GCC 11.1.0 and GNU ld 2.36.1 are the repository baseline. Clang 23.1.7 targeted MinGW with `--cc:clang --passC:--target=x86_64-w64-windows-gnu --passL:--target=x86_64-w64-windows-gnu`. Its default driver and explicit `-fuse-ld=lld` both resolved to LLD, so they count as one backend. Nimble 0.28.1 reported its version and a sandbox write error for its per-user metadata. The timed runs used explicit WinIM 4.0.0 and parsetoml 0.7.2 paths. The installed ccache 4.3 was outside the compiler invocation.

Times are median seconds for three serial invocations per cell, with `--parallelBuild:0`. Cold means an empty Nim cache for that target and profile, with ordinary OS file caching. The small workload was `examples/systeminfo.nim`. The larger workload was `tests/test_hotkey_setup.nim`, which imports the TOML runner and uses a simulated hotkey backend. Each change was made in a disposable source copy. The small edit added a runtime marker to the entry point. The shared edit added a marker to the common WinIM lean import, then a separate build restored the original before the entry-point edit.

| Backend and target | Cold debug | Warm | Small edit | Shared edit | Cold release | Release edit | Test compilation |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| GCC · example | 4.62 | 2.93 | 3.26 | 4.09 | 5.35 | 3.18 | — |
| Clang + LLD · example | 3.84 | 2.89 | 3.17 | 3.50 | 4.34 | 3.08 | — |
| GCC · test | 28.00 | 21.70 | 22.34 | 23.14 | — | — | 28.00 |
| Clang + LLD · test | 24.70 | 21.93 | 21.92 | 22.54 | — | — | 24.70 |

Clang shortened cold builds by 12–19% and the small example's shared-module rebuild by 15%. Its ordinary small edits were 2–3% faster. Warm builds were within 1.4% in either direction. Both backends compiled and launched the example and passed the existing hotkey setup test. Debug and release example binaries printed the entry-point marker after recompilation, and both debug workloads reflected the shared-module edit. The caches were disjoint by backend, profile, target, mode and trial, with independent C object and link commands. Warm invocations rewrote the executable even when object files were reused.

| GCC C compile workers | Cold test | Small test rebuild |
| --- | ---: | ---: |
| 1 | 39.60 | 21.63 |
| 2 | 31.52 | 22.81 |
| 4 | 29.01 | 21.69 |
| Automatic | 27.80 | 22.27 |

Four workers came within 1.21 seconds of automatic on the median cold test build. Use two workers for concurrent incremental development, where the frontend dominates elapsed time, and automatic for a dedicated cold build. Four workers are a useful middle ground for occasional cold builds during concurrent work.

The focused Zig 0.17.1 comparison used `zig cc -target x86_64-windows-gnu` with isolated Nim and Zig caches. Its larger test built cold in 94.47 s, warm in 22.65 s and after an entry-point edit in 23.18 s. The cold run included first-use Zig runtime compilation. The test passed. Clang + LLD was faster in each measured case, and Zig did not improve rebuilds.

Nim 2.4.4's experimental `--ic:on` produced these debug timings. The example figures are medians of three runs. The larger test values are one cold run and spot measurements from separate automatic and four-worker runs. The shared edit followed an entry-point edit in the initial run. Follow-up edits at four workers were measured independently with restoration checks.

| GCC with `--ic:on` | Cold | Warm | Entry edit | Leaf edit | Shared edit |
| --- | ---: | ---: | ---: | ---: | ---: |
| Example, automatic | 32.36 | 0.52 | 2.05 | — | 3.89 |
| Test, automatic | 95.76 | 1.00 | 5.23 | — | 6.16 |
| Test, four workers | — | 0.82 | 5.12 | 5.56 | 5.31 |

Warm IC runs left the executable timestamp intact. The larger test passed and all three edit markers appeared. Restoring the entry point and the CLI argument leaf removed their markers. Restoring WinIM lean returned exit 0 but left the removed marker in generated C and in the executable. The restored source had the same SHA-256 as the installed source. Keep experimental IC disabled for routine builds on this toolchain.

`nim check` on the original test took 22.55 and 22.34 s. Spot runs took 23.82 s with `nim c --compileOnly:on`, 23.79 s with `--noLinking:on`, and 23.67 s with a normal unchanged build. That normal invocation queued zero C compilations in its build JSON. Replaying its GCC link command took 0.43 s. Nim's normal C backend skips cached object compilations and then invokes the linker unconditionally. `nim check` safely skips object generation and linking for semantic-only validation. The measurements place most of the cost in frontend work, with code generation and cache validation too close to run-to-run variance to isolate. The compile-time VM profiler's largest reported inclusive entries were 0.14 and 0.13 CPU seconds in WinIM helpers. That profile measures VM execution and cannot attribute all expansion-related semantic work.

Standalone `nim check` probes took 3.86 s for WinIM lean and 8.90 s for full WinIM. Switching the legacy Windows process backend to lean plus Toolhelp32 in the disposable tree reduced the larger test's semantic check to 20.42 s. That change alone still took 22.88 s for a warm build and 22.98 s after a small edit. The larger opportunity was to gate runner-only imports and startup code behind the existing `isMainModule` boundary so the simulated-backend test can import hotkey registration without compiling the Windows backend and UIA plugin.

Both import changes were applied. With GCC, ordinary object caching and two C workers, the larger test compiled cold in 9.12 s, warmed to a 3.70 s median and picked up entry-point edits in a 4.03 s median. This reduced warm time by 83% and routine edit time by 82% versus the original GCC baseline. The test passed, including three edit-and-restore cycles that checked runtime markers in both directions. `nim check` took 2.90 and 2.88 s on the optimized test. The standalone runner compiled in 30.76 s and exited successfully with a missing disposable config path. Runner startup with a real configuration was outside this check.

A disposable module importing the existing hotkey setup, CLI argument and wait suites ran all six cases in one executable. Its warm build took 3.78 s versus 8.58 s in total for the three separately cached binaries. This works for the sampled suites because their tests run at module initialization. The regular Nimble task still uses separate binaries, including the keyboard executable that needs its own seam define.

From the repository root, the following reuses the verified local GCC debug cache. The dependency paths match the packages used in this benchmark.

```powershell
$winim = (Get-ChildItem nimcache/packages/pkgs2/winim-4.0.0-* -Directory).FullName
$toml = (Get-ChildItem nimcache/packages/pkgs2/parsetoml-0.7.2-* -Directory).FullName
$cache = 'nimcache/dev/nim244-gcc-orc-debug-hotkey-setup'
nim c --cc:gcc --mm:orc --ic:off --parallelBuild:2 "--path:$winim" "--path:$toml" "--nimcache:$cache" "--out:$cache/bench.exe" tests/test_hotkey_setup.nim
& "$cache/bench.exe"
```

Use `nim check --path:src "--path:$winim" "--path:$toml" tests/test_hotkey_setup.nim` for semantic-only feedback. Use `--parallelBuild:0` for the original automatic worker policy, or run the existing `nimble test --offline` task with its default settings. The repository still defaults to GCC. Give concurrent builds their own output and cache directories. Use separate directories for each backend, product, debug/release profile and incompatible configuration such as memory manager or test seam flags. Keep the caches between sessions.

The Windows defaults now live in `nim.cfg`. On Nim 2.4.4 with GCC 11.1.0, `nimble runner --offline` exited 0 with a sampled peak of two GCC compiler processes. It used the persistent runner cache and kept the existing `nimcache/main.exe` output. Nimble required access to its per-user NimScript cache after the sandbox denied its write. The first targeted hotkey build under the new project config refreshed its objects. The next `nim c -r` reused all 41 objects and passed the test. A separate `nim c --parallelBuild:0` build of `examples/systeminfo.nim` exited 0 with a sampled peak of six GCC compiler processes.

For M2-D deployment follow-up, `objdump -p` on that system-info executable listed only `KERNEL32.dll` and `msvcrt.dll` as static imports. The example exited 0 from the Windows directory with a process-local PATH restricted to Windows directories. This verifies local startup without the toolchain on PATH. Clean-host execution remains pending.

## M2-E · scalar window messages and external consumers

Resumed on clean main at `788047f94bfb8325c746bb6b9ae88eb63e5401f9`, two build-performance commits after the supplied M2-D checkpoint. The configured GitHub push URL returned the same main SHA via `git ls-remote --exit-code` with network access. All 19 specialist TOML files parsed with GPT-6.2 Sol Low and default tier. The startup smoke test was reused because the configuration was unchanged.

On Nim 2.4.4 x64, Nimble 0.28.1 and GCC 11.1.0, the following source checks used the existing offline WinIM 4.0.0 package path for `$winim`. All commands exited 0.

| Command | Elapsed |
| --- | ---: |
| `nim check --path:src "--path:$winim" src/nimahk/messages.nim` | 3518 ms |
| `nim c --path:src "--path:$winim" --nimcache:nimcache/m2e-messages-debug --out:nimcache/m2e-messages.exe examples/messages.nim` | 8479 ms |
| `nimcache/m2e-messages.exe --verify` | 359 ms |
| `nimble install --offline -y`, with the existing local `NIMBLE_DIR` and per-user script cache access | 2463 ms |

The native example verified rejected null and broadcast targets, out-of-range IDs and invalid durations, full-width scalar and zero replies, an explicit timeout from a deliberately delayed handler, and exact posted payload delivery by child exit. It targeted only its message-only child after checking the PID, class and title. It generated no keyboard or mouse input. The same-process send guard was inspected statically.

In a fresh TEMP directory, copied `examples/messages.nim` and `examples/systeminfo.nim` built with installed NimAHK and WinIM paths only. Used `nim c --cc:gcc --parallelBuild:2 --ic:off "--path:$nimahk" "--path:$winim"` with a separate `--nimcache` and `--out` for each target and `-d:release` for release. Each build and run exited 0. The runs used a process-local PATH restricted to Windows directories.

| External consumer | Build | Run |
| --- | ---: | ---: |
| Release `messages.exe --verify` | 6824 ms | 284 ms |
| Debug `systeminfo-debug.exe` | 5089 ms | 87 ms |
| Release `systeminfo.exe` | 5479 ms | 88 ms |

`objdump -p` listed `KERNEL32.dll` and `msvcrt.dll` as static imports for the 324602-byte release message executable and the 259008-byte release system information executable. The message executable also exercised dynamically loaded Windows APIs. These are local deployment checks. Clean-host execution and the isolated desktop gates remain pending.

## M2-F · input box, memory bitmap tests and installed fixture coverage

Resumed from clean main at `89d1b57`. Targeted checks used Nim 2.4.4 and WinIM 4.0.0. The checkout's ordinary GCC defaults applied. The dialogue fixture's first compile exited 1 in 5636 ms because its new button IDs were inferred as `int` instead of `int32`. Corrected the harness IDs and reran. The initial pixel seam run passed in 6860 ms with an unused import warning, which was resolved before the final run.

| Command | Exit | Elapsed |
| --- | ---: | ---: |
| `nim c --hints:off --path:src "--path:$winim" --nimcache:nimcache/m2f-dialogs-debug --out:nimcache/m2f-dialogs.exe tests/fixtures/check_dialogs.nim` | 0 | 8830 ms |
| `nimcache/m2f-dialogs.exe --verify-private-dialog` | 0 | 428 ms |
| `nim c -r --hints:off -d:nimahkPixelTestSeam --path:src "--path:$winim" --nimcache:nimcache/test_pixels_seam --out:nimcache/test_pixels_seam.exe tests/test_pixels.nim` | 0 | 7207 ms |
| `nim c -r --path:src "--path:$winim" --nimcache:nimcache/m2f-pixels-example --out:nimcache/m2f-pixels-example.exe examples/pixels.nim` | 0 | 6276 ms |
| `nimble install --offline -y`, with local `NIMBLE_DIR` and per-user script cache access | 0 | 3313 ms |

The dialog fixture handled MessageBox Yes and Cancel, accepted synthetic Unicode and empty input-box prefill, handled Cancel and close, rejected invalid prefill, and verified owner enabled-state restoration on a private non-input desktop. The 4096-unit boundary, actual typing, focus and layout were outside this check. The two pixel tests used a 2×2 owned memory bitmap and a compile-defined test seam that prevents opening the screen DC. They verified signed coordinates, RGB decode, unavailable samples, row-major order, tolerance and invalid region rejection. The new pixel suite is wired into `nimble test`. The exact added test compiled and ran independently. A full Nimble suite rerun was outside this checkpoint.

Built the following consumers in fresh TEMP directories with `nim c --hints:off -d:release --cc:gcc --parallelBuild:2 --ic:off "--path:$nimahk" "--path:$winim" "--nimcache:cache/$target" "--out:$target.exe" "$target.nim"` and installed-only dependency paths. Each compilation and run exited 0. The runs used a Windows-only PATH. An old package-directory probe lacked `dialogs.nim`, while the selected installed package supplied the new `inputBox` used by the release fixture.

| Release consumer | Build | Run | Scope |
| --- | ---: | ---: | --- |
| `check_gui.exe` | 6821 ms | 139 ms | Hidden owned controls, typed callbacks and cleanup |
| `check_dialogs.exe --verify-private-dialog` before changes | 9776 ms | 216 ms | Existing MessageBox Yes and Cancel |
| `check_dialogs.exe --verify-private-dialog` after changes | 9587 ms | 386 ms | Full private dialog fixture including input box |
| `dialogs.exe` | 9018 ms | 112 ms | Usage only |
| `pixels.exe` | 5915 ms | 188 ms | Usage only |

Live screen sampling, input-desktop focus and typing, file dialog acceptance, and clean-host deployment remain pending.

## M2-G · Value pattern and external owned-fixture checks

Resumed from clean main at `b1bd2ea`. Checkout builds used `nim c --hints:off --path:src "--path:$winim"` with separate persistent caches and outputs. The `native_window.nim` build refreshed `nimcache/native-fixture.exe` in 5576 ms. `check_uia_selectors.nim` built in 9277 ms and passed against that executable in 6845 ms. `examples/uia_selectors.nim` built in 7482 ms and its usage path ran in 91 ms. Each command exited 0.

After tightening the Value write success check to require `S_OK`, `nimble install --offline -y` with local `NIMBLE_DIR` and per-user script cache access exited 0 in 1819 ms. The external consumers were built in fresh TEMP directories using only installed NimAHK and WinIM paths with `nim c --hints:off -d:release --cc:gcc --parallelBuild:2 --ic:off "--path:$nimahk" "--path:$winim"` and per-target `--nimcache` and `--out`. All results in the table exited 0. Runs used a Windows-only PATH. The monitor consumer used the M2-F install.

| External command | Build | Run | Verified scope |
| --- | ---: | ---: | --- |
| `monitors.exe --list` | 6327 ms | 92 ms | Monitor bounds and work area |
| `check_uia_selectors.exe <native-fixture.exe>` | 10063 ms | 6594 ms | Owned selectors and Invoke, Unicode and empty Value reads/writes, missing/unsupported results, read-only value preservation and password refusal |
| `check_native_window.exe <native-fixture.exe>` | 4036 ms | 188 ms | Owned classic Edit lookup and Unicode round-trip, geometry, coordinate mapping, window state and cleanup |
| `check_window_images.exe <native-fixture.exe>` | 7107 ms | 131 ms | Owned client capture, four marker pixels and template matching |

The first external classic-control regression built in 8323 ms and exited 1 in 147 ms. It used the newly assigned read-only control ID as its missing ID. The rerun used an unused ID and preserved the missing-target assertion. The campaign used synthetic data and generated no desktop input. Actual interactive input and focus, inspector interactions, live screen sampling, and clean-host deployment remain pending.

## M2-H · named keyboard chords and structured logging

Resumed from clean main at `c64f1dd`. Targeted commands used Nim 2.4.4, GCC 11.1.0 and WinIM 4.0.0. All commands in the table exited 0.

| Command | Elapsed |
| --- | ---: |
| `nim c -r --hints:off -d:nimahkKeyboardTestSeam --path:src "--path:$winim" --nimcache:nimcache/test_keyboard_seam --out:nimcache/test_keyboard_seam.exe tests/test_keyboard.nim` | 9299 ms |
| `nim c --hints:off --path:src "--path:$winim" --nimcache:nimcache/m2h-keyboard-example --out:nimcache/m2h-keyboard-example.exe examples/keyboard.nim` | 5823 ms |
| `nimcache/m2h-keyboard-example.exe --parse-chord Ctrl+Alt+NumpadEnter` | 144 ms |
| `nimble install --offline -y`, with local `NIMBLE_DIR` and per-user script cache access | 1873 ms |

The 22 keyboard tests used simulated input, state and timing. The four new cases assert named modifier order, extended keypad Enter, keypad and right modifiers, invalid-notation rejection without events, and literal plus delivery as Unicode packets.

In separate fresh TEMP directories, compiled `examples/logging.nim` and `examples/keyboard.nim` with `nim c --hints:off -d:release --cc:gcc --parallelBuild:2 --ic:off "--path:$package" --nimcache:cache` and the appropriate `--out` and source file. The keyboard build also used `"--path:$winim"`. Only installed dependency paths were supplied. Each executable ran with a Windows-only PATH. The logging example used the M2-G install, built in 6134 ms and ran in 108 ms. PowerShell asserted exactly one JSON record, timestamp presence, level, message and both synthetic field values. The keyboard example used the updated install, built in 6460 ms and ran `--parse-chord Ctrl+Alt+NumpadEnter` in 103 ms, reporting three keys. All builds and runs exited 0.

The named sender's actual input delivery and keypad identity remain pending on an isolated input desktop. Clean-host deployment remains pending.

## M2-I · region capture and simulated packet-generation baseline

Resumed from clean main at `d270966`. `nimble test --offline` ran with the existing local `NIMBLE_DIR` and per-user script cache access, exiting 0 in 90519 ms. The existing 12 modules ran 59 assertions with the keyboard and pixel seams. The full command output is in `nimcache/m2i-offline-test.log`. This task ran before adding the screen-region seam to its manifest. The exact newly added build and run were verified separately below.

The checkout builds used `nim c --hints:off --path:src "--path:$winim"`, with WinIM 4.0.0. Each command exited 0.

| Source and added flags | Output | Build | Run |
| --- | --- | ---: | ---: |
| `tests/test_screen_image.nim -d:nimahkImageTestSeam` | `nimcache/test_screen_image_seam.exe` | 6404 ms | 219 ms |
| `examples/images.nim` | `nimcache/m2i-images-example.exe` | 5724 ms | 156 ms |
| `benchmarks/keyboard_packets.nim -d:release -d:nimahkKeyboardTestSeam` | `nimcache/m2i-keyboard-bench.exe` | 6167 ms | 649 ms |

The image fixture verifies a native GDI transfer of an owned memory bitmap, with a nonzero source offset, signed destination origin, RGB and row orientation, a composed template match, and invalid size and coordinate rejection. The capture example ran its synthetic default path. Neither used the live screen.

The release keyboard benchmark used a counting sender to verify packet call totals and signatures on every batch. It used 3 warmups and 11 measured batches of 10,000 operations each. These local figures include the simulated sender's validation overhead. They do not measure `SendInput`, OS hotkey dispatch, or clipboard operations.

| Operation | Packets/op | Minimum ns/op | Median ns/op | Maximum ns/op |
| --- | ---: | ---: | ---: | ---: |
| Typed keypad chord | 6 | 98 | 98 | 158 |
| Named keypad chord including parsing | 6 | 994 | 1042 | 1374 |
| Unicode text packets | 8 | 217 | 218 | 251 |

`nimble install --offline -y` exited 0 in 3208 ms with local package storage and per-user script cache access. In a fresh TEMP directory, built `check_window_images.nim` and `images.nim` with `nim c --hints:off -d:release --cc:gcc --parallelBuild:2 --ic:off "--path:$package" "--path:$winim"` with installed-only imports and separate cache and output paths. The owned-window regression built in 7075 ms and passed in 135 ms, checking all four RGB markers and the template match. The example built in 6478 ms and repeated its synthetic match in 108 ms. Each exited 0 with a Windows-only PATH at runtime. Live screen acquisition, mixed-DPI behavior and clean-host deployment remain unverified.

## M2-J · clipboard benchmark and legacy inspector build

Resumed from clean main at `08d42e8`. Reused the ignored wNim 1.0.0 compatibility copy. The one-line adjustment in `wnim/private/wResizer.nim` changes `self.mObjects = initHashSet[wResizable]()` to `sets.init(self.mObjects)`. The installed version was untouched.

```powershell
$compat = (Resolve-Path nimcache/wnim-compat-a214e8ee-aa10-435e-80e6-100333ac0cbc).Path
$deps = @(Get-ChildItem nimcache/packages/pkgs2 -Directory |
  Where-Object Name -match '^(winim-4\.0\.0|parsetoml-0\.7\.2|npeg-1\.3\.0|memlib-1\.3\.0)-' |
  ForEach-Object { "--path:$($_.FullName)" })
nim c -d:release --hints:off --path:src "--path:$compat" @deps --nimcache:nimcache/m2j-legacy-wnim-release --out:nimcache/m2j-legacy-wnim-release.exe src/features/uia/uia_inspector.nim
```

The inspector release build exited 0 in 66390 ms under Nim 2.4.4 and GCC 11.1.0. Startup queries the desktop UI Automation tree and then opens the inspector, so the executable was left unrun. Stock wNim compatibility and interactive behavior remain open.

`nim c --hints:off -d:release --path:src "--path:$winim" --nimcache:nimcache/m2j-clipboard-fixture --out:nimcache/m2j-clipboard-fixture.exe tests/fixtures/check_clipboard.nim`, with WinIM 4.0.0, exited 0 in 6798 ms. On a host approved for private station testing, the no-argument path runs assertions. The `--benchmark-private-clipboard` path measures synthetic read, write and conditional transform batches with three warmups and eleven samples of 256 operations. Both paths require a newly created private station and verified non-input desktop attachment. Neither ran here because the previous private station attempts were denied and the host conditions had not changed. No native clipboard measurements are available.

`objdump -p` succeeded for both executables and listed `KERNEL32.dll` and `msvcrt.dll` as static imports. The inspector was 1565635 bytes and the clipboard fixture was 343740 bytes. WinIM also loads Windows APIs dynamically, so the import table alone does not prove runtime or clean-host acceptance.

## M2-K · standalone bundle rehearsal

Resumed from clean main at `8a90610`. Windows PowerShell 5.1 parsed both scripts successfully. An initial `powershell.exe -NoProfile -File scripts/build-standalone-verification.ps1 …` exited 1 in 312 ms with `UnauthorizedAccess` because its effective execution policy was Restricted. The supported PowerShell 7.6.9 session allowed local scripts. No policy was changed.

```powershell
& scripts/build-standalone-verification.ps1 -NimAhkPath $nimahk -WinImPath $winim -Destination $bundle
& (Join-Path $bundle 'verify-standalone.ps1')
```

`$nimahk` was the installed M2-I package and `$winim` was installed WinIM 4.0.0. The local output was `nimcache/M2-K standalone verification`. All five release builds ran from fresh TEMP using explicit package paths and no Nimble search fallback. The builder finished in 32653 ms, and the verifier completed in 908 ms. All SHA-256 entries matched. Each executable exited 0 and emitted its expected result with a Windows-only child PATH.

| Workload | Verifier elapsed |
| --- | ---: |
| System information and process/native x64 checks | 78 ms |
| Owned process launch, wait and termination | 92 ms |
| Cross-process single-instance guard | 105 ms |
| Owned scalar window messages | 264 ms |
| Synthetic image matching | 78 ms |

The existing-destination guard rejected a second build in 63 ms and left the original manifest unchanged. The verifier rejected a modified hash and a duplicate entry on a disposable copy in a combined 86 ms, before launching workloads. This run establishes local standalone execution only. No independently confirmed clean Windows target was available. Interactive input, clipboard, Shell and Office gates remain separate.

## M2-L · input delivery preflight and release inspector

Resumed from clean main at `481f4b3`. `nim c -d:release --hints:off --path:src "--path:$winim" "--path:$toml" --nimcache:nimcache/m2l-native-inspector-release --out:nimcache/m2l-native-inspector-release.exe src/features/uia_inspector/inspector_window.nim` exited 0 in 31822 ms using WinIM 4.0.0 and parsetoml 0.7.2. The executable was left unrun.

Copied `tests/fixtures/check_input_delivery.nim` to a fresh TEMP directory. `nim c --hints:off -d:release --cc:gcc --parallelBuild:2 --ic:off --noNimblePath "--path:$package" "--path:$winim" "--nimcache:$cache/m2l-input-release" "--out:$cache/m2l-input-delivery.exe" check_input_delivery.nim` used installed NimAHK and WinIM paths and exited 0 in 6360 ms. The no-argument usage path exited 0 in 64 ms. `--verify-isolated-input` with `Default`, `Winlogon` and `Disconnect` each exited 1 with the expected guard message in 58 ms, 18 ms and 23 ms respectively, before creating any fixture window or reading the cursor.

On an approved isolated host, start the executable on the separately named input desktop and supply that exact name after `--verify-isolated-input`. The executable verifies the desktop's name and input status and never switches desktops. The intended native checks are exact Unicode text in the focused owned Edit and synthetic-marked mouse down/up on the owned client. The guard and build evidence do not establish either delivery outcome. Drag, scroll, remap and OS hotkey checks are separate.

## M2-M · classic checkbox states and report inbox workflow

Resumed from clean main at `d663ef9`. Checkout builds used `nim c --hints:off --path:src "--path:$winim"` with WinIM 4.0.0 and the corresponding cache/output paths. The stable `native-fixture.exe` built from `tests/fixtures/native_window.nim` in 3278 ms. `check_native_window.nim` built in 7919 ms and passed against the owned child in 424 ms. An initial `watch_inbox.nim` build and self-test passed in 6939 ms and 71 ms. After review the final example arms the watch before its stale-file check to avoid a gap before readiness.

`nimble install --offline -y` with local `NIMBLE_DIR` and per-user script cache access exited 0 in 2483 ms. In a fresh TEMP directory, `check_native_window.nim` and `watch_inbox.nim` built with `nim c --hints:off -d:release --cc:gcc --parallelBuild:2 --ic:off --noNimblePath "--path:$package" "--path:$winim"` and separate per-target cache and output paths. They used installed imports only. The fixture built in 8038 ms and ran in 194 ms. The inbox example built in 7355 ms and its self-test ran in 95 ms. Both runs used a Windows-only PATH. The builds and successful workload runs exited 0.

The control fixture verified unchanged Edit behavior, both two-state values, all three three-state values, a refused indeterminate write on the two-state control with previous state preserved, and refusal to read or write state on a push button. The external inbox `--wait` workflow announced readiness, detected a synthetic Unicode report rename in an owned directory and exited 0 in 55 ms. Its stale final file check exited 1 as expected in 11 ms. Previously built external UIA and client capture consumers also passed against the updated owned window in 6571 ms and 94 ms. No synthetic desktop input was sent. Clean-host and interactive acceptance remain pending.

## M2-N · guarded hook delivery and offline suite

Resumed from clean main at `b61a688`. `nimble test --offline`, with local `NIMBLE_DIR` and per-user script cache access, exited 0 in 61786 ms. All 13 modules ran 60 passing assertions, including the off-screen image transfer case and simulated keyboard suite. See the local `nimcache/m2n-offline-test.log`.

The M2-L installed release build command was repeated from a fresh TEMP directory with the M2-M package and WinIM 4.0.0. It rebuilt the stable `nimcache/m2l-input-delivery.exe` in 7552 ms with exit 0. Usage exited 0 in 68 ms. In input mode, Default, Winlogon and Disconnect were refused with exit 1 in 56, 18 and 23 ms. In hook mode the same names were refused with exit 1 in 16, 17 and 17 ms. Those paths exit before window creation, hotkey registration or hook installation.

On an approved isolated desktop, `m2l-input-delivery.exe --verify-isolated-hooks "<exact isolated desktop name>"` prompts for a physical Ctrl+Alt+Shift+F11 press/release followed by one F9 tap/release, with 20 seconds per gesture. The runtime expects OS hotkey dispatch, then a marked F10 press/release on the owned foreground window with no F9 leak. That execution remains pending. The fixture does not switch desktops.

## M2-O · explicit file dialog folders and isolated Shell preflight

Resumed from clean main at `1d66149`. `nim check --hints:off --path:src "--path:$winim" src/nimahk/dialogs.nim` exited 0 in 5529 ms. `nimble install --offline -y` with local `NIMBLE_DIR` and per-user script cache access exited 0 in 1872 ms.

Copied `tests/fixtures/check_file_dialogs.nim`, `tests/fixtures/check_dialogs.nim` and `examples/dialogs.nim` to fresh TEMP. Each was built with `nim c --hints:off -d:release --cc:gcc --parallelBuild:2 --ic:off --noNimblePath "--path:$package" "--path:$winim" "--nimcache:cache/$target" "--out:$target.exe" "$target.nim"`. They used installed NimAHK and WinIM 4.0.0 only. Each build and workload below exited 0 with Windows-only PATH at runtime.

| Workload | Build | Run |
| --- | ---: | ---: |
| `check_file_dialogs.exe --verify-folder-preflight` | 10102 ms | 104 ms |
| `check_dialogs.exe --verify-private-dialog` | 9612 ms | 381 ms |
| `dialogs.exe` usage | 10080 ms | 99 ms |

The new preflight verified rejection of empty, relative, drive-relative, device, Shell namespace and embedded-NUL paths for both folder APIs. A deliberate mismatched expected profile passed the guard check, exiting 1 with the expected message in 44 ms before any Shell interaction. The private MessageBox and input-box regression passed on the existing private non-input desktop.

On an independently approved disposable Shell profile, run `check_file_dialogs.exe --verify-isolated-file-dialog "<exact approved profile path>"`. The fixture checks the actual token profile and input desktop, then asks the operator to check the displayed initial folder, select a synthetic Unicode file or suggested Save path, and exercise cancellation. The Save path check expects no file creation. No file picker was opened in this checkpoint, so initial location, selection and cancellation remain unverified.

## M2-P · owned virtual desktop call and tray preflight

Resumed from clean main at `46f0e5a`. Copied the three fixtures and shared test helper to fresh TEMP. Built with `nim c --hints:off -d:release --cc:gcc --parallelBuild:2 --ic:off --noNimblePath "--path:$package" "--path:$winim" "--nimcache:cache/$target" "--out:$target.exe" "$target.nim"`, using installed M2-O NimAHK and WinIM 4.0.0. Each build and safe run below exited 0.

| Fixture and safe run | Build | Run |
| --- | ---: | ---: |
| `check_virtual_desktop_move.exe` usage | 7398 ms | 207 ms |
| `check_tray_shell.exe` usage | 8905 ms | 108 ms |
| `check_file_dialogs.exe --verify-folder-preflight` | 10157 ms | 111 ms |

`check_virtual_desktop_move.exe --verify-same-desktop` exited 0 in 96 ms under the desktop account, which was needed for the Shell COM service in the earlier query checks. It rejected invalid move arguments, invoked the native move method for its own nonactivating top-level window using its just-observed desktop ID, and confirmed the ID remained unchanged. No workspace was switched. On an approved disposable Shell host with two preexisting test virtual desktops, `--verify-isolated-move` waits for an operator switch, checks distinct source and destination IDs against fixture-owned windows, then moves and restores the source. That mode was left unrun.

The tray and file-dialog fixtures each refused a deliberately mismatched profile before Shell interaction, exiting 1 as expected in 49 ms and 24 ms respectively. On an independently approved disposable Shell profile use `check_tray_shell.exe --verify-isolated-tray "<exact approved profile path>"`. The live mode requests a synthetic notification, prompts for visual confirmation and checks activation, context-menu selection and cleanup through public APIs. Windows can suppress notification display. The native popup requires a selection or cancellation. No tray icon or file picker was opened in this checkpoint.

## M2-Q · Excel preflight and COM scalar round trips

Resumed from clean main at `ee1552c`. A read-only `Microsoft.Win32.RegistryKey.OpenBaseKey(ClassesRoot, view).OpenSubKey('Excel.Application\CLSID', false)` probe found no registered CLSID in either Registry64 or Registry32. No Excel activation was attempted.

Built `tests/fixtures/check_com.nim`, `tests/fixtures/check_office_excel.nim` and `examples/com_office.nim` from a fresh TEMP directory with their relative source layout. Commands used `nim c --hints:off -d:release --cc:gcc --parallelBuild:2 --ic:off --noNimblePath "--path:$package" "--path:$winim" "--nimcache:cache/$target" "--out:$target.exe" $source`. Only installed M2-O NimAHK and WinIM 4.0.0 were supplied. All build and usage commands in the table exited 0. After the initial Office fixture build reported an unused example import, made that import conditional and rebuilt the example and fixture in their existing caches. The table records the final runs.

| External consumer | Build | Run |
| --- | ---: | ---: |
| `check_com.exe --xml` | 7256 ms | 123 ms |
| `check_office_excel.exe` usage | 4199 ms | 95 ms |
| `com_office.exe` usage | 4186 ms | 101 ms |

The Dictionary fixture round-tripped synthetic Unicode text, a signed integer and an exact fractional double using the public APIs. The in-memory XML fixture exercised object access and session cleanup. `check_office_excel.exe --verify-isolated-excel 'NimAHK deliberately mismatched profile'` exited 1 in 46 ms with the expected profile guard message before Office activation. Excel workbook readback and cleanup remain pending. The live mode requires the exact independently approved disposable profile path and a registered Excel Automation server.

## M2-R · committed hotstring edit planning

Resumed from clean main at `c2be365`. `nim c -r --hints:off --path:src --nimcache:nimcache/test_hotstrings --out:nimcache/test_hotstrings.exe tests/test_hotstrings.nim` exited 0 in 3891 ms. The twelve assertions cover the existing streaming matcher and new cases for Unicode byte offsets, exact observed suffix, rule priority, boundary matching, full UTF-8 validation and preservation of streaming state. The checkout example built in 5107 ms and its committed edit path exited 0 in 202 ms before the additional moved-caret assertion was added for the final release run.

`nimble install --offline -y` with local `NIMBLE_DIR` and per-user script cache access exited 0 in 1921 ms. In fresh TEMP, `nim c --hints:off -d:release --cc:gcc --parallelBuild:2 --ic:off --noNimblePath "--path:$package" --nimcache:cache --out:hotstrings.exe hotstrings.nim` selected only the updated installed NimAHK package and exited 0 in 5518 ms. Both modes ran with a Windows-only PATH. Default streaming output matched the existing example (98 ms). `--verify-committed-edit` passed (9 ms), applying the Unicode replacement, preserving the delimiter and trailing text, and rejecting stale revision, changed expected text and moved caret. No external application text or physical input was accessed. Third-party committed-text sourcing and automatic replacement remain pending.

## M2-S · isolated fixture bundle and deployment regression

Resumed from clean main at `81ebe5b`. Windows PowerShell 5.1 parsed the updated builder successfully. PowerShell 7 ran both build modes with the installed M2-R NimAHK and WinIM 4.0.0 roots. The paths below are the local outputs under the checkout's ignored cache.

```powershell
& scripts/build-standalone-verification.ps1 -NimAhkPath $nimahk -WinImPath $winim -Destination 'nimcache/M2-S isolated verification' -IsolatedFixtures
& scripts/build-standalone-verification.ps1 -NimAhkPath $nimahk -WinImPath $winim -Destination 'nimcache/M2-S standalone verification'
& 'nimcache/M2-S standalone verification/verify-standalone.ps1'
```

The isolated build completed in 50776 ms. The bundle contained exactly six executables, the SHA-256 manifest and the manual guide. All six hashes matched and the bundled guide matched the source copy. The file-dialog malformed-folder preflight and input usage path exited 0. The local output log is `nimcache/m2s-isolated-build.log`. No live mode was run.

The default build completed in 32488 ms and its verifier finished in 871 ms. System information, process lifecycle, single-instance guard, scalar window messages and synthetic image matching passed in 77, 96, 94, 265 and 75 ms with a Windows-only child PATH. The combined rehearsal exited 0. The local output log is `nimcache/m2s-standalone-build.log`. Independently approved isolated execution and clean-host deployment remain pending.

## M2-T · live screen fixture preflight

Resumed from clean main at `9888662`. `nim check --hints:off --path:src "--path:$winim" tests/fixtures/check_live_screen.nim` exited 0 in 5097 ms with WinIM 4.0.0. The fixture's live mode uses an opaque, owned four-color marker and validates foreground ownership, client coordinates and each point of its 8×8 screen region before the public capture and pixel calls.

`scripts/build-standalone-verification.ps1 -NimAhkPath $nimahk -WinImPath $winim -Destination 'nimcache/M2-T isolated verification' -IsolatedFixtures` completed in 60034 ms using the installed M2-R library. All seven executable hashes and the copied guide matched. The build log is `nimcache/m2t-isolated-build.log`. `check_live_screen.exe` usage exited 0 in 61 ms. `check_live_screen.exe --verify-isolated-screen 'NimAHK deliberately mismatched profile'` exited 1 in 23 ms with the expected guard message before window creation or screen capture. No live screen was sampled. The user requested a stop after this checkpoint. [Pause record and kickstart prompt](stalls/20261231T174350Z.md)
