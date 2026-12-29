# GOAL — NimAHK Native Windows Automation Library

## Primary objective

Transform the existing `Nim_AutohotkeyLearning` repository into a comprehensive, ergonomic, library-first Windows automation toolkit written in Nim.

The library should serve as a practical native-compiled alternative to AutoHotkey for everyday workplace automation, personal scripting, application interaction, and Windows utilities.

The objective is broad practical capability coverage, excellent API ergonomics, reliability, fast compilation, and straightforward deployment.

Strict AutoHotkey language compatibility and exact function-by-function parity are not required.

## Source repository

https://github.com/multiplex55/Nim_AutohotkeyLearning

Inspect the current repository, active branches, existing implementation, dependencies, examples, documentation, and tests before making architectural changes.

Preserve useful existing functionality. Do not unnecessarily rewrite working implementations.

Use `nimahk` as the provisional public package name, subject to availability.

## Core design requirements

- Windows-first, targeting Windows 10 and Windows 11 x64.
- Support current stable Nim 2.x.
- Library-first architecture rather than application-first architecture.
- Use Nim itself as the scripting language.
- Do not create a custom scripting language, interpreter, or AutoHotkey parser.
- Do not create another application launcher.
- Prioritize concise, intuitive, discoverable public APIs.
- Provide ordinary typed procedures underneath convenience templates and macros.
- Support standalone native executable compilation.
- Minimize runtime dependencies and deployment requirements.
- Keep heavyweight features optional.
- Support selective imports to minimize compilation overhead.
- Prefer direct Windows APIs and existing WinIM bindings.
- Avoid unnecessary dependencies and abstraction layers.
- Do not require administrator privileges for ordinary automation.

## Phase A — Repository audit and stabilization

1. Verify Nim, Nimble, and the native C compiler.
2. Resolve toolchain problems without weakening download integrity verification.
3. Audit all existing source modules.
4. Identify working, partial, broken, duplicated, and obsolete functionality.
5. Build all existing entry points.
6. Repair package definitions and dependency declarations.
7. Run existing tests and resolve failures.
8. Preserve existing UI Automation inspector functionality.
9. Establish a capability register.
10. Establish baseline compilation and runtime measurements.

## Phase B — Public library architecture

Create a clean public API accessible through:

`import nimahk`

Support selective imports such as:

`import nimahk/[hotkeys, clipboard]`

Separate public APIs, internal platform implementations, optional features, examples, and standalone tools.

Standardize error handling, timeout behavior, resource ownership, Unicode handling, callback lifetimes, and runtime shutdown.

Preserve access to advanced Windows functionality without requiring ordinary users to understand HWNDs, COM pointers, message pumps, or low-level WinAPI details.

## Phase C — Essential automation capabilities

Implement and validate the following capability families:

- Global hotkeys and runtime registration.
- Context-sensitive hotkeys.
- Hotstrings and text expansion.
- Keyboard remapping.
- Key-down, key-up, tap, hold, and repeat behavior.
- Modifier combinations and numpad support.
- Unicode text input.
- Configurable input timing.
- Mouse movement, clicks, dragging, and scrolling.
- Screen, window, and client coordinate modes.
- Window discovery by title, process, class, and handle.
- Window activation, movement, resizing, visibility, opacity, and topmost state.
- Process launch, wait, enumeration, and termination.
- Clipboard read, write, clear, wait, transform, backup, and restoration.
- Timers, delayed tasks, recurring tasks, and cancellation.
- Condition-based waits with explicit timeouts.
- Application lifecycle and single-instance behavior.

Provide simple public APIs for every implemented capability.

## Phase D — Advanced workplace automation

Expand the library with:

- Classic Win32 control discovery and manipulation.
- Background control interaction where supported.
- Windows UI Automation selectors and patterns.
- UI Automation inspection and debugging.
- COM automation helpers, including practical Office automation examples.
- Message boxes, input boxes, file dialogs, and notifications.
- System tray menus and application lifecycle controls.
- Pixel color retrieval and pixel searching.
- Screen and region image searching.
- Monitor enumeration and DPI-aware coordinates.
- Lightweight native GUI creation.
- Event handling for buttons, inputs, checkboxes, lists, and other common controls.

Reuse the existing inspector and platform functionality wherever practical.

Do not attempt to guarantee background input or UI Automation support for applications that do not expose the necessary interfaces.

## Phase E — Extended capabilities

Implement additional useful capabilities based on practical value:

- Filesystem monitoring.
- Registry operations.
- Screen and window capture.
- Virtual desktop identification and supported operations.
- Interprocess communication.
- Windows message helpers.
- Environment and system information.
- Reusable automation sequences.
- Structured logging.
- Optional automation CLI.
- Optional desktop testing helpers.

Evaluate reusable code from the existing Nim_OTR repository where relevant.

Avoid expanding scope into unrelated productivity applications.

## Phase F — Documentation, deployment, and performance

Provide:

- Complete public API reference.
- Quick-start documentation.
- AutoHotkey-to-Nim migration cookbook.
- Runnable examples for every major capability family.
- Simple workplace automation examples.
- Debug and release build instructions.
- Instructions for deploying compiled scripts to another Windows computer.
- Dependency and runtime requirement documentation.
- Troubleshooting for focus, clipboard contention, elevated applications, keyboard layouts, DPI, and UI Automation.

Establish benchmarks for:

- Clean compilation.
- Incremental compilation.
- Minimal executable size.
- Executable startup.
- Idle memory and CPU.
- Hotkey dispatch latency.
- Input generation overhead.
- Clipboard operations.
- Window enumeration.

Do not claim performance improvements without measurements.

## API ergonomics

A basic automation script should be achievable with one import and a few lines of code.

Prefer readable APIs such as:

- `hotkey "Ctrl+Alt+N":`
- `hotstring ";email", "example@company.com"`
- `send "Ctrl+S"`
- `sendText "Hello"`
- `run "notepad.exe"`
- `findWindow(process = "notepad.exe")`
- `clipboard.getText()`
- `clipboard.setText("Hello")`
- `every 5.seconds:`
- `runForever()`

These examples express the intended API style. Adapt exact signatures when necessary for correctness and idiomatic Nim.

Do not sacrifice reliable behavior for superficial syntax similarity to AutoHotkey.

## Reliability and security

- Use least privilege.
- Respect Windows integrity-level and desktop-session restrictions.
- Do not bypass workplace security policies, endpoint protection, or application access controls.
- Do not collect or persist unrelated keyboard input.
- Scope keyboard hooks to required hotkey and hotstring functionality.
- Prevent synthetic input from recursively triggering automation.
- Ensure modifier keys are released after failures.
- Prevent unbounded waits.
- Handle stale window handles safely.
- Release native handles and COM resources correctly.
- Avoid logging sensitive clipboard contents or workplace data by default.
- Provide reliable shutdown and hook cleanup.

## Verification policy

Use functionality-first development.

Batch related implementation work where appropriate, but take advantage of fast Nim compilation to validate changes frequently.

Every completed capability must have:

1. A working implementation.
2. A usable public API.
3. Automated tests where practical.
4. A representative compiled Nim example that exercises the public API.
5. Documentation of limitations.
6. Native Windows validation where required.

Track six distinct verification levels in the capability register and record command results in the validation log:

1. Static type checking or compilation.
2. Automated unit tests, including whether Windows calls were simulated.
3. Execution of a compiled public API example, with the exercised path identified.
4. Native Windows integration against disposable, owned fixtures.
5. Interactive desktop checks where behavior depends on input delivery, focus, hooks, or GUI interaction.
6. Installed-package consumer and standalone deployment checks, with local execution and clean-host evidence recorded separately.

Compilation and usage-only runs establish build and startup evidence. Validate functional behavior through ordinary public APIs wherever the applicable native gate can be exercised safely.

Use a disposable Windows fixture with predictable windows, controls, edit data and behavior. Use isolated test data for clipboard operations. Confirm interactive desktop access and any required session or station isolation before testing input, focus, hooks or modal GUI behavior. Keep tests confined to owned fixtures. Preserve personal clipboard contents, unrelated applications, workplace applications and Windows security boundaries.

Use the coordinator-controlled build and desktop slots for targeted checks and coherent native batches. Record the exact blocker when a gate cannot run safely and keep that gate pending. Retry when new evidence changes the conditions. Continue independent approved work when a desktop gate is unavailable.

## Execution and tracking

Maintain concise authoritative documentation:

- `docs/GOAL.md`
- `docs/CAPABILITY_REGISTER.md`
- `docs/PROGRESS.md`
- `docs/VALIDATION_LOG.md`
- `docs/API_DESIGN.md`

Use these documents as the source of truth.

Avoid redundant planning documents and excessive documentation overhead.

Work autonomously through the phases in priority order. Commit coherent, validated checkpoints. Continue expanding capability coverage while maintaining reliability, compilation speed, and API consistency.

If usage or execution time becomes constrained, finish the current coherent checkpoint, record the remaining work, and leave the repository in a buildable state.

## Definition of success

The resulting library should allow a developer familiar with AutoHotkey to implement most common Windows automation scripts in concise, idiomatic Nim, compile them into native executables, and deploy them without requiring an AutoHotkey interpreter.

Success is measured by practical capability, API simplicity, reliability, documentation, deployment convenience, and measured performance—not by reproducing every AutoHotkey function or maximizing source-code volume.
