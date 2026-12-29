# AGENTS.md — NimAHK

Repository: https://github.com/multiplex55/Nim_AutohotkeyLearning

## Authority and objective

Build a Windows-first, library-first native Nim alternative to common AutoHotkey automation. Prioritize practical capability coverage, concise idiomatic APIs, reliable standalone deployment and fast builds; do not recreate the AHK language or build another launcher. The current request, checked-out source and approved goal govern scope. Inspect actual files, callers, dependencies and tests before editing. Preserve existing useful functionality and report conflicts.

Use `docs/GOAL.md`, `docs/CAPABILITY_REGISTER.md`, `docs/PROGRESS.md`, `docs/VALIDATION_LOG.md` and `docs/API_DESIGN.md` when present; create missing records only as required by the approved goal. PROGRESS is the single continuation record. Reconcile it with Git on resume. Track implementation, public API, example, automated test and native evidence separately. Never invent completion.

## NimAHK engineering requirements

- Target Windows 10/11 x64 and the installed supported Nim 2.x toolchain. Verify `nim --version`, `nimble --version` and the actual C compiler; do not bypass checksum failures.
- Prefer existing WinIM bindings, ordinary typed procedures and narrow modules. Offer ergonomic templates/macros over stable procedures; keep umbrella imports lightweight and GUI, COM, UIA inspector and image features opt-in. Preserve selective imports.
- Use explicit error/timeout contracts, Unicode-safe input, pointer-width-correct handles, correct calling conventions, deterministic handle/hook cleanup and COM apartment/thread ownership. Avoid unsafe casts unless narrowly justified. Keep callbacks short and message loops responsive.
- Distinguish literal text from key sequences, prevent synthetic input recursion, release modifiers on failure, scope hooks to requested triggers and avoid collecting unrelated keystrokes. Restore clipboard only when safe; handle contention, ownership and concurrent changes. Respect DPI, focus, session and integrity boundaries. No security bypasses or real workplace data in tests.
- Prioritize hotkeys, hotstrings, keyboard/mouse, windows, processes, clipboard, timers and waits; then controls, UIA, COM, dialogs, tray, screen search and optional GUI. Use standard Nim facilities for general programming rather than duplicating AHK built-ins.
- Verify with existing Nimble tasks, targeted `nim check` and `nim c -r` as appropriate. Use separate output/nimcache directories for independent builds; serialize shared outputs and native desktop control. Compile examples and verify standalone runtime dependencies. Do not claim native behavior from compilation alone.
- Keep a disposable native fixture and restore test state; use a stable coordinator-owned executable path for native campaigns. SSH alone does not prove interactive desktop access. Record actual commands, exit codes, timings and deferred gates. Benchmark before claiming speedups.

## Compilation and Build Performance Policy

All sessions and agents use the Windows defaults in `nim.cfg` without asking for compiler settings. Use GCC with two C compiler workers for ordinary development and concurrent work. Pass `--parallelBuild:0` for a dedicated cold build. Keep experimental Nim incremental compilation disabled until separate testing demonstrates reliable cache invalidation, including edits and their reversal in shared modules.

- Reuse persistent caches and outputs across builds and sessions. Keep separate `--nimcache` and output paths for each target, backend, profile, incompatible flag set and concurrent build slot. Reuse the established Nimble task paths for their default configurations. Coordinate build slots to avoid cache contention and CPU oversubscription, with one heavy Nim/Nimble build at a time.
- Batch related changes before compiling. Avoid routine clean builds, forced recompilation and repeated builds of unchanged targets. Use `nim check` for semantic-only feedback and run targeted executable tests when runtime evidence is required. Combine compatible suites only when it saves build work and preserves assertions, configuration and isolation.
- Keep native implementation separate from platform-independent logic. Keep heavy WinIM, Windows backend, COM and UI Automation imports out of lightweight modules and simulated tests that do not use them, including through transitive imports.

The [compilation benchmark](docs/VALIDATION_LOG.md#one-shot-windows-compilation-benchmark) measured the larger hotkey setup test before and after narrowing native imports.

| Metric | Original GCC | Optimized GCC |
| --- | ---: | ---: |
| Cold debug build | 28.00 s | 9.12 s |
| Unchanged build | 21.70 s | 3.70 s |
| Small incremental rebuild | 22.34 s | 4.03 s |
| Semantic validation | ~22.4 s | ~2.9 s |

Narrowing imports saved substantially more rebuild time than switching backends. Clang + LLD improved cold builds and gave little benefit on routine edits. Zig CC gave no rebuild advantage. Experimental IC left stale executable code after a shared-module edit was reverted.

## Engineering and scope

- Prioritize correctness, clear ownership, types, testability, compatibility
  and maintainability. Fix root causes; reuse existing abstractions.
- Preserve behavior, APIs, commands, serialized/configured data, automation
  semantics, hotkeys, Windows behavior and user data unless explicitly changed.
- Implement only assigned scope. Expand only for correctness, compilation,
  compatibility or completing the requested migration; report unrelated issues.
- Prefer explicit domain types, narrow interfaces and contextual errors. Avoid
  needless dependencies, recoverable-path panics and broad warning suppression.
  Avoid `unsafe`; narrowly document safety assumptions when required.
- Keep reusable domain behavior out of rendering code. Preserve GUI identity,
  focus, modal and lifecycle behavior. For Windows, respect handles, API errors,
  UI-thread responsiveness, DPI and multi-monitor placement; fix input/focus at
  its owner, not with duplicate hooks, polling, synthetic input or delays.
- In migrations, identify callers, migrate affected tests/integrations, remove
  obsolete paths when safe and search for stale bypasses.

## Planning and implementation

Substantial work needs a bounded approved plan. Handoffs identify the real
owner, objective, current facts, concrete paths/callers, changes, invariants,
non-goals, dependencies, tests, narrow verification, done criteria and genuine
uncertainties. Use the fewest useful milestones; do not pre-implement or debug
hypothetical failures during planning.

Implement one coherent milestone per owner. Confirm handoff/dependencies, make
the smallest complete change and add or migrate focused tests. Do not broaden
scope or weaken valid assertions. Serialize overlapping/shared writes; parallel
work requires disjoint ownership, stable inputs and deterministic integration.
The coordinator owns shared integration, Git, build/native slots and acceptance.
Workers do not stage, commit, push, switch branches, or overlap heavy checks.

## Verification and completion

Run the narrowest useful checks for changed behavior and affected invariants;
prefer targeted Nim tests/scoped Nimble tasks. Full suites, release builds and native
campaigns are not automatic: require an explicit gate or concrete technical
reason, and honor user verification budgets and shared slots. Diagnose failures
at their responsible boundary; never hide a failure by deleting or weakening
tests.
Report deferred evidence as pending.

Native/visual claims require actual evidence. Distinguish implemented, static,
automated, runtime, visual and accepted states. Use disposable fixtures and coordinator-owned native desktop slots.
Before completion inspect the diff/status, intended integration, tests,
compatibility and remaining risks. Report changes, decisions, files, tests,
actual commands/results and open checks. Continue independent
approved packages after checkpoints until the delivery gate or a genuine blocker.

## Git rules

Preserve branch, user changes and remote configuration. Never rewrite history,
force-push or perform destructive operations. The coordinator alone mutates
Git. Keep commits scoped and coherent; use informative Conventional Commit
subjects and planned stage tags (`<type>(<scope>): [M#-X] <description>`).
Commit before materially different work, not for trivial/WIP changes. Before a
commit verify branch, HEAD, upstream, staged paths and no unresolved merge.

### Best-effort push after commits

On coordinator start/resume inspect `git remote -v`,
`git remote get-url --push --all origin`, and `git branch -vv`. Use the verified GitHub remote for fetch/pull; do not assume its name. Immediately after each successful local commit, attempt
one non-force push of only the current branch with explicit refspec to the
verified GitHub URL. If the selected remote has multiple push URLs, push to the verified
GitHub URL directly. Verify with
`git ls-remote --exit-code <url> refs/heads/<branch>` and compare the SHA to the
commit (or verify an advanced tip contains it). Never change remotes, push
another branch, or retry in a loop. On failure/unavailability preserve local
work and report it; push is not a prerequisite for continuing.

## Testing and documentation

Test changed behavior, not unrelated systems. Use isolated test hotkeys and disposable data; preserve production defaults. Never casually use production data or
clipboard contents. Keep one authoritative record per fact; update docs for
material behavior/workflow changes without creating duplicate status/plans.
Maintain the capability register and validation log.

## Autonomous decisions and blockers

Choose ordinary implementation details from current architecture, patterns,
tests and compatibility. Ask only for genuinely non-inferable product or
destructive choices, or conflicting requirements. For persistent blockers
preserve partial work/evidence, stop identical retries, distinguish causes
from hypotheses and report the smallest safe next step/authority. Continue
independent work when safe; never claim unfinished acceptance is complete.

## Agent orchestration and escalation

Maximize accepted, verified work per weekly allowance. Optimize accepted automation capability per elapsed hour and allowance, preserving correctness.
Before substantial implementation the coordinator must identify bounded independent
packages, dependencies and exclusive owners. Delegate eligible exploration,
implementation, test development and review before doing equivalent work locally.
With three or more independent packages, attempt an initial batch of three.
Replenish useful work dynamically within the effective runtime limit and the
project ceiling of eight concurrent agents. Never invent tasks to fill slots or
serialize independent work merely because the coordinator can do it.
Continue independent source, tests, documentation and investigation during
shared verification. Serialize overlapping writes and shared contract changes.
For Codex, the active profile in `.codex/config.toml` and
`.codex/agents/*.toml` governs model assignments, reasoning effort, service
tier and concurrency. Select roles by responsibility and risk. Use their
configured settings even when multiple roles share a model or effort level.
Never derive overrides from role descriptions, historical tables or receipts.
Verify runtime support and preserve permissions, engineering and acceptance
requirements.

- The root coordinator owns decomposition, scheduling, dependencies, shared
  architecture and contracts, integration, acceptance, Git, verification slots
  and genuine blockers. Handle trivial or tightly coupled integration directly
  when delegation adds overhead. Child agents finish after their assignment.
- On fresh startup or configuration change, before substantial implementation,
  verify trusted project loading, effective concurrency of eight and specialist
  availability. Run a bounded read-only delegation smoke test and report actual
  results. After this repair, wait for the user's manual restart and prompt.
- For each failed spawn record role, model, effort and exact available error.
  Distinguish model or configuration rejection, permissions, exhausted slots
  and unavailable runtime features. Attempt one compatible configured fallback
  when justified, preserving ownership, restrictions and ceilings. Never repeat
  an identical rejection. Explain any necessary coordinator takeover before
  serializing. If startup delegation remains blocked, report and pause for review.
- Use `explorer` for discovery, `planner` for bounded handoffs,
  `bulk_implementer` for established patterns and `implementer` for nontrivial
  routine changes. Delegate diagnostics/tests to `verification_worker` and
  checkpoint documentation to `documentation_worker`.
- Use `routine_reviewer` for ordinary batches and `reviewer` for shared architecture,
  state, Windows lifecycle, input authority or elevated risk. Review relevant diffs
  and evidence without editing or running unscheduled tests. Avoid duplicate reviews.
- Select the lowest capable role, including for lengthy or cross-component work
  with clear ownership, invariants and acceptance criteria. Before escalating,
  distinguish insufficient capability from missing context, unclear requirements,
  incorrect assumptions, environmental limits and incomplete diagnostics.
- Prefer a bounded correction by the current worker when new evidence supports it.
  Route genuinely complex work to `complex_implementer`; use `escalation_implementer`
  for an alternative specialist and `advanced_implementer` for evidence-backed
  difficult blockers. Use `final_escalation_implementer` only for a distinct,
  justified independent approach. Escalation does not authorize a settings override.
- Escalation requests are advisory; the coordinator selects the lowest capable role.
  Carry forward diffs, diagnostics, failed approaches and a concrete new hypothesis.
  Task length, elapsed time, file count and implementation volume alone do not
  justify escalation. Do not require every tier to fail first or repeat failed
  approaches without new evidence. Missing tool access requires a capable runtime.
- Never exceed configured model or reasoning ceilings without explicit user
  authorization. When escalation is unjustified or exhausted, preserve partial
  work and evidence, record the blocker and continue independent work.
- Batch disjoint work within the effective runtime limit. Reuse useful worker
  context, retire completed workers, prefer blocking waits and avoid repeated polling,
  duplicate investigation, large logs and rereading unchanged documents.
- Evaluate compaction or checkpoint renewal around 100k–150k active context tokens;
  balance against cache loss and never restart mid-work.
- Use deterministic build monitoring and concise diagnostics. Maintain one heavy
  Nim/Nimble build and one native desktop controller; native workers require actual
  tool access. Preserve all mandatory acceptance gates.
- Track accepted milestones per observed weekly allowance delta, first-pass
  acceptance, rework, escalation and agent/token activity in existing records when
  available. Aim for 15–25% root usage events as a diagnostic, not a quota or billing
  share. Never invent telemetry.

## Documentation and comments

Prefer clear types/names/control flow. Comment rationale, platform constraints,
invariants and non-obvious safety only. Update user-facing docs when behavior
materially changes.

## Stalled goals

When a substantial goal genuinely stops blocked, paused or deferred, record one concise report under `docs/stalls/<UTC-timestamp>.md` and index it in PROGRESS. Include branch/HEAD/upstream, checkpoint, exact failed or unrun commands, expected/actual results, diagnostics, attempted fixes, proven causes versus hypotheses, missing gates, preserved changes and smallest safe next action. Do not include secrets or clipboard payloads. A reporting commit is not implementation acceptance. Preserve local work and push only under the Git policy above. Continue independent approved work when safe.
