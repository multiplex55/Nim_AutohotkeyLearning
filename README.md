# NimAHK

Build Windows x64 automation scripts with Nim 2.2.6 or later. Use a configured C compiler and Nimble. From this checkout run

```powershell
nimble install -d
nim c -r --path:src examples/wait_until.nim
nim c -r --path:src examples/list_windows.nim
nim c -d:release --path:src examples/wait_until.nim
```

```nim
import nimahk
import nimahk/windows

if waitUntil(proc(): bool = findWindowByTitle("My fixture").isSome,
             timeout = initDuration(seconds = 2)):
  echo "Window found"
```

See the [public API](docs/API_DESIGN.md), [coverage](docs/CAPABILITY_REGISTER.md) and [test evidence](docs/VALIDATION_LOG.md). The package name is provisional. The examples above do not generate input.

## Legacy runner and tools

Build the existing TOML runner with `nimble runner`. Review your TOML actions before launching `nimcache/main.exe path/to/config.toml`. Some configurations send input or terminate processes. Use a disposable session for the UIA demo. The separate historical wNim inspector needs wNim and has a known compiler compatibility issue.

## 📘 Full guide
Ready for step-by-step recipes, module walkthroughs, and troubleshooting? Jump to **[howto.md](howto.md)**.

## ✨ Features at a glance
- Register global hotkeys mapped to Nim callbacks
- Enumerate, start, and terminate processes
- Discover, move, and activate windows
- Drive mouse/keyboard input via SendInput
- UI Automation helpers for control discovery and patterns

## 🎮 Legacy hotkey examples (configuration dependent)
- `ESC`: Exit
- `Ctrl+Alt+A`: Launch Notepad
- `Ctrl+Alt+Q`: Kill all `notepad.exe`
- `Ctrl+Alt+W`: Center active window
- `Ctrl+Alt+E`: Print active window info
- `Ctrl+Alt+M`: Move mouse to screen center
- `Ctrl+Alt+L`: Left-click at cursor
- `Ctrl+Alt+T`: Type "Hello from Nim!"

## 📚 More
For architecture diagrams, detailed module references, UIA prerequisites, benchmarks, and extended examples, see **[howto.md](howto.md)**.
