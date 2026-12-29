# NimAHK

NimAHK is a Windows x64 automation library for native Nim scripts. Use Nim 2.2.6 or later, Nimble, and a configured C compiler. To install from a checkout and run two read-only examples, run the following from the repository root.

```powershell
nimble install
nim c -r --path:src examples/wait_until.nim
nim c -r --path:src examples/list_windows.nim
```

```nim
import nimahk
import nimahk/windows

if waitUntil(proc(): bool = findWindowByTitle("My fixture").isSome,
             timeout = initDuration(seconds = 2)):
  echo "Window found"
```

The `nimahk` import provides bounded waits. Import capability modules individually as needed.

- [Timers](examples/timers.nim) and [single-instance guards](examples/lifecycle.nim) for application lifecycle.
- [Windows](examples/windows.nim) and [processes](examples/processes.nim) for discovery and control.
- [Hotkeys](examples/hotkeys.nim), [keyboard](examples/keyboard.nim), [mouse](examples/mouse.nim), and [clipboard](examples/clipboard.nim) for desktop automation.

The package name is provisional. See the [public API](docs/API_DESIGN.md) for contracts and examples, the [capability register](docs/CAPABILITY_REGISTER.md) for coverage, and the [validation log](docs/VALIDATION_LOG.md) for verification evidence.

## Legacy runner and tools

Build the existing TOML runner with `nimble runner`. Review your TOML actions before launching `nimcache/main.exe path/to/config.toml`. Some configurations send input or terminate processes. Use a disposable session for the UIA demo. The separate historical wNim inspector needs wNim and has a known compiler compatibility issue.

### Legacy hotkey examples (configuration dependent)
- `ESC`: Exit
- `Ctrl+Alt+A`: Launch Notepad
- `Ctrl+Alt+Q`: Kill all `notepad.exe`
- `Ctrl+Alt+W`: Center active window
- `Ctrl+Alt+E`: Print active window info
- `Ctrl+Alt+M`: Move mouse to screen center
- `Ctrl+Alt+L`: Left-click at cursor
- `Ctrl+Alt+T`: Type "Hello from Nim!"

See the [full guide](howto.md) for architecture diagrams, detailed module references, UIA prerequisites, benchmarks, and extended examples.
