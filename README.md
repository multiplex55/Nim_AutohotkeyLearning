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

## Build and deploy a standalone script

On the build machine, use Windows 10 or 11 x64, Nim 2.2.6 or later, Nimble, and a MinGW-w64 GCC toolchain on PATH. From the checkout, install NimAHK and its Nimble dependencies, WinIM and parsetoml, then copy the read-only system information example to a temporary directory.

```powershell
nimble install
$consumer = New-Item -ItemType Directory -Path (Join-Path $env:TEMP "nimahk-consumer-$([guid]::NewGuid())")
Copy-Item examples/systeminfo.nim $consumer.FullName
Set-Location $consumer.FullName
nimble path nimahk winim
```

Set the paths below to the installed package directories printed by Nimble. If it lists multiple copies, select the NimAHK package you just installed and a compatible WinIM release. The explicit paths let the copy build outside the checkout. Since the checkout's `nim.cfg` no longer applies, the commands pass its Windows compiler defaults directly.

```powershell
$nimahk = 'C:\path\to\installed\nimahk-package'
$winim = 'C:\path\to\installed\winim-package'
$buildFlags = @('--cc:gcc', '--parallelBuild:2', '--ic:off', "--path:$nimahk", "--path:$winim")
nim c @buildFlags --nimcache:cache/debug --out:systeminfo-debug.exe systeminfo.nim
.\systeminfo-debug.exe
nim c @buildFlags -d:release --nimcache:cache/release --out:systeminfo.exe systeminfo.nim
.\systeminfo.exe
```

Copy `systeminfo.exe` to a Windows 10 or 11 x64 destination and run it from PowerShell with `.\systeminfo.exe`. It should print processor architecture, logical processor count, and physical memory. A compiled script runs without Nim, Nimble, GCC, or AutoHotkey on the destination. For your own script, check its DLL imports (for example, with `objdump -p` on the build machine) and any runtime components it opens. Office Automation requires the relevant Office application registered as a COM server, and tray interaction requires a running Explorer notification area.

The system information example ran locally with a Windows-only PATH. Clean-host verification is pending. [Validation log](docs/VALIDATION_LOG.md#one-shot-windows-compilation-benchmark)

## Legacy runner and tools

Build the existing TOML runner with `nimble runner`. Review your TOML actions before launching `nimcache/main.exe path/to/config.toml`. Some configurations send input or terminate processes. Use a disposable session for the UIA demo. The historical wNim inspector requires an adapted wNim 1.0.0 copy to build on the tested Nim toolchain. [Compatibility and release build record](docs/VALIDATION_LOG.md#m2-j--clipboard-benchmark-and-legacy-inspector-build)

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
