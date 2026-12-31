# NimAHK isolated Windows acceptance

Use this bundle on an independently approved disposable Windows 10 or 11 x64 host with synthetic data. Run only the checks for which the environment is ready. Each command is a separate operator-run check.

## Verify the bundle

From the bundle directory, verify the executable hashes before running any fixture. Compare the manifest with the one generated on the build host.

```powershell
$files = @(
  'check_input_delivery.exe', 'check_clipboard.exe',
  'check_file_dialogs.exe', 'check_tray_shell.exe',
  'check_office_excel.exe', 'check_virtual_desktop_move.exe',
  'check_live_screen.exe'
)
$manifest = @(Get-Content -LiteralPath '.\SHA256SUMS.txt')
if ($manifest.Count -ne $files.Count) { throw 'Unexpected manifest entry count' }
foreach ($file in $files) {
  $hash = (Get-FileHash -LiteralPath $file -Algorithm SHA256 -ErrorAction Stop).Hash
  if ($manifest -cnotcontains "$hash  $file") { throw "Hash mismatch for $file" }
}
```

## Run checks individually

Set `$desktop` to the exact separately named input desktop approved for keyboard and mouse testing. The input fixture confirms that the calling thread is on that desktop and that it receives input. Set `$profile` to the exact independently approved disposable Windows profile path for the Shell, Excel and live screen checks. Those fixtures compare the process token's profile and check the input desktop before launch. Supply the values only on the approved host.

| Check | Command | Required setup and success evidence |
| --- | --- | --- |
| Keyboard and mouse | `.\check_input_delivery.exe --verify-isolated-input $desktop` | Launch from the approved named input desktop. Expect `Verified Unicode keyboard delivery and a marked mouse click on owned controls`. |
| Hotkeys and remap | `.\check_input_delivery.exe --verify-isolated-hooks $desktop` | Use the same input desktop. Physically press and release Ctrl+Alt+Shift+F11, then tap and release F9 when prompted. Leave F10 untouched. Expect `Verified OS hotkey dispatch and marked F9 to F10 remap delivery`. |
| Clipboard | `.\check_clipboard.exe` | The fixture must create and attach to its own private window station and non-input desktop. Expect `Verified clipboard text, sequence transactions, clearing, owner guards, and contention in a private window station`. If station creation fails, stop this check. |
| Clipboard timings | `.\check_clipboard.exe --benchmark-private-clipboard` | The same private station requirement applies. Expect `clipboard_read`, `clipboard_write`, and `clipboard_transform` measurements in ns/op for synthetic data. |
| File dialogs | `.\check_file_dialogs.exe --verify-isolated-file-dialog $profile` | Use a disposable Shell profile with synthetic folders. Follow the prompts for initial folders, Open and Save selections, and cancellation. Expect `Verified Unicode Open and Save paths and cancellation in the disposable profile`. |
| Notification area | `.\check_tray_shell.exe --verify-isolated-tray $profile` | Use a disposable Shell profile with Explorer running. Observe whether Windows displays the synthetic notification, then activate the icon and select the context-menu action as prompted. Expect `Verified tray activation, context menu action, and icon cleanup`. Record notification display separately from Shell acceptance. |
| Excel | `.\check_office_excel.exe --verify-isolated-excel $profile` | Use a disposable profile with Excel registered for COM Automation. Expect `Verified Unicode and numeric cells in an unsaved Excel workbook`. The fixture closes its scratch workbook without saving. |
| Virtual desktop, same assignment | `.\check_virtual_desktop_move.exe --verify-same-desktop` | Use the approved Shell host. Expect `Verified virtual desktop move API with an unchanged owned-window assignment`. |
| Virtual desktop, move and restore | `.\check_virtual_desktop_move.exe --verify-isolated-move` | Use an approved disposable Shell host with two existing test virtual desktops and switch manually when prompted. Expect `Verified moving and restoring an owned window between two virtual desktops`. |
| Live pixels and screen-region capture | `.\check_live_screen.exe --verify-isolated-screen $profile` | Use the approved disposable profile. Bring the window titled NimAHK synthetic screen fixture to the foreground within 20 seconds and keep it unobstructed. The fixture samples a tiny owned client region, saves no capture output, and closes its window. Expect `Verified live pixel reads, pixel search, region capture, and image match on the owned marker`. Record the monitor and scaling conditions. Keep mixed-DPI behavior pending if the run did not exercise it. |

The file-dialog fixture also accepts `--verify-folder-preflight` to check malformed folder arguments without opening a picker. Its success marker is `Verified malformed file dialog folders are rejected`.

Record the OS version and architecture, installed prerequisites for each check, the command, elapsed time, exit code, and relevant success marker or failure. Require exit code 0 and the expected evidence for each pass. Record any manual observation separately and omit clipboard payloads, real user data, and personal profile paths. A usage or preflight run establishes only startup or guard evidence. This bundle covers the isolated checks listed above. Use the separate standalone verification bundle for execution on an independently confirmed toolchain-free host.
