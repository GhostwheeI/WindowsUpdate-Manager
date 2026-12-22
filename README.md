# Windows Update Manager

[![CI](https://github.com/GhostwheeI/WindowsUpdate-Manager/actions/workflows/ci.yml/badge.svg)](https://github.com/GhostwheeI/WindowsUpdate-Manager/actions/workflows/ci.yml)

One PowerShell script to scan for, install, hide and uninstall Windows updates. Use it through a menu, or run it unattended from Task Scheduler, Intune or an RMM tool. It builds on the [PSWindowsUpdate](https://www.powershellgallery.com/packages/PSWindowsUpdate) module.

Current version: 3.1.0. See the [changelog](CHANGELOG.md). If you use 3.0.0, update: its install, uninstall and reset actions did not work.

## Requirements

| | Supported |
|---|---|
| Windows 11 | Yes, x64 and ARM64 |
| Windows 10, Windows Server 2016 and later | Yes |
| PowerShell | Windows PowerShell 5.1 (included in Windows) or PowerShell 7 |
| Rights | Administrator |
| Module | PSWindowsUpdate. The menu offers to install it |

Every change is tested on Windows 11 (ARM64) and Windows Server 2025 (x64), each with Windows PowerShell 5.1 and PowerShell 7. The other versions use the same commands but are not part of the automated tests.

## Quick start

Download `WindowsUpdate-Manager.ps1` and `Run-WindowsUpdate-Manager.cmd` to the same folder, then double-click the `.cmd` file. It starts PowerShell 7 if installed, otherwise Windows PowerShell 5.1, and keeps the window open after an error. The script requests administrator access through UAC when needed; Windows still requires an administrator account or credentials.

To start the script directly from PowerShell instead:

```powershell
Unblock-File .\WindowsUpdate-Manager.ps1
powershell.exe -ExecutionPolicy Bypass -File .\WindowsUpdate-Manager.ps1
```

The launcher and command apply `-ExecutionPolicy Bypass` to that PowerShell process only. They cannot override an execution policy enforced by Group Policy. The script offers to install PSWindowsUpdate if it is missing, then a short wizard asks for your preferences.

## Screenshots

The first-run wizard walks through update source, restart behavior, restore points and other preferences.

![Windows Update Manager first-run setup](screenshots/Startup.png)

The main menu groups update, management, maintenance, configuration and advanced actions.

![Windows Update Manager main menu](screenshots/Main_Menu.png)

Settings can be revisited later to change update behavior and appearance.

![Windows Update Manager settings](screenshots/Settings.png)

## What the menu does

| Group | Actions |
|---|---|
| Updates | Status, scan, install all, install selected |
| Manage | Hide, unhide, uninstall by KB, history |
| Maintenance | Reset the Windows Update components, update PSWindowsUpdate |
| Configuration | Target computers, settings |
| Advanced | Remote install job, compliance report, live dashboard |

Before it changes this computer, the script checks disk space, the update service and the connection, and creates a restore point. You can turn restore points off.

KBs on the exclusion list are never installed by "install all", remote jobs or unattended runs. "Install selected" asks first.

## Unattended use

`-Action` runs once, never prompts and ends with an exit code.

```powershell
# List available updates and save them
.\WindowsUpdate-Manager.ps1 -Action Scan -OutputPath C:\Reports\updates.csv

# Install everything except excluded KBs
.\WindowsUpdate-Manager.ps1 -Action Install -ConfigPath C:\ProgramData\WindowsUpdateManager\config.json
```

Actions: `Status`, `Scan`, `Install`, `History`, `Report`. `-OutputPath` writes CSV, JSON or text, depending on the extension.

| Exit code | Meaning |
|---|---|
| 0 | Success |
| 1 | Failed. This includes any single update that was not installed |
| 2 | PSWindowsUpdate is missing or could not be loaded |
| 3 | A pre-flight check failed |
| 5 | Not running as administrator |
| 3010 | Success, restart required |

### Scheduled task

Set up the computer once, as administrator:

```powershell
Install-Module PSWindowsUpdate -Scope AllUsers
```

Then create the task. This one runs as SYSTEM every Sunday at 03:00:

```powershell
$run = '-NoProfile -ExecutionPolicy Bypass -File C:\Tools\WindowsUpdate-Manager.ps1 -Action Install -ConfigPath C:\ProgramData\WindowsUpdateManager\config.json'
Register-ScheduledTask -TaskName 'Windows Update Manager' -User 'SYSTEM' -RunLevel Highest `
  -Action (New-ScheduledTaskAction -Execute 'powershell.exe' -Argument $run) `
  -Trigger (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Sunday -At 3am)
```

Three things to know:

- **Pass `-ConfigPath`.** SYSTEM does not see the settings in your own profile. Without a configuration file the defaults apply, and the exclusion list is empty. To create the file, run the menu once with the same `-ConfigPath`.
- **Protect both folders.** The task runs the script as SYSTEM, so only administrators should be able to change `C:\Tools` and the configuration folder.
- **Restarts are off by default.** The run ends with 3010 and leaves the restart to you, unless `AutoReboot` is on.

## Windows 11 notes

- Windows 11 is recognized by its build number. The product name in the registry still says "Windows 10".
- Cumulative updates cannot be removed with `wusa.exe`. The script finds the matching package and removes it through DISM. If it cannot identify exactly one package, it removes nothing and points you to Settings.
- Windows creates at most one restore point per 24 hours. A second request is reported as skipped, not as an error.
- Status and scan results show policies that hold updates back: WSUS, paused updates, deferrals and a pinned feature release.
- The menu fits the default Windows Terminal window.

## Limits

- Some updates cannot be uninstalled at all, by any tool.
- Microsoft Update as the source bypasses WSUS. The script warns you when it finds a WSUS policy.
- Remote targets need PSWindowsUpdate installed and remote access set up. Installs run there as a background task, so the result is in the log on the target, not in the menu.

## Troubleshooting

| Problem | Try this |
|---|---|
| "Running scripts is disabled on this system" | Start it as shown under Quick start |
| PSWindowsUpdate does not install | Check that `www.powershellgallery.com` is reachable, then run `Install-Module PSWindowsUpdate -Scope AllUsers` as administrator |
| Scan fails or finds nothing | Menu 1 shows policies and the last successful search. Menu 9 resets the update components |
| Something else | Logs are in `%APPDATA%\WindowsUpdateManager\logs`, or next to your `-ConfigPath` file |

The [user guide](USER_GUIDE.md) covers every menu item, setting and parameter.

## Development

```powershell
Install-Module Pester, PSScriptAnalyzer -Scope CurrentUser
Invoke-ScriptAnalyzer .\WindowsUpdate-Manager.ps1 -Settings .\PSScriptAnalyzerSettings.psd1
Invoke-Pester .\tests
```

The tests replace every command that could change the computer, so they are safe to run anywhere. Keep the script's encoding as UTF-8 with BOM; Windows PowerShell 5.1 misreads it otherwise.

Issues and pull requests are welcome.

## Disclaimer

Provided as is, without warranty. Updates can restart computers and change how they behave, so test before using this in production.
