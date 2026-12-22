# Windows Update Manager - User Guide

For version 3.1.0. The [README](README.md) covers requirements, the quick start and scheduled tasks.

- [Starting the script](#starting-the-script)
- [Menu](#menu)
- [Settings](#settings)
- [Unattended mode](#unattended-mode)
- [Remote computers](#remote-computers)
- [Configuration file](#configuration-file)
- [Logs and reports](#logs-and-reports)
- [Troubleshooting](#troubleshooting)

## Starting the script

```powershell
.\WindowsUpdate-Manager.ps1 [-Action <name>] [-OutputPath <file>] [-ConfigPath <file>] [-LogPath <file>]
                            [-NoElevation] [-SkipDependencyCheck] [-Silent]
```

| Parameter | Effect |
|---|---|
| `-Action` | `Menu` (default), or `Status`, `Scan`, `Install`, `History`, `Report` for an unattended run |
| `-OutputPath` | With `-Action`: save the result as `.csv`, `.json`, or text for any other extension |
| `-ConfigPath` | Configuration file. Default: `%APPDATA%\WindowsUpdateManager\config.json` |
| `-LogPath` | Write a transcript of the session to this file |
| `-NoElevation` | Do not ask for administrator rights. Most actions then fail |
| `-SkipDependencyCheck` | Do not offer to install PSWindowsUpdate |
| `-Silent` | Accepted with `-Action`, which never prompts anyway. Rejected on its own |

`Get-Help .\WindowsUpdate-Manager.ps1 -Full` shows the same information.

**What happens at the start**

1. Without administrator rights, the script opens a new window and Windows asks for permission. If you decline, the menu opens anyway with a warning.
2. If PSWindowsUpdate is missing, the script offers to install it from the PowerShell Gallery.
3. On the first run, a wizard asks for the update source, restarts, restore points and sounds. In Windows PowerShell 5.1 it also offers PowerShell 7 once. You do not need it.

## Menu

### Updates

**1 Status** shows the Windows version, whether a restart is pending, whether an installation is running, the last successful search and installation, free disk space, and policies that hold updates back.

**2 Scan for updates** lists what is available. You can filter by title, KB number, or category (security, critical, drivers), and save the list as CSV.

**3 Install ALL updates** scans, shows the list without excluded KBs, asks once, and installs everything in one go. Afterwards it lists each update that was not installed.

**4 Install SELECTED updates** lets you choose from the last scan or a new one. A selection window opens where Windows provides one. Otherwise, type numbers such as `1,3-5` or `all`. If you select an excluded KB, the script asks before installing it.

Both install actions run these steps first:

| Check | Result |
|---|---|
| Free space on the system drive | Below 5 GB is a problem, below 10 GB a warning |
| Windows Update service | Disabled is a problem. Stopped is normal, because Windows starts it on demand |
| Connection to the update server, or to WSUS if configured | Warning only |
| Pending restart | Warning only |
| Restore point | Created if turned on. If that fails, you decide whether to continue |

If an installation needs a restart, the script asks, unless you changed that in the settings.

### Manage

**5 Hide SELECTED updates** tells Windows Update not to offer the updates any more. It then offers to add their KBs to the exclusion list too.

**6 Unhide by KB** reverses this, and offers to remove the KB from the exclusion list.

**7 Uninstall by KB** looks for the installed package that belongs to the KB, shows its name and asks before removing it. Cumulative updates do not always name their KB. In that case the script compares build numbers from the update history. If it does not find exactly one package, it removes nothing. Use Settings > Windows Update > Update history > Uninstall updates instead. Some updates cannot be uninstalled at all.

**8 Update history** shows the latest entries, 50 by default, and can save them as CSV.

### Maintenance

**9 Reset update components** stops the update services, clears the update cache and registers the components again. Use it when scans or installations keep failing. The history shown in Settings is lost. Installed updates stay. Restart afterwards. This action works on this computer only.

**10 Update PSWindowsUpdate** compares the installed version with the PowerShell Gallery and offers the newer one.

### Configuration

**11 Target computers** sets the computers that the other actions apply to. See [Remote computers](#remote-computers). Enter `local` to return to this computer.

**12 Settings** is described [below](#settings).

### Advanced

**13 Remote install job** starts an installation of all updates, except excluded KBs, on remote computers without scanning first.

**14 Compliance report** scans and writes a report as text and JSON. The result is one of:

- `COMPLIANT`: no outstanding updates. Excluded KBs are listed separately and do not count.
- `NOT COMPLIANT`: updates are outstanding.
- `UNKNOWN`: the scan failed, or at least one target could not be reached.

**15 Live dashboard** shows the state of this computer and refreshes every 5 seconds until you press a key.

## Settings

| Number | Setting | Notes |
|---|---|---|
| 1 | Update source | Microsoft Update also covers Office and other Microsoft products. It bypasses WSUS |
| 2 | Restart automatically | Restarts without asking when an update needs it |
| 3 | Never restart or ask | Turns off setting 2, and the other way round |
| 4 | Detailed module output | Shows the verbose messages of PSWindowsUpdate |
| 5 | Create restore points | Before installing, uninstalling and resetting. Not available on Windows Server |
| 6 | Logging | Records this session |
| 7 | KB exclusion list | Add, remove or clear. `5031234` and `KB5031234` are the same |
| 8 | Appearance and sounds | See below |

**Appearance and sounds**

| Setting | Values |
|---|---|
| Color theme | Default, Matrix, Amber, Ocean, HighContrast |
| Border style | Single, Double, Heavy, Rounded, ASCII |
| Banner | Standard, Slant, Cyberpunk |
| Color gradients | Need a terminal with 24-bit color, such as Windows Terminal |
| Banner animation, animation speed | Draws the banner line by line: Slow, Normal, Fast |
| Screen transitions | A short wipe between screens |
| Dashboard above the menu | Restart status, disk space, last scan, policies |
| Sounds | One switch for all, plus one for each event |
| Performance mode | Turns off all effects, sounds included |

Choose ASCII borders if the frame shows wrong characters. Effects are off in unattended runs and when the output goes to a file.

## Unattended mode

`-Action` runs once and never waits for input. The result is written as objects, so you can work with it in PowerShell.

| Action | Result |
|---|---|
| `Status` | One row per computer |
| `Scan` | One row per available update, with an `Excluded` column |
| `Install` | One row per update, with a `Result` column |
| `History` | The latest 50 entries |
| `Report` | The compliance report. As `.csv`, only its list of updates |

Differences from the menu:

- Problems in the pre-flight checks stop an installation with exit code 3. Warnings do not.
- A restore point that cannot be created is reported, and the installation continues.
- Nothing is restarted unless `AutoReboot` is on. Exit code 3010 tells you that a restart is needed.
- Missing software is not installed, and administrator rights are not requested. The run ends with 2 or 5.
- A damaged configuration file stops the run, because it could contain exclusions.

**Values in the `Result` column**

| Value | Meaning |
|---|---|
| `Installed` | Done |
| `Excluded` | Skipped, because the KB is on the exclusion list |
| `Submitted`, `SubmitFailed` | Remote target: the job was started, or could not be created |
| `NotInstalled` | Windows Update did not report a result |
| Anything else | The last state that Windows Update reported, such as `Failed` or `InstalledWithErrors` |

Exit code 1 means that at least one update has a result other than the first three (`Installed`, `Excluded`, `Submitted`), that a computer could not be reached, or that the run itself failed. The full list of exit codes is in the [README](README.md#unattended-use).

`Status` also works without administrator rights, but some values may then be missing. The `Problem` column names them, and the exit code is 1.

## Remote computers

Prepare each target once, as administrator on the target:

```powershell
Install-Module PSWindowsUpdate -Scope AllUsers
Enable-WURemoting
```

`Enable-WURemoting` opens firewall rules. Use it only in networks you trust, and check it against your own policies.

Windows does not let a remote session install updates. The script therefore creates a task named `WindowsUpdateManager` on the target, which installs as SYSTEM. It writes its log on the target:

```
C:\Windows\Temp\WindowsUpdateManager.log
```

From your computer, open `\\TARGET\admin$\Temp\WindowsUpdateManager.log`. "Submitted" means that the task was started, not that the updates are installed.

If a target cannot be reached, the script names it and continues with the others. Disk space checks, restore points and the installer status cover this computer only.

## Configuration file

Default location: `%APPDATA%\WindowsUpdateManager\config.json`

```json
{
  "ConfigVersion": 2,
  "UseMicrosoftUpdate": true,
  "AutoReboot": false,
  "IgnoreReboot": false,
  "Verbose": false,
  "TargetComputers": [],
  "CreateRestorePoint": true,
  "ExcludedKBs": [],
  "Visual": {
    "AsciiArtStyle": "Cyberpunk",
    "ColorTheme": "Default",
    "BorderStyle": "Double",
    "EnableGradients": true,
    "EnableAnimations": true,
    "AnimationSpeed": "Normal",
    "ShowTransitions": false,
    "ShowLiveDashboard": false,
    "EnableSounds": false,
    "PerformanceMode": false
  },
  "Sounds": {
    "Startup": true,
    "Success": true,
    "Error": true,
    "Warning": true,
    "Complete": true,
    "MenuClick": false
  }
}
```

Files from 3.0.0 work as they are. Missing settings get their default value, and invalid values are replaced. If the file cannot be read at all, the menu saves a copy with `.bad_` and the date in its name and starts with default settings.

## Logs and reports

Both folders are next to the configuration file:

| File | Content |
|---|---|
| `logs\ErrorLog_<date>.txt` | Errors with details. Only created when something goes wrong |
| `logs\Transcript_<date>.log` | The session, if logging is on |
| `reports\` | CSV exports and compliance reports from the menu |

The script does not delete old files.

## Troubleshooting

**The scan finds nothing, but Settings shows updates.** Compare the update source (menu 12). Optional and gradually released updates can appear in Settings first. Check the policies under Status.

**An update is not offered.** Status shows WSUS, pauses, deferrals and a pinned feature release. The update may also be hidden: try menu 6.

**No restore point is created.** System Protection is often off. Turn it on with `SystemPropertiesProtection.exe`. Windows also skips a restore point if there is one from the last 24 hours.

**The remote job cannot be created.** Check the steps under [Remote computers](#remote-computers) and that your account is an administrator on the target.

**Scans keep failing.** Restart, then use menu 9, restart again and scan.
