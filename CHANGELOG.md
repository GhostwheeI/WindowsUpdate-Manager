# Changelog

## Unreleased

- Added a double-click launcher that starts PowerShell with a process-scoped execution-policy bypass and leaves the window open after an error.

## 3.1.0

Existing configuration files keep working. Menu numbers 1 to 14 are unchanged.

### Fixed

- Install all, install selected, uninstall and reset quit without doing anything, even with restore points turned off.
- Status, install selected and hide selected stopped at a raw PowerShell parameter prompt.
- "Install all" ignored the KB exclusion list.
- A failed scan was reported as "up to date", and a failed installation as a success.
- The first-run wizard never appeared.
- Unhide used a parameter that does not exist, and remote install jobs could not run.
- Updates without a KB number were stored as "N/A" and used as a filter.
- The restart status was wrong.
- The compliance report ignored the update source, the target computers and the exclusion list.
- `-LogPath` did not start a log.
- A damaged configuration file was overwritten with defaults. The menu now keeps a copy, and unattended runs stop.
- The connection check used ping, which many networks block. A stopped update service was reported as a fault although Windows starts it on demand.

### Added

- `-Action` for unattended use, with `-OutputPath` and exit codes.
- Windows 11 detection, and the policies that hold updates back, in status and reports.
- Color themes, border styles, banner animation, transitions, sounds and a dashboard. These settings existed in 3.0.0 but did nothing.
- Live dashboard (menu 15).
- Automated tests on Windows 11 and Windows Server 2025.

### Changed

- Restore points use a method that also works in PowerShell 7, and the 24-hour limit is reported as such.
- Uninstalling uses DISM, which current cumulative updates require. If the package is not certain, nothing is removed.
- With remote targets, installs always run as a job on the target. Checks and restore points on the local computer are skipped.
- The menu fits a 30-line window. The script no longer resizes the window.
- PowerShell 7 is offered once, in the wizard, instead of at every start.
- Exports and reports are saved next to the configuration file instead of in the temp folder.
- `-Silent` on its own is rejected. Use it with `-Action`.

### Removed

- The `AutoAcceptEULA` setting. It had no effect; installing accepts the license terms.

## 3.0.0

- Banner styles, color gradients, sounds and new border characters.
