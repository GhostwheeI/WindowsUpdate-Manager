<#
.SYNOPSIS
  Menu-driven and unattended Windows Update management for Windows 11, Windows 10 and Windows Server.

.DESCRIPTION
  WindowsUpdate-Manager wraps the PSWindowsUpdate module. Run it without parameters for the
  interactive menu, or with -Action for a prompt-free run from Task Scheduler, Intune or an RMM tool.

  It can scan for, install, hide, unhide and uninstall updates, show update history, reset the
  Windows Update components, submit install jobs to remote computers and write a compliance report.
  A KB exclusion list is applied to every "install all" run, interactive or unattended.

.PARAMETER Action
  What to do. "Menu" (default) opens the interactive menu. Status, Scan, Install, History and
  Report run once without prompting and end with an exit code.

.PARAMETER OutputPath
  With -Action: also write the result to this file. The extension selects the format:
  .csv, .json, or anything else for plain text.

.PARAMETER ConfigPath
  Configuration file. Default: %APPDATA%\WindowsUpdateManager\config.json
  Logs and exported reports are stored next to it.

.PARAMETER LogPath
  Write a transcript of the session to this file.

.PARAMETER NoElevation
  Do not relaunch as administrator. Most operations will then fail unless already elevated.

.PARAMETER SkipDependencyCheck
  Import PSWindowsUpdate without offering to install it when it is missing.

.PARAMETER Silent
  Accepted together with -Action for compatibility; -Action never prompts. Not valid on its own.

.EXAMPLE
  .\WindowsUpdate-Manager.ps1
  Opens the interactive menu and requests administrator rights if needed.

.EXAMPLE
  .\WindowsUpdate-Manager.ps1 -Action Scan -OutputPath C:\Reports\updates.csv
  Lists available updates, also writing them to a CSV file.

.EXAMPLE
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File C:\Tools\WindowsUpdate-Manager.ps1 -Action Install -ConfigPath C:\ProgramData\WindowsUpdateManager\config.json
  Unattended installation, suitable for a scheduled task.

.NOTES
  Author  : Ghostwheel
  Version : 3.1.0

  Requires Windows PowerShell 5.1 or PowerShell 7, administrator rights, and the PSWindowsUpdate
  module (https://www.powershellgallery.com/packages/PSWindowsUpdate).

  Exit codes with -Action:
    0     Success
    1     The operation failed
    2     PSWindowsUpdate is missing or could not be loaded
    3     A pre-flight check failed
    5     Administrator rights are required
    3010  Success, restart required

  Provided "as-is" without warranty. Use at your own risk.
#>

[CmdletBinding()]
param(
  [ValidateSet('Menu', 'Status', 'Scan', 'Install', 'History', 'Report')]
  [string]$Action = 'Menu',

  [string]$OutputPath = '',

  [ValidateNotNullOrEmpty()]
  [string]$ConfigPath = (Join-Path ($env:APPDATA, $env:HOME | Where-Object { $_ } | Select-Object -First 1) 'WindowsUpdateManager\config.json'),

  [string]$LogPath = '',

  [switch]$NoElevation,

  [switch]$SkipDependencyCheck,

  [switch]$Silent
)

#region Script state

$script:Version = '3.1.0'
$script:ConfigVersion = 2
$script:Unattended = ($Action -ne 'Menu')
$script:ExitCode = 0
$script:Config = $null
$script:IsElevated = $false
$script:TranscriptOn = $false
$script:ErrorLogPath = ''
$script:SupportsAnsi = $false
$script:OriginalOutputEncoding = $null
$script:WindowsInfo = $null
$script:LastScan = @()
$script:LastScanTime = $null
$script:TargetErrors = @()

$script:MicrosoftUpdateServiceId = '7971f918-a847-4430-9279-4a52d1efe18d'
$script:RemoteLogFile = 'WindowsUpdateManager.log'

$script:AsciiArtStyles = @('Standard', 'Slant', 'Cyberpunk')
$script:BorderStyles = @('Single', 'Double', 'Heavy', 'Rounded', 'ASCII')
$script:AnimationSpeeds = @('Slow', 'Normal', 'Fast')

# A role set to $null uses the terminal's own foreground color.
$script:Themes = [ordered]@{
  Default      = @{ Accent = 'Cyan';   Text = $null;    Muted = 'Gray';       Success = 'Green'; Warning = 'Yellow'; Error = 'Red'; From = @(0, 255, 255);   To = @(0, 110, 255) }
  Matrix       = @{ Accent = 'Green';  Text = 'Green';  Muted = 'DarkGreen';  Success = 'Green'; Warning = 'Yellow'; Error = 'Red'; From = @(0, 255, 70);    To = @(0, 120, 30) }
  Amber        = @{ Accent = 'Yellow'; Text = 'Yellow'; Muted = 'DarkYellow'; Success = 'Green'; Warning = 'White';  Error = 'Red'; From = @(255, 200, 0);   To = @(200, 90, 0) }
  Ocean        = @{ Accent = 'Cyan';   Text = 'White';  Muted = 'DarkCyan';   Success = 'Green'; Warning = 'Yellow'; Error = 'Red'; From = @(120, 255, 220); To = @(0, 90, 200) }
  HighContrast = @{ Accent = 'White';  Text = 'White';  Muted = 'White';      Success = 'Green'; Warning = 'Yellow'; Error = 'Red'; From = @(255, 255, 255); To = @(255, 255, 255) }
}

$script:Borders = @{
  Single  = @{ TL = '┌'; TR = '┐'; BL = '└'; BR = '┘'; H = '─'; V = '│'; LJ = '├'; RJ = '┤' }
  Double  = @{ TL = '╔'; TR = '╗'; BL = '╚'; BR = '╝'; H = '═'; V = '║'; LJ = '╠'; RJ = '╣' }
  Heavy   = @{ TL = '┏'; TR = '┓'; BL = '┗'; BR = '┛'; H = '━'; V = '┃'; LJ = '┣'; RJ = '┫' }
  Rounded = @{ TL = '╭'; TR = '╮'; BL = '╰'; BR = '╯'; H = '─'; V = '│'; LJ = '├'; RJ = '┤' }
  ASCII   = @{ TL = '+'; TR = '+'; BL = '+'; BR = '+'; H = '-'; V = '|'; LJ = '+'; RJ = '+' }
}

# Single-quoted: the art contains backticks, which double quotes would swallow.
$script:AsciiArt = @{
  Standard = @'
 _    _ _           _                      _   _           _       _
| |  | (_)         | |                    | | | |         | |     | |
| |  | |_ _ __   __| | _____      _____   | | | |_ __   __| | __ _| |_ ___
| |/\| | | '_ \ / _` |/ _ \ \ /\ / / __|  | | | | '_ \ / _` |/ _` | __/ _ \
\  /\  / | | | | (_| | (_) \ V  V /\__ \  | |_| | |_) | (_| | (_| | ||  __/
 \/  \/|_|_| |_|\__,_|\___/ \_/\_/ |___/   \___/| .__/ \__,_|\__,_|\__\___|
                                                 | |
                                                 |_|

╔╦╗┌─┐┌┐┌┌─┐┌─┐┌─┐┬─┐
║║║├─┤│││├─┤│ ┬├┤ ├┬┘
╩ ╩┴ ┴┘└┘┴ ┴└─┘└─┘┴└─
'@

  Slant = @'
 _       ___           __                     __  __          __      __
| |     / (_)___  ____/ /___ _      _____   / / / /___  ____/ /___ _/ /____
| | /| / / / __ \/ __  / __ \ | /| / / __|  / / / / __ \/ __  / __ `/ __/ _ \
| |/ |/ / / / / / /_/ / /_/ / |/ |/ /\__ \  / /_/ / /_/ / /_/ / /_/ / /_/  __/
|__/|__/_/_/ /_/\__,_/\____/|__/|__//___/  \____/ .___/\__,_/\__,_/\__/\___/
                                                /_/

╔╦╗┌─┐┌┐┌┌─┐┌─┐┌─┐┬─┐
║║║├─┤│││├─┤│ ┬├┤ ├┬┘
╩ ╩┴ ┴┘└┘┴ ┴└─┘└─┘┴└─
'@

  Cyberpunk = @'
╦ ╦┬┌┐┌┌┬┐┌─┐┬ ┬┌─┐  ╦ ╦┌─┐┌┬┐┌─┐┌┬┐┌─┐
║║║││││ │││ ││││└─┐  ║ ║├─┘ ││├─┤ │ ├┤
╚╩╝┴┘└┘─┴┘└─┘└┴┘└─┘  ╚═╝┴  ─┴┘┴ ┴ ┴ └─┘
╔╦╗┌─┐┌┐┌┌─┐┌─┐┌─┐┬─┐
║║║├─┤│││├─┤│ ┬├┤ ├┬┘
╩ ╩┴ ┴┘└┘┴ ┴└─┘└─┘┴└─
'@
}

#endregion

#region Console output

function Initialize-Console {
  # SupportsVirtualTerminal is accurate in both Windows PowerShell 5.1 and PowerShell 7.
  try { $script:SupportsAnsi = [bool]$Host.UI.SupportsVirtualTerminal } catch { $script:SupportsAnsi = $false }

  if (-not $script:Unattended) {
    try {
      $script:OriginalOutputEncoding = [Console]::OutputEncoding
      [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    } catch {
      Write-Verbose "Console encoding could not be changed: $($_.Exception.Message)"
    }
  }
}

function Restore-Console {
  if ($null -eq $script:OriginalOutputEncoding) { return }
  try { [Console]::OutputEncoding = $script:OriginalOutputEncoding } catch { Write-Verbose $_.Exception.Message }
}

function Test-OutputRedirected {
  try { return [Console]::IsOutputRedirected } catch { return $true }
}

function Get-ConsoleSize {
  $size = @{ Width = 80; Height = 24 }
  try {
    $window = $Host.UI.RawUI.WindowSize
    if ($window.Width -gt 0) { $size.Width = $window.Width }
    if ($window.Height -gt 0) { $size.Height = $window.Height }
  } catch {
    Write-Verbose 'Console size is not available; assuming 80x24.'
  }
  return $size
}

function Get-LayoutWidth {
  # One column is left free so that a full-width line never wraps.
  return [Math]::Max(60, [Math]::Min(118, (Get-ConsoleSize).Width - 1))
}

function Test-VisualFeature {
  <# True when an effect is switched on and this session can and should show it. #>
  param(
    [Parameter(Mandatory)]
    [ValidateSet('EnableAnimations', 'ShowTransitions', 'EnableGradients', 'EnableSounds', 'ShowLiveDashboard')]
    [string]$Name
  )

  if ($script:Unattended -or $null -eq $script:Config) { return $false }
  if ($script:Config.Visual.PerformanceMode) { return $false }
  if (Test-OutputRedirected) { return $false }
  if ($Name -eq 'EnableGradients' -and -not $script:SupportsAnsi) { return $false }
  return [bool]$script:Config.Visual.$Name
}

function Get-Theme {
  $name = 'Default'
  if ($script:Config -and $script:Themes.Contains([string]$script:Config.Visual.ColorTheme)) {
    $name = [string]$script:Config.Visual.ColorTheme
  }
  return $script:Themes[$name]
}

function Write-Themed {
  param(
    [Parameter(Mandatory, Position = 0)]
    [AllowEmptyString()]
    [string]$Message,

    [ValidateSet('Accent', 'Text', 'Muted', 'Success', 'Warning', 'Error')]
    [string]$Role = 'Text',

    [switch]$NoNewline
  )

  $params = @{ Object = $Message; NoNewline = [bool]$NoNewline }
  $color = (Get-Theme)[$Role]
  if ($color) { $params.ForegroundColor = $color }
  Write-Host @params
}

function Write-Info {
  param([Parameter(Mandatory)][string]$Message)
  Write-Themed "[i] $Message" -Role Accent
}

function Write-Success {
  param([Parameter(Mandatory)][string]$Message)
  $mark = if ($script:Unattended) { 'OK' } else { '✓' }
  Write-Themed "[$mark] $Message" -Role Success
}

function Write-Warn {
  param([Parameter(Mandatory)][string]$Message)
  Write-Themed "[!] $Message" -Role Warning
  Invoke-Sound -Name Warning
}

function Write-Err {
  param(
    [Parameter(Mandatory)][string]$Message,
    [System.Management.Automation.ErrorRecord]$ErrorRecord
  )
  $mark = if ($script:Unattended) { 'ERROR' } else { '✗' }
  Write-Themed "[$mark] $Message" -Role Error
  Write-ErrorLog -Message $Message -ErrorRecord $ErrorRecord
  Invoke-Sound -Name Error
}

function Get-GradientText {
  <# Returns the text with a 24-bit color escape sequence before each character. #>
  param(
    [Parameter(Mandatory)][AllowEmptyString()][string]$Text,
    [Parameter(Mandatory)][int[]]$From,
    [Parameter(Mandatory)][int[]]$To
  )

  $esc = [char]27
  $last = [Math]::Max(1, $Text.Length - 1)
  $builder = New-Object System.Text.StringBuilder
  for ($i = 0; $i -lt $Text.Length; $i++) {
    $rgb = foreach ($c in 0..2) { [int]($From[$c] + ($To[$c] - $From[$c]) * $i / $last) }
    [void]$builder.Append("$esc[38;2;$($rgb -join ';')m").Append($Text[$i])
  }
  return $builder.Append("$esc[0m").ToString()
}

function Get-BoxLine {
  <# Builds the lines of a bordered box. Every line is exactly $Width characters. #>
  param(
    [string]$Title = '',
    [AllowEmptyCollection()][string[]]$Content = @(),
    [string]$Style = 'Double',
    [int]$Width = 80
  )

  if (-not $script:Borders.ContainsKey($Style)) { $Style = 'Double' }
  $b = $script:Borders[$Style]
  $inner = $Width - 2
  $fit = {
    param($text)
    $text = " $text"
    if ($text.Length -gt $inner) { $text = $text.Substring(0, $inner - 1) + '~' }
    $b.V + $text.PadRight($inner) + $b.V
  }

  $b.TL + ($b.H * $inner) + $b.TR
  if ($Title) {
    & $fit $Title
    if ($Content.Count -gt 0) { $b.LJ + ($b.H * $inner) + $b.RJ }
  }
  foreach ($line in $Content) { & $fit $line }
  $b.BL + ($b.H * $inner) + $b.BR
}

function Write-Box {
  param(
    [string]$Title = '',
    [AllowEmptyCollection()][string[]]$Content = @(),
    [string]$Role = 'Accent'
  )

  $lines = Get-BoxLine -Title $Title -Content $Content -Style $script:Config.Visual.BorderStyle -Width (Get-LayoutWidth)
  $theme = Get-Theme
  $useGradient = Test-VisualFeature EnableGradients
  foreach ($line in $lines) {
    if ($useGradient) {
      Write-Host (Get-GradientText -Text $line -From $theme.From -To $theme.To)
    } else {
      Write-Themed $line -Role $Role
    }
  }
}

function Show-Transition {
  if (-not (Test-VisualFeature ShowTransitions)) { return }
  # Ten steps of 15 ms keep the wipe under 200 ms.
  $step = [Math]::Max(1, [int]((Get-LayoutWidth) / 10))
  foreach ($i in 1..10) {
    Write-Themed ('░' * $step) -Role Accent -NoNewline
    Start-Sleep -Milliseconds 15
  }
}

function Clear-Screen {
  if ($script:Unattended -or (Test-OutputRedirected)) { return }
  Clear-Host
}

function Write-Header {
  param(
    [Parameter(Mandatory)][string]$Title,
    [switch]$NoTransition
  )

  if (-not $NoTransition) { Show-Transition }
  Clear-Screen

  $targets = if ($script:Config.TargetComputers.Count -gt 0) { $script:Config.TargetComputers -join ', ' } else { 'this computer' }
  $source = Get-UpdateSourceName
  $reboot = if ($script:Config.AutoReboot) { 'automatic' } elseif ($script:Config.IgnoreReboot) { 'suppressed' } else { 'ask' }
  $rights = if ($script:IsElevated) { 'administrator' } else { 'NOT ELEVATED - most operations will fail' }
  $logging = if ($script:TranscriptOn) { 'on' } else { 'off' }

  Write-Box -Title "Windows Update Manager $($script:Version) - $Title" -Content @(
    "Target: $targets   Source: $source"
    "$((Get-WindowsInfo).Summary)"
    "Restart: $reboot   Logging: $logging   Rights: $rights"
  )
}

function Show-Banner {
  Clear-Screen
  Invoke-Sound -Name Startup

  $style = [string]$script:Config.Visual.AsciiArtStyle
  if (-not $script:AsciiArt.ContainsKey($style)) { $style = 'Cyberpunk' }

  $theme = Get-Theme
  $useGradient = Test-VisualFeature EnableGradients
  $delay = 0
  if (Test-VisualFeature EnableAnimations) {
    $delay = switch ($script:Config.Visual.AnimationSpeed) { 'Slow' { 90 } 'Fast' { 15 } default { 40 } }
  }

  foreach ($line in ($script:AsciiArt[$style] -split "`r?`n")) {
    if ($useGradient) {
      Write-Host (Get-GradientText -Text $line -From $theme.From -To $theme.To)
    } else {
      Write-Themed $line -Role Accent
    }
    if ($delay) { Start-Sleep -Milliseconds $delay }
  }
  Write-Themed "`n  Version $($script:Version)`n" -Role Muted
}

function Invoke-Sound {
  param(
    [Parameter(Mandatory)]
    [ValidateSet('Startup', 'Success', 'Error', 'Warning', 'Complete', 'MenuClick')]
    [string]$Name
  )

  if (-not (Test-VisualFeature EnableSounds)) { return }
  if (-not $script:Config.Sounds.$Name) { return }

  $notes = switch ($Name) {
    'Startup'   { @(523, 100), @(659, 100), @(784, 150) }
    'Success'   { @(784, 100), @(1047, 200) }
    'Error'     { @(400, 200), @(300, 300) }
    'Warning'   { , @(600, 200) }
    'Complete'  { @(523, 100), @(659, 100), @(784, 100), @(1047, 300) }
    'MenuClick' { , @(800, 50) }
  }
  try {
    foreach ($note in $notes) { [Console]::Beep($note[0], $note[1]) }
  } catch {
    Write-Verbose 'This console cannot play sounds.'
  }
}

function Wait-Enter {
  param([string]$Message = 'Press Enter to continue')
  if ($script:Unattended) { return }
  Write-Host ''
  [void](Read-Host $Message)
}

function Read-YesNo {
  <# Asks a yes/no question. Unattended runs never prompt and take the default. #>
  param(
    [Parameter(Mandatory)][string]$Prompt,
    [switch]$DefaultYes
  )

  if ($script:Unattended) { return [bool]$DefaultYes }

  $suffix = if ($DefaultYes) { '[Y/n]' } else { '[y/N]' }
  $answer = Read-Host "$Prompt $suffix"
  if ([string]::IsNullOrWhiteSpace($answer)) { return [bool]$DefaultYes }
  return ($answer.Trim() -in @('y', 'yes'))
}

#endregion

#region Paths and logging

function Initialize-Path {
  # An elevated process starts in System32, so relative paths must be resolved before relaunching.
  $resolve = { param($p) $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($p) }
  $script:ConfigPath = & $resolve $script:ConfigPath
  if ($script:LogPath) { $script:LogPath = & $resolve $script:LogPath }
  if ($script:OutputPath) { $script:OutputPath = & $resolve $script:OutputPath }
}

function Get-DataFolder {
  <# Returns a folder next to the config file, creating it when needed. #>
  param([ValidateSet('logs', 'reports')][string]$Name)
  $folder = Join-Path (Split-Path -Parent $script:ConfigPath) $Name
  if (-not (Test-Path -LiteralPath $folder)) {
    New-Item -ItemType Directory -Path $folder -Force -ErrorAction Stop | Out-Null
  }
  return $folder
}

function Write-ErrorLog {
  <# Appends to the session's error log. The file is only created once there is something to write. #>
  param(
    [Parameter(Mandatory)][string]$Message,
    [System.Management.Automation.ErrorRecord]$ErrorRecord
  )

  try {
    if (-not $script:ErrorLogPath) {
      $script:ErrorLogPath = Join-Path (Get-DataFolder logs) ('ErrorLog_{0:yyyyMMdd_HHmmss}.txt' -f (Get-Date))
    }
    $lines = @('[{0:yyyy-MM-dd HH:mm:ss}] {1}' -f (Get-Date), $Message)
    if ($ErrorRecord) {
      $lines += '  Exception: {0}' -f $ErrorRecord.Exception.Message
      $lines += '  Category : {0}' -f $ErrorRecord.CategoryInfo.Category
      $lines += '  Location : {0}' -f ($ErrorRecord.InvocationInfo.PositionMessage -split "`r?`n" | Select-Object -First 1)
    }
    Add-Content -LiteralPath $script:ErrorLogPath -Value $lines -Encoding UTF8 -ErrorAction Stop
  } catch {
    # Logging must never break the operation being logged.
    Write-Verbose "Error log could not be written: $($_.Exception.Message)"
  }
}

function Start-Logging {
  $path = $script:LogPath
  try {
    if (-not $path) {
      $path = Join-Path (Get-DataFolder logs) ('Transcript_{0:yyyyMMdd_HHmmss}.log' -f (Get-Date))
    }
    Start-Transcript -Path $path -Append -ErrorAction Stop | Out-Null
    $script:TranscriptOn = $true
    Write-Success "Logging to $path"
  } catch {
    Write-Err "Logging could not be started: $($_.Exception.Message)" -ErrorRecord $_
  }
}

function Stop-Logging {
  if (-not $script:TranscriptOn) { return }
  try { Stop-Transcript | Out-Null } catch { Write-Verbose $_.Exception.Message }
  $script:TranscriptOn = $false
}

function Save-Result {
  <# Writes objects (CSV, JSON) or text lines to a file; the extension selects the format. #>
  param(
    [Parameter(Mandatory)][AllowNull()][AllowEmptyCollection()]$Data,
    [Parameter(Mandatory)][string]$Path,
    [string[]]$Text
  )

  $folder = Split-Path -Parent $Path
  if ($folder -and -not (Test-Path -LiteralPath $folder)) {
    New-Item -ItemType Directory -Path $folder -Force -ErrorAction Stop | Out-Null
  }

  switch ([IO.Path]::GetExtension($Path).ToLowerInvariant()) {
    '.csv' {
      $rows = @($Data)
      if ($rows.Count -gt 0) {
        $rows | Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding UTF8 -Force -ErrorAction Stop
      } else {
        Set-Content -LiteralPath $Path -Value '' -Encoding UTF8 -Force -ErrorAction Stop
      }
    }
    '.json' {
      # -InputObject keeps an empty or single-item list a JSON array.
      ConvertTo-Json -InputObject $Data -Depth 6 | Set-Content -LiteralPath $Path -Encoding UTF8 -Force -ErrorAction Stop
    }
    default {
      if (-not $Text) { $Text = @(($Data | Format-List | Out-String -Width 200).Trim()) }
      Set-Content -LiteralPath $Path -Value $Text -Encoding UTF8 -Force -ErrorAction Stop
    }
  }
}

function Export-Interactive {
  <# Offers to save results from a menu action. #>
  param(
    [Parameter(Mandatory)]$Data,
    [Parameter(Mandatory)][string]$Name
  )

  if (-not (Read-YesNo 'Export to CSV?')) { return }
  try {
    $path = Join-Path (Get-DataFolder reports) ('{0}_{1:yyyyMMdd_HHmmss}.csv' -f $Name, (Get-Date))
    Save-Result -Data $Data -Path $path
    Write-Success "Exported to $path"
    if (Read-YesNo 'Open the file?') { Start-Process -FilePath $path }
  } catch {
    Write-Err "Export failed: $($_.Exception.Message)" -ErrorRecord $_
  }
}

#endregion

#region Configuration

function Get-DefaultConfig {
  return [pscustomobject]@{
    ConfigVersion      = $script:ConfigVersion
    UseMicrosoftUpdate = $true
    AutoReboot         = $false
    IgnoreReboot       = $false
    Verbose            = $false
    TargetComputers    = @()
    CreateRestorePoint = $true
    ExcludedKBs        = @()
    Visual             = [pscustomobject]@{
      AsciiArtStyle     = 'Cyberpunk'
      ColorTheme        = 'Default'
      BorderStyle       = 'Double'
      EnableGradients   = $true
      EnableAnimations  = $true
      AnimationSpeed    = 'Normal'
      ShowTransitions   = $false
      ShowLiveDashboard = $false
      EnableSounds      = $false
      PerformanceMode   = $false
    }
    Sounds             = [pscustomobject]@{
      Startup   = $true
      Success   = $true
      Error     = $true
      Warning   = $true
      Complete  = $true
      MenuClick = $false
    }
  }
}

function ConvertTo-KBNumber {
  <# Returns "KB1234567" for "1234567", "kb1234567" or " KB1234567 "; nothing for anything else. #>
  param([AllowNull()][AllowEmptyString()][string]$Value)
  if ($Value -match '^\s*(?:KB)?\s*(\d{5,8})\s*$') { return "KB$($Matches[1])" }
}

function Update-ConfigSection {
  <# Adds missing settings and replaces values of the wrong type with their defaults. #>
  param($Section, $Default)

  foreach ($property in $Default.PSObject.Properties) {
    $existing = $Section.PSObject.Properties[$property.Name]
    if ($null -eq $existing) {
      $Section | Add-Member -NotePropertyName $property.Name -NotePropertyValue $property.Value
    } elseif ($property.Value -is [bool] -and $existing.Value -isnot [bool]) {
      # A hand-edited "false" is a non-empty string, which PowerShell would treat as true.
      $parsed = $false
      if ([bool]::TryParse([string]$existing.Value, [ref]$parsed)) {
        $existing.Value = $parsed
      } else {
        $existing.Value = $property.Value
      }
    }
  }
}

function Repair-Config {
  <# Brings a loaded configuration, including one written by v3.0, up to the current format. #>
  param([Parameter(Mandatory)]$Config)

  $default = Get-DefaultConfig
  $isOldFormat = ($null -eq $Config.PSObject.Properties['ConfigVersion'])

  foreach ($name in 'Visual', 'Sounds') {
    if ($Config.$name -isnot [pscustomobject]) {
      $Config | Add-Member -NotePropertyName $name -NotePropertyValue $default.$name -Force
    } else {
      Update-ConfigSection -Section $Config.$name -Default $default.$name
    }
  }
  Update-ConfigSection -Section $Config -Default $default

  if ($isOldFormat) {
    # v3.0 wrote every sound as off and offered no way to change them, so its master switch did
    # nothing. Keep a hand-edited selection; otherwise use the new defaults behind the master switch.
    $chosen = @($Config.Sounds.PSObject.Properties | Where-Object { $_.Value })
    if ($chosen.Count -gt 0) { $Config.Visual.EnableSounds = $true } else { $Config.Sounds = $default.Sounds }
    $Config.ConfigVersion = $script:ConfigVersion
  }

  $Config.TargetComputers = @($Config.TargetComputers | Where-Object { Test-ComputerName $_ })
  $Config.ExcludedKBs = @($Config.ExcludedKBs | ForEach-Object { ConvertTo-KBNumber $_ } | Select-Object -Unique)

  if ($Config.AutoReboot -and $Config.IgnoreReboot) { $Config.AutoReboot = $false }

  $allowed = @{
    AsciiArtStyle  = $script:AsciiArtStyles
    ColorTheme     = @($script:Themes.Keys)
    BorderStyle    = $script:BorderStyles
    AnimationSpeed = $script:AnimationSpeeds
  }
  foreach ($name in $allowed.Keys) {
    if ($Config.Visual.$name -notin $allowed[$name]) { $Config.Visual.$name = $default.Visual.$name }
  }

  return $Config
}

function Import-Config {
  <# Loads the configuration. Throws when the file exists but cannot be read, so that a damaged
     file is never mistaken for an empty exclusion list. #>
  if (-not (Test-Path -LiteralPath $script:ConfigPath)) { return Get-DefaultConfig }

  $loaded = Get-Content -LiteralPath $script:ConfigPath -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
  if ($loaded -isnot [pscustomobject]) { throw 'The file does not contain a JSON object.' }
  return Repair-Config -Config $loaded
}

function Save-Config {
  try {
    $folder = Split-Path -Parent $script:ConfigPath
    if (-not (Test-Path -LiteralPath $folder)) {
      New-Item -ItemType Directory -Path $folder -Force -ErrorAction Stop | Out-Null
    }
    $script:Config | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Force -ErrorAction Stop
  } catch {
    Write-Err "The configuration could not be saved: $($_.Exception.Message)" -ErrorRecord $_
  }
}

function Test-ComputerName {
  <# Names end up in command lines, so only host name characters are accepted. #>
  param([AllowNull()][AllowEmptyString()][string]$Name)
  return ($Name -match '^[A-Za-z0-9]([A-Za-z0-9._-]{0,253})$')
}

#endregion

#region Windows information and checks

function Get-WindowsInfo {
  <# Describes the local Windows installation. Cached, because it cannot change during a session. #>
  if ($script:WindowsInfo) { return $script:WindowsInfo }

  $os = $null
  $cv = $null
  try { $os = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop } catch { Write-ErrorLog 'Windows version query failed' $_ }
  try { $cv = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction Stop } catch { Write-ErrorLog 'Windows version registry read failed' $_ }

  $build = if ($os) { [int]$os.BuildNumber } elseif ($cv) { [int]$cv.CurrentBuildNumber } else { 0 }
  $isClient = ($os -and $os.ProductType -eq 1)
  $release = if ($cv.DisplayVersion) { $cv.DisplayVersion } else { $cv.ReleaseId }
  $fullBuild = if ($cv -and $null -ne $cv.UBR) { "$build.$($cv.UBR)" } else { "$build" }

  # The registry ProductName still reads "Windows 10" on Windows 11, so the build number decides.
  $isWindows11 = ($isClient -and $build -ge 22000)
  $name = if ($os) { ([string]$os.Caption -replace '^Microsoft\s+', '').Trim() } else { 'Unknown Windows version' }

  $script:WindowsInfo = [pscustomobject]@{
    Name         = $name
    Release      = $release
    Build        = $build
    FullBuild    = $fullBuild
    Architecture = if ($os) { $os.OSArchitecture } else { '' }
    IsClient     = $isClient
    IsWindows11  = $isWindows11
    Summary      = ("$name $release (build $fullBuild)" -replace '\s+', ' ')
  }
  return $script:WindowsInfo
}

function Get-UpdatePolicy {
  <# Reads the settings that most often explain why an update is not offered. #>
  $policy = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate' -ErrorAction SilentlyContinue
  $au = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate\AU' -ErrorAction SilentlyContinue
  $ux = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\WindowsUpdate\UX\Settings' -ErrorAction SilentlyContinue

  $wsus = if ($au.UseWUServer -eq 1 -and $policy.WUServer) { [string]$policy.WUServer } else { '' }
  $notes = @()

  if ($wsus) { $notes += "Managed by WSUS: $wsus" }
  if ($policy.TargetReleaseVersion -eq 1 -and $policy.TargetReleaseVersionInfo) {
    $notes += ("Held at feature release: $($policy.ProductVersion) $($policy.TargetReleaseVersionInfo)" -replace '\s+', ' ')
  }
  if ($policy.DeferQualityUpdatesPeriodInDays) { $notes += "Quality updates deferred by $($policy.DeferQualityUpdatesPeriodInDays) day(s)" }
  if ($policy.DeferFeatureUpdatesPeriodInDays) { $notes += "Feature updates deferred by $($policy.DeferFeatureUpdatesPeriodInDays) day(s)" }

  if ($ux.PauseUpdatesExpiryTime) {
    $until = [DateTimeOffset]::MinValue
    $culture = [Globalization.CultureInfo]::InvariantCulture
    if ([DateTimeOffset]::TryParse([string]$ux.PauseUpdatesExpiryTime, $culture, [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$until) -and $until -gt [DateTimeOffset]::UtcNow) {
      $notes += "Updates paused until $($until.LocalDateTime.ToString('yyyy-MM-dd'))"
    }
  }

  return [pscustomobject]@{ WsusServer = $wsus; Notes = $notes }
}

function Get-UpdateSourceName {
  if ($script:Config.UseMicrosoftUpdate) { return 'Microsoft Update' }
  if ((Get-UpdatePolicy).WsusServer) { return 'WSUS' }
  return 'Windows Update'
}

function Test-IsAdmin {
  try {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object Security.Principal.WindowsPrincipal($identity)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
  } catch {
    Write-ErrorLog 'Administrator check failed' $_
    return $false
  }
}

function Test-PendingReboot {
  <# Local check through the registry; PSWindowsUpdate's own cmdlet can ask to restart. #>
  $keys = @(
    'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired'
    'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending'
  )
  foreach ($key in $keys) { if (Test-Path -Path $key) { return $true } }
  return $false
}

function Get-FreeDiskSpace {
  <# Free space on the system drive in GB, or nothing when it cannot be determined. #>
  try {
    $drive = New-Object System.IO.DriveInfo($env:SystemDrive)
    return [Math]::Round($drive.AvailableFreeSpace / 1GB, 1)
  } catch {
    Write-ErrorLog 'Disk space check failed' $_
  }
}

function Test-UpdateConnectivity {
  <# Uses HTTP and the system proxy, like Windows Update does. Any HTTP answer, even an error
     status, proves that the server is reachable. #>
  $wsus = if ($script:Config.UseMicrosoftUpdate) { '' } else { (Get-UpdatePolicy).WsusServer }
  $urls = if ($wsus) { @($wsus) } else { @('http://download.windowsupdate.com', 'http://www.msftconnecttest.com/connecttest.txt') }

  foreach ($url in $urls) {
    try {
      Invoke-WebRequest -Uri $url -Method Head -UseBasicParsing -TimeoutSec 10 -ErrorAction Stop | Out-Null
      return $true
    } catch {
      if ($_.Exception.PSObject.Properties['Response'] -and $_.Exception.Response) { return $true }
    }
  }
  return $false
}

function Test-Preflight {
  <# Checks the local computer. Problems make success unlikely; warnings are worth knowing. #>
  $problems = @()
  $warnings = @()

  $free = Get-FreeDiskSpace
  if ($null -eq $free) {
    $warnings += 'Free disk space could not be determined.'
  } elseif ($free -lt 5) {
    $problems += "Only $free GB free on $env:SystemDrive. Updates need at least 5 GB; 10 GB is recommended."
  } elseif ($free -lt 10) {
    $warnings += "$free GB free on $env:SystemDrive. 10 GB is recommended."
  }

  # Windows starts wuauserv on demand, so "stopped" is normal. Only "disabled" prevents updating.
  try {
    $service = Get-CimInstance -ClassName Win32_Service -Filter "Name='wuauserv'" -ErrorAction Stop
    if (-not $service) { $problems += 'The Windows Update service (wuauserv) does not exist.' }
    elseif ($service.StartMode -eq 'Disabled') { $problems += 'The Windows Update service (wuauserv) is disabled.' }
  } catch {
    $warnings += 'The Windows Update service could not be checked.'
    Write-ErrorLog 'Service check failed' $_
  }

  if (-not (Test-UpdateConnectivity)) { $warnings += 'The update server could not be reached over HTTP.' }
  if (Test-PendingReboot) { $warnings += 'A restart is pending. Some updates may not install until it is done.' }

  return [pscustomobject]@{ Passed = ($problems.Count -eq 0); Problems = $problems; Warnings = $warnings }
}

function Confirm-Preflight {
  <# Shows the pre-flight result. Returns $true when the operation should go ahead. #>
  if ($script:Config.TargetComputers.Count -gt 0) {
    Write-Info 'Pre-flight checks cover this computer only and are skipped for remote targets.'
    return $true
  }

  Write-Info 'Running pre-flight checks...'
  $result = Test-Preflight
  foreach ($text in $result.Problems) { Write-Err $text }
  foreach ($text in $result.Warnings) { Write-Warn $text }

  if ($result.Passed -and $result.Warnings.Count -eq 0) { Write-Success 'All checks passed.' }
  if ($script:Unattended) { return $result.Passed }
  if ($result.Passed -and $result.Warnings.Count -eq 0) { return $true }
  return (Read-YesNo 'Continue anyway?' -DefaultYes:$result.Passed)
}

#endregion

#region Restore points

function New-SystemRestorePoint {
  <# Returns Created, Skipped (not wanted or not needed) or Failed.
     Uses the SystemRestore CIM class: Checkpoint-Computer does not exist in PowerShell 7. #>
  param([string]$Description = 'Windows Update Manager')

  if (-not $script:Config.CreateRestorePoint) { return 'Skipped' }
  if ($script:Config.TargetComputers.Count -gt 0) {
    Write-Info 'No restore point: they can only be created on this computer, not on remote targets.'
    return 'Skipped'
  }
  if (-not (Get-WindowsInfo).IsClient) {
    Write-Info 'No restore point: Windows Server does not support them.'
    return 'Skipped'
  }
  if (-not $script:IsElevated) {
    Write-Warn 'Restore points require administrator rights.'
    return 'Failed'
  }

  $getLatest = {
    Get-CimInstance -Namespace 'root/default' -ClassName SystemRestore -ErrorAction SilentlyContinue |
      Sort-Object -Property SequenceNumber | Select-Object -Last 1
  }

  try {
    Write-Info 'Creating a restore point...'
    $before = & $getLatest
    $arguments = @{
      Description      = $Description
      RestorePointType = [uint32]12   # MODIFY_SETTINGS
      EventType        = [uint32]100  # BEGIN_SYSTEM_CHANGE
    }
    $result = Invoke-CimMethod -Namespace 'root/default' -ClassName SystemRestore -MethodName CreateRestorePoint -Arguments $arguments -ErrorAction Stop

    if ($result.ReturnValue -eq 1058) {
      Write-Warn 'System Protection is turned off, so no restore point was created. To turn it on, run SystemPropertiesProtection.exe.'
      return 'Failed'
    }
    if ($result.ReturnValue -ne 0) { throw "Windows returned error $($result.ReturnValue)." }

    # Windows reports success without creating anything when the last restore point is less than 24
    # hours old. Otherwise the new one can take some seconds to appear.
    $isRecent = $false
    if ($before -and "$($before.CreationTime)" -match '^\d{14}') {
      $created = [datetime]::ParseExact($Matches[0], 'yyyyMMddHHmmss', [Globalization.CultureInfo]::InvariantCulture)
      $isRecent = (([datetime]::UtcNow - $created).TotalHours -lt 24)
    }
    $attempts = if ($isRecent) { 1 } else { 20 }
    for ($i = 1; $i -le $attempts; $i++) {
      $after = & $getLatest
      if ($after -and (-not $before -or $after.SequenceNumber -gt $before.SequenceNumber)) {
        Write-Success 'Restore point created.'
        return 'Created'
      }
      if ($i -lt $attempts) { Start-Sleep -Seconds 2 }
    }
    if ($isRecent) {
      Write-Info "No new restore point: Windows allows one per 24 hours. The existing one is '$($before.Description)'."
      return 'Skipped'
    }
    Write-Warn 'Windows accepted the request, but the restore point did not appear. Check System Protection.'
    return 'Failed'
  } catch {
    Write-Err "The restore point could not be created: $($_.Exception.Message)" -ErrorRecord $_
    return 'Failed'
  }
}

function Confirm-RestorePoint {
  <# Creates a restore point. Returns $true when the operation should go ahead. #>
  param([Parameter(Mandatory)][string]$Description)

  if ((New-SystemRestorePoint -Description $Description) -ne 'Failed') { return $true }
  if ($script:Unattended) {
    Write-Warn 'Continuing without a restore point.'
    return $true
  }
  return (Read-YesNo 'Continue without a restore point?')
}

#endregion

#region Dependencies and elevation

function Get-HostExecutable {
  <# Path of the PowerShell that is running this script. #>
  $path = (Get-Process -Id $PID).Path
  if ($path -match 'powershell_ise\.exe$') { return (Join-Path $PSHOME 'powershell.exe') }
  # The Microsoft Store build cannot be elevated through its real path, only through its alias.
  if ($path -match '\\WindowsApps\\') { return 'pwsh.exe' }
  return $path
}

function Get-RelaunchArgument {
  $arguments = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$PSCommandPath`"", '-ConfigPath', "`"$script:ConfigPath`"")
  if ($script:LogPath) { $arguments += '-LogPath', "`"$script:LogPath`"" }
  if ($script:SkipDependencyCheck) { $arguments += '-SkipDependencyCheck' }
  return $arguments
}

function Start-ElevatedInstance {
  <# Relaunches the interactive menu as administrator. Returns $true when the new window opened. #>
  Write-Info 'Administrator rights are required. Windows will ask for permission.'
  try {
    Start-Process -FilePath (Get-HostExecutable) -ArgumentList (Get-RelaunchArgument) -Verb RunAs -ErrorAction Stop
    return $true
  } catch {
    Write-Err "Elevation failed or was declined: $($_.Exception.Message)" -ErrorRecord $_
    Write-Warn 'Continuing without administrator rights. Most operations will fail.'
    Wait-Enter
    return $false
  }
}

function Initialize-Gallery {
  <# Prepares Windows PowerShell 5.1 for the PowerShell Gallery; PowerShell 7 needs neither step. #>
  if ($PSVersionTable.PSVersion.Major -ge 6) { return }

  # 5.1 may not enable TLS 1.2, which the gallery requires.
  [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

  if (Get-PackageProvider -Name NuGet -ListAvailable -ErrorAction SilentlyContinue) { return }
  Write-Info 'Installing the NuGet package provider...'
  $scope = if ($script:IsElevated) { 'AllUsers' } else { 'CurrentUser' }
  Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope $scope -Force -ErrorAction Stop | Out-Null
}

function Get-GalleryModuleVersion {
  Initialize-Gallery
  if (Get-Command Find-Module -ErrorAction SilentlyContinue) {
    return [version](Find-Module -Name PSWindowsUpdate -Repository PSGallery -ErrorAction Stop).Version
  }
  return [version](Find-PSResource -Name PSWindowsUpdate -Repository PSGallery -ErrorAction Stop | Select-Object -First 1).Version
}

function Install-GalleryModule {
  <# Installs the latest PSWindowsUpdate, for all users when possible so that SYSTEM tasks find it. #>
  $scope = if ($script:IsElevated) { 'AllUsers' } else { 'CurrentUser' }
  Initialize-Gallery

  if (Get-Command Install-Module -ErrorAction SilentlyContinue) {
    Install-Module -Name PSWindowsUpdate -Repository PSGallery -Scope $scope -Force -AllowClobber -ErrorAction Stop
  } else {
    Install-PSResource -Name PSWindowsUpdate -Repository PSGallery -Scope $scope -TrustRepository -ErrorAction Stop
  }
}

function Get-InstalledModuleVersion {
  $module = Get-Module -ListAvailable -Name PSWindowsUpdate | Sort-Object Version -Descending | Select-Object -First 1
  if ($module) { return $module.Version }
}

function Initialize-Dependency {
  <# Makes PSWindowsUpdate available. Returns $true on success. #>
  if (-not $script:SkipDependencyCheck -and -not (Get-InstalledModuleVersion)) {
    $manual = 'Install-Module PSWindowsUpdate -Scope AllUsers'
    if ($script:Unattended) {
      Write-Err "The PSWindowsUpdate module is not installed. Unattended runs do not install software; run this once as administrator: $manual"
      return $false
    }
    Write-Warn 'The PSWindowsUpdate module is required and not installed.'
    if (-not (Read-YesNo 'Install it from the PowerShell Gallery now?' -DefaultYes)) { return $false }
    try {
      Write-Info 'Installing PSWindowsUpdate...'
      Install-GalleryModule
      Write-Success 'PSWindowsUpdate installed.'
    } catch {
      Write-Err "Installation failed: $($_.Exception.Message)" -ErrorRecord $_
      Write-Info "To install it manually, run as administrator: $manual"
      return $false
    }
  }

  try {
    Import-Module PSWindowsUpdate -ErrorAction Stop -WarningAction SilentlyContinue
    return $true
  } catch {
    Write-Err "PSWindowsUpdate could not be loaded: $($_.Exception.Message)" -ErrorRecord $_
    return $false
  }
}

function Show-PowerShell7Offer {
  <# Part of the first-run wizard, so the question is asked once. #>
  if ($PSVersionTable.PSVersion.Major -ge 7) { return }
  if (Get-Command pwsh.exe -ErrorAction SilentlyContinue) {
    Write-Info 'PowerShell 7 is installed. You can start this script with pwsh.exe as well.'
    return
  }

  Write-Info 'Windows PowerShell 5.1 is fully supported. PowerShell 7 is optional.'
  if (-not (Read-YesNo 'Install the current PowerShell 7 with winget?')) { return }

  if (Get-Command winget.exe -ErrorAction SilentlyContinue) {
    & winget.exe install --id Microsoft.PowerShell --source winget --accept-package-agreements --accept-source-agreements | Out-Host
    if ($LASTEXITCODE -eq 0) {
      Write-Success 'PowerShell 7 installed. This session continues in Windows PowerShell 5.1.'
      return
    }
    Write-Warn "winget ended with code $LASTEXITCODE."
  }
  Write-Info 'Download it from https://aka.ms/install-powershell'
}

#endregion

#region Update engine

function Get-WUParameter {
  <# Builds the parameters shared by the PSWindowsUpdate cmdlets.
     Confirmation is always off: the module asks on nearly every cmdlet, this script asks its own
     questions, and an unattended run would otherwise wait forever. #>
  param(
    [switch]$Source,
    [switch]$Reboot
  )

  $params = @{ Confirm = $false; ErrorAction = 'Stop' }
  if ($script:Config.Verbose) { $params.Verbose = $true }
  if ($Source -and $script:Config.UseMicrosoftUpdate) { $params.MicrosoftUpdate = $true }
  if ($Reboot) {
    # With neither switch the module asks whether to restart. This script asks instead, in the menu only.
    if ($script:Config.AutoReboot) { $params.AutoReboot = $true } else { $params.IgnoreReboot = $true }
  }
  return $params
}

function Expand-Result {
  <# PSWindowsUpdate can return several results as one collection object. Passes them on one by one. #>
  param([Parameter(ValueFromPipeline)]$InputObject)
  process { foreach ($entry in $InputObject) { if ($null -ne $entry) { $entry } } }
}

function ConvertTo-DateText {
  <# Text sorts and exports the same everywhere; Windows PowerShell 5.1 writes dates to JSON as
     /Date(...)/. Windows reports "never" as the year 1601, which becomes nothing. #>
  param([AllowNull()]$Date)
  if ($Date -is [datetime] -and $Date.Year -gt 1980) { return $Date.ToString('yyyy-MM-dd HH:mm:ss') }
}

function Invoke-ForEachTarget {
  <# Runs a script block once for this computer, or once per target computer. It receives a hashtable
     to splat (empty, or ComputerName) and the computer's name. One unreachable target does not stop
     the others: its error is kept in $script:TargetErrors. When every target fails, this throws. #>
  param([Parameter(Mandatory)][scriptblock]$ScriptBlock)

  $script:TargetErrors = @()
  $targets = @($script:Config.TargetComputers)
  if ($targets.Count -eq 0) {
    & $ScriptBlock @{} $env:COMPUTERNAME
    return
  }

  foreach ($target in $targets) {
    try {
      & $ScriptBlock @{ ComputerName = $target } $target
    } catch {
      $script:TargetErrors += "${target}: $($_.Exception.Message)"
      Write-Err "${target}: $($_.Exception.Message)" -ErrorRecord $_
    }
  }
  if ($script:TargetErrors.Count -eq $targets.Count) { throw 'No target computer could be reached.' }
}

function Register-MicrosoftUpdate {
  <# Scans against Microsoft Update fail until the service is registered. #>
  param([hashtable]$Remote = @{})

  if (-not $script:Config.UseMicrosoftUpdate) { return }
  try {
    $params = Get-WUParameter
    # Compared by ID, because the service name is localized.
    $registered = @(Get-WUServiceManager @params @Remote | Expand-Result | Where-Object { $_.ServiceID -eq $script:MicrosoftUpdateServiceId })
    if ($registered.Count -gt 0) { return }
    Write-Info 'Registering the Microsoft Update service...'
    Add-WUServiceManager -MicrosoftUpdate @params @Remote | Out-Null
  } catch {
    Write-Warn 'Microsoft Update could not be registered. If the scan fails, switch the update source to Windows Update in Settings.'
    Write-ErrorLog 'Microsoft Update registration failed' $_
  }
}

function ConvertTo-UpdateItem {
  <# Reduces a PSWindowsUpdate result to the values this script displays, exports and installs by. #>
  param(
    [Parameter(Mandatory, ValueFromPipeline)]$Update,
    [string]$ComputerName = $env:COMPUTERNAME
  )

  process {
    $kb = ConvertTo-KBNumber ([string]$Update.KB)
    if (-not $kb) {
      foreach ($id in $Update.KBArticleIDs) {
        $kb = ConvertTo-KBNumber ([string]$id)
        if ($kb) { break }
      }
    }
    $size = $null
    if ($Update.MaxDownloadSize) { $size = [Math]::Round([double]$Update.MaxDownloadSize / 1MB, 1) }

    [pscustomobject]@{
      ComputerName   = $ComputerName
      KB             = [string]$kb
      Title          = [string]$Update.Title
      Severity       = [string]$Update.MsrcSeverity
      SizeMB         = $size
      Excluded       = [bool]($kb -and $kb -in $script:Config.ExcludedKBs)
      UpdateID       = [string]$Update.Identity.UpdateID
      RevisionNumber = $Update.Identity.RevisionNumber
    }
  }
}

function Invoke-UpdateScan {
  <# Returns the available updates and remembers them for the "selected" menu actions. #>
  param([hashtable]$Filter = @{})

  $script:LastScan = @()
  $script:LastScanTime = $null
  $params = Get-WUParameter -Source
  foreach ($key in $Filter.Keys) { $params[$key] = $Filter[$key] }

  $items = @(Invoke-ForEachTarget {
      param($remote, $computer)
      Register-MicrosoftUpdate -Remote $remote
      Get-WindowsUpdate @params @remote | Expand-Result | ConvertTo-UpdateItem -ComputerName $computer
    })
  $script:LastScan = $items
  $script:LastScanTime = Get-Date
  return $items
}

function Get-UpdateSelector {
  <# Identifies updates for the module: by update ID, or by KB when an ID is missing. #>
  param(
    [Parameter(Mandatory)][object[]]$Item,
    [switch]$IdOnly
  )

  $ids = @($Item | Where-Object { $_.UpdateID -as [guid] } | ForEach-Object { $_.UpdateID } | Select-Object -Unique)
  if (@($Item | Where-Object { -not ($_.UpdateID -as [guid]) }).Count -eq 0) { return @{ UpdateID = $ids } }

  if ($IdOnly) { throw 'At least one selected update has no update ID.' }
  $unnamed = @($Item | Where-Object { -not $_.KB })
  if ($unnamed.Count -gt 0) { throw "This update has neither an ID nor a KB number: $($unnamed[0].Title)" }
  return @{ KBArticleID = @($Item | ForEach-Object { $_.KB } | Select-Object -Unique) }
}

function New-InstallRow {
  param([Parameter(Mandatory)]$Item, [Parameter(Mandatory)][string]$Result)
  return [pscustomobject]@{ ComputerName = $Item.ComputerName; KB = $Item.KB; Title = $Item.Title; Result = $Result }
}

function Install-LocalUpdate {
  <# Installs the given updates on this computer in one call, so that an automatic restart comes
     after the last update and not after the first. Returns one row per update. #>
  param([Parameter(Mandatory)][object[]]$Item)

  $params = Get-WUParameter -Source -Reboot
  $params += Get-UpdateSelector -Item $Item

  # The module reports each update once per stage: accepted, downloaded, installed.
  $results = @{}
  Install-WindowsUpdate @params -AcceptAll | Expand-Result | Where-Object { $_.Title } | ForEach-Object {
    $title = [string]$_.Title
    $isFailure = ([string]$results[$title] -match 'Failed|Aborted|WithErrors')
    if (-not $isFailure) { $results[$title] = [string]$_.Result }
    Write-Themed ('  {0,-12} {1,-10} {2}' -f $_.Result, $_.KB, $title) -Role Muted
  }

  foreach ($update in $Item) {
    $result = if ($results[$update.Title]) { $results[$update.Title] } else { 'NotInstalled' }
    if ($result -ne 'Installed') { Write-ErrorLog "$($result): $($update.KB) $($update.Title)" }
    New-InstallRow -Item $update -Result $result
  }
}

function Install-UpdateItem {
  <# Installs updates here, or hands them to a job on each target. Returns one row per update. #>
  param([Parameter(Mandatory)][object[]]$Item)

  if ($script:Config.TargetComputers.Count -eq 0) { return @(Install-LocalUpdate -Item $Item) }

  foreach ($group in ($Item | Group-Object -Property ComputerName)) {
    $ids = @((Get-UpdateSelector -Item $group.Group -IdOnly).UpdateID)
    $submitted = Submit-RemoteInstall -ComputerName $group.Name -UpdateID $ids
    $result = if ($submitted) { 'Submitted' } else { 'SubmitFailed' }
    foreach ($update in $group.Group) { New-InstallRow -Item $update -Result $result }
  }
}

function Get-RemoteInstallScript {
  <# Builds the command for a remote job. The module runs it as powershell.exe -Command "...", so it
     must be a single line without double quotes, and every inserted value must be validated. #>
  param(
    [bool]$MicrosoftUpdate,
    [bool]$AutoReboot,
    [AllowEmptyCollection()][string[]]$ExcludedKB = @(),
    [AllowEmptyCollection()][string[]]$UpdateID = @()
  )

  $quote = { param($values) ($values | ForEach-Object { "'$_'" }) -join ',' }
  $kbs = @($ExcludedKB | ForEach-Object { ConvertTo-KBNumber $_ })
  $ids = @($UpdateID | Where-Object { $_ -as [guid] })
  if ($ids.Count -ne $UpdateID.Count) { throw 'An update ID is not valid.' }

  $command = 'Install-WindowsUpdate -AcceptAll -Confirm:$false'
  if ($MicrosoftUpdate) { $command += ' -MicrosoftUpdate' }
  $command += if ($AutoReboot) { ' -AutoReboot' } else { ' -IgnoreReboot' }
  if ($ids.Count -gt 0) { $command += " -UpdateID $(& $quote $ids)" }
  elseif ($kbs.Count -gt 0) { $command += " -NotKBArticleID $(& $quote $kbs)" }

  $prepare = 'Import-Module PSWindowsUpdate; '
  if ($MicrosoftUpdate) { $prepare += 'Add-WUServiceManager -MicrosoftUpdate -Confirm:$false | Out-Null; ' }
  # The script block makes sure that a failing Import-Module is logged as well.
  return "& { $prepare$command } *>&1 | Out-File `$env:SystemRoot\Temp\$script:RemoteLogFile -Append"
}

function Submit-RemoteInstall {
  <# Windows does not allow a remote session to install updates, so the work is handed to a
     scheduled task that runs as SYSTEM on each target. #>
  param(
    [Parameter(Mandatory)][string[]]$ComputerName,
    [bool]$MicrosoftUpdate = $script:Config.UseMicrosoftUpdate,
    [bool]$AutoReboot = $script:Config.AutoReboot,
    [AllowEmptyCollection()][string[]]$UpdateID = @()
  )

  $jobScript = Get-RemoteInstallScript -MicrosoftUpdate $MicrosoftUpdate -AutoReboot $AutoReboot -ExcludedKB $script:Config.ExcludedKBs -UpdateID $UpdateID
  $params = Get-WUParameter
  $succeeded = 0
  foreach ($computer in $ComputerName) {
    try {
      Invoke-WUJob @params -ComputerName $computer -TaskName 'WindowsUpdateManager' -Script $jobScript -RunNow -Force | Out-Null
      Write-Success "${computer}: install job started. Log: \\$computer\admin`$\Temp\$script:RemoteLogFile"
      $succeeded++
    } catch {
      Write-Err "${computer}: the job could not be created: $($_.Exception.Message)" -ErrorRecord $_
    }
  }
  if ($succeeded -lt $ComputerName.Count) {
    Write-Info 'Targets need PSWindowsUpdate installed and remote access enabled (Enable-WURemoting on the target).'
  }
  return ($succeeded -eq $ComputerName.Count)
}

function Find-UpdatePackage {
  <# Finds the installed DISM package(s) for a KB. Cumulative updates are named after their build
     number ("Package_for_RollupFix...26100.4652"), so their details and the update history are
     searched as well. #>
  param([Parameter(Mandatory)][string]$KB)

  $installed = @(Get-WindowsPackage -Online -ErrorAction Stop | Where-Object { "$($_.PackageState)" -in 'Installed', 'InstallPending' })

  $named = @($installed | Where-Object { $_.PackageName -match "^Package_for_$KB~" })
  if ($named.Count -gt 0) { return $named }

  $rollups = @($installed | Where-Object { $_.PackageName -match '^Package_for_\w*Rollup' })
  $described = @(foreach ($package in $rollups) {
      $detail = Get-WindowsPackage -Online -PackageName $package.PackageName -ErrorAction SilentlyContinue
      if ("$($detail.Description) $($detail.SupportInformation)" -match "\b(KB)?$($KB.Substring(2))\b") { $package }
    })
  if ($described.Count -gt 0) { return $described }

  $params = Get-WUParameter
  # Only the part after the dot is compared: version 25H2 calls itself 26200, its packages say 26100.
  $revisions = @(Get-WUHistory @params -Last 200 | Expand-Result | Where-Object { $_.Title -match "\b$KB\b" -and $_.Title -match '\(\d{5}\.(\d+)\)' } |
      ForEach-Object { [regex]::Match($_.Title, '\(\d{5}\.(\d+)\)').Groups[1].Value } | Select-Object -Unique)
  return @($rollups | Where-Object {
      $version = ($_.PackageName -split '~')[-1]
      $version -match '^\d{5}\.(\d+)\.' -and $Matches[1] -in $revisions
    })
}

function Get-StatusObject {
  <# Update status of one computer; without -ComputerName, of this one. #>
  param([string]$ComputerName)

  $status = [ordered]@{
    ComputerName       = if ($ComputerName) { $ComputerName } else { $env:COMPUTERNAME }
    Windows            = ''
    RestartPending     = $null
    InstallerBusy      = $null
    LastSearch         = $null
    LastInstallation   = $null
    FreeDiskGB         = $null
    Policies           = ''
    Problem            = ''
  }
  $problems = @()

  $remote = @{}
  if ($ComputerName) {
    $remote.ComputerName = $ComputerName
    try {
      $params = Get-WUParameter
      $status.RestartPending = [bool](Get-WURebootStatus @params @remote -Silent)
    } catch { $problems += "Restart status: $($_.Exception.Message)" }
  } else {
    $status.Windows = (Get-WindowsInfo).Summary
    $status.RestartPending = Test-PendingReboot
    $status.FreeDiskGB = Get-FreeDiskSpace
    $status.Policies = (Get-UpdatePolicy).Notes -join '; '
    try {
      $params = Get-WUParameter
      $status.InstallerBusy = [bool](Get-WUInstallerStatus @params -Silent)
    } catch { $problems += "Installer status: $($_.Exception.Message)" }
  }

  try {
    $params = Get-WUParameter
    $last = Get-WULastResults @params @remote | Expand-Result | Select-Object -First 1
    $status.LastSearch = ConvertTo-DateText $last.LastSearchSuccessDate
    $status.LastInstallation = ConvertTo-DateText $last.LastInstallationSuccessDate
  } catch { $problems += "Last results: $($_.Exception.Message)" }

  $status.Problem = $problems -join '; '
  foreach ($text in $problems) { Write-ErrorLog "$($status.ComputerName): $text" }
  return [pscustomobject]$status
}

function Get-StatusList {
  if ($script:Config.TargetComputers.Count -eq 0) { return @(Get-StatusObject) }
  return @($script:Config.TargetComputers | ForEach-Object { Get-StatusObject -ComputerName $_ })
}

function Get-HistoryItem {
  param([int]$Last = 50)
  $params = Get-WUParameter
  return @(Invoke-ForEachTarget {
      param($remote, $computer)
      Get-WUHistory @params @remote -Last $Last | Expand-Result |
        Select-Object @{ N = 'ComputerName'; E = { $computer } }, @{ N = 'Date'; E = { ConvertTo-DateText $_.Date } }, OperationName, Result, KB, Title
    })
}

function Get-ReportObject {
  $report = [ordered]@{
    Generated = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    Source    = Get-UpdateSourceName
    Compliant = $null
    Status    = @(Get-StatusList)
    Available = @()
    Excluded  = @()
    ScanError = ''
  }
  try {
    $updates = @(Invoke-UpdateScan)
    $report.Available = @($updates | Where-Object { -not $_.Excluded })
    $report.Excluded = @($updates | Where-Object { $_.Excluded })
    if ($script:TargetErrors.Count -gt 0) { throw ($script:TargetErrors -join '; ') }
    $report.Compliant = ($report.Available.Count -eq 0)
  } catch {
    # A failed scan must never read as "no updates available".
    $report.ScanError = $_.Exception.Message
    Write-ErrorLog 'Report scan failed' $_
  }
  return [pscustomobject]$report
}

function Format-Report {
  <# Renders a report object as text lines. #>
  param([Parameter(Mandatory)]$Report)

  $rule = '=' * 80
  $list = {
    param($items)
    foreach ($item in $items) { '  [{0}] {1}: {2}' -f $(if ($item.KB) { $item.KB } else { 'no KB' }), $item.ComputerName, $item.Title }
  }

  $rule
  'Windows Update Compliance Report'
  "Generated: $($Report.Generated)    Update source: $($Report.Source)"
  $rule
  ''
  if ($Report.ScanError) { "RESULT: UNKNOWN - the scan failed or is incomplete: $($Report.ScanError)" }
  elseif ($Report.Compliant) { 'RESULT: COMPLIANT - no outstanding updates' }
  else { "RESULT: NOT COMPLIANT - $($Report.Available.Count) outstanding update(s)" }
  ''
  'COMPUTERS'
  foreach ($status in $Report.Status) {
    foreach ($property in $status.PSObject.Properties) {
      if ($null -ne $property.Value -and "$($property.Value)" -ne '') { '  {0,-17}: {1}' -f $property.Name, $property.Value }
    }
    ''
  }
  if (-not $Report.ScanError -or $Report.Available.Count -gt 0) {
    "OUTSTANDING UPDATES ($($Report.Available.Count))"
    & $list $Report.Available
    ''
    "AVAILABLE BUT EXCLUDED BY KB LIST ($($Report.Excluded.Count))"
    & $list $Report.Excluded
    ''
  }
  $rule
}

#endregion

#region Selection

function ConvertTo-IndexList {
  <# Turns "1,3-5" or "all" into numbers from 1 to $Maximum. Throws on anything it cannot read, so
     that a typing error never installs the wrong update. #>
  param(
    [Parameter(Mandatory)][AllowEmptyString()][string]$Text,
    [Parameter(Mandatory)][int]$Maximum
  )

  if ($Text.Trim() -eq 'all') { return @(1..$Maximum) }

  $numbers = foreach ($part in ($Text -split '[,;\s]+' | Where-Object { $_ })) {
    if ($part -notmatch '^(\d{1,4})(?:-(\d{1,4}))?$') { throw "'$part' is not a number or a range." }
    $first = [int]$Matches[1]
    $last = if ($Matches[2]) { [int]$Matches[2] } else { $first }
    if ($first -lt 1 -or $last -gt $Maximum -or $first -gt $last) { throw "'$part' is outside 1-$Maximum." }
    $first..$last
  }
  return @($numbers | Select-Object -Unique)
}

function Format-Cell {
  <# Pads or truncates text to an exact width. #>
  param([AllowEmptyString()][string]$Text, [int]$Width)
  if ($Text.Length -gt $Width) { return $Text.Substring(0, [Math]::Max(0, $Width - 1)) + '~' }
  return $Text.PadRight($Width)
}

function Write-UpdateTable {
  param([Parameter(Mandatory)][object[]]$Item)

  $isRemote = ($script:Config.TargetComputers.Count -gt 0)
  $width = Get-LayoutWidth
  $number = 0

  Write-Host ''
  Write-Themed ('  #  KB          Size MB  Severity   ' + $(if ($isRemote) { 'Computer        ' }) + 'Title') -Role Accent
  foreach ($update in $Item) {
    $number++
    $line = '{0,3}  {1,-10}  {2,7}  {3,-9}  ' -f $number, $(if ($update.KB) { $update.KB } else { '-' }), $(if ($null -ne $update.SizeMB) { $update.SizeMB } else { '-' }), $(if ($update.Severity) { $update.Severity } else { '-' })
    if ($isRemote) { $line += (Format-Cell $update.ComputerName 14) + '  ' }
    if ($update.Excluded) { $line += '[excluded] ' }
    $role = if ($update.Excluded) { 'Muted' } elseif ($update.Severity -eq 'Critical') { 'Warning' } else { 'Text' }
    Write-Themed (Format-Cell ($line + $update.Title) $width).TrimEnd() -Role $role
  }
  Write-Host ''
}

function Select-UpdateItem {
  <# Lets the user choose from the list: in a grid window where possible, otherwise by number. #>
  param(
    [Parameter(Mandatory)][object[]]$Item,
    [Parameter(Mandatory)][string]$Title
  )

  if (Get-Command Out-GridView -ErrorAction SilentlyContinue) {
    try {
      Write-Info 'Select the updates in the window that opens, then choose OK.'
      return @($Item | Out-GridView -Title $Title -OutputMode Multiple -ErrorAction Stop)
    } catch {
      # Out-GridView exists but fails on Server Core and in remote sessions.
      Write-ErrorLog 'Out-GridView is not usable; using the console list' $_
    }
  }

  Write-UpdateTable -Item $Item
  while ($true) {
    $answer = Read-Host "$Title - numbers such as 1,3-5, 'all', or Enter to cancel"
    if ([string]::IsNullOrWhiteSpace($answer)) { return @() }
    try {
      return @(ConvertTo-IndexList -Text $answer -Maximum $Item.Count | ForEach-Object { $Item[$_ - 1] })
    } catch {
      Write-Warn $_.Exception.Message
    }
  }
}

function Get-ScanForSelection {
  <# Reuses a recent scan when the user agrees; otherwise scans again. #>
  if ($script:LastScan.Count -gt 0 -and $script:LastScanTime) {
    $age = [int]((Get-Date) - $script:LastScanTime).TotalMinutes
    if (Read-YesNo "Use the scan from $age minute(s) ago ($($script:LastScan.Count) update(s))?" -DefaultYes) { return $script:LastScan }
  }
  Write-Info 'Scanning. This can take several minutes...'
  return @(Invoke-UpdateScan)
}

function Read-KBNumber {
  param([Parameter(Mandatory)][string]$Prompt)
  $answer = Read-Host $Prompt
  if ([string]::IsNullOrWhiteSpace($answer)) { return }
  $kb = ConvertTo-KBNumber $answer
  if (-not $kb) { Write-Warn "'$answer' is not a KB number. Example: KB5031234" }
  return $kb
}

function Read-ScanFilter {
  <# Returns the module parameters for the chosen filter, plus the title text. #>
  if (-not (Read-YesNo 'Filter the results?')) { return @{ Parameters = @{}; Title = '' } }

  $parameters = @{}
  $title = (Read-Host 'Title contains (Enter for any)').Trim()
  $kb = Read-KBNumber 'KB number (Enter for any)'
  if ($kb) { $parameters.KBArticleID = $kb }

  Write-Host '  [1] All   [2] Security updates   [3] Critical updates   [4] Drivers'
  # Category names are localized; the IDs are the same everywhere.
  switch ((Read-Host 'Category [1]').Trim()) {
    '2' { $parameters.CategoryIDs = '0fa1201d-4330-4fa8-8ae9-b877473b6441' }
    '3' { $parameters.CategoryIDs = 'e6cf1350-c01b-414d-a61f-263d14d133b4' }
    '4' { $parameters.UpdateType = 'Driver' }
  }
  return @{ Parameters = $parameters; Title = $title }
}

#endregion

#region Menu actions

function Write-Status {
  param([Parameter(Mandatory)]$Status)
  foreach ($property in $Status.PSObject.Properties) {
    if ($property.Name -eq 'Problem' -and -not $property.Value) { continue }
    $value = $property.Value
    if ($null -eq $value) { $value = 'unknown' }
    elseif ($value -is [bool]) { $value = if ($value) { 'Yes' } else { 'No' } }
    elseif ("$value" -eq '') { $value = '-' }
    $role = 'Text'
    if ($property.Name -eq 'Problem' -or ($property.Name -eq 'RestartPending' -and $property.Value)) { $role = 'Warning' }
    Write-Themed ('  {0,-17}: {1}' -f $property.Name, $value) -Role $role
  }
  Write-Host ''
}

function Invoke-StatusAction {
  Write-Info 'Reading the update status...'
  Write-Host ''
  foreach ($status in (Get-StatusList)) { Write-Status $status }
}

function Invoke-ScanAction {
  $filter = Read-ScanFilter
  Write-Info 'Scanning. This can take several minutes...'
  try {
    $items = @(Invoke-UpdateScan -Filter $filter.Parameters)
  } catch {
    Write-Err "The scan failed: $($_.Exception.Message)" -ErrorRecord $_
    if ($script:Config.TargetComputers.Count -eq 0) {
      $check = Test-Preflight
      foreach ($text in @($check.Problems) + @($check.Warnings)) { Write-Warn "Possible cause: $text" }
    }
    return
  }

  if ($filter.Title) {
    $items = @($items | Where-Object { $_.Title -match [regex]::Escape($filter.Title) })
    $script:LastScan = $items
  }
  if ($items.Count -eq 0) {
    if ($script:TargetErrors.Count -gt 0) { Write-Warn 'No updates found on the computers that answered.' }
    elseif ($filter.Title -or $filter.Parameters.Count -gt 0) { Write-Info 'No updates match the filter.' }
    else { Write-Success 'No updates available.' }
    foreach ($note in (Get-UpdatePolicy).Notes) { Write-Info $note }
    return
  }

  Write-Success "$($items.Count) update(s) found."
  Write-UpdateTable -Item $items
  Invoke-Sound -Name Complete
  Export-Interactive -Data $items -Name 'Scan'
}

function Invoke-InstallAndReport {
  <# Shared by "install all" and "install selected": checks, restore point, install, result. #>
  param([Parameter(Mandatory)][object[]]$Item)

  if (-not (Confirm-Preflight)) { return }
  if (-not (Confirm-RestorePoint -Description 'Before Windows updates')) { return }

  Write-Info "Installing $($Item.Count) update(s). Do not turn off the computer."
  $rows = @(Install-UpdateItem -Item $Item)

  if ($script:Config.TargetComputers.Count -gt 0) {
    Write-Info 'The updates install in the background on the targets. Check the log files for the result.'
    return
  }

  $failed = @($rows | Where-Object { $_.Result -ne 'Installed' })
  Write-Host ''
  if ($failed.Count -eq 0) {
    Write-Success "All $($rows.Count) update(s) installed."
    Invoke-Sound -Name Complete
  } else {
    Write-Err "$($failed.Count) of $($rows.Count) update(s) were not installed:"
    foreach ($row in $failed) { Write-Themed "  $($row.Result): $($row.KB) $($row.Title)" -Role Error }
  }
  $script:LastScan = @()

  if (Test-PendingReboot) {
    if ($script:Config.AutoReboot) { Write-Warn 'Windows restarts to finish the installation.' }
    elseif ($script:Config.IgnoreReboot) { Write-Warn 'A restart is required to finish the installation.' }
    elseif (Read-YesNo 'A restart is required to finish the installation. Restart now?') { Restart-Computer -Force }
  }
}

function Invoke-InstallAllAction {
  Write-Info 'Scanning. This can take several minutes...'
  $found = @(Invoke-UpdateScan)
  $items = @($found | Where-Object { -not $_.Excluded })
  $excludedCount = $found.Count - $items.Count

  if ($excludedCount -gt 0) { Write-Warn "$excludedCount update(s) are on the KB exclusion list and will not be installed." }
  if ($items.Count -eq 0) {
    Write-Success 'Nothing to install.'
    return
  }

  Write-UpdateTable -Item $items
  if (-not (Read-YesNo "Install these $($items.Count) update(s)?")) { return }
  Invoke-InstallAndReport -Item $items
}

function Invoke-InstallSelectedAction {
  $found = @(Get-ScanForSelection)
  if ($found.Count -eq 0) { Write-Success 'Nothing to install.'; return }

  $items = @(Select-UpdateItem -Item $found -Title 'Install updates')
  if ($items.Count -eq 0) { Write-Info 'Nothing selected.'; return }

  $excluded = @($items | Where-Object { $_.Excluded })
  if ($excluded.Count -gt 0) {
    Write-Warn "On the KB exclusion list: $($excluded.KB -join ', ')"
    if (-not (Read-YesNo 'Install them anyway?')) { $items = @($items | Where-Object { -not $_.Excluded }) }
    if ($items.Count -eq 0) { Write-Info 'Nothing left to install.'; return }
  }

  Write-UpdateTable -Item $items
  if (-not (Read-YesNo "Install these $($items.Count) update(s)?")) { return }
  Invoke-InstallAndReport -Item $items
}

function Invoke-HideAction {
  $found = @(Get-ScanForSelection)
  if ($found.Count -eq 0) { Write-Info 'There are no updates to hide.'; return }

  $items = @(Select-UpdateItem -Item $found -Title 'Hide updates')
  if ($items.Count -eq 0) { Write-Info 'Nothing selected.'; return }
  Write-UpdateTable -Item $items
  if (-not (Read-YesNo "Hide these $($items.Count) update(s)?")) { return }

  $params = Get-WUParameter -Source
  $params += Get-UpdateSelector -Item $items
  $changed = @(Invoke-ForEachTarget {
      param($remote)
      Get-WindowsUpdate @params @remote -Hide | Expand-Result
    })
  $script:LastScan = @()

  if ($changed.Count -eq 0) { Write-Err 'Windows Update did not report any hidden update.'; return }
  Write-Success "$($changed.Count) update(s) hidden."
  Invoke-Sound -Name Success

  $new = @($items.KB | Where-Object { $_ -and $_ -notin $script:Config.ExcludedKBs } | Select-Object -Unique)
  if ($new.Count -gt 0 -and (Read-YesNo "Also add $($new -join ', ') to the exclusion list?" -DefaultYes)) {
    $script:Config.ExcludedKBs = @($script:Config.ExcludedKBs) + $new
    Save-Config
  }
}

function Invoke-UnhideAction {
  $kb = Read-KBNumber 'KB number to unhide'
  if (-not $kb) { return }

  $params = Get-WUParameter -Source
  $changed = @(Invoke-ForEachTarget {
      param($remote)
      Get-WindowsUpdate @params @remote -KBArticleID $kb -WithHidden -Hide:$false | Expand-Result
    })
  $script:LastScan = @()

  if ($changed.Count -gt 0) {
    Write-Success "$kb is visible again."
    Invoke-Sound -Name Success
  } else {
    Write-Warn "$kb was not found among the hidden updates."
  }
  if ($kb -in $script:Config.ExcludedKBs -and (Read-YesNo "$kb is still on the exclusion list. Remove it?" -DefaultYes)) {
    $script:Config.ExcludedKBs = @($script:Config.ExcludedKBs | Where-Object { $_ -ne $kb })
    Save-Config
  }
}

function Invoke-UninstallAction {
  $kb = Read-KBNumber 'KB number to uninstall'
  if (-not $kb) { return }

  if ($script:Config.TargetComputers.Count -gt 0) {
    if (-not (Read-YesNo "Uninstall $kb from $($script:Config.TargetComputers -join ', ')?")) { return }
    $params = Get-WUParameter
    Invoke-ForEachTarget {
      param($remote)
      Remove-WindowsUpdate @params @remote -KBArticleID $kb -IgnoreReboot | Out-Host
    }
    Write-Info 'Request sent. Restart the targets, then check their update history.'
    return
  }

  # wusa.exe cannot remove the combined cumulative updates of current Windows versions; DISM can.
  Write-Info "Looking for the package of $kb..."
  $packages = @(Find-UpdatePackage -KB $kb)
  if ($packages.Count -ne 1) {
    if ($packages.Count -eq 0) { Write-Warn "No installed package could be matched to $kb." }
    else {
      Write-Warn "$($packages.Count) packages match $kb. None is removed, because the right one is not certain:"
      foreach ($package in $packages) { Write-Themed "  $($package.PackageName)" -Role Muted }
    }
    Write-Info 'Uninstall it in Settings > Windows Update > Update history > Uninstall updates.'
    return
  }

  Write-Themed "  Package  : $($packages[0].PackageName)"
  Write-Themed "  Installed: $($packages[0].InstallTime)"
  if (-not (Read-YesNo "Uninstall $kb by removing this package?")) { return }
  if (-not (Confirm-RestorePoint -Description "Before uninstalling $kb")) { return }

  Write-Info 'Removing the package. This can take several minutes...'
  $result = Remove-WindowsPackage -Online -PackageName $packages[0].PackageName -NoRestart -ErrorAction Stop
  Write-Success "$kb removed."
  Invoke-Sound -Name Success
  if ($result.RestartNeeded -and (Read-YesNo 'A restart is required to finish. Restart now?')) { Restart-Computer -Force }
}

function Invoke-HistoryAction {
  $answer = (Read-Host 'Number of entries [50]').Trim()
  $last = 50
  if ($answer -and (-not [int]::TryParse($answer, [ref]$last) -or $last -lt 1)) {
    Write-Warn "'$answer' is not a valid number; showing 50 entries."
    $last = 50
  }

  $items = @(Get-HistoryItem -Last $last)
  if ($items.Count -eq 0) { Write-Info 'The update history is empty.'; return }

  $width = Get-LayoutWidth
  Write-Host ''
  Write-Themed ('  {0,-19}  {1,-12}  {2,-10}  {3}' -f 'Date', 'Result', 'KB', 'Title') -Role Accent
  foreach ($entry in $items) {
    $role = if ($entry.Result -match 'Failed|Aborted') { 'Error' } elseif ($entry.Result -match 'WithErrors') { 'Warning' } else { 'Text' }
    $prefix = if ($script:Config.TargetComputers.Count -gt 0) { "$($entry.ComputerName): " } else { '' }
    $line = '  {0,-19}  {1,-12}  {2,-10}  {3}{4}' -f $entry.Date, $entry.Result, $entry.KB, $prefix, $entry.Title
    Write-Themed (Format-Cell $line $width).TrimEnd() -Role $role
  }
  Write-Host ''
  Export-Interactive -Data $items -Name 'History'
}

function Invoke-ResetAction {
  if ($script:Config.TargetComputers.Count -gt 0) {
    Write-Warn 'Components can only be reset on this computer. Run the script on the target, or switch to this computer under Target computers.'
    return
  }
  Write-Warn 'This stops the update services, clears the update cache and re-registers the components.'
  Write-Info 'Update history shown in Settings is lost. Installed updates are not affected.'
  if (-not (Read-YesNo 'Reset the Windows Update components?')) { return }
  if (-not (Confirm-RestorePoint -Description 'Before Windows Update reset')) { return }

  $params = Get-WUParameter
  Reset-WUComponents @params | Out-Host
  Write-Success 'Reset finished. Restart the computer before the next scan.'
  Invoke-Sound -Name Success
}

function Invoke-ModuleAction {
  $installed = Get-InstalledModuleVersion
  Write-Info "Installed version: $installed"
  Write-Info 'Checking the PowerShell Gallery...'
  $latest = Get-GalleryModuleVersion
  Write-Info "Latest version   : $latest"

  if ($installed -and $installed -ge $latest) { Write-Success 'PSWindowsUpdate is up to date.'; return }
  if (-not (Read-YesNo "Install version ${latest}?" -DefaultYes)) { return }
  Install-GalleryModule
  Write-Success 'Installed. Restart this script to use the new version.'
}

function Set-TargetComputer {
  <# Validates and stores the target list. Returns $true when it was changed. #>
  param([Parameter(Mandatory)][AllowEmptyString()][string]$Text)

  $names = @($Text -split '[,;\s]+' | Where-Object { $_ } | Select-Object -Unique)
  $invalid = @($names | Where-Object { -not (Test-ComputerName $_) })
  if ($invalid.Count -gt 0) {
    Write-Warn "Not a valid computer name: $($invalid -join ', '). Nothing was changed."
    return $false
  }
  $script:Config.TargetComputers = $names
  # The remembered scan belongs to the previous targets.
  $script:LastScan = @()
  Save-Config
  return $true
}

function Invoke-TargetAction {
  $current = if ($script:Config.TargetComputers.Count -gt 0) { $script:Config.TargetComputers -join ', ' } else { 'this computer' }
  Write-Info "Current target: $current"
  Write-Info 'Remote targets need PSWindowsUpdate and remote access (Enable-WURemoting) set up.'
  Write-Host ''
  $answer = (Read-Host "Computer names separated by commas, 'local' for this computer, or Enter to keep").Trim()
  if (-not $answer) { return }
  if ($answer -eq 'local') { $answer = '' }
  if (Set-TargetComputer -Text $answer) { Write-Success 'Targets saved.' }
}

function Invoke-RemoteJobAction {
  $targets = @($script:Config.TargetComputers)
  if ($targets.Count -eq 0) {
    Write-Info 'No target computers are configured. Enter them for this job only.'
    $targets = @((Read-Host 'Computer names, separated by commas') -split '[,;\s]+' | Where-Object { $_ } | Select-Object -Unique)
    if ($targets.Count -eq 0) { return }
    $invalid = @($targets | Where-Object { -not (Test-ComputerName $_) })
    if ($invalid.Count -gt 0) { Write-Warn "Not a valid computer name: $($invalid -join ', ')"; return }
  }

  $excluded = if ($script:Config.ExcludedKBs.Count -gt 0) { $script:Config.ExcludedKBs -join ', ' } else { 'none' }
  $restart = if ($script:Config.AutoReboot) { 'automatic, if required' } else { 'suppressed' }
  Write-Info "Targets : $($targets -join ', ')"
  Write-Info "Installs: every available update. Excluded KBs: $excluded"
  Write-Info "Restart : $restart"
  if (-not (Read-YesNo 'Start the install job on these computers now?')) { return }
  if (Submit-RemoteInstall -ComputerName $targets) { Invoke-Sound -Name Success }
}

function Invoke-ReportAction {
  Write-Info 'Collecting status and scanning. This can take several minutes...'
  $report = Get-ReportObject
  $text = @(Format-Report -Report $report)
  $path = Join-Path (Get-DataFolder reports) ('Compliance_{0:yyyyMMdd_HHmmss}.txt' -f (Get-Date))
  Save-Result -Data $report -Path $path -Text $text
  Save-Result -Data $report -Path ([IO.Path]::ChangeExtension($path, '.json'))

  $text | Out-Host
  Write-Success "Report saved as text and JSON: $path"
  Invoke-Sound -Name Success
  if (Read-YesNo 'Open the report?') { Start-Process -FilePath $path }
}

#endregion

#region Settings

function Get-ToggleText {
  param([bool]$Value)
  if ($Value) { return 'On' }
  return 'Off'
}

function Get-NextValue {
  <# The value after the current one, starting over at the end. #>
  param([Parameter(Mandatory)][string[]]$Values, [string]$Current)
  return $Values[([Array]::IndexOf($Values, $Current) + 1) % $Values.Count]
}

function Switch-RebootSetting {
  <# Automatic restart and "never restart or ask" exclude each other. #>
  param([Parameter(Mandatory)][ValidateSet('AutoReboot', 'IgnoreReboot')][string]$Name)
  $other = if ($Name -eq 'AutoReboot') { 'IgnoreReboot' } else { 'AutoReboot' }
  $script:Config.$Name = -not $script:Config.$Name
  if ($script:Config.$Name) { $script:Config.$other = $false }
}

function Write-SettingLine {
  param([string]$Key, [string]$Name, [string]$Value, [string]$Hint = '')
  Write-Themed ('  {0,4} {1,-28}' -f "[$Key]", $Name) -NoNewline
  Write-Themed (' {0,-18}' -f $Value) -Role Accent -NoNewline
  Write-Themed " $Hint" -Role Muted
}

function Invoke-SettingsAction {
  while ($true) {
    Write-Header -Title 'Settings'
    $c = $script:Config
    Write-Host ''
    Write-SettingLine 1 'Update source' (Get-UpdateSourceName) 'Microsoft Update adds Office, drivers and other products'
    Write-SettingLine 2 'Restart automatically' (Get-ToggleText $c.AutoReboot) 'Restart without asking when an update needs it'
    Write-SettingLine 3 'Never restart or ask' (Get-ToggleText $c.IgnoreReboot) 'You restart the computer yourself'
    Write-SettingLine 4 'Detailed module output' (Get-ToggleText $c.Verbose)
    Write-SettingLine 5 'Create restore points' (Get-ToggleText $c.CreateRestorePoint) 'Before install, uninstall and reset'
    Write-SettingLine 6 'Logging' (Get-ToggleText $script:TranscriptOn) 'This session only'
    Write-SettingLine 7 'KB exclusion list' "$($c.ExcludedKBs.Count) KB(s)" 'Never installed by "install all"'
    Write-SettingLine 8 'Appearance and sounds' $c.Visual.ColorTheme
    Write-SettingLine 0 'Back' ''
    Write-Host ''

    switch ((Read-Host 'Choice').Trim()) {
      '1' {
        $c.UseMicrosoftUpdate = -not $c.UseMicrosoftUpdate
        $script:LastScan = @()
        Save-Config
        if ($c.UseMicrosoftUpdate -and (Get-UpdatePolicy).WsusServer) {
          Write-Warn 'This computer is managed by WSUS. Microsoft Update bypasses it.'
          Wait-Enter
        }
      }
      '2' { Switch-RebootSetting AutoReboot; Save-Config }
      '3' { Switch-RebootSetting IgnoreReboot; Save-Config }
      '4' { $c.Verbose = -not $c.Verbose; Save-Config }
      '5' { $c.CreateRestorePoint = -not $c.CreateRestorePoint; Save-Config }
      '6' {
        if ($script:TranscriptOn) { Stop-Logging; Write-Success 'Logging stopped.' } else { Start-Logging }
        Wait-Enter
      }
      '7' { Show-ExclusionMenu }
      '8' { Show-VisualMenu }
      '0' { return }
    }
  }
}

function Show-VisualMenu {
  while ($true) {
    Write-Header -Title 'Appearance and sounds'
    $v = $script:Config.Visual
    Write-Host ''
    Write-SettingLine 1 'Color theme' $v.ColorTheme ($script:Themes.Keys -join ', ')
    Write-SettingLine 2 'Border style' $v.BorderStyle ($script:BorderStyles -join ', ')
    Write-SettingLine 3 'Banner' $v.AsciiArtStyle ($script:AsciiArtStyles -join ', ')
    Write-SettingLine 4 'Color gradients' (Get-ToggleText $v.EnableGradients)
    Write-SettingLine 5 'Banner animation' (Get-ToggleText $v.EnableAnimations)
    Write-SettingLine 6 'Animation speed' $v.AnimationSpeed ($script:AnimationSpeeds -join ', ')
    Write-SettingLine 7 'Screen transitions' (Get-ToggleText $v.ShowTransitions)
    Write-SettingLine 8 'Dashboard above the menu' (Get-ToggleText $v.ShowLiveDashboard)
    Write-SettingLine 9 'Sounds' (Get-ToggleText $v.EnableSounds)
    Write-SettingLine 10 'Choose sounds'
    Write-SettingLine 11 'Performance mode' (Get-ToggleText $v.PerformanceMode) 'Turns off every effect above, sounds included'
    Write-SettingLine 12 'Preview the banner'
    Write-SettingLine 0 'Back'
    Write-Host ''

    $choice = (Read-Host 'Choice').Trim()
    switch ($choice) {
      '1' { $v.ColorTheme = Get-NextValue @($script:Themes.Keys) $v.ColorTheme }
      '2' { $v.BorderStyle = Get-NextValue $script:BorderStyles $v.BorderStyle }
      '3' { $v.AsciiArtStyle = Get-NextValue $script:AsciiArtStyles $v.AsciiArtStyle }
      '4' { $v.EnableGradients = -not $v.EnableGradients }
      '5' { $v.EnableAnimations = -not $v.EnableAnimations }
      '6' { $v.AnimationSpeed = Get-NextValue $script:AnimationSpeeds $v.AnimationSpeed }
      '7' { $v.ShowTransitions = -not $v.ShowTransitions }
      '8' { $v.ShowLiveDashboard = -not $v.ShowLiveDashboard }
      '9' { $v.EnableSounds = -not $v.EnableSounds; Invoke-Sound -Name Success }
      '10' { Show-SoundMenu }
      '11' { $v.PerformanceMode = -not $v.PerformanceMode }
      '12' { Show-Banner; Wait-Enter }
      '0' { return }
    }
    if ($choice -in @(1..9) + 11) { Save-Config }
  }
}

function Show-SoundMenu {
  $names = @($script:Config.Sounds.PSObject.Properties.Name)
  while ($true) {
    Write-Header -Title 'Sounds'
    Write-Host ''
    if (-not $script:Config.Visual.EnableSounds) { Write-Info 'Sounds are switched off as a whole. Turn them on under Appearance and sounds.' }
    for ($i = 0; $i -lt $names.Count; $i++) {
      Write-SettingLine ($i + 1) $names[$i] (Get-ToggleText $script:Config.Sounds.($names[$i]))
    }
    Write-SettingLine 0 'Back'
    Write-Host ''

    $answer = (Read-Host 'Choice').Trim()
    if ($answer -eq '0') { return }
    $number = 0
    if ([int]::TryParse($answer, [ref]$number) -and $number -ge 1 -and $number -le $names.Count) {
      $name = $names[$number - 1]
      $script:Config.Sounds.$name = -not $script:Config.Sounds.$name
      Save-Config
      if ($name -in 'Startup', 'Success', 'Error', 'Warning', 'Complete', 'MenuClick') { Invoke-Sound -Name $name }
    }
  }
}

function Show-ExclusionMenu {
  while ($true) {
    Write-Header -Title 'KB exclusion list'
    Write-Host ''
    Write-Info '"Install all", remote jobs and unattended installs skip these updates.'
    $list = if ($script:Config.ExcludedKBs.Count -gt 0) { $script:Config.ExcludedKBs -join ', ' } else { '(empty)' }
    Write-Themed "  $list"
    Write-Host ''
    Write-Themed '  [1] Add   [2] Remove   [3] Clear   [0] Back'

    switch ((Read-Host 'Choice').Trim()) {
      '1' {
        $kb = Read-KBNumber 'KB number to add'
        if ($kb -and $kb -notin $script:Config.ExcludedKBs) {
          $script:Config.ExcludedKBs = @($script:Config.ExcludedKBs) + $kb
          Save-Config
        } elseif (-not $kb) { Wait-Enter }
      }
      '2' {
        $kb = Read-KBNumber 'KB number to remove'
        if ($kb -and $kb -notin $script:Config.ExcludedKBs) { Write-Warn "$kb is not on the list."; Wait-Enter }
        elseif ($kb) {
          $script:Config.ExcludedKBs = @($script:Config.ExcludedKBs | Where-Object { $_ -ne $kb })
          Save-Config
        }
      }
      '3' {
        if (Read-YesNo 'Remove every KB from the list?') { $script:Config.ExcludedKBs = @(); Save-Config }
      }
      '0' { return }
    }
    # A remembered scan carries the old exclusion marks.
    foreach ($item in $script:LastScan) { $item.Excluded = [bool]($item.KB -and $item.KB -in $script:Config.ExcludedKBs) }
  }
}

function Show-FirstRunWizard {
  Write-Box -Title 'First run' -Content @('A few questions. Everything can be changed later under Settings.')
  Write-Host ''

  $script:Config.UseMicrosoftUpdate = Read-YesNo 'Also update Office and other Microsoft products (Microsoft Update)?' -DefaultYes
  if ($script:Config.UseMicrosoftUpdate -and (Get-UpdatePolicy).WsusServer) {
    Write-Warn 'This computer is managed by WSUS. Microsoft Update bypasses it.'
    $script:Config.UseMicrosoftUpdate = Read-YesNo 'Use Microsoft Update anyway?'
  }
  $script:Config.AutoReboot = Read-YesNo 'Restart automatically when an update requires it?'
  $script:Config.CreateRestorePoint = Read-YesNo 'Create a restore point before installing or removing updates?' -DefaultYes
  $script:Config.Visual.EnableSounds = Read-YesNo 'Play sounds?'
  Save-Config
  Write-Host ''
  Show-PowerShell7Offer
  Wait-Enter
}

#endregion

#region Main menu and dashboard

$script:MenuItems = @(
  [pscustomobject]@{ Number = 1; Column = 0; Group = 'UPDATES'; Name = 'Status'; Hint = 'Restart pending, last scan, policies'; Command = 'Invoke-StatusAction' }
  [pscustomobject]@{ Number = 2; Column = 0; Group = 'UPDATES'; Name = 'Scan for updates'; Hint = 'List what is available'; Command = 'Invoke-ScanAction' }
  [pscustomobject]@{ Number = 3; Column = 0; Group = 'UPDATES'; Name = 'Install ALL updates'; Hint = 'Except excluded KBs'; Command = 'Invoke-InstallAllAction' }
  [pscustomobject]@{ Number = 4; Column = 0; Group = 'UPDATES'; Name = 'Install SELECTED updates'; Hint = 'Choose from a list'; Command = 'Invoke-InstallSelectedAction' }
  [pscustomobject]@{ Number = 5; Column = 0; Group = 'MANAGE'; Name = 'Hide SELECTED updates'; Hint = 'No longer offered'; Command = 'Invoke-HideAction' }
  [pscustomobject]@{ Number = 6; Column = 0; Group = 'MANAGE'; Name = 'Unhide by KB'; Hint = 'Offer it again'; Command = 'Invoke-UnhideAction' }
  [pscustomobject]@{ Number = 7; Column = 0; Group = 'MANAGE'; Name = 'Uninstall by KB'; Hint = 'Remove an update'; Command = 'Invoke-UninstallAction' }
  [pscustomobject]@{ Number = 8; Column = 0; Group = 'MANAGE'; Name = 'Update history'; Hint = 'View and export'; Command = 'Invoke-HistoryAction' }
  [pscustomobject]@{ Number = 9; Column = 1; Group = 'MAINTENANCE'; Name = 'Reset update components'; Hint = 'Repair Windows Update'; Command = 'Invoke-ResetAction' }
  [pscustomobject]@{ Number = 10; Column = 1; Group = 'MAINTENANCE'; Name = 'Update PSWindowsUpdate'; Hint = 'The module in use'; Command = 'Invoke-ModuleAction' }
  [pscustomobject]@{ Number = 11; Column = 1; Group = 'CONFIGURATION'; Name = 'Target computers'; Hint = 'Local or remote'; Command = 'Invoke-TargetAction' }
  [pscustomobject]@{ Number = 12; Column = 1; Group = 'CONFIGURATION'; Name = 'Settings'; Hint = 'Behavior and appearance'; Command = 'Invoke-SettingsAction' }
  [pscustomobject]@{ Number = 13; Column = 1; Group = 'ADVANCED'; Name = 'Remote install job'; Hint = 'Install on other PCs'; Command = 'Invoke-RemoteJobAction' }
  [pscustomobject]@{ Number = 14; Column = 1; Group = 'ADVANCED'; Name = 'Compliance report'; Hint = 'Text and JSON'; Command = 'Invoke-ReportAction' }
  [pscustomobject]@{ Number = 15; Column = 1; Group = 'ADVANCED'; Name = 'Live dashboard'; Hint = 'Refreshes every 5 s'; Command = 'Show-LiveDashboard' }
)

function Get-MenuLine {
  <# Lays the menu out in two columns. Returns one object per line with the text and role of each
     side. Hints appear only where they fit. #>
  param([Parameter(Mandatory)][int]$Width)

  $columnWidth = [int][Math]::Floor(($Width - 2) / 2)
  $columns = foreach ($column in 0, 1) {
    $cells = New-Object System.Collections.Generic.List[object]
    foreach ($group in ($script:MenuItems | Where-Object { $_.Column -eq $column } | Group-Object -Property Group | Sort-Object { $_.Group[0].Number })) {
      if ($cells.Count -gt 0) { $cells.Add(@{ Text = ''; Role = 'Text' }) }
      $cells.Add(@{ Text = $group.Name; Role = 'Accent' })
      foreach ($item in $group.Group) {
        $text = '{0,5} {1,-24}' -f "[$($item.Number)]", $item.Name
        if ($text.Length + 1 + $item.Hint.Length -le $columnWidth) { $text += " $($item.Hint)" }
        $cells.Add(@{ Text = $text; Role = 'Text' })
      }
    }
    , $cells
  }

  $count = [Math]::Max($columns[0].Count, $columns[1].Count)
  for ($i = 0; $i -lt $count; $i++) {
    $sides = foreach ($cells in $columns) { if ($i -lt $cells.Count) { $cells[$i] } else { @{ Text = ''; Role = 'Text' } } }
    [pscustomobject]@{
      Left      = Format-Cell $sides[0].Text $columnWidth
      LeftRole  = $sides[0].Role
      Right     = (Format-Cell $sides[1].Text $columnWidth).TrimEnd()
      RightRole = $sides[1].Role
    }
  }
}

function Get-DashboardLine {
  <# Two lines about this computer. Only quick, local checks: it is drawn with every menu. #>
  $free = Get-FreeDiskSpace
  $restart = if (Test-PendingReboot) { 'YES' } else { 'no' }
  $disk = if ($null -ne $free) { "$free GB free" } else { 'unknown' }
  $scan = 'not yet in this session'
  if ($script:LastScanTime) {
    $excluded = @($script:LastScan | Where-Object { $_.Excluded }).Count
    $scan = '{0:HH:mm}, {1} update(s), {2} excluded' -f $script:LastScanTime, $script:LastScan.Count, $excluded
  }
  $notes = @((Get-UpdatePolicy).Notes)
  $policy = if ($notes.Count -gt 0) { $notes -join '; ' } else { 'none' }

  "Restart pending: $restart   Disk $($env:SystemDrive) $disk   Last scan: $scan"
  "Update policies: $policy"
}

function Show-MainMenu {
  Write-Header -Title 'Main menu'
  if (Test-VisualFeature ShowLiveDashboard) { Write-Box -Title 'This computer' -Content @(Get-DashboardLine) }

  foreach ($line in (Get-MenuLine -Width (Get-LayoutWidth))) {
    Write-Themed "$($line.Left)  " -Role $line.LeftRole -NoNewline
    Write-Themed $line.Right -Role $line.RightRole
  }
  Write-Themed '  [0] Exit' -Role Warning
  return (Read-Host 'Choice').Trim()
}

function Wait-Key {
  <# Returns $true as soon as a key is pressed, or $false when the time is up. #>
  param([Parameter(Mandatory)][int]$Seconds)

  # PowerShell ISE and redirected input cannot report key presses.
  try { [void][Console]::KeyAvailable } catch { Wait-Enter; return $true }

  Write-Themed 'Press any key to return to the menu.' -Role Muted
  for ($i = 0; $i -lt $Seconds * 10; $i++) {
    if ([Console]::KeyAvailable) { [void][Console]::ReadKey($true); return $true }
    Start-Sleep -Milliseconds 100
  }
  return $false
}

function Show-LiveDashboard {
  <# Redraws every 5 seconds until a key is pressed. #>
  while ($true) {
    Write-Header -Title 'Live dashboard' -NoTransition
    $busy = 'unknown'
    try {
      $params = Get-WUParameter
      $busy = if (Get-WUInstallerStatus @params -Silent) { 'YES' } else { 'no' }
    } catch { Write-Verbose $_.Exception.Message }
    $service = Get-Service -Name wuauserv -ErrorAction SilentlyContinue
    $state = if ($service) { $service.Status } else { 'unknown' }

    Write-Box -Title "This computer at $(Get-Date -Format 'HH:mm:ss')" -Content (@(Get-DashboardLine) + "Installer busy: $busy   Windows Update service: $state")

    if (Wait-Key -Seconds 5) { return }
  }
}

function Invoke-MenuItem {
  <# Runs one menu action. An error is reported and returns to the menu instead of ending the script. #>
  param([Parameter(Mandatory)]$Item)

  $ownsScreen = $Item.Command -in 'Invoke-SettingsAction', 'Show-LiveDashboard'
  if (-not $ownsScreen) { Write-Header -Title $Item.Name }
  try {
    & $Item.Command
  } catch {
    Write-Err "$($Item.Name) failed: $($_.Exception.Message)" -ErrorRecord $_
    $ownsScreen = $false
  }
  if (-not $ownsScreen) { Wait-Enter }
}

function Invoke-MenuLoop {
  while ($true) {
    $choice = Show-MainMenu
    if ($choice -eq '0') { return }
    $item = $script:MenuItems | Where-Object { "$($_.Number)" -eq $choice }
    if (-not $item) { continue }
    Invoke-Sound -Name MenuClick
    Invoke-MenuItem -Item $item
  }
}

#endregion

#region Unattended mode

function Invoke-Unattended {
  <# Runs one action without prompting. Writes the result objects to the pipeline and leaves the exit
     code in $script:ExitCode. #>
  if ($script:Action -ne 'Status' -and -not $script:IsElevated) {
    Write-Err "-Action $script:Action requires administrator rights."
    $script:ExitCode = 5
    return
  }
  if (-not (Initialize-Dependency)) {
    $script:ExitCode = 2
    return
  }

  $rows = @()
  $text = $null
  $success = $true
  $restart = $false

  switch ($script:Action) {
    'Status' {
      $rows = @(Get-StatusList)
      $problems = @($rows | Where-Object { $_.Problem })
      foreach ($status in $problems) { Write-Warn "$($status.ComputerName): $($status.Problem)" }
      $success = ($problems.Count -eq 0)
    }
    'Scan' {
      $rows = @(Invoke-UpdateScan)
      $success = ($script:TargetErrors.Count -eq 0)
      Write-Info "$($rows.Count) update(s) available."
    }
    'History' {
      $rows = @(Get-HistoryItem)
      $success = ($script:TargetErrors.Count -eq 0)
    }
    'Report' {
      $rows = Get-ReportObject
      $text = @(Format-Report -Report $rows)
      $success = (-not $rows.ScanError)
      if (-not $success) { Write-Err "The scan failed or is incomplete: $($rows.ScanError)" }
    }
    'Install' {
      if (-not (Confirm-Preflight)) {
        $script:ExitCode = 3
        return
      }
      $found = @(Invoke-UpdateScan)
      $success = ($script:TargetErrors.Count -eq 0)
      $items = @($found | Where-Object { -not $_.Excluded })
      foreach ($update in ($found | Where-Object { $_.Excluded })) {
        Write-Info "Excluded: $($update.KB) $($update.Title)"
        $rows += New-InstallRow -Item $update -Result 'Excluded'
      }

      if ($items.Count -eq 0) {
        Write-Info 'Nothing to install.'
      } else {
        [void](Confirm-RestorePoint -Description 'Before Windows updates')
        Write-Info "Installing $($items.Count) update(s)..."
        $installed = @(Install-UpdateItem -Item $items)
        $rows += $installed
        $failed = @($installed | Where-Object { $_.Result -notin 'Installed', 'Submitted' })
        if ($failed.Count -gt 0) {
          Write-Err "$($failed.Count) of $($installed.Count) update(s) were not installed."
          $success = $false
        }
      }
      $restart = ($script:Config.TargetComputers.Count -eq 0 -and (Test-PendingReboot))
    }
  }

  if ($script:OutputPath) {
    $data = $rows
    # A report nests lists, which CSV cannot hold; its CSV form is the list of updates.
    if ($script:Action -eq 'Report' -and [IO.Path]::GetExtension($script:OutputPath) -eq '.csv') { $data = @($rows.Available) + @($rows.Excluded) }
    Save-Result -Data $data -Path $script:OutputPath -Text $text
    Write-Info "Saved to $script:OutputPath"
  }

  if (-not $success) { $script:ExitCode = 1 }
  elseif ($restart) { $script:ExitCode = 3010; Write-Warn 'A restart is required.' }
  $rows
}

#endregion

#region Entry point

function Invoke-Interactive {
  $isFirstRun = -not (Test-Path -LiteralPath $script:ConfigPath)
  try {
    $script:Config = Import-Config
  } catch {
    # Keep the damaged file: it may hold an exclusion list worth recovering.
    $backup = '{0}.bad_{1:yyyyMMdd_HHmmss}' -f $script:ConfigPath, (Get-Date)
    $script:Config = Get-DefaultConfig
    Copy-Item -LiteralPath $script:ConfigPath -Destination $backup -ErrorAction Stop
    Write-Err "The configuration file is damaged: $($_.Exception.Message)" -ErrorRecord $_
    Write-Warn "Default settings are in use, and the KB exclusion list is empty. A copy of the damaged file is at $backup"
    Wait-Enter
  }

  $script:IsElevated = Test-IsAdmin
  if (-not $script:IsElevated -and -not $script:NoElevation) {
    if (Start-ElevatedInstance) { return }
  }
  if ($script:LogPath) { Start-Logging }

  Show-Banner
  if (-not (Initialize-Dependency)) {
    $script:ExitCode = 2
    Wait-Enter
    return
  }
  if ($isFirstRun) { Show-FirstRunWizard }
  Invoke-MenuLoop
}

function Invoke-Main {
  try {
    Initialize-Path
    Initialize-Console

    if (-not $script:Unattended) {
      if ($script:Silent -or $script:OutputPath) {
        Write-Warning '-Silent and -OutputPath need an action. Example: -Action Install -Silent'
        $script:ExitCode = 1
        return
      }
      Invoke-Interactive
      return
    }

    # An unreadable file stops the run: it may hold exclusions that must not be ignored.
    if (-not (Test-Path -LiteralPath $script:ConfigPath)) { Write-Warning "No configuration file at $script:ConfigPath. Default settings apply." }
    $script:Config = Import-Config
    $script:IsElevated = Test-IsAdmin
    if ($script:LogPath) { Start-Logging }
    Invoke-Unattended
  } catch {
    Write-Err "Stopped: $($_.Exception.Message)" -ErrorRecord $_
    $script:ExitCode = 1
    Wait-Enter
  } finally {
    Stop-Logging
    if ($script:ErrorLogPath) { Write-Info "Error log: $script:ErrorLogPath" }
    Restore-Console
  }
}

# Dot-sourcing loads the functions without starting anything; the tests rely on this.
if ($MyInvocation.InvocationName -ne '.') {
  Invoke-Main
  exit $script:ExitCode
}

#endregion
