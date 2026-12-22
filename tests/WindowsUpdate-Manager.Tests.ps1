#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.3.0' }
# Every command that could change a computer is replaced by a stub or mock (see Stubs.ps1).

Describe 'WindowsUpdate-Manager' {
  BeforeAll {
    $scriptPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'WindowsUpdate-Manager.ps1'
    . (Join-Path $PSScriptRoot 'Stubs.ps1')
    . $scriptPath -ConfigPath (Join-Path $TestDrive 'config.json')

    function New-FakeUpdate {
      param([string]$KB, [string]$Title = "Update $KB", [string]$Id = [guid]::NewGuid(), [string]$Severity = 'Important')
      [pscustomobject]@{
        KB = $KB; Title = $Title; KBArticleIDs = @(); MsrcSeverity = $Severity; MaxDownloadSize = 50MB
        Identity = [pscustomobject]@{ UpdateID = $Id; RevisionNumber = 200 }
      }
    }

    # The console output of a block as one string.
    function Get-Screen { param([scriptblock]$Block) (& $Block 6>&1 | Out-String -Width 400) }
  }

  BeforeEach {
    $script:ConfigPath = Join-Path $TestDrive "$([guid]::NewGuid())/config.json"
    $script:Config = Get-DefaultConfig
    $script:Config.CreateRestorePoint = $false
    $script:Unattended = $false
    $script:IsElevated = $true
    $script:ExitCode = 0
    $script:LastScan = @()
    $script:LastScanTime = $null
    $script:TargetErrors = @()
    $script:ErrorLogPath = ''
    $script:Action = 'Menu'
    $script:OutputPath = ''
    $script:WindowsInfo = [pscustomobject]@{ Summary = 'Windows 11 Pro 25H2 (build 26200.1)'; IsClient = $true; IsWindows11 = $true; Build = 26200 }

    Mock Read-Host { throw "Unexpected prompt: $Prompt" }
    Mock Start-Process { throw 'Unexpected Start-Process' }
    Mock Test-Preflight { [pscustomobject]@{ Passed = $true; Problems = @(); Warnings = @() } }
    Mock Test-PendingReboot { $false }
    Mock Get-UpdatePolicy { [pscustomobject]@{ WsusServer = ''; Notes = @() } }
    Mock Get-FreeDiskSpace { 100 }
    Mock Initialize-Dependency { $true }
    Mock Get-WUServiceManager { [pscustomobject]@{ ServiceID = '7971f918-a847-4430-9279-4a52d1efe18d' } }
    Mock Install-WindowsUpdate { }
    Mock Get-WindowsUpdate { }
    Mock Restart-Computer { }
  }

  Describe 'Script file' {
    BeforeAll {
      $bytes = [IO.File]::ReadAllBytes($scriptPath)
      $errors = $null
      $ast = [Management.Automation.Language.Parser]::ParseFile($scriptPath, [ref]$null, [ref]$errors)
    }

    It 'keeps its UTF-8 byte order mark, without which Windows PowerShell 5.1 misreads the box characters' {
      $bytes[0..2] | Should -Be @(0xEF, 0xBB, 0xBF)
    }

    It 'parses without errors' { $errors | Should -BeNullOrEmpty }

    It 'never follows a variable in a string with "?", which PowerShell reads as part of the name' {
      $names = $ast.FindAll({ param($n) $n -is [Management.Automation.Language.VariableExpressionAst] }, $true).VariablePath.UserPath
      $names | Where-Object { $_ -match '\?$' -and $_ -ne '?' } | Should -BeNullOrEmpty
    }

    It 'has balanced regions' {
      $lines = Get-Content -LiteralPath $scriptPath -Encoding UTF8
      @($lines -match '^\s*#region').Count | Should -Be @($lines -match '^\s*#endregion').Count
    }

    It 'defines every menu command' {
      foreach ($item in $script:MenuItems) { Get-Command $item.Command -CommandType Function | Should -Not -BeNullOrEmpty }
    }

    It 'states the same version in the help and in the code' {
      ($ast.GetHelpContent().Notes) | Should -Match ([regex]::Escape("Version : $script:Version"))
    }
  }

  Describe 'KB numbers' {
    It 'normalizes "<Value>" to "<Expected>"' -ForEach @(
      @{ Value = '5031234'; Expected = 'KB5031234' }
      @{ Value = ' kb5031234 '; Expected = 'KB5031234' }
      @{ Value = 'N/A'; Expected = $null }
      @{ Value = ''; Expected = $null }
      @{ Value = "KB1'; Remove-Item C:"; Expected = $null }
    ) { ConvertTo-KBNumber $Value | Should -Be $Expected }
  }

  Describe 'Configuration' {
    It 'loads a v3.0 file and drops the invalid "N/A" exclusion it could contain' {
      New-Item -ItemType Directory -Path (Split-Path $script:ConfigPath) | Out-Null
      '{"UseMicrosoftUpdate":false,"AutoReboot":true,"IgnoreReboot":true,"TargetComputers":["PC1"],"ExcludedKBs":["N/A","5031234","KB5031234"],"Visual":{"EnableSounds":true,"BorderStyle":"Nope"},"Sounds":{"Startup":false}}' |
        Set-Content $script:ConfigPath
      $config = Import-Config
      $config.UseMicrosoftUpdate | Should -BeFalse
      $config.ExcludedKBs | Should -Be @('KB5031234')
      $config.TargetComputers | Should -Be @('PC1')
      $config.AutoReboot | Should -BeFalse -Because 'the two restart settings exclude each other'
      $config.Visual.BorderStyle | Should -Be 'Double'
      $config.Visual.ColorTheme | Should -Be 'Default'
      $config.Sounds.Success | Should -BeTrue -Because 'v3.0 had a master switch that never had any effect'
    }

    It 'throws on a damaged file, so that lost exclusions are noticed' {
      New-Item -ItemType Directory -Path (Split-Path $script:ConfigPath) | Out-Null
      '{ broken' | Set-Content $script:ConfigPath
      { Import-Config } | Should -Throw
    }

    It 'reads a quoted "false" as false' {
      $config = Get-DefaultConfig
      $config.AutoReboot = 'false'
      (Repair-Config $config).AutoReboot | Should -BeFalse
    }

    It 'survives saving and loading, including single-item lists' {
      $script:Config.ExcludedKBs = @('KB5031234')
      $script:Config.TargetComputers = @()
      Save-Config
      $config = Import-Config
      , $config.ExcludedKBs | Should -BeOfType [array]
      $config.ExcludedKBs | Should -Be @('KB5031234')
      $config.TargetComputers.Count | Should -Be 0
    }

    It 'turns one restart setting off when the other is turned on' {
      Switch-RebootSetting AutoReboot
      Switch-RebootSetting IgnoreReboot
      $script:Config.AutoReboot | Should -BeFalse
      $script:Config.IgnoreReboot | Should -BeTrue
    }

    It 'refuses the computer name "<_>"' -ForEach @("PC1'; calc", '-PC', 'a b', '') { Test-ComputerName $_ | Should -BeFalse }
    It 'accepts the computer name "<_>"' -ForEach @('PC1', 'srv-01.contoso.com', '10.0.0.5') { Test-ComputerName $_ | Should -BeTrue }
  }

  Describe 'Module parameters' {
    It 'always suppresses confirmation and stops on errors' {
      $params = Get-WUParameter
      $params.Confirm | Should -BeFalse
      $params.ErrorAction | Should -Be 'Stop'
    }

    It 'never leaves the restart question to the module (automatic: <Auto>)' -ForEach @(@{ Auto = $true }, @{ Auto = $false }) {
      $script:Config.AutoReboot = $Auto
      $params = Get-WUParameter -Reboot
      $params.ContainsKey('AutoReboot') | Should -Be $Auto
      $params.ContainsKey('IgnoreReboot') | Should -Be (-not $Auto)
    }
  }

  Describe 'Scan' {
    It 'keeps the values that installing and displaying need' {
      Mock Get-WindowsUpdate { New-FakeUpdate -KB 'KB5031234' -Id '11111111-1111-1111-1111-111111111111' }
      $item = Invoke-UpdateScan
      $item.KB | Should -Be 'KB5031234'
      $item.UpdateID | Should -Be '11111111-1111-1111-1111-111111111111'
      $item.SizeMB | Should -Be 50
    }

    It 'handles several updates that the module returns as one collection' {
      Mock Get-WindowsUpdate { , ([Collections.Generic.List[object]]@((New-FakeUpdate 'KB5031234'), (New-FakeUpdate 'KB5039999'))) }
      (Invoke-UpdateScan).KB | Should -Be @('KB5031234', 'KB5039999')
    }

    It 'leaves the KB empty when an update has none' {
      Mock Get-WindowsUpdate { New-FakeUpdate -KB '' -Title 'Driver' }
      (Invoke-UpdateScan).KB | Should -BeNullOrEmpty
    }

    It 'marks excluded updates' {
      $script:Config.ExcludedKBs = @('KB5031234')
      Mock Get-WindowsUpdate { New-FakeUpdate 'KB5031234'; New-FakeUpdate 'KB5039999' }
      (Invoke-UpdateScan).Excluded | Should -Be @($true, $false)
    }

    It 'reports a failed scan as a failure and not as "up to date"' {
      Mock Read-Host { 'n' }
      Mock Get-WindowsUpdate { throw '0x80072EE2' }
      $screen = Get-Screen { Invoke-ScanAction }
      $screen | Should -Match 'scan failed: 0x80072EE2'
      $screen | Should -Not -Match 'No updates available'
    }

    It 'continues with the other computers when one is unreachable, and says so' {
      $script:Config.TargetComputers = @('PC1', 'PC2')
      Mock Get-WindowsUpdate { if ($ComputerName -eq 'PC1') { throw 'offline' }; New-FakeUpdate 'KB5031234' }
      $items = @(Invoke-UpdateScan 6>$null)
      $items.ComputerName | Should -Be @('PC2')
      $script:TargetErrors | Should -Be @('PC1: offline')
    }

    It 'filters categories by ID, because their names are localized' {
      Mock Read-Host { switch -Wildcard ($Prompt) { 'Filter*' { 'y' } 'Category*' { '2' } default { '' } } }
      Get-Screen { Invoke-ScanAction } | Out-Null
      Should -Invoke Get-WindowsUpdate -ParameterFilter { $CategoryIDs -eq '0fa1201d-4330-4fa8-8ae9-b877473b6441' }
    }

    It 'treats the title filter as text and not as a pattern' {
      Mock Get-WindowsUpdate { New-FakeUpdate 'KB5031234' 'Tool (x64)'; New-FakeUpdate 'KB5031235' 'Tool x64' }
      Mock Read-Host { switch -Wildcard ($Prompt) { 'Filter*' { 'y' } 'Title*' { '(X64)' } default { '' } } }
      Get-Screen { Invoke-ScanAction } | Out-Null
      $script:LastScan.KB | Should -Be @('KB5031234')
    }
  }

  Describe 'Install' {
    BeforeEach {
      Mock Get-WindowsUpdate { New-FakeUpdate 'KB5031234' 'First'; New-FakeUpdate 'KB5035555' 'Second'; New-FakeUpdate 'KB5039999' 'Third' }
      Mock Install-WindowsUpdate {
        foreach ($title in 'First', 'Third') {
          foreach ($result in 'Accepted', 'Downloaded', 'Installed') { [pscustomobject]@{ Title = $title; KB = ''; Result = $result } }
        }
      }
      Mock Read-Host { 'y' }
    }

    It 'installs all but the excluded updates, in one call' {
      $script:Config.ExcludedKBs = @('KB5035555')
      $screen = Get-Screen { Invoke-InstallAllAction }
      Should -Invoke Install-WindowsUpdate -Exactly 1 -ParameterFilter { $UpdateID.Count -eq 2 -and $AcceptAll -and $IgnoreReboot -and $MicrosoftUpdate }
      $screen | Should -Match 'All 2 update\(s\) installed'
    }

    It 'does not call an update installed when the module never said so' {
      Get-Screen { Invoke-InstallAllAction } | Should -Match '1 of 3 update\(s\) were not installed'
    }

    It 'counts "<_>" as a failure' -ForEach @('Failed', 'Aborted', 'InstalledWithErrors', 'Accepted') {
      $final = $_
      Mock Install-WindowsUpdate { [pscustomobject]@{ Title = 'First'; Result = 'Accepted' }; [pscustomobject]@{ Title = 'First'; Result = $final } }.GetNewClosure()
      $item = New-FakeUpdate 'KB5031234' 'First' | ConvertTo-UpdateItem
      (Install-UpdateItem $item 6>$null).Result | Should -Be $final
    }

    It 'reads results that the module returns as one collection' {
      Mock Install-WindowsUpdate { , ([Collections.Generic.List[object]]@([pscustomobject]@{ Title = 'First'; Result = 'Installed' }, [pscustomobject]@{ Title = 'Second'; Result = 'Failed' })) }
      $items = (New-FakeUpdate 'KB5031234' 'First'), (New-FakeUpdate 'KB5035555' 'Second') | ConvertTo-UpdateItem
      (Install-UpdateItem $items 6>$null).Result | Should -Be @('Installed', 'Failed')
    }

    It 'keeps a failed download as the result even if a later stage is reported' {
      Mock Install-WindowsUpdate { [pscustomobject]@{ Title = 'First'; Result = 'Failed' }; [pscustomobject]@{ Title = 'First'; Result = 'Installed' } }
      (Install-UpdateItem (New-FakeUpdate 'KB5031234' 'First' | ConvertTo-UpdateItem) 6>$null).Result | Should -Be 'Failed'
    }

    It 'goes ahead without a question when the restore point was skipped' {
      Mock New-SystemRestorePoint { 'Skipped' }
      Mock Read-Host { if ($Prompt -match 'restore point') { 'n' } else { 'y' } }
      Get-Screen { Invoke-InstallAllAction } | Out-Null
      Should -Invoke Install-WindowsUpdate -Exactly 1
    }

    It 'stops when the restore point failed and the user declines' {
      Mock New-SystemRestorePoint { 'Failed' }
      Mock Read-Host { if ($Prompt -match 'restore point') { 'n' } else { 'y' } }
      Get-Screen { Invoke-InstallAllAction } | Out-Null
      Should -Invoke Install-WindowsUpdate -Exactly 0
    }

    It 'asks before a restart, and restarts only on yes' {
      Mock Test-PendingReboot { $true }
      Mock Read-Host { if ($Prompt -match 'Restart now') { 'n' } else { 'y' } }
      Get-Screen { Invoke-InstallAllAction } | Out-Null
      Should -Invoke Restart-Computer -Exactly 0
      Mock Read-Host { 'y' }
      Get-Screen { Invoke-InstallAllAction } | Out-Null
      Should -Invoke Restart-Computer -Exactly 1
    }

    It 'installs the selected update, choosing from the console when the grid window fails' {
      Mock Out-GridView { throw 'Server Core' }
      Mock Read-Host { if ($Prompt -match '1,3-5') { '3' } else { 'y' } }
      Get-Screen { Invoke-InstallSelectedAction } | Out-Null
      Should -Invoke Install-WindowsUpdate -Exactly 1 -ParameterFilter { $UpdateID.Count -eq 1 }
    }

    It 'identifies updates by KB only when an ID is missing' {
      $item = [pscustomobject]@{ UpdateID = ''; KB = 'KB5031234'; Title = 'x' }
      (Get-UpdateSelector $item).KBArticleID | Should -Be @('KB5031234')
      $item.KB = ''
      { Get-UpdateSelector $item } | Should -Throw
    }
  }

  Describe 'Selection by number' {
    It 'reads "<Text>"' -ForEach @(
      @{ Text = '1,3-5'; Expected = 1, 3, 4, 5 }
      @{ Text = ' 2 2 '; Expected = , 2 }
      @{ Text = 'ALL'; Expected = 1..6 }
    ) { ConvertTo-IndexList $Text 6 | Should -Be $Expected }

    It 'refuses "<_>"' -ForEach @('0', '7', '5-3', '1-', 'x', '-1') { { ConvertTo-IndexList $_ 6 } | Should -Throw }
  }

  Describe 'Remote targets' {
    BeforeEach {
      $script:Config.TargetComputers = @('PC1', 'PC2')
      Mock Get-WindowsUpdate { New-FakeUpdate 'KB5031234' }
      Mock Invoke-WUJob { }
      Mock Read-Host { 'y' }
    }

    It 'hands installs to a job per computer and installs nothing locally' {
      Get-Screen { Invoke-InstallAllAction } | Out-Null
      Should -Invoke Install-WindowsUpdate -Exactly 0
      Should -Invoke Test-Preflight -Exactly 0 -Because 'local checks say nothing about a remote computer'
      Should -Invoke Invoke-WUJob -Exactly 2 -ParameterFilter { $RunNow -and $Script -match "-UpdateID '[0-9a-f-]{36}'" }
    }

    It 'builds a one-line job without double quotes or $using, and applies the exclusions' {
      $text = Get-RemoteInstallScript -MicrosoftUpdate $true -AutoReboot $false -ExcludedKB 'KB5031234', 'KB5035555'
      $text | Should -Not -Match '["\r\n]|\$using:'
      $text | Should -Match "-NotKBArticleID 'KB5031234','KB5035555'"
      $text | Should -Match '-IgnoreReboot'
      $errors = $null
      [void][Management.Automation.Language.Parser]::ParseInput($text, [ref]$null, [ref]$errors)
      $errors | Should -BeNullOrEmpty
    }

    It 'refuses an update ID that is not a GUID' {
      { Get-RemoteInstallScript -MicrosoftUpdate $true -AutoReboot $false -UpdateID "x'; calc" } | Should -Throw
    }

    It 'reports a job that could not be created' {
      Mock Invoke-WUJob { if ($ComputerName -eq 'PC2') { throw 'Access denied' } }
      Submit-RemoteInstall -ComputerName PC1, PC2 6>$null | Should -BeFalse
    }

    It 'creates no local restore point' {
      $script:Config.CreateRestorePoint = $true
      Mock Invoke-CimMethod { }
      New-SystemRestorePoint 6>$null | Should -Be 'Skipped'
      Should -Invoke Invoke-CimMethod -Exactly 0
    }

    It 'forgets the last scan when the targets change' {
      $script:LastScan = @([pscustomobject]@{ KB = 'KB5031234' })
      Set-TargetComputer 'PC9' | Should -BeTrue
      $script:LastScan.Count | Should -Be 0
    }
  }

  Describe 'Restore points' {
    BeforeEach { $script:Config.CreateRestorePoint = $true }

    It 'returns Created when a new one exists afterwards' {
      $script:sequence = 5
      Mock Get-CimInstance { [pscustomobject]@{ SequenceNumber = $script:sequence; Description = 'x' } }
      Mock Invoke-CimMethod { $script:sequence++; [pscustomobject]@{ ReturnValue = 0 } }
      New-SystemRestorePoint 6>$null | Should -Be 'Created'
    }

    It 'waits for a new one that Windows shows only after some seconds' {
      $script:calls = 0
      Mock Start-Sleep { }
      Mock Get-CimInstance { $script:calls++; if ($script:calls -gt 4) { [pscustomobject]@{ SequenceNumber = 1; Description = 'x' } } }
      Mock Invoke-CimMethod { [pscustomobject]@{ ReturnValue = 0 } }
      New-SystemRestorePoint 6>$null | Should -Be 'Created'
    }

    It 'returns Failed when none appears although the last one is old' {
      Mock Start-Sleep { }
      Mock Get-CimInstance { [pscustomobject]@{ SequenceNumber = 5; Description = 'x'; CreationTime = '20200101000000.000000-000' } }
      Mock Invoke-CimMethod { [pscustomobject]@{ ReturnValue = 0 } }
      New-SystemRestorePoint 6>$null | Should -Be 'Failed'
    }

    It 'returns Skipped within the 24-hour limit' {
      Mock Get-CimInstance { [pscustomobject]@{ SequenceNumber = 5; Description = 'x'; CreationTime = [datetime]::UtcNow.AddHours(-2).ToString('yyyyMMddHHmmss') + '.000000-000' } }
      Mock Invoke-CimMethod { [pscustomobject]@{ ReturnValue = 0 } }
      New-SystemRestorePoint 6>$null | Should -Be 'Skipped'
    }

    It 'returns Failed when System Protection is off' {
      Mock Invoke-CimMethod { [pscustomobject]@{ ReturnValue = 1058 } }
      New-SystemRestorePoint 6>$null | Should -Be 'Failed'
    }

    It 'returns Skipped on Windows Server and when turned off' {
      Mock Invoke-CimMethod { throw 'must not be called' }
      $script:WindowsInfo.IsClient = $false
      New-SystemRestorePoint 6>$null | Should -Be 'Skipped'
      $script:Config.CreateRestorePoint = $false
      New-SystemRestorePoint | Should -Be 'Skipped'
    }
  }

  Describe 'Hide and unhide' {
    BeforeEach {
      Mock Read-Host { 'y' }
      Mock Out-GridView { $InputObject }
    }

    It 'hides by update ID and does not exclude a missing KB' {
      Mock Get-WindowsUpdate { New-FakeUpdate '' 'Driver' }
      Get-Screen { Invoke-HideAction } | Out-Null
      Should -Invoke Get-WindowsUpdate -Exactly 1 -ParameterFilter { $Hide -and $UpdateID.Count -eq 1 }
      $script:Config.ExcludedKBs.Count | Should -Be 0
    }

    It 'unhides with -Hide:$false, which is what the module documents' {
      Mock Read-Host { if ($Prompt -match 'KB number') { '5031234' } else { 'y' } }
      Mock Get-WindowsUpdate { New-FakeUpdate 'KB5031234' }
      $screen = Get-Screen { Invoke-UnhideAction }
      Should -Invoke Get-WindowsUpdate -Exactly 1 -ParameterFilter { $KBArticleID -eq 'KB5031234' -and $WithHidden -and $PesterBoundParameters.ContainsKey('Hide') -and -not $Hide }
      $screen | Should -Match 'KB5031234 is visible again'
    }
  }

  Describe 'Uninstall' {
    BeforeEach {
      $script:packages = @(
        [pscustomobject]@{ PackageName = 'Package_for_KB5031234~31bf3856ad364e35~amd64~~22621.1.1.0'; PackageState = 'Installed' }
        [pscustomobject]@{ PackageName = 'Package_for_RollupFix~31bf3856ad364e35~amd64~~26100.1742.1.10'; PackageState = 'Installed' }
        [pscustomobject]@{ PackageName = 'Package_for_RollupFix~31bf3856ad364e35~amd64~~26100.1150.1.7'; PackageState = 'Superseded' }
      )
      Mock Get-WindowsPackage { if ($PackageName) { [pscustomobject]@{ Description = 'Fix for RollupFix'; SupportInformation = '' } } else { $script:packages } }
      Mock Get-WUHistory { [pscustomobject]@{ Title = '2024-09 Cumulative Update for Windows 11 (KB5043080) (26200.1742)' } }
      Mock Remove-WindowsPackage { [pscustomobject]@{ RestartNeeded = $false } }
      Mock Remove-WindowsUpdate { }
    }

    It 'finds a package named after its KB' { (Find-UpdatePackage 'KB5031234').PackageName | Should -Match '^Package_for_KB5031234~' }

    It 'finds a cumulative update through the build number in the update history' {
      (Find-UpdatePackage 'KB5043080').PackageName | Should -Match '26100\.1742'
    }

    It 'names the KB in the question and removes exactly that package' {
      $script:question = ''
      Mock Read-Host { if ($Prompt -match 'KB number') { '5043080' } else { $script:question += $Prompt; 'y' } }
      Get-Screen { Invoke-UninstallAction } | Out-Null
      $script:question | Should -Match 'KB5043080'
      Should -Invoke Remove-WindowsPackage -Exactly 1 -ParameterFilter { $PackageName -match '26100\.1742' -and $NoRestart }
    }

    It 'removes nothing when no package, or more than one, matches' {
      Mock Read-Host { if ($Prompt -match 'KB number') { '5099999' } else { 'y' } }
      Get-Screen { Invoke-UninstallAction } | Should -Match 'No installed package'
      Mock Find-UpdatePackage { $script:packages[0, 1] }
      Get-Screen { Invoke-UninstallAction } | Should -Match '2 packages match'
      Should -Invoke Remove-WindowsPackage -Exactly 0
    }
  }

  Describe 'Status, reset and report' {
    It 'shows whether a restart is really pending (<_>)' -ForEach @($true, $false) {
      $pending = $_
      Mock Test-PendingReboot { $pending }.GetNewClosure()
      Mock Get-WUInstallerStatus { $false }
      Mock Get-WULastResults { [pscustomobject]@{ LastSearchSuccessDate = Get-Date; LastInstallationSuccessDate = $null } }
      $word = if ($pending) { 'Yes' } else { 'No' }
      Get-Screen { Invoke-StatusAction } | Should -Match "RestartPending\s*: $word"
    }

    It 'shows no date where Windows reports the year 1601' {
      ConvertTo-DateText ([datetime]'1601-01-01') | Should -BeNullOrEmpty
      ConvertTo-DateText ([datetime]'2026-12-01 08:30') | Should -Be '2026-12-01 08:30:00'
    }

    It 'refuses to reset remote computers, which the module cannot do' {
      $script:Config.TargetComputers = @('PC1')
      Mock Reset-WUComponents { }
      Get-Screen { Invoke-ResetAction } | Should -Match 'only be reset on this computer'
      Should -Invoke Reset-WUComponents -Exactly 0
    }

    It 'resets without a module prompt' {
      Mock Read-Host { 'y' }
      Mock Reset-WUComponents { }
      Get-Screen { Invoke-ResetAction } | Out-Null
      Should -Invoke Reset-WUComponents -Exactly 1
    }

    It 'honors the exclusions and the update source in the report' {
      $script:Config.ExcludedKBs = @('KB5031234')
      $script:Config.UseMicrosoftUpdate = $false
      Mock Get-WindowsUpdate { New-FakeUpdate 'KB5031234' }
      $report = Get-ReportObject
      $report.Compliant | Should -BeTrue
      $report.Excluded.Count | Should -Be 1
      Should -Invoke Get-WindowsUpdate -ParameterFilter { -not $MicrosoftUpdate }
      (Format-Report $report) -join "`n" | Should -Match 'RESULT: COMPLIANT'
    }

    It 'is not compliant when the scan failed' {
      Mock Get-WindowsUpdate { throw 'offline' }
      $report = Get-ReportObject
      $report.Compliant | Should -BeNullOrEmpty
      (Format-Report $report) -join "`n" | Should -Match 'RESULT: UNKNOWN'
    }

    It 'is not compliant when one of several computers was unreachable' {
      $script:Config.TargetComputers = @('PC1', 'PC2')
      Mock Get-WindowsUpdate { if ($ComputerName -eq 'PC1') { throw 'offline' } }
      (Get-ReportObject 6>$null).Compliant | Should -BeNullOrEmpty
    }
  }

  Describe 'Pre-flight checks' {
    BeforeEach {
      # Restore the real function, which the outer block mocks.
      Mock Test-UpdateConnectivity { $true }
      $ast = (Get-Command $scriptPath).ScriptBlock.Ast
      $definition = $ast.Find({ param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Test-Preflight' }, $true)
      $script:preflight = $definition.Body.GetScriptBlock()
    }

    It 'accepts a stopped update service, which Windows starts on demand' {
      Mock Get-CimInstance { [pscustomobject]@{ StartMode = 'Manual'; State = 'Stopped' } }
      (& $script:preflight).Passed | Should -BeTrue
    }

    It 'fails on a disabled update service' {
      Mock Get-CimInstance { [pscustomobject]@{ StartMode = 'Disabled'; State = 'Stopped' } }
      (& $script:preflight).Passed | Should -BeFalse
    }

    It 'only warns when the update server cannot be reached' {
      Mock Get-CimInstance { [pscustomobject]@{ StartMode = 'Manual' } }
      Mock Test-UpdateConnectivity { $false }
      $result = & $script:preflight
      $result.Passed | Should -BeTrue
      $result.Warnings.Count | Should -Be 1
    }

    It 'fails with too little disk space' {
      Mock Get-CimInstance { [pscustomobject]@{ StartMode = 'Manual' } }
      Mock Get-FreeDiskSpace { 3 }
      (& $script:preflight).Passed | Should -BeFalse
    }
  }

  Describe 'Windows version' {
    It 'recognizes <Caption> build <Build>: Windows 11 = <Expected>' -ForEach @(
      @{ Caption = 'Microsoft Windows 11 Pro'; Build = '26200'; Type = 1; Expected = $true }
      @{ Caption = 'Microsoft Windows 10 Pro'; Build = '19045'; Type = 1; Expected = $false }
      @{ Caption = 'Microsoft Windows Server 2025 Standard'; Build = '26100'; Type = 3; Expected = $false }
    ) {
      $script:WindowsInfo = $null
      Mock Get-CimInstance { [pscustomobject]@{ Caption = $Caption; BuildNumber = $Build; ProductType = $Type; OSArchitecture = '64-bit' } }
      Mock Get-ItemProperty { [pscustomobject]@{ DisplayVersion = '25H2'; UBR = 100; ProductName = 'Windows 10 Pro' } }
      $info = Get-WindowsInfo
      $info.IsWindows11 | Should -Be $Expected
      $info.Summary | Should -Be "$($Caption -replace 'Microsoft ') 25H2 (build $Build.100)"
    }
  }

  Describe 'Appearance' {
    It 'fits the main menu, header and dashboard into 30 lines at <Width> columns' -ForEach @(@{ Width = 120 }, @{ Width = 80 }) {
      $script:Config.Visual.EnableGradients = $false
      $script:Config.Visual.ShowLiveDashboard = $true
      Mock Get-ConsoleSize { @{ Width = $Width; Height = 30 } }
      Mock Test-OutputRedirected { $false }
      Mock Clear-Host { }
      Mock Read-Host { '0' }
      $script:screenLines = New-Object System.Collections.Generic.List[string]
      $script:current = ''
      Mock Write-Host { $script:current += "$Object"; if (-not $NoNewline) { $script:screenLines.Add($script:current); $script:current = '' } }
      Show-MainMenu | Should -Be '0'
      $script:screenLines.Count | Should -BeLessOrEqual 28 -Because 'the prompt and one spare line follow'
      ($script:screenLines | Measure-Object -Property Length -Maximum).Maximum | Should -BeLessThan $Width
      foreach ($item in $script:MenuItems) { ($script:screenLines -join "`n") | Should -Match ([regex]::Escape($item.Name)) }
    }

    It 'draws the <_> border with lines of equal width' -ForEach @('Single', 'Double', 'Heavy', 'Rounded', 'ASCII') {
      $lines = Get-BoxLine -Title 'Title' -Content 'a', ('b' * 200) -Style $_ -Width 70
      $lines.Count | Should -Be 6
      $lines | ForEach-Object { $_.Length } | Select-Object -Unique | Should -Be 70
    }

    It 'defines every role in every theme' {
      foreach ($theme in $script:Themes.Values) {
        foreach ($role in 'Accent', 'Text', 'Muted', 'Success', 'Warning', 'Error', 'From', 'To') { $theme.ContainsKey($role) | Should -BeTrue }
      }
    }

    It 'turns every effect off in performance mode, when unattended and when redirected' {
      Mock Test-OutputRedirected { $false }
      $script:Config.Visual.EnableSounds = $true
      Test-VisualFeature EnableSounds | Should -BeTrue
      $script:Config.Visual.PerformanceMode = $true
      Test-VisualFeature EnableSounds | Should -BeFalse
      $script:Config.Visual.PerformanceMode = $false
      $script:Unattended = $true
      Test-VisualFeature EnableSounds | Should -BeFalse
      $script:Unattended = $false
      Mock Test-OutputRedirected { $true }
      Test-VisualFeature EnableSounds | Should -BeFalse
    }

    It 'keeps the backticks of the banner art' { $script:AsciiArt.Standard | Should -Match '`' }

    It 'opens and leaves every settings screen' {
      foreach ($screen in 'Invoke-SettingsAction', 'Show-VisualMenu', 'Show-SoundMenu', 'Show-ExclusionMenu') {
        Mock Read-Host { '0' }
        Get-Screen { & $screen } | Should -Match 'Back'
      }
    }

    It 'redraws the live dashboard until a key is pressed' {
      $script:keys = New-Object System.Collections.Queue (, @($false, $true))
      Mock Wait-Key { $script:keys.Dequeue() }
      Mock Get-WUInstallerStatus { $true }
      Mock Get-Service { [pscustomobject]@{ Status = 'Running' } }
      Get-Screen { Show-LiveDashboard } | Should -Match 'Installer busy: YES   Windows Update service: Running'
      Should -Invoke Wait-Key -Exactly 2
    }

    It 'cycles through the color themes and saves the choice' {
      $script:answers = New-Object System.Collections.Queue (, @('1', '0'))
      Mock Read-Host { $script:answers.Dequeue() }
      Get-Screen { Show-VisualMenu } | Out-Null
      (Import-Config).Visual.ColorTheme | Should -Be 'Matrix'
    }
  }

  Describe 'Start' {
    It 'shows the wizard on the first run only' {
      Mock Test-IsAdmin { $true }
      Mock Show-Banner { }
      Mock Invoke-MenuLoop { }
      Mock Show-FirstRunWizard { Save-Config }
      Invoke-Interactive
      Should -Invoke Show-FirstRunWizard -Exactly 1
      Invoke-Interactive
      Should -Invoke Show-FirstRunWizard -Exactly 1
    }

    It 'keeps a copy of a damaged configuration' {
      Mock Test-IsAdmin { $true }
      Mock Show-Banner { }
      Mock Invoke-MenuLoop { }
      Mock Read-Host { '' }
      New-Item -ItemType Directory -Path (Split-Path $script:ConfigPath) | Out-Null
      '{ broken' | Set-Content $script:ConfigPath
      Get-Screen { Invoke-Interactive } | Should -Match 'damaged'
      @(Get-ChildItem (Split-Path $script:ConfigPath) -Filter '*.bad_*').Count | Should -Be 1
    }

    It 'relaunches with the parameters, quoting paths' {
      $script:LogPath = 'C:\My Logs\a.log'
      try { $arguments = (Get-RelaunchArgument) -join ' ' } finally { $script:LogPath = '' }
      $arguments | Should -Match '-LogPath "C:\\My Logs\\a\.log"'
      $arguments | Should -Match '-ConfigPath ".+"'
    }

    It 'reports an error in a menu action and returns to the menu' {
      Mock Read-Host { '' }
      Mock Invoke-StatusAction { throw 'boom' }
      Get-Screen { Invoke-MenuItem $script:MenuItems[0] } | Should -Match 'Status failed: boom'
    }
  }

  Describe 'Unattended mode' {
    BeforeEach {
      $script:Unattended = $true
      $script:Action = 'Install'
      Mock Get-WindowsUpdate { New-FakeUpdate 'KB5031234' 'First'; New-FakeUpdate 'KB5035555' 'Second' }
      Mock Install-WindowsUpdate { [pscustomobject]@{ Title = 'First'; Result = 'Installed' }; [pscustomobject]@{ Title = 'Second'; Result = 'Installed' } }
    }

    It 'installs without a prompt and ends with 0' {
      $rows = Invoke-Unattended 6>$null
      $rows.Result | Should -Be @('Installed', 'Installed')
      $script:ExitCode | Should -Be 0
      Should -Invoke Read-Host -Exactly 0
      Should -Invoke Install-WindowsUpdate -Exactly 1 -ParameterFilter { $IgnoreReboot -and -not $AutoReboot }
    }

    It 'applies the exclusion list and lists what it skipped' {
      $script:Config.ExcludedKBs = @('KB5035555')
      $rows = Invoke-Unattended 6>$null
      ($rows | Where-Object KB -EQ 'KB5035555').Result | Should -Be 'Excluded'
      Should -Invoke Install-WindowsUpdate -Exactly 1 -ParameterFilter { $UpdateID.Count -eq 1 }
    }

    It 'ends with 3010 when a restart is pending' {
      Mock Test-PendingReboot { $true }
      Invoke-Unattended 6>$null | Out-Null
      $script:ExitCode | Should -Be 3010
      Should -Invoke Restart-Computer -Exactly 0
    }

    It 'ends with 1 when an update failed, even if a restart is pending' {
      Mock Test-PendingReboot { $true }
      Mock Install-WindowsUpdate { [pscustomobject]@{ Title = 'First'; Result = 'Failed' } }
      Invoke-Unattended 6>$null | Out-Null
      $script:ExitCode | Should -Be 1
    }

    It 'ends with 3 when a pre-flight check failed, without installing' {
      Mock Test-Preflight { [pscustomobject]@{ Passed = $false; Problems = @('Disk full'); Warnings = @() } }
      Invoke-Unattended 6>$null | Out-Null
      $script:ExitCode | Should -Be 3
      Should -Invoke Install-WindowsUpdate -Exactly 0
    }

    It 'ends with 2 when the module is missing' {
      Mock Initialize-Dependency { $false }
      Invoke-Unattended 6>$null | Out-Null
      $script:ExitCode | Should -Be 2
    }

    It 'ends with 5 without administrator rights' {
      $script:IsElevated = $false
      Invoke-Unattended 6>$null | Out-Null
      $script:ExitCode | Should -Be 5
      Should -Invoke Start-Process -Exactly 0
    }

    It 'continues without a restore point' {
      Mock New-SystemRestorePoint { 'Failed' }
      Invoke-Unattended 6>$null | Out-Null
      Should -Invoke Install-WindowsUpdate -Exactly 1
    }

    It 'writes <Extension> output' -ForEach @(
      @{ Extension = '.csv'; Read = { param($p) Import-Csv $p } }
      @{ Extension = '.json'; Read = { param($p) Get-Content $p -Raw | ConvertFrom-Json } }
    ) {
      $script:Action = 'Scan'
      $script:OutputPath = Join-Path $TestDrive "out/updates$Extension"
      Invoke-Unattended 6>$null | Out-Null
      @((& $Read $script:OutputPath).KB) | Should -Be @('KB5031234', 'KB5035555')
    }

    It 'ends with 1 when the scan fails' {
      $script:Action = 'Report'
      Mock Get-WindowsUpdate { throw 'offline' }
      Invoke-Unattended 6>$null | Out-Null
      $script:ExitCode | Should -Be 1
    }
  }

  Describe 'Exit codes of the real process' {
    BeforeAll {
      $shell = (Get-Process -Id $PID).Path
      function Invoke-Script { & $shell -NoProfile -File $scriptPath @args *>&1 | Out-String }
    }

    It 'rejects -Silent without an action' {
      Invoke-Script -Silent -ConfigPath (Join-Path $TestDrive 'a.json') | Should -Match 'need an action'
      $LASTEXITCODE | Should -Be 1
    }

    It 'stops an unattended run when the configuration is damaged' {
      $path = Join-Path $TestDrive 'damaged.json'
      '{ broken' | Set-Content $path
      Invoke-Script -Action Install -ConfigPath $path | Out-Null
      $LASTEXITCODE | Should -Be 1
    }
  }
}
