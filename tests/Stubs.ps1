# Stand-ins for every external command the script calls, so that the tests can never touch the
# computer they run on, and also run where these commands do not exist.
#
# Each stub declares exactly the parameters the script may use. A call with any other parameter fails
# the test, and Module.Contract.Tests.ps1 checks these declarations against the real PSWindowsUpdate.

function Get-WindowsUpdate {
  [CmdletBinding(SupportsShouldProcess)]
  param([string[]]$ComputerName, [switch]$MicrosoftUpdate, [string[]]$KBArticleID, [string[]]$UpdateID,
    [string[]]$CategoryIDs, [string]$UpdateType, [switch]$Hide, [switch]$WithHidden)
}
function Install-WindowsUpdate {
  [CmdletBinding(SupportsShouldProcess)]
  param([switch]$MicrosoftUpdate, [string[]]$KBArticleID, [string[]]$UpdateID, [string[]]$NotKBArticleID,
    [switch]$AcceptAll, [switch]$AutoReboot, [switch]$IgnoreReboot)
}
function Remove-WindowsUpdate {
  [CmdletBinding(SupportsShouldProcess)]
  param([string[]]$ComputerName, [string]$KBArticleID, [switch]$IgnoreReboot)
}
function Get-WUHistory { [CmdletBinding(SupportsShouldProcess)] param([string[]]$ComputerName, [int]$Last) }
function Get-WUInstallerStatus { [CmdletBinding(SupportsShouldProcess)] param([switch]$Silent) }
function Get-WULastResults { [CmdletBinding(SupportsShouldProcess)] param([string[]]$ComputerName) }
function Get-WURebootStatus { [CmdletBinding(SupportsShouldProcess)] param([string[]]$ComputerName, [switch]$Silent) }
function Get-WUServiceManager { [CmdletBinding(SupportsShouldProcess)] param([string[]]$ComputerName) }
function Add-WUServiceManager { [CmdletBinding(SupportsShouldProcess)] param([string[]]$ComputerName, [switch]$MicrosoftUpdate) }
function Reset-WUComponents { [CmdletBinding(SupportsShouldProcess)] param([string[]]$ComputerName) }
function Invoke-WUJob {
  [CmdletBinding(SupportsShouldProcess)]
  param([string[]]$ComputerName, [string]$TaskName, [string]$Script, [switch]$RunNow, [switch]$Force)
}

# Windows commands
function Get-CimInstance { [CmdletBinding()] param([string]$ClassName, [string]$Namespace, [string]$Filter) }
function Invoke-CimMethod { [CmdletBinding()] param([string]$Namespace, [string]$ClassName, [string]$MethodName, [hashtable]$Arguments) }
function Get-WindowsPackage { [CmdletBinding()] param([switch]$Online, [string]$PackageName) }
function Remove-WindowsPackage { [CmdletBinding()] param([switch]$Online, [string]$PackageName, [switch]$NoRestart) }
function Get-Service { [CmdletBinding()] param([string]$Name) }
function Restart-Computer { [CmdletBinding()] param([switch]$Force) }
function Out-GridView { [CmdletBinding()] param([Parameter(ValueFromPipeline)]$InputObject, [string]$Title, [string]$OutputMode) }
