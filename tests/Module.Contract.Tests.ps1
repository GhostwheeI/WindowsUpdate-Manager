#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.3.0' }
# Checks tests/Stubs.ps1 against the installed PSWindowsUpdate module, so that a module release that
# renames or drops a parameter fails here and not on somebody's server.

BeforeDiscovery {
  $ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot 'Stubs.ps1'), [ref]$null, [ref]$null)
  $functions = $ast.FindAll({ param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] }, $true)
  $cases = foreach ($function in ($functions | Where-Object { $_.Name -match '-WU|WindowsUpdate$' })) {
    @{ Command = $function.Name; Parameters = @($function.Body.ParamBlock.Parameters | ForEach-Object { $_.Name.VariablePath.UserPath }) }
  }
  $moduleMissing = -not (Get-Module -ListAvailable -Name PSWindowsUpdate)
}

Describe 'PSWindowsUpdate module' -Tag Contract -Skip:$moduleMissing {
  BeforeAll { Import-Module PSWindowsUpdate -ErrorAction Stop }
  AfterAll { Remove-Module PSWindowsUpdate -ErrorAction SilentlyContinue }

  It 'has <Command> with the parameters the script uses' -ForEach $cases {
    $real = Get-Command -Name $Command -Module PSWindowsUpdate -ErrorAction Stop
    foreach ($parameter in $Parameters + 'Confirm') { $real.Parameters.Keys | Should -Contain $parameter }
  }
}
