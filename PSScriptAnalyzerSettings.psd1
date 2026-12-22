@{
  Severity     = @('Error', 'Warning')
  ExcludeRules = @(
    'PSAvoidUsingWriteHost'                        # Colored console output is the user interface.
    'PSUseSingularNouns'                           # "Status" and "Settings" are not plurals here.
    'PSUseShouldProcessForStateChangingFunctions'  # Internal functions; the menu asks before each change.
  )
  Rules        = @{
    PSUseCompatibleSyntax = @{
      Enable         = $true
      TargetVersions = @('5.1', '7.0')
    }
  }
}
