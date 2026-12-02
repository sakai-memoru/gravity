function Test-ApplicationConfig {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)]
        [hashtable]$Config
    )

    $requiredKeys = @(
        'DebugMode'
        'BackupFolder'
        'TargetFolder'
        'TargetExtensions'
    )

    $missingKeys = @(
        foreach ($key in $requiredKeys) {
            if (-not $Config.ContainsKey($key)) {
                $key
            }
        }
    )

    if ($missingKeys.Count -gt 0) {
        throw "Config does NOT have necessary items: $($missingKeys -join ', ')"
    }

    if ([string]::IsNullOrWhiteSpace([string]$Config.TargetFolder)) {
        throw 'TargetFolder is Null or Whitespace'
    }

    if ([string]::IsNullOrWhiteSpace([string]$Config.BackupFolder)) {
        throw 'BackupFolder is Null or Whitespace'
    }

    if ($Config.TargetExtensions.Count -eq 0) {
        throw 'TargetExtensions is not defined.'
    }

    return $true
}