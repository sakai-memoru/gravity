function Get-ConfigFileName {
    [CmdletBinding()]
    [OutputType([string])]
    param (
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$ScriptName,

        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$BusinessUnit,

        [ValidateNotNullOrEmpty()]
        [string]$Extension = 'psd1'
    )

    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($ScriptName)

    return '{0}_{1}.{2}' -f $baseName, $BusinessUnit, $Extension
}


function Import-ApplicationConfig {
    [CmdletBinding()]
    [OutputType([hashtable])]
     param (
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$ScriptName,

        [Parameter()]
        [string]$BusinessUnit,

        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$ConfigDirectory
    )

    if ([string]::IsNullOrWhiteSpace($BusinessUnit)) {
        $BusinessUnit = $env:BU_ID
    }

    if ([string]::IsNullOrWhiteSpace($BusinessUnit)) {
        throw 'BusinessUnit is not set on the parameter,and Env:BU_ID has no value.'
    }

    $configFileName = Get-ConfigFileName `
        -ScriptName $ScriptName `
        -BusinessUnit $BusinessUnit

    $configPath = Join-Path -Path $ConfigDirectory -ChildPath $configFileName

    if (-not (Test-Path -LiteralPath $configPath -PathType Leaf)) {
        throw "No Exist: $configPath"
    }

    try {
        $config = Import-PowerShellDataFile -LiteralPath $configPath -ErrorAction Stop
    }
    catch {
        throw "Occur an error reading Config: $configPath`n$($_.Exception.Message)"
    }

    if ($null -eq $config) {
        throw "Config is null: $configPath"
    }

    return $config
}


Export-ModuleMember -Function @(
    'Get-ConfigFileName'
    'Import-ApplicationConfig'
)