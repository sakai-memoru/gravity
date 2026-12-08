# LogWriter.psm1

$script:LogFilePath = $null


function Initialize-Log {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)]
        [string]$LogDirectory,

        [Parameter()]
        [string]$LogName = 'appl'
    )

    if (-not (Test-Path -LiteralPath $LogDirectory)) {
        New-Item `
            -Path $LogDirectory `
            -ItemType Directory `
            -Force | Out-Null
    }

    $timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'

    $script:LogFilePath = Join-Path `
        -Path $LogDirectory `
        -ChildPath "${LogName}_${timestamp}.log"

    return $script:LogFilePath
}


function Write-Log {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)]
        [string]$Message,

        [Parameter()]
        [ValidateSet(
            'DEBUG',
            'INFO',
            'WARN',
            'ERROR'
        )]
        [string]$Level = 'INFO'
    )

    if ([string]::IsNullOrWhiteSpace($script:LogFilePath)) {
        throw 'LogWriter is Not initialized. Execute Initialize-Log'
    }

    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'

    $logMessage = '{0} [{1,-5}] {2}' -f `
        $timestamp,
        $Level,
        $Message

    if($Level -eq 'DEBUG') {
        if($DebugPreference -eq 'Continue') {
            Add-Content `
                -LiteralPath $script:LogFilePath `
                -Value $logMessage `
                -Encoding UTF8
            Write-Debug $logMessage # [ ]FIXME
        }
    } else {
        Add-Content `
            -LiteralPath $script:LogFilePath `
            -Value $logMessage `
            -Encoding UTF8
        Write-Information $logMessage # [ ]FIXME
    }
    
}


function Get-LogFilePath {
    [CmdletBinding()]
    param ()

    return $script:LogFilePath
}


Export-ModuleMember -Function @(
    'Initialize-Log'
    'Write-Log'
    'Get-LogFilePath'
)