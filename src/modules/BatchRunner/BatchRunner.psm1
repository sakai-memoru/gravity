function Invoke-BatchRunner {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$ScriptName,

        [string]$BusinessUnit,

        [Parameter(Mandatory)]
        [string]$ConfigDirectory,

        [Parameter(Mandatory)]
        [string]$LogDirectory,

        [Parameter(Mandatory)]
        [string]$LogName,

        [Parameter(Mandatory)]
        [scriptblock]$Process
    )

    try {
        # ----------------------------------------
        # Resolve Business Unit
        # ----------------------------------------
        if ([string]::IsNullOrWhiteSpace($BusinessUnit)) {
            $BusinessUnit = $env:BU_ID
        }

        if ([string]::IsNullOrWhiteSpace($BusinessUnit)) {
            throw "BusinessUnit is not specified."
        }

        # ----------------------------------------
        # Initialize Logging
        # ----------------------------------------
        'Initialize Logging!'

        Initialize-Log `
            -LogDirectory $LogDirectory `
            -LogName $LogName

        # Write-Log "========================================"
        # Write-Log "Batch Start"
        # Write-Log "Script : $ScriptName"
        # Write-Log "BU     : $BusinessUnit"
        # Write-Log "========================================"

        # ----------------------------------------
        # Load Configuration
        # ----------------------------------------
        $config = Import-ApplicationConfig `
            -ScriptName $ScriptName `
            -BusinessUnit $BusinessUnit `
            -ConfigDirectory $ConfigDirectory

        Test-ApplicationConfig -Config $config | Out-Null

        # ----------------------------------------
        # Debug Configuration
        # ----------------------------------------
        $DebugPreference = $config.DebugMode

        # Write-Log `
        #     -Level Debug `
        #     -Message "Module: $($config.Module)"

        # ----------------------------------------
        # Execute Business Process
        # ----------------------------------------
        & $Process $config $BusinessUnit

        # Write-Log "========================================"
        # Write-Log "Batch Completed"
        # Write-Log "========================================"
    }
    catch {
        # Write-Log "========================================"
        # Write-Log -Level Error -Message "Batch Failed"
        # Write-Log -Level Error -Message $_.Exception.Message

        throw
    }
    finally {
        # Write-Log "Batch End"
    }
}

function Import-BatchModules {

    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$RootDirectory,

        [string[]]$AdditionalModules
    )

    $commonModules = @(
        "modules\LogWriter\LogWriter.psm1"
        "modules\Configuration\Configuration.psm1"
    )

    foreach ($module in $commonModules) {

        $modulePath = Join-Path `
            -Path $RootDirectory `
            -ChildPath $module

        Import-Module $modulePath `
            -Force `
            -ErrorAction Stop
    }

    foreach ($module in $AdditionalModules) {

        $modulePath = Join-Path `
            -Path $RootDirectory `
            -ChildPath $module

        Import-Module $modulePath `
            -Force `
            -ErrorAction Stop
    }
}

Export-ModuleMember -Function @(
    'Invoke-BatchRunner'
    'Import-BatchModules'
)