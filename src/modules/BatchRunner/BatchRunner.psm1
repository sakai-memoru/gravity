function Invoke-BatchRunner {
    [CmdletBinding()]
    param(
        [string]$BusinessUnit,

        [Parameter(Mandatory)]
        $Config,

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
        # Execute Business Process
        # ----------------------------------------
        Write-Log "======================================== batch start."
        Write-Log "Script : $ScriptName"
        Write-Log "BU     : $BusinessUnit"
        Write-Log `
            -Level Debug `
            -Message "Module: $($config.Module)"

        Write-Log `
            -Level Debug `
            -Message "Target: $($Config.TargetFolder)"

        Write-Log `
            -Level Debug `
            -Message "Backup: $($Config.BackupFolder)"


        ## Business Process 
        & $Process -config $Config -businessUnit $BusinessUnit

    }
    catch {
        Write-Log "----------------------------------------"
        Write-Log -Level Error -Message "Batch Failed"
        Write-Log -Level Error -Message $_.Exception.Message

        throw
    }
    finally {
        Write-Log "======================================== batch end..."
    }
}


Export-ModuleMember -Function @(
    'Invoke-BatchRunner'
)