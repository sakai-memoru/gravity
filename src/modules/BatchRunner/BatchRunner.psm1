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