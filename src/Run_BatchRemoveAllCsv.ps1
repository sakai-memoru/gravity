[CmdletBinding()]
param(
    [string]$BusinessUnit,
    [string]$Param2
)

$ErrorActionPreference = 'Stop'
$InformationPreference = 'Continue'


# ============================================================
# Import Batch Runner
# ============================================================
$batchRunnerModulePath = Join-Path `
    -Path $PSScriptRoot `
    -ChildPath "modules\BatchRunner\BatchRunner.psm1"
# $batchRunnerModulePath
Import-Module $batchRunnerModulePath `
    -Force `
    -ErrorAction Stop


# ============================================================
# Import Modules
# ============================================================
Import-BatchModules `
    -RootDirectory $PSScriptRoot `
    -AdditionalModules @(
        "modules_customed\validations\Validations.psm1"
        "modules_bp\RemovalProcess\RemovalProcess.psm1"
    )


# ============================================================
# Batch Process
# ============================================================

$batchProcess = {

    param(
        $Config,
        $BusinessUnit
    )

    Write-Log "## Main Process"

    Write-Log `
        -Level Debug `
        -Message "Target: $($Config.TargetFolder)"

    Write-Log `
        -Level Debug `
        -Message "Backup: $($Config.BackupFolder)"

    Remove-AllCsv `
        -TargetFolder $Config.TargetFolder `
        -BackupFolder $Config.BackupFolder `
        -Filter $Config.TargetExtensions

    Write-Log "## Main Process Completed"
}


# ============================================================
# Run Batch
# ============================================================
$ConfigDirectory = Join-Path $PSScriptRoot "config"
$LogDirectory = Join-Path $PSScriptRoot "logs"

$ConfigDirectory
$LogDirectory

Invoke-BatchRunner `
    -ScriptName $PSCommandPath `
    -BusinessUnit $BusinessUnit `
    -ConfigDirectory $ConfigDirectory `
    -LogDirectory $LogDirectory `
    -LogName "RemoveAllCsv" `
    -Process $batchProcess
