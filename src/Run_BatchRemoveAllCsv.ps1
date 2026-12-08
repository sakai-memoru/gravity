[CmdletBinding()]
param(
    [string]$BusinessUnit,
    [string]$Param2
)

# ============================================================
# Import BatchModules
# ============================================================
function Import-BatchModules {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$RootDirectory,
        [string[]]$AdditionalModules
    )

    foreach ($module in $AdditionalModules) {
        $modulePath = Join-Path `
            -Path $RootDirectory `
            -ChildPath $module

        Import-Module $modulePath `
            -Force `
            -ErrorAction Stop
    }
}

# ============================================================
# ScriptBlock: Batch Process
# ============================================================
$batchProcess = {
    param(
        $Config,
        $BusinessUnit
    )
    Write-Log "## -------------------------------- ## Main Process Start."
    #
    Remove-AllCsv `
        -targetFolder $Config.TargetFolder `
        -backupFolder $Config.BackupFolder `
        -filters $Config.TargetExtensions
    #
    Write-Log "## -------------------------------- ## Main Process End..."
}


## --------------------------------------------------------- ## entry point
# ============================================================
# Constants
# ============================================================
$ErrorActionPreference = 'Stop'
$InformationPreference = 'Continue' # 'SilentlyContinue'
$ScriptName = $PSCommandPath
$ConfigDirectory = Join-Path $PSScriptRoot "config"
$LogDirectory = Join-Path $PSScriptRoot "logs"

# ============================================================
# Import modules
# ============================================================
Import-BatchModules `
    -RootDirectory $PSScriptRoot `
    -AdditionalModules @(
        "modules\BatchRunner\BatchRunner.psm1"
        "modules\LogWriter\LogWriter.psm1"
        "modules\Configuration\Configuration.psm1"
        "modules_customed\validations\Validations.psm1"
        "modules_bp\RemovalProcess\RemovalProcess.psm1"
    )

# ----------------------------------------
# Load Configuration
# ----------------------------------------
$config = Import-ApplicationConfig `
    -ScriptName $ScriptName `
    -BusinessUnit $BusinessUnit `
    -ConfigDirectory $ConfigDirectory

Test-ApplicationConfig -Config $config | Out-Null

$DebugPreference = $Config.DebugMode
$LogName = $Config.LogPrefix

# ----------------------------------------
# Initialize Logging
# ----------------------------------------
Initialize-Log `
    -LogDirectory $LogDirectory `
    -LogName $LogName | Out-Null

# ----------------------------------------
# Batch Start...
# ----------------------------------------
 
# ============================================================
# Run Batch
# ============================================================
Invoke-BatchRunner `
    -Config $Config `
    -BusinessUnit $BusinessUnit `
    -Process $batchProcess
