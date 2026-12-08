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
$scriptblockPath = "G:\workspace\26\gravity\src\ScriptBlocks\batch_call_vba.ps1"
$scriptText = Get-Content -Path $scriptblockPath -Raw
$scriptBlock2 = {
    param(
        $Config,
        $BusinessUnit
    )
    Write-Log "## -------------------------------- ## Main Process Start."
    #
    Write-Log -Level Debug -Message "Module: $($config.Module)"
    Write-Log -Level Debug -Message "Target: $($config.TargetFolder)"
    Write-Log -Level Debug -Message "Xlsm File: $($config.XlsmFilePath)"
    Write-Log -Level Debug -Message "Macro Book: $($config.MacroBook)"
    Write-Log -Level Debug -Message "Macro Name: $($config.MacroName)"
    #
    # ------------------------------------------------------------
    # Excel VBA Macro Runner
    # ------------------------------------------------------------
    ## Variable and Object Initialization
    $excel = $null
    $workbook = $null
    $macrobook = Join-Path $config.XlsmFilePath $config.MacroBook
    $macroName = "'$($config.MacroBook)'!$($config.MacroName)"
    Write-Log -Level Debug -Message "Macro Book: $macrobook"
    Write-Log -Level Debug -Message "Macro Name: $macroName"
    ## Process Execution
    try {
        # Excel Book
        $excelFile = Join-Path $PSScriptRoot $macrobook
        if (-not (Test-Path $excelFile)) {
            throw "Excel file not found: $excelFile"
        }

        # Excel COM Object
        $excel = New-Object -ComObject Excel.Application

        # Silent mode
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $excel.ScreenUpdating = $false

        Write-Log "## ----------------------------- ## Start"
        # Open Workbook
        $workbook = $excel.Workbooks.Open($excelFile)

        # Execute VBA Macro
        $excel.Run($macroName)

        # Close Workbook
        $workbook.Close($false)
        Write-Log "## ----------------------------- ## End"
    }
    catch {
        Write-Error "Excel Macro execution failed: $($_.Exception.Message)"
    }
    finally {
        if ($workbook) {
            try {
                $workbook.Close($false)
            }
            catch {
            }

            [System.Runtime.InteropServices.Marshal]::ReleaseComObject(
                $workbook
            ) | Out-Null
        }

        if ($excel) {
            try {
                $excel.Quit()
            }
            catch {
            }

            [System.Runtime.InteropServices.Marshal]::ReleaseComObject(
                $excel
            ) | Out-Null
        }

        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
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

# Test-ApplicationConfig -Config $config | Out-Null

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
$scriptBlock = [ScriptBlock]::Create($scriptText)
Invoke-BatchRunner `
    -Config $Config `
    -BusinessUnit $BusinessUnit `
    -Process $scriptBlock2
