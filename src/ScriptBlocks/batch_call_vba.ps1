# ------------------------------------------------------------
# Excel VBA Macro Runner
# ------------------------------------------------------------

# {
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
    Write-Log -Level Debug -Message "----------------------"
    Write-Log -Level Debug -Message "Macro Book Path: $macrobook"
    Write-Log -Level Debug -Message "Macro fullName: $macroName"
    ## Process Execution
    try {
        # Excel Book
        # $excelFile = Join-Path $PSScriptRoot $macrobook
        $excelFile = Join-Path '.\' $macrobook
        Write-Log -Level Debug -Message "Excel File Path: $excelFile"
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
# }
