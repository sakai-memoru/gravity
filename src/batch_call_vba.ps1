# ------------------------------------------------------------
# Excel VBA Macro Runner
# ------------------------------------------------------------

$excel = $null
$workbook = $null
$InformationPreference = 'Continue'
$macrobook = "xlsm/Try-Macro.xlsm"
$macroName = "'Try-Macro.xlsm'!Pop_Msgbox"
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

    Write-Information "## ----------------------------- ## Start"
    # Open Workbook
    $workbook = $excel.Workbooks.Open($excelFile)

    # Execute VBA Macro
    $excel.Run($macroName)

    # Close Workbook
    $workbook.Close($false)
    Write-Information "## ----------------------------- ## End"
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