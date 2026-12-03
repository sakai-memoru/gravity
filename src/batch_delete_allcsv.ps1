function Remove-DataFolder {
param(
    [string]$bu
    , [string]$param2
)
begin{
    ### ----------------------------------------
    ### import modules
    ##
    $InformationPreference = 'continue'
    ## Common Module
    $logwriterModulePath = Join-Path -Path $PSScriptRoot -ChildPath ".\modules\LogWriter\LogWriter.psm1"
    Import-Module $logwriterModulePath -Force -ErrorAction stop
    $configModulePath = Join-Path -Path $PSScriptRoot -ChildPath ".\modules\Configuration\Configuration.psm1"
    Import-Module $configModulePath -Force -ErrorAction stop
    ## Custom Moudule
    $validationModulePath = Join-Path -Path $PSScriptRoot -ChildPath ".\modules_customed\validations\Validations.psm1"
    Import-Module $validationModulePath -Force -ErrorAction stop
    ## Business Moudule
    $businessModulePath = Join-Path -Path $PSScriptRoot -ChildPath ".\modules_bp\RemovalProcess\RemovalProcess.psm1"
    Import-Module $businessModulePath -Force -ErrorAction stop

    
    ### ----------------------------------------
    ### initialize
    #
    if([string]::IsNullOrWhiteSpace($bu)) {
      $BU = $Env:BU_ID
    }
    ### ----------------------------------------
    ### initialize Write-Log
    #
    $logDirectory = Join-Path -Path $PSScriptRoot -ChildPath 'logs'
    Initialize-Log -LogDirectory $logDirectory -logName 'RemoveAllCsv'
    ### ----------------------------------------
    ### get config
    #
    $configDirectory = Join-Path -Path $PSScriptRoot -ChildPath 'config' 
    $CONF = Import-ApplicationConfig `
            -ScriptName $PSCommandPath `
            -BusinessUnit $bu `
            -ConfigDirectory $configDirectory
    Test-ApplicationConfig -Config $CONF | Out-Null

    Write-Debug "CONF:"
    $CONF

    ### ----------------------------------------
    ### set variable from config values
    #
    $DebugPreference = $CONF.DebugMode
    #
    $backup_folder = $CONF.BackupFolder
    $target_folder = $CONF.TargetFolder
    # $param2
    if(!$param2){
        $param2 = $bu
    }
    Write-Log "## ----------------------"
    Write-Log -Level Debug -Message $CONF.Module
    Write-Log "Start with Targetted .. ${bu}"
    Write-Log -Level Debug -Message "Target: ${target_folder}"
    Write-Log -Level Debug -Message "Backup: ${backup_folder}"
}
process{
    # main process
    Write-Log "## ---------------------- ## main"
    Remove-AllCsv -target_folder $target_folder -backup_folder $backup_folder -filter $CONF.TargetExtensions
    Write-Log "## ---------------------- ## main end .."

}
end{
    Write-Log "End .."

}
## 
}


## ==========================================
## debug
echo "... start $(Get-Date -format 'yyMMdd HHmmss')"
Remove-DataFolder
echo "... end.. $(Get-Date -format 'yyMMdd HHmmss')"