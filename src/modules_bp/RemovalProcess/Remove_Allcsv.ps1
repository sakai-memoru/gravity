function Remove-AllCsv {
[Cmdletbinding()]
Param(
  [string] $targetFolder
  , [string] $backupFolder
  , [string[]] $filters
  , [string] $tdmStr
)
## ----------------------------------------------
begin {
    ### ----------------------------------------
    ### module path
    $modulePath = Join-Path -Path $PSScriptRoot -ChildPath '..\..\modules\FileOperations\FileOperations.psm1'
    ### import
    Import-Module $modulePath -Force

}
process{
    
    # Copy to backup folder
    # Copy-Folder $target_folder $backup_folder $tdm_str
    Copy-Folder -fromPath $targetFolder -toPath $backupFolder
    Write-Debug "... Completed to backup"
    Write-Debug "$backupFolder\$tdm_str"
  
    # remove files
    Remove-Files -targetPath $targetFolder -filters $filters
    Write-Debug "... Finished removing csvs"
    Write-Debug $targetFolder

}
## 
}
