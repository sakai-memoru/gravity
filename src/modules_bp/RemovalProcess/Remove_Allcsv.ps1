function Remove-AllCsv {
[Cmdletbinding()]
Param(
  [string] $target_folder
  , [string] $backup_folder
  , [string[]] $filters
  , [string] $tdm_str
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
    ## variables
    [string[]]$filters = $CONF.TargetExtensions
    
    # Copy to backup folder
    # Copy-Folder $target_folder $backup_folder $tdm_str
    Copy-Folder -fromPath $target_folder -toPath $backup_folder
    Write-Debug "... Completed to backup"
    Write-Debug "$backup_folder\$tdm_str"
  
    # remove files
    Remove-Files -targetPath $target_folder -filters $filters
    Write-Debug "... Finished removing csvs"
    Write-Debug $target_folder

}
## 
}
