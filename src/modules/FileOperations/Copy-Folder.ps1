## dot source
. .\modules\FileOperations\Validate-Path.ps1
##
function Copy-Folder {
[Cmdletbinding()]
Param(
  [string] $fromPath
  , [string] $toPath
  , [string] $tdm_str
)
## ----------------------------------------------
process{
    try {
        ## Folder Exists
        #
        If(!(Test-Path -PathType container $fromPath)){
            throw "File Not Found - ""${fromPath}"""
        }
        Validate-Path $toPath
        if([string]::IsNullOrEmpty($tdm_str)){
            $tdm_str= Get-Date -format 'yyMMdd_HHmmsss'
        }
        $backupDir = Join-Path -Path $toPath -ChildPath $tdm_str
        Validate-Path $backupDir

        ## Copy folder
        Copy-Item -Path $fromPath -Destination $backupDir -Recurse
  
    } catch {
        Write-Error -Message "A error has occured. $_" -ErrorAction Stop
    }
}
## ----------------------------------------------
}


#############################
## Debug
#echo '... Debug'
#$param1 = 'C:\Users\643283\Desktop\Work'
#$param2 = 'C:\Users\643283\Desktop\Backup_test'
#$param3 = Get-Date -format 'yyMMdd_HHmmsss'
#Copy-Folder $param1 $param2 $param3
#echo "... Debug end..."
