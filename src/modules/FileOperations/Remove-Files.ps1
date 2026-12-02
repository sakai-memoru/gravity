## dot source
. .\modules\FileOperations\Validate-Path.ps1
##
function Remove-Files {
[Cmdletbinding()]
Param(
  [string] $targetPath
  , [string[]] $filters
)
## ----------------------------------------------
process{
    try {
        ## Folder Exists
        #
        If(!(Test-Path -PathType container $TargetPath)){
            throw "File Not Found - ""${fromPath}"""
        }

        ## Get list and remove files
        $lst = @()
        foreach ($flr in $filters)
        {
            $lst = dir $TargetPath -File -include $flr -Recurse
            foreach ($f in $lst)
            {
                Write-Information "remove .. $f"
                Remove-Item $f -Verbose
            } 
        }

    
  
    } catch {
        Write-Error -Message "A error has occured. $_" -ErrorAction Stop
    }
}
## ----------------------------------------------
}


#############################
## Debug
# echo '... Debug'
# $param1 = 'C:\Users\643283\Desktop\Work'
# $param2 = @('*.csv', '*.csv*')
# Remove-Files $param1 $param2
# echo "... Debug end..."
