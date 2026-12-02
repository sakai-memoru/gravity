function Validate-Path {
## ----------------------------------------------
param (
  [string] $path
)
Process{
    If(!(Test-Path -PathType container $path))
    {
        $dir = New-Item -ItemType Directory -Path $path
        Write-information "mkdir ${dir}"
    }
}
## -----------------------------------------------
}

