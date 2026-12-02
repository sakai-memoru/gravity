. .\modules\FileOperations\Copy-Folder.ps1
. .\modules\FileOperations\Remove-Files.ps1


Export-ModuleMember -Function @(
    'Copy-Folder'
    'Remove-Files'
)
