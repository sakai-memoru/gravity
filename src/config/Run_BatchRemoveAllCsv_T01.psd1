@{
    Module = 'Run batch to remove all csv'
    LogPrefix = 'RemoveAll'
    DebugMode = 'SilentlyContinue' # 'SilentlyContinue'
    BackupFolder = 'G:\workspace\26\gravity\src\debug env\backups'
    TargetFolder = 'G:\workspace\26\gravity\src\debug env\targets'
    TargetExtensions = @('*.csv', '*.*ERR')
}
