@{
    Module = 'Run batch to Call VBA'
    LogPrefix = 'CallVBA'
    DebugMode = 'Continue' # 'SilentlyContinue'
    TargetFolder = 'G:\workspace\26\gravity\src\debug env\targets'
    TargetExtensions = @('*.csv', '*.*ERR')
    XlsmFilePath = 'xlsm'
    MacroBook = 'Try-Macro.xlsm'
    MacroName = 'Pop_Msgbox'
}
