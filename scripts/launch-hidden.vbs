' 后台启动本机 AI 助手服务（无窗口）
' 由开始菜单 / 桌面 / 开机启动快捷方式调用；输出日志写入安装目录 logs\server.log
Option Explicit
Dim fso, shell, appDir, logDir, logFile, cmd
Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
' 脚本位于 <安装目录>\scripts\launch-hidden.vbs，向上两级即安装目录
appDir = fso.GetParentFolderName(fso.GetParentFolderName(WScript.ScriptFullName))
logDir = appDir & "\logs"
If Not fso.FolderExists(logDir) Then
  fso.CreateFolder logDir
End If
logFile = logDir & "\server.log"
shell.CurrentDirectory = appDir
cmd = "cmd /c node src\server\index.ts --prod > """ & logFile & """ 2>&1"
shell.Run cmd, 0, False
