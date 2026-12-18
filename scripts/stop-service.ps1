# 停止由本安装目录启动的 Outlook AI 助手本机服务。
# 仅匹配命令行同时包含本目录路径与 src\server\index.ts 的 node 进程，避免误杀其它 Node 程序。
$root = Split-Path -Parent $PSScriptRoot
$escaped = [regex]::Escape($root)
Get-CimInstance Win32_Process -Filter "Name='node.exe'" | Where-Object {
    $_.CommandLine -and $_.CommandLine -match $escaped -and $_.CommandLine -like '*src\server\index.ts*'
} | ForEach-Object {
    Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue
}
