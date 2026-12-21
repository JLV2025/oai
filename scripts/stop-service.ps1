# 停止由本应用启动的本机服务（node src\server\index.ts）。
# 1) 先按 3000 端口找监听进程，仅当它是 node 且命令行包含 src\server\index.ts 时才停止
#    （VBS 启动时命令行只有相对路径，不含安装目录，所以不能只靠命令行匹配目录）；
# 2) 兜底：命令行同时包含本安装目录与 src\server\index.ts 的 node 进程。
$stopped = @()

try {
  $conns = Get-NetTCPConnection -LocalPort 3000 -State Listen -ErrorAction SilentlyContinue
  foreach ($conn in $conns) {
    $proc = Get-CimInstance Win32_Process -Filter "ProcessId=$($conn.OwningProcess)" -ErrorAction SilentlyContinue
    if ($proc -and $proc.Name -eq 'node.exe' -and $proc.CommandLine -like '*src\server\index.ts*') {
      Stop-Process -Id $proc.ProcessId -Force -ErrorAction SilentlyContinue
      $stopped += $proc.ProcessId
    }
  }
} catch { }

$root = Split-Path -Parent $PSScriptRoot
$escaped = [regex]::Escape($root)
Get-CimInstance Win32_Process -Filter "Name='node.exe'" | Where-Object {
    $_.CommandLine -and $_.CommandLine -like '*src\server\index.ts*' -and $_.CommandLine -match $escaped
} | ForEach-Object {
    if ($stopped -notcontains $_.ProcessId) {
        Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue
    }
}
