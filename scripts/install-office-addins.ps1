param(
  [string]$InputFile = '',
  [string]$OutputFile = '',
  [string[]]$Apps = @()
)

# 自动把本机 AI 助手加载项添加到 Word / Excel / PowerPoint。
# 两种调用方式：
#   1) 安装向导/服务端：-InputFile input.json -OutputFile output.json（UTF-8 JSON）
#   2) AI 助手/手工：-Apps Word,Excel,PowerPoint [-OutputFile out.json]
# 输出 JSON：{ ok, catalogUrl, results: [{ app, ok, status, message }] }
# 已安装（功能区出现 AI 助手按钮）会直接识别为 installed，不会重复点击。
# 应用正在运行且未安装时不关闭用户文档，返回提示让用户保存关闭后重试。

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

$CatalogGuid = '{4069fdaf-fadb-4c47-810c-1a48bf57a4bf}'
$ScriptRoot = Split-Path -Parent $PSScriptRoot
$ManifestSource = Join-Path $ScriptRoot 'manifest-office.xml'
$CatalogDir = Join-Path $ScriptRoot 'addin-catalog'
$CatalogManifest = Join-Path $CatalogDir 'manifest-office.xml'

$AppInfo = @{
  word = @{
    Display = 'Word'; Exe = 'WINWORD.EXE'; Process = 'WINWORD'
    BlankNames = @('Blank document', ([string]::new([char[]](0x7A7A, 0x767D, 0x6587, 0x6863))))
  }
  excel = @{
    Display = 'Excel'; Exe = 'EXCEL.EXE'; Process = 'EXCEL'
    BlankNames = @('Blank workbook', ([string]::new([char[]](0x7A7A, 0x767D, 0x5DE5, 0x4F5C, 0x7C3F))))
  }
  powerpoint = @{
    Display = 'PowerPoint'; Exe = 'POWERPNT.EXE'; Process = 'POWERPNT'
    BlankNames = @('Blank Presentation', ([string]::new([char[]](0x7A7A, 0x767D, 0x6F14, 0x793A, 0x6587, 0x7A3F))))
  }
}

$script:Results = New-Object System.Collections.ArrayList

function Add-Result([string]$app, [bool]$ok, [string]$status, [string]$message) {
  [void]$script:Results.Add([ordered]@{ app = $app; ok = $ok; status = $status; message = $message })
}

function Write-JsonResult($obj) {
  $json = $obj | ConvertTo-Json -Depth 6
  if ($OutputFile) {
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($OutputFile, $json, $utf8NoBom)
  } else {
    [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
    Write-Output $json
  }
}

function Ensure-Catalog {
  if (-not (Test-Path -LiteralPath $ManifestSource)) {
    throw "未找到清单文件：$ManifestSource"
  }
  if (-not (Test-Path -LiteralPath $CatalogDir)) {
    New-Item -ItemType Directory -Path $CatalogDir -Force | Out-Null
  }
  Copy-Item -LiteralPath $ManifestSource -Destination $CatalogManifest -Force

  $rootFull = [System.IO.Path]::GetFullPath($ScriptRoot).TrimEnd('\')
  if ($rootFull -match '^([A-Za-z]):\\(.*)$') {
    $catalogUrl = '\\localhost\' + $Matches[1].ToUpper() + '$\' + $Matches[2] + '\addin-catalog'
  } else {
    $catalogUrl = Join-Path $rootFull 'addin-catalog'
  }
  $regPath = 'HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\' + $CatalogGuid
  if (-not (Test-Path $regPath)) {
    New-Item -Path $regPath -Force | Out-Null
  }
  New-ItemProperty -Path $regPath -Name 'Id' -Value $CatalogGuid -PropertyType String -Force | Out-Null
  New-ItemProperty -Path $regPath -Name 'Url' -Value $catalogUrl -PropertyType String -Force | Out-Null
  New-ItemProperty -Path $regPath -Name 'Flags' -Value 1 -PropertyType DWord -Force | Out-Null
  return $catalogUrl
}

function Find-OfficeExe([string]$exeName) {
  $candidates = New-Object System.Collections.ArrayList
  try {
    $ctr = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction Stop
    if ($ctr.InstallationPath) {
      [void]$candidates.Add((Join-Path $ctr.InstallationPath ("root\Office16\" + $exeName)))
      [void]$candidates.Add((Join-Path $ctr.InstallationPath ("Office16\" + $exeName)))
    }
  } catch {}
  foreach ($base in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) {
    if ($base) {
      [void]$candidates.Add((Join-Path $base ("Microsoft Office\root\Office16\" + $exeName)))
      [void]$candidates.Add((Join-Path $base ("Microsoft Office\Office16\" + $exeName)))
    }
  }
  $cmd = Get-Command $exeName -ErrorAction SilentlyContinue
  if ($cmd -and $cmd.Source) { [void]$candidates.Add($cmd.Source) }
  foreach ($c in $candidates) {
    if ($c -and (Test-Path -LiteralPath $c)) { return $c }
  }
  return $null
}

Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
if (-not ('OaiWin32' -as [type])) {
  Add-Type @"
using System;
using System.Runtime.InteropServices;
public class OaiWin32 {
  [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr hWnd, IntPtr after, int x, int y, int cx, int cy, uint flags);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int cmd);
  [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] public static extern void mouse_event(uint flags, uint dx, uint dy, uint data, UIntPtr extra);
}
"@
}

$AE = [System.Windows.Automation.AutomationElement]
$TS = [System.Windows.Automation.TreeScope]

function Get-Descendants($element) {
  return $element.FindAll($TS::Descendants, [System.Windows.Automation.Condition]::TrueCondition)
}

function Get-MainWindow([int]$procId) {
  $root = $AE::RootElement
  $wins = $root.FindAll($TS::Children, [System.Windows.Automation.Condition]::TrueCondition)
  $best = $null
  $bestArea = 0
  foreach ($w in $wins) {
    try {
      if ($w.Current.ProcessId -eq $procId -and $w.Current.ControlType.ProgrammaticName -eq 'ControlType.Window') {
        $r = $w.Current.BoundingRectangle
        $area = [double]$r.Width * [double]$r.Height
        if ($r.Width -gt 300 -and $r.Height -gt 300 -and $area -gt $bestArea) {
          $best = $w
          $bestArea = $area
        }
      }
    } catch {}
  }
  return $best
}

function Focus-Window([IntPtr]$hwnd) {
  try {
    [OaiWin32]::ShowWindow($hwnd, 9) | Out-Null
    [OaiWin32]::SetWindowPos($hwnd, [IntPtr](-1), 0, 0, 0, 0, 0x0001 -bor 0x0002) | Out-Null
    [OaiWin32]::SetForegroundWindow($hwnd) | Out-Null
    Start-Sleep -Milliseconds 250
    [OaiWin32]::SetWindowPos($hwnd, [IntPtr](-2), 0, 0, 0, 0, 0x0001 -bor 0x0002) | Out-Null
    Start-Sleep -Milliseconds 200
  } catch {}
}

function Click-Point([int]$x, [int]$y) {
  [OaiWin32]::SetCursorPos($x, $y) | Out-Null
  Start-Sleep -Milliseconds 150
  [OaiWin32]::mouse_event(0x0002, 0, 0, 0, [UIntPtr]::Zero)
  Start-Sleep -Milliseconds 60
  [OaiWin32]::mouse_event(0x0004, 0, 0, 0, [UIntPtr]::Zero)
}

function Try-Invoke($element) {
  try {
    $pattern = $null
    if ($element.TryGetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern, [ref]$pattern)) {
      $pattern.Invoke()
      return $true
    }
  } catch {}
  return $false
}

function Test-AiButtonVisible($win) {
  if (-not $win) { return $false }
  $aiName = [string]::new([char[]](0x41, 0x49, 0x20, 0x52A9, 0x624B))
  foreach ($e in (Get-Descendants $win)) {
    try {
      if ($e.Current.ControlType.ProgrammaticName -eq 'ControlType.Button' -and $e.Current.Name -eq $aiName) {
        $r = $e.Current.BoundingRectangle
        if ($r.Width -gt 10 -and $r.Width -lt 200 -and $r.Height -gt 10) { return $true }
      }
    } catch {}
  }
  return $false
}

function Open-BlankDocument($win, [IntPtr]$hwnd, [string[]]$blankNames) {
  foreach ($e in (Get-Descendants $win)) {
    try {
      $n = $e.Current.Name
      if ($blankNames -contains $n) {
        $r = $e.Current.BoundingRectangle
        if ($r.Width -le 0) { continue }
        if (Try-Invoke $e) { return $true }
        Focus-Window $hwnd
        Click-Point ([int]($r.X + $r.Width / 2)) ([int]($r.Y + $r.Height / 2))
        return $true
      }
    } catch {}
  }
  return $false
}

function Find-AddinDialogInWindow($win) {
  $found = $null
  $bestWidth = 9999
  foreach ($e in (Get-Descendants $win)) {
    try {
      if ($e.Current.ControlType.ProgrammaticName -eq 'ControlType.Window') {
        $r = $e.Current.BoundingRectangle
        if ($r.Width -ge 650 -and $r.Width -le 850 -and $r.Height -ge 800 -and $r.Height -le 1000 -and $r.Width -lt $bestWidth) {
          $found = $e
          $bestWidth = $r.Width
        }
      }
    } catch {}
  }
  return $found
}

function Find-AddinDialogRoot([int]$procId) {
  $root = $AE::RootElement
  $wins = $root.FindAll($TS::Children, [System.Windows.Automation.Condition]::TrueCondition)
  $found = $null
  $bestWidth = 9999
  foreach ($w in $wins) {
    try {
      if ($w.Current.ProcessId -eq $procId -and $w.Current.ControlType.ProgrammaticName -eq 'ControlType.Window') {
        $r = $w.Current.BoundingRectangle
        if ($r.Width -ge 650 -and $r.Width -le 850 -and $r.Height -ge 800 -and $r.Height -le 1000 -and $r.Width -lt $bestWidth) {
          $found = $w
          $bestWidth = $r.Width
        }
      }
    } catch {}
  }
  return $found
}

function Wait-AddinDialog($win, [int]$procId, [int]$timeoutSec) {
  $deadline = (Get-Date).AddSeconds($timeoutSec)
  while ((Get-Date) -lt $deadline) {
    Start-Sleep -Milliseconds 500
    $dialog = Find-AddinDialogInWindow $win
    if ($dialog) { return $dialog }
    $dialog = Find-AddinDialogRoot $procId
    if ($dialog) { return $dialog }
  }
  return $null
}

function Start-AndPrepareApp($info) {
  $exe = Find-OfficeExe $info.Exe
  if (-not $exe) {
    throw "未找到 $($info.Display) 的可执行文件（$($info.Exe)），请确认已安装 Microsoft Office 桌面版。"
  }
  Start-Process -FilePath $exe | Out-Null

  $proc = $null
  $deadline = (Get-Date).AddSeconds(35)
  while ((Get-Date) -lt $deadline) {
    Start-Sleep -Milliseconds 700
    $candidates = @(Get-Process -Name $info.Process -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 })
    if ($candidates.Count -gt 0) {
      $proc = $candidates | Sort-Object StartTime -Descending | Select-Object -First 1
      break
    }
  }
  if (-not $proc) { throw "启动 $($info.Display) 超时，请稍后重试或按手动步骤添加。" }

  $win = $null
  $uiDeadline = (Get-Date).AddSeconds(35)
  while ((Get-Date) -lt $uiDeadline) {
    $win = Get-MainWindow $proc.Id
    if ($win) {
      $all = Get-Descendants $win
      if ($all.Count -gt 20) { break }
    }
    Start-Sleep -Milliseconds 600
  }
  if (-not $win) { throw "未找到 $($info.Display) 主窗口。" }
  Focus-Window $proc.MainWindowHandle
  Start-Sleep -Milliseconds 800

  $opened = Open-BlankDocument $win $proc.MainWindowHandle $info.BlankNames
  if ($opened) {
    Start-Sleep -Seconds 4
    $win = Get-MainWindow $proc.Id
  } else {
    Start-Sleep -Seconds 2
  }
  return @{ Proc = $proc; Window = $win }
}

function Close-OfficeApp([string]$key, [int]$procId) {
  try {
    if ($key -eq 'word') {
      $com = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
      $com.DisplayAlerts = 0
      while ($com.Documents.Count -gt 0) { $com.Documents.Item(1).Close(0) }
      $com.Quit()
    } elseif ($key -eq 'excel') {
      $com = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
      $com.DisplayAlerts = $false
      while ($com.Workbooks.Count -gt 0) { $com.Workbooks.Item(1).Close($false) }
      $com.Quit()
    } elseif ($key -eq 'powerpoint') {
      $com = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
      if ($com.Presentations.Count -gt 0) { $com.Presentations.Item(1).Saved = -1 }
      $com.Quit()
    }
    Start-Sleep -Milliseconds 1500
  } catch {}
  Start-Sleep -Milliseconds 400
  $still = Get-Process -Id $procId -ErrorAction SilentlyContinue
  if ($still) {
    try {
      $still.CloseMainWindow() | Out-Null
      Start-Sleep -Milliseconds 1500
    } catch {}
  }
  $still = Get-Process -Id $procId -ErrorAction SilentlyContinue
  if ($still) {
    try { Stop-Process -Id $procId -Force -ErrorAction SilentlyContinue } catch {}
  }
}

function Get-FlyoutAdvancedLink($win) {
  $names = @(
    'Advanced...',
    ([string]::new([char[]](0x9AD8, 0x7EA7, 0x002E, 0x002E, 0x002E))),
    ([string]::new([char[]](0x9AD8, 0x7EA7, 0x2026))),
    ([string]::new([char[]](0x9AD8, 0x7EA7)))
  )
  foreach ($e in (Get-Descendants $win)) {
    try {
      if ($e.Current.ControlType.ProgrammaticName -eq 'ControlType.Hyperlink') {
        $n = $e.Current.Name
        if ($names -contains $n -or $n -like 'Advanced*') { return $e }
      }
    } catch {}
  }
  return $null
}

function Process-App([string]$key) {
  $info = $AppInfo[$key]
  $runningProcs = @(Get-Process -Name $info.Process -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 })
  if ($runningProcs.Count -gt 0) {
    $running = $runningProcs | Sort-Object StartTime | Select-Object -First 1
    $win = Get-MainWindow $running.Id
    if ($win -and (Test-AiButtonVisible $win)) {
      Add-Result $key $true 'installed' "$($info.Display) 已安装 AI 助手（应用正在运行）"
      return
    }
    Add-Result $key $false 'skipped' "请先保存并关闭正在运行的 $($info.Display)，再点一次自动添加（或按手动步骤添加）"
    return
  }

  $session = $null
  try {
    $session = Start-AndPrepareApp $info
    $win = $session.Window
    $hwnd = $session.Proc.MainWindowHandle

    if (Test-AiButtonVisible $win) {
      Add-Result $key $true 'installed' "$($info.Display) 已安装 AI 助手"
      return
    }

    # 打开「加载项」面板
    $addinsBtn = $null
    foreach ($e in (Get-Descendants $win)) {
      try {
        if ($e.Current.AutomationId -eq 'OfficeExtensionsShowAddinFlyout') { $addinsBtn = $e; break }
      } catch {}
    }
    if (-not $addinsBtn) {
      throw "未找到 $($info.Display) 的「加载项」按钮，请更新 Office 或按手动步骤添加。"
    }
    Focus-Window $hwnd
    $br = $addinsBtn.Current.BoundingRectangle
    Click-Point ([int]($br.X + $br.Width / 2)) ([int]($br.Y + $br.Height / 2))
    Start-Sleep -Milliseconds 2000

    # 点面板左下「高级...」
    $adv = $null
    for ($attempt = 0; $attempt -lt 4 -and -not $adv; $attempt++) {
      $adv = Get-FlyoutAdvancedLink $win
      if (-not $adv) { Start-Sleep -Milliseconds 800 }
    }
    if (-not $adv) {
      throw "未找到加载项面板中的「高级...」入口，请按手动步骤在 $($info.Display) 中添加。"
    }
    Focus-Window $hwnd
    $ar = $adv.Current.BoundingRectangle
    Click-Point ([int]($ar.X + $ar.Width / 2)) ([int]($ar.Y + $ar.Height / 2))

    # 等待 Office Add-ins 对话框（尺寸固定 744x921 左右）
    $dialog = Wait-AddinDialog $win $session.Proc.Id 10
    if (-not $dialog) {
      throw "未能打开 Office 加载项窗口，请按手动步骤在 $($info.Display) 中添加。"
    }
    Start-Sleep -Milliseconds 1200
    $dr = $dialog.Current.BoundingRectangle
    Focus-Window $hwnd

    # 选中共享文件夹列表里的第一项（对话框默认停在「共享文件夹」页签）
    Click-Point ([int]($dr.X + $dr.Width * 0.08)) ([int]($dr.Y + $dr.Height * 0.078))
    Start-Sleep -Milliseconds 900
    # 点右下角「添加」按钮
    Click-Point ([int]($dr.X + $dr.Width * 0.857)) ([int]($dr.Y + $dr.Height * 0.97))
    Start-Sleep -Seconds 4

    $still = Find-AddinDialogInWindow $win
    if (-not $still) { $still = Find-AddinDialogRoot $session.Proc.Id }
    if ($still) {
      Start-Sleep -Milliseconds 900
      Click-Point ([int]($dr.X + $dr.Width * 0.857)) ([int]($dr.Y + $dr.Height * 0.97))
      Start-Sleep -Seconds 3
      $still = Find-AddinDialogInWindow $win
      if (-not $still) { $still = Find-AddinDialogRoot $session.Proc.Id }
    }
    if ($still) {
      throw "未能确认添加成功（Office 加载项窗口仍打开），请按手动步骤在 $($info.Display) 中添加。"
    }
    Add-Result $key $true 'added' "$($info.Display) 已添加 AI 助手，功能区应出现「AI 助手」按钮"
  } catch {
    Add-Result $key $false 'failed' $_.Exception.Message
  } finally {
    if ($session -and $session.Proc) {
      Close-OfficeApp $key $session.Proc.Id
    }
  }
}

# ---------- 入口 ----------

$targetApps = @()
try {
  if ($InputFile) {
    $raw = [System.IO.File]::ReadAllText($InputFile, [System.Text.Encoding]::UTF8).TrimStart([char]0xFEFF)
    $data = $raw | ConvertFrom-Json
    if ($data.apps) { $targetApps = @($data.apps) }
  } elseif ($Apps -and $Apps.Count -gt 0) {
    $targetApps = @($Apps)
  } else {
    $targetApps = @('word', 'excel', 'powerpoint')
  }
  $normalized = @()
  foreach ($a in $targetApps) {
    $k = ([string]$a).Trim().ToLowerInvariant()
    if ($AppInfo.ContainsKey($k) -and ($normalized -notcontains $k)) { $normalized += $k }
  }
  if ($normalized.Count -eq 0) {
    throw '未指定任何有效应用（可选 word / excel / powerpoint）'
  }

  $catalogUrl = Ensure-Catalog
  foreach ($appKey in $normalized) {
    Process-App $appKey
  }
  $allOk = $true
  foreach ($r in $script:Results) {
    if (-not $r.ok) { $allOk = $false }
  }
  Write-JsonResult ([ordered]@{
    ok = $allOk
    catalogUrl = $catalogUrl
    results = [object[]]$script:Results.ToArray()
  })
} catch {
  Write-JsonResult ([ordered]@{
    ok = $false
    error = $_.Exception.Message
    results = [object[]]$script:Results.ToArray()
  })
  exit 1
}
