param(
  [Parameter(Mandatory=$true)][string]$InputFile,
  [Parameter(Mandatory=$true)][string]$OutputFile
)

# 通过经典版 Outlook 的 COM 接口只读搜索近期邮件（收件箱 + 已发送）。
# 输入/输出均为 UTF-8 JSON 文件；本脚本只读取，不修改邮箱中的任何数据。

$ErrorActionPreference = 'Stop'

function Write-Result($obj) {
  $json = $obj | ConvertTo-Json -Depth 6 -Compress
  [IO.File]::WriteAllText($OutputFile, $json, (New-Object System.Text.UTF8Encoding($false)))
}

try {
  $request = Get-Content -LiteralPath $InputFile -Raw -Encoding UTF8 | ConvertFrom-Json
  $keywords = @($request.keywords | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ })
  $days = [int]$request.days
  if ($days -le 0) { $days = 30 }
  $maxResults = [int]$request.maxResults
  if ($maxResults -le 0) { $maxResults = 10 }
  if ($keywords.Count -eq 0) {
    Write-Result @{ ok = $false; error = '至少需要一个关键词' }
    exit 0
  }

  try {
    $outlook = [Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application')
  } catch {
    Write-Result @{ ok = $false; error = '未检测到正在运行的经典版 Outlook，请先打开桌面版 Outlook 并登录邮箱后重试。' }
    exit 0
  }

  $namespace = $outlook.GetNamespace('MAPI')
  $cutoff = (Get-Date).AddDays(-$days)
  $folderInfos = @(
    @{ Folder = $namespace.GetDefaultFolder(6); Label = '收件箱'; SortKey = '[ReceivedTime]' },
    @{ Folder = $namespace.GetDefaultFolder(5); Label = '已发送'; SortKey = '[SentOn]' }
  )

  $results = New-Object System.Collections.ArrayList
  $maxScan = 1200
  $scanned = 0

  foreach ($info in $folderInfos) {
    if ($results.Count -ge $maxResults) { break }
    if ($scanned -ge $maxScan) { break }
    try {
      $items = $info.Folder.Items
      $sorted = $true
      try { $items.Sort($info.SortKey, $true) } catch {
        $sorted = $false
        try { $items.Sort('[ReceivedTime]', $true) } catch { $sorted = $false }
      }
      $count = $items.Count
      for ($i = 1; $i -le $count; $i++) {
        if ($results.Count -ge $maxResults -or $scanned -ge $maxScan) { break }
        try { $item = $items.Item($i) } catch { continue }
        if ($null -eq $item) { continue }
        try {
          if ($item.Class -ne 43) { continue }   # 43 = olMail
          $when = $null
          if ($info.SortKey -eq '[SentOn]') {
            $when = $item.SentOn
            if ($null -eq $when) { $when = $item.ReceivedTime }
          } else {
            $when = $item.ReceivedTime
          }
          if ($null -ne $when -and $when -lt $cutoff) {
            if ($sorted) { break }
            continue
          }
          $scanned++

          $subject = [string]$item.Subject
          $body = [string]$item.Body
          $haystack = ($subject + "`n" + $body).ToLowerInvariant()
          $matched = $false
          foreach ($kw in $keywords) {
            if ($haystack.Contains($kw.ToLowerInvariant())) { $matched = $true; break }
          }
          if (-not $matched) { continue }

          $from = ''
          try {
            $senderName = [string]$item.SenderName
            $senderEmail = [string]$item.SenderEmailAddress
            if ($senderName -and $senderEmail) {
              $from = "$senderName <$senderEmail>"
            } elseif ($senderName) {
              $from = $senderName
            } elseif ($senderEmail) {
              $from = $senderEmail
            } elseif ($info.Label -eq '已发送') {
              $from = '我（已发送）'
            }
          } catch {
            if ($info.Label -eq '已发送') { $from = '我（已发送）' }
          }

          $bodyText = $body
          if ($bodyText.Length -gt 3000) { $bodyText = $bodyText.Substring(0, 3000) }
          $dateText = if ($null -ne $when) { $when.ToString('yyyy-MM-dd HH:mm') } else { '未注明时间' }

          $null = $results.Add([ordered]@{
            date = $dateText
            from = $from
            subject = $subject
            body = $bodyText
            source = $info.Label
          })
        } catch { continue }
      }
    } catch { continue }
  }

  Write-Result @{ ok = $true; emails = @($results.ToArray()) }
} catch {
  Write-Result @{ ok = $false; error = ('搜索邮件时出错：' + $_.Exception.Message) }
}
