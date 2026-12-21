# AI 助手安装 / 修复说明（给会执行命令的 AI 助手）

本文给 **Claude Code、Codex 等能执行本机命令的 AI 助手** 使用：照着做即可在一台 Windows 电脑上安装或修复「本机 AI 助手」的 Office 加载项，并把结果汇报给用户。

> 普通用户请直接看 [使用说明.md](使用说明.md) 或安装包完成后的「安装向导」页面（`https://localhost:3000/setup.html`）。

## 目标与边界

- 安装/升级本机服务（Node 运行时已内置在 0.4.0 安装包中，**不需要**用户另外安装 Node.js）。
- 启动本机服务并确认 `https://localhost:3000/api/health` 返回 `{"ok":true}`。
- 把 `manifest-office.xml` 自动添加到 **Word / Excel / PowerPoint**。
- **Outlook 无法全自动**：添加 Outlook 加载项需要用户在 `https://aka.ms/olksideload` 的网页对话框中登录自己的微软邮箱并点选文件，这一步只能引导用户完成。
- 不要删除安装目录下的 `config\providers.json`（保存着用户的 API Key），不要卸载或清理用户的文档。

## 第 1 步：安装或确认已安装 0.4.0+

安装包名为 `OAI-Setup-0.4.0.exe`（仓库 `installer/output/`、Releases 或用户提供的路径）。

```powershell
# 1) 查找已安装目录（从卸载注册表读取）；首次安装可用默认目录
$uninstallKey = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\{B4C7D867-D4F6-4D54-9CDC-DAA2160646E7}_is1'
$installDir = (Get-ItemProperty $uninstallKey -ErrorAction SilentlyContinue).InstallLocation
if (-not $installDir) { $installDir = Join-Path $env:LOCALAPPDATA 'Programs\OAI' }
$installDir = $installDir.TrimEnd('\')

# 2) 查看已安装版本（package.json）
if (Test-Path (Join-Path $installDir 'package.json')) {
  (Get-Content (Join-Path $installDir 'package.json') -Raw | ConvertFrom-Json).version
}

# 3) 如果还没装或版本低于 0.4.0，静默安装（示例：安装包在仓库 installer/output 下）
$installer = 'F:\projects\oai\installer\output\OAI-Setup-0.4.0.exe'
Start-Process -FilePath $installer -ArgumentList '/VERYSILENT','/SUPPRESSMSGBOXES','/NORESTART',('/DIR="' + $installDir + '"') -Wait
```

说明：

- 静默安装（`/VERYSILENT`）会跳过安装包里的 `[Run]` 启动项，所以**必须继续执行第 2 步启动服务**。
- 如果用户使用的是已安装的旧版（如 0.3.0），直接运行新的 0.4.0 安装包覆盖升级即可，`providers.json` 会保留。
- 安装目录可能是 `D:\Programs\OAI` 或 `%LOCALAPPDATA%\Programs\OAI`，以后脚本都使用 `$installDir`。

## 第 2 步：确保本机服务在运行

```powershell
$health = $null
try { $health = Invoke-WebRequest -Uri 'https://localhost:3000/api/health' -UseBasicParsing -SkipCertificateCheck -TimeoutSec 3 } catch {}
if (-not $health -or $health.StatusCode -ne 200) {
  Start-Process -FilePath 'wscript.exe' -ArgumentList ('"' + $installDir + '\scripts\launch-hidden.vbs"')
  Start-Sleep -Seconds 3
  Invoke-WebRequest -Uri 'https://localhost:3000/api/health' -UseBasicParsing -SkipCertificateCheck
}
```

- Windows PowerShell 5.1 不支持 `-SkipCertificateCheck`；如你的环境是 5.1，可改用 `curl.exe -sk https://localhost:3000/api/health`。
- 看到 `{"ok":true}` 即服务正常。日志在 `$installDir\logs\server.log`。

## 第 3 步：自动添加 Word / Excel / PowerPoint 加载项

**先提醒用户：保存并关闭正在运行的 Word / Excel / PowerPoint。** 脚本不会关闭用户已打开的应用；正在运行且未安装加载项的应用会被跳过并给出提示。

```powershell
$out = Join-Path $env:TEMP 'oai-addins.json'
powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $installDir 'scripts\install-office-addins.ps1') `
  -Apps Word,Excel,PowerPoint -OutputFile $out
# 读取 UTF-8 结果
Get-Content -Raw -Encoding UTF8 $out
```

输出是 JSON，例如：

```json
{
  "ok": true,
  "catalogUrl": "\\\\localhost\\D$\\Programs\\OAI\\addin-catalog",
  "results": [
    { "app": "word", "ok": true, "status": "added", "message": "Word 已添加 AI 助手，功能区应出现「AI 助手」按钮" },
    { "app": "excel", "ok": true, "status": "installed", "message": "Excel 已安装 AI 助手（应用正在运行）" }
  ]
}
```

脚本会自动完成：

1. 把 `$installDir\manifest-office.xml` 同步到 `$installDir\addin-catalog\`；
2. 在注册表登记受信任目录：`HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\{4069fdaf-fadb-4c47-810c-1a48bf57a4bf}`（Url 指向 `\\localhost\<盘符>$\...\addin-catalog`）；
3. 逐个处理应用：
   - 应用已在运行且功能区已有「AI 助手」按钮 → `installed`（成功）；
   - 应用未运行 → 启动它、打开空白文档、通过「开始 → 加载项 → 高级... → 共享文件夹 → AI 助手（本机）→ 添加」完成添加，然后关闭它启动的空白窗口 → `added`（成功）；
   - 应用已在运行但没有加载项 → `skipped`，提示用户保存并关闭该应用后重跑脚本；
   - 其它自动化失败 → `failed`，按下面的「手动兜底」引导用户。

也可以只处理单个应用：`-Apps Word`、`-Apps Excel` 或 `-Apps PowerPoint`；不传 `-Apps` 默认三个都处理。

## 第 4 步：Outlook（人工确认，不能全自动）

如果用户还没添加过 Outlook 插件，按下面引导用户：

1. 打开 <https://aka.ms/olksideload> 并登录用户的 Outlook 邮箱；
2. 点左侧 **My add-ins** → 最底部 **Custom Add-ins** → **Add a custom add-in** → **Add from File…**；
3. 选择清单文件：`$installDir\manifest.xml`（把实际路径告诉用户）；
4. 点 **Install**，关闭窗口并重启桌面版 Outlook。

不要尝试替用户输入邮箱密码或绕过登录。

## 第 5 步：配置模型与验证

- 让用户打开 `https://localhost:3000/setup.html`（安装向导）或 `https://localhost:3000/taskpane.html?tab=settings`，填入模型 API Key 并保存。
- 也可以检查当前配置数量（不读取/不回显 Key）：`curl.exe -sk https://localhost:3000/api/setup/status`，查看 `providersCount`。
- 最后向用户汇报：
  - 服务是否正常（health 200）；
  - 三个应用各自的结果（已安装 / 本次已添加 / 需要关闭应用后重跑 / 需要手动添加）；
  - Outlook 是否需要用户按引导添加；
  - 安装向导地址 `https://localhost:3000/setup.html`。

## 手动兜底（脚本失败时让用户这样做）

1. 打开 Word（Excel / PowerPoint 同理）→「**开始**」选项卡最右侧点「**加载项**」→ 弹层左下角点「**高级...**」。
2. 在 Office 加载项窗口顶部选「**共享文件夹**」→ 点选「**AI 助手（本机）**」→ 点右下角「**添加**」。
3. 窗口关闭后「开始」选项卡最右侧出现「**AI 助手**」按钮即成功；其余两个应用重复一次。

如果「共享文件夹」里没有条目，运行安装包重新登记受信任目录（0.4.0 安装包会自动登记），或让脚本再跑一次以上步骤 3（脚本也会补齐目录和注册表）。

## 安全与排查提醒

- 操作 Office 界面的自动化依赖本机 UI，运行期间用户不要同时操作 Word / Excel / PowerPoint。
- 不要动用户正在编辑的文档/工作簿/演示文稿；脚本只会关闭它自己启动的空白窗口。
- 安装/修复后用户配置保存在 `$installDir\config\providers.json`（API Key 不随安装包覆盖）。
- 如服务起不来，先看 `$installDir\logs\server.log`，并检查 3000 端口是否被其它 node 进程占用。
