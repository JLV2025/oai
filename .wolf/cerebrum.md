# Cerebrum

> OpenWolf's learning memory. Updated automatically as the AI learns from interactions.
> Do not edit manually unless correcting an error.
> Last updated: 2026-12-18

## User Preferences

<!-- How the user likes things done. Code style, tools, patterns, communication. -->

## Key Learnings

- **Project:** oai-outlook-addin
- **Description:** 本机自用的 Outlook AI 助手加载项（Office.js 任务窗格 + 本机 Node HTTPS 服务）

## Do-Not-Repeat

<!-- Mistakes made and corrected. Each entry prevents the same mistake recurring. -->
<!-- Format: [YYYY-MM-DD] Description of what went wrong and what to do instead. -->

## Decision Log

<!-- Significant technical decisions with rationale. Why X was chosen over Y. -->

- [2026-12-21] oai v0.3.0→v0.4.0：新增 Word/Excel/PowerPoint 多宿主（共用 `manifest-office.xml` 与 `OfficePanel`）、Outlook COM 背景调查、中英回复与待查点；v0.4.0 安装包内置 `runtime\node.exe`，自动登记受信任加载项目录 `HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\{4069fdaf-fadb-4c47-810c-1a48bf57a4bf}`，并提供安装向导 `https://localhost:3000/setup.html` 与 AI 安装脚本 `scripts/install-office-addins.ps1`。
- [2026-12-21] 桌面版 Word/Excel/PowerPoint 添加加载项实测路径：开始 → 最右「加载项」→ 弹层左下「高级...」→ 共享文件夹 → 「AI 助手（本机）」→ 添加（桌面版没有网页版的“上传我的加载项”）；三个应用各需添加一次，添加后开始选项卡固定出现 AI 助手按钮。
- [2026-12-21] Inno Setup `PrepareToInstall` 调用 PowerShell 必须用完整路径 `{win}\System32\WindowsPowerShell\v1.0\powershell.exe`；静默安装跳过 `[Run]` 中 `skipifsilent` 项，需手动运行 `launch-hidden.vbs`；PowerShell 5.1 脚本含中文需 UTF-8 BOM，字符串内避免中文弯引号“ ”，`[char[]]` 拼中文核对完整 Unicode 码点。
