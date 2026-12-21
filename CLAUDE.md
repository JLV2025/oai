# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## 项目概述

本机自用的 Microsoft Office AI 助手加载项（Outlook / Word / Excel / PowerPoint）：Office.js 任务窗格（React + TypeScript）+ 本机 Node HTTPS 服务。
任务窗格不直接请求模型，由本机服务统一转发到 OpenAI 兼容接口（云端 DeepSeek 等与本地 Ollama 可选）。
v0.3.0 起：Outlook 用 `manifest.xml`（MailApp）与 `ChatPanel`；Word / Excel / PowerPoint 共用 `manifest-office.xml`（TaskPaneApp）与 `OfficePanel`，任务窗格页面同为本机 `taskpane.html`。v0.4.0 起安装包内置 Node 运行时、自动登记受信任加载项目录，并提供本机安装向导页 `https://localhost:3000/setup.html` 与 AI 可执行的安装/修复脚本 `scripts/install-office-addins.ps1`。设计文档见 `C:\Users\jingl\.claude\plans\copilot-office-office-copilot-github-co-immutable-tulip.md`，0.3.0 计划见 `docs/superpowers/plans/2026-12-21-office-suite.md`。

## 常用命令

- `npm install` — 安装依赖
- `start.bat` — 源码目录手动启动脚本（双击运行）：检查/安装依赖、缺 dist 则构建、缺 `config/providers.json` 则从示例复制，然后 `npm start`。**文件编码为 GBK（CRLF）**，Windows 控制台代码页 936 下中文才不乱码；修改时请保持编码，不要加 BOM。
- `npm run build:installer` — 生成 Windows 安装包 `installer/output/OAI-Setup-<version>.exe`（需本机装 Inno Setup 6、Node 24+；脚本 `scripts/build-installer.mjs` 会构建前端、把 `runtime\node.exe` 与 `addin-catalog\manifest-office.xml` 一并放进 `.build/install`、安装生产依赖、在 3199 端口冒烟验证 `/api/health`、`/taskpane.html`、`/setup.html` 后调用 ISCC）。安装版与 `start.bat`/`npm start` 不能同时运行（都占 3000 端口）。
- `powershell -NoProfile -ExecutionPolicy Bypass -File scripts\install-office-addins.ps1 -Apps Word,Excel,PowerPoint` — 自动把加载项添加到三个桌面应用（也可 `-InputFile/-OutputFile` JSON 方式，由安装向导/服务端调用）；会补齐 `addin-catalog` 与 `HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\{4069fdaf-fadb-4c47-810c-1a48bf57a4bf}`，并识别已安装/跳过运行中的应用。静默升级安装包后需手动运行 `scripts\launch-hidden.vbs` 启动服务。
- `npm run dev` — 启动本机 HTTPS 服务（开发模式，Vite 热更新），任务窗格地址 `https://localhost:3000/taskpane.html`
- `npm run build` → `npm start` — 构建并以正式模式启动（托管 `dist/`）
- `npm test` — Vitest 单元测试（`tests/`）
- `npm run typecheck` — TypeScript 类型检查
- `npm run validate:manifest` — 校验 `manifest.xml` 与 `manifest-office.xml`
- `npm run sideload` / `npm run sideload:stop` — 用 office-addin-debugging 带插件启动/停止 Outlook 桌面版（仅 Outlook 清单）
- `npm run certs:install` — 安装本机受信任 localhost 证书（首次，服务启动时也会自动安装）
- `node scripts/gen-icons.mjs` — 重新生成 `public/assets/icon-*.png`

## 架构

- `README.md` — 面向用户的说明：0.4.0 两步安装（运行内置 Node 的安装包 → 按自动打开的安装向导完成 Office 加载项与模型配置）、功能与常见问题。
- `manifest.xml` — Outlook 经典 XML 加载项清单：Mailbox 1.3、`ReadWriteItem`、阅读态与撰写态功能区按钮，任务窗格地址 `https://localhost:3000/taskpane.html`。
- `manifest-office.xml` — Word / Excel / PowerPoint 共用清单（TaskPaneApp，Id 与 Outlook 不同）：Hosts=`Document`/`Workbook`/`Presentation`、`ReadWriteDocument`、三个宿主各一个 PrimaryCommandSurface「AI 助手」按钮指向同一任务窗格；不使用 Requirements（避免某宿主的要求集挡住其他宿主）。
- `installer/` — `oai.iss`（Inno Setup 脚本：AppName「本机 AI 助手」，默认装到 `{localappdata}\Programs\OAI`，**无需系统 Node**（内置 `runtime\node.exe`），开机自启快捷方式，升级前用完整路径 `{win}\System32\WindowsPowerShell\v1.0\powershell.exe` 调用 `stop-service.ps1`，安装后登记受信任加载项目录（`CatalogGuid` 常量，与 `src/server/setup.ts`、`scripts/install-office-addins.ps1` 保持一致）并打开安装向导，卸载时清理登记并保留 `config/providers.json`，安装时清理旧开始菜单目录）、`ChineseSimplified.isl`、`oai.ico`（由 `scripts/gen-icons.mjs` 生成）、`output/`（构建产物，git 忽略）。
- `scripts/launch-hidden.vbs` / `scripts/open-setup.vbs` / `scripts/stop-service.ps1` — 安装版后台启动服务（优先用 `runtime\node.exe`，日志写到 `logs\server.log`）、延迟打开安装向导 `setup.html` 与按 3000 端口精准停止服务。
- `scripts/install-office-addins.ps1` — 自动/检测 Word、Excel、PowerPoint 的加载项：基于 UIAutomation + 鼠标点击完成「开始 → 加载项 → 高级... → 共享文件夹 → AI 助手（本机）→ 添加」；应用已运行且未安装时跳过提示；输出 UTF-8 JSON。
- `public/setup.html` — 安装向导页（静态 HTML+JS，构建进 `dist/setup.html`）：显示服务/配置/受信任目录状态、一键自动添加三个文档加载项（POST `/api/setup/office-addins`）、手动步骤、Outlook 引导与模型设置入口、AI 安装提示词。
- `scripts/outlook-search.ps1` — 通过本机经典版 Outlook COM（只读）搜索收件箱+已发送的近期邮件；UTF-8 BOM 编码，输入/输出均为 UTF-8 JSON 文件（避免中文参数乱码）。
- `taskpane.html` — 任务窗格入口（加载 Office.js CDN + `src/taskpane/main.tsx`）。
- `src/taskpane/` — React 界面：`App.tsx`（按 `Office.onReady` 的 `info.host` 分派：Outlook/浏览器用 `ChatPanel`，Word/Excel/PPT 用 `OfficePanel`；标签页、模型选择、仅 Outlook 注册 ItemChanged）、`api.ts`（请求本机服务）、`components/ChatPanel.tsx`（邮件阅读/撰写快捷动作、背景调查、预览卡片）、`components/OfficePanel.tsx`（Word/Excel/PowerPoint 共用面板：上下文条、按宿主快捷动作、流式对话、预览卡片；Excel 公式/清洗与 PPT 文本框写回）、`components/SettingsPanel.tsx`（模型提供方设置）、`presets.ts`。
- `src/office/outlook.ts` — Outlook 适配层：判断阅读/撰写模式，读取邮件上下文（`readEmailContext`、`readComposeContext`），写回（`displayReplyDraft`、`applyDraftToMail`、`replaceBodyText`、`replaceSelectedText`）。
- `src/office/host.ts` — 宿主识别（`resolveHostKind`、`HOST_LABELS`）与 `isRequirementSupported`。
- `src/office/word.ts` / `excel.ts` / `powerpoint.ts` — 三端适配层：Word 用 `Word.run`（读写选区/全文、光标插入）；Excel 用 `Excel.run`（读选区与公式、最多 100×20 截断、单格时附带已用区域、公式写活动单元格、清洗写新建工作表）；PowerPoint 用 `PowerPoint.run`（要求 PowerPointApi 1.5；读选中/活动幻灯片文本形状、写回按 shapeId、新建页加标题/要点文本框、读取整份演示文稿）。
- `src/shared/` — 纯逻辑（可单测）：`types.ts`、`sse.ts`（SSE 解析）、`email.ts`（邮件上下文/引用分段与日期线索/提示词：结构化总结+待查点、中英文回复、翻译、去 AI 味、纯文本转 HTML）、`style.ts`（语言/正式口语/内外部风格检测）、`background.ts`（待查点解析、背景下拉提示词、本地引用历史来源）、`compose.ts`（起草与编辑提示词、草稿解析；`buildEditMessages` 支持 `textKind` 供文档宿主复用）、`document.ts`（Office 通用系统提示词）、`word.ts`/`excel.ts`/`powerpoint.ts`（三端上下文格式化、提示词与模型输出解析：公式提取、TSV 行列校验与数值转换、PPT 文本框分段与标题/要点解析）。
- `src/server/index.ts` — 本机 HTTPS 入口：用 `office-addin-dev-certs` 取受信任证书；`--prod` 时托管 `dist/`，否则把 Vite 挂成中间件（同一端口、同源，避免 CORS 与混合内容问题）。
- `src/server/app.ts` — `createApp()`：API 路由（`/api/health`、`/api/providers`、`/api/providers/test`、`/api/chat`、`/api/mail/search`、`/api/setup/status`、POST `/api/setup/office-addins`（仅本机回环可访问）、GET `/docs/:name` 白名单文档）与可选静态托管；测试时直接挂临时 HTTP 服务（可注入 `outlookSearch`、`readTrustedCatalogUrl`、`installOfficeAddins` 替身）。
- `src/server/setup.ts` — 安装向导后端：`OFFICE_APPS`、`CATALOG_GUID`、`getSetupStatus`（目录/清单/注册表/模型数量/内置 Node）、`readTrustedCatalogUrlFromRegistry`、`runOfficeAddinInstaller`（临时 JSON 文件调用 `install-office-addins.ps1`）。
- `src/server/providers.ts` / `chat.ts` / `outlookSearch.ts` — 提供方配置读写（Key 不回传前端，编辑时留空沿用旧 Key）、OpenAI 兼容流式转发（对外统一事件：`delta` / `error` / `done` / `truncated`）、通过 PowerShell 脚本调用 Outlook COM 搜索近期邮件。
- `config/providers.example.json` — 提供方示例；实际配置为 `config/providers.json`（git 忽略，含 API Key）。
- `docs/使用说明.md` — 安装、加载项加载（安装向导/手动步骤/Outlook）、模型配置、使用与排错说明。
- `docs/AI安装说明.md` — 给 Claude Code/Codex 等 AI 助手的安装/修复手册（服务启动、`install-office-addins.ps1` 用法、Outlook 人工步骤、安全边界）。
- `tests/` — Vitest 单元测试（node 环境 + jsdom 组件交互测试，22 个文件、171 个用例）：服务端/安装向导接口/配置/SSE/提示词/风格检测/背景调查/待查点解析/Outlook 适配层/Word·Excel·PowerPoint 提示词与适配层/两份清单/界面状态机与宿主分派（`office-ui.test.tsx`）。
- `public/assets/` — 功能区与加载项列表图标（由 `scripts/gen-icons.mjs` 生成）。

## 约定

- 对话、注释、文档统一使用简体中文，专业术语和缩写保留原文。
- 代码注释是硬性要求：公共类型/方法写 XML 文档注释，业务规则写行内注释，不要以"代码自解释"为由省略注释。
- Node 24 原生运行 `.ts`：本地相对导入必须带 `.ts` 扩展名；`tsconfig.json` 开启 `erasableSyntaxOnly` 与 `verbatimModuleSyntax`（只用 `import type` 引类型，不用 enum/namespace）。
- 结论优先，过程简述。

## 工作区上下文

- 本目录位于多项目工作区 `F:\projects` 下，继承上级的 OpenWolf 上下文管理规则：
  - `F:\projects\CLAUDE.md` 引入 OpenWolf 协议（正文在 `F:\projects\.wolf\OPENWOLF.md`）
  - `F:\projects\.claude\rules\openwolf.md` 为项目规则摘要
- 目前 `.wolf/` 数据（`anatomy.md`、`cerebrum.md`、`memory.md`、`buglog.json`）位于上级目录 `F:\projects\.wolf\`；若本项目以后建立自己的 `.wolf/`，以项目内为准。
