# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## 项目概述

本机自用的 Outlook AI 助手加载项（面向 Windows 经典版 Outlook）：Office.js 任务窗格（React + TypeScript）+ 本机 Node HTTPS 服务。
任务窗格不直接请求模型，由本机服务统一转发到 OpenAI 兼容接口（规划：云端 DeepSeek 等与本地 Ollama 可选）。
先做 Outlook，后续再扩展 Word / Excel / PowerPoint。设计文档见 `C:\Users\jingl\.claude\plans\copilot-office-office-copilot-github-co-immutable-tulip.md`。

## 常用命令

- `npm install` — 安装依赖
- `start.bat` — 源码目录手动启动脚本（双击运行）：检查/安装依赖、缺 dist 则构建、缺 `config/providers.json` 则从示例复制，然后 `npm start`。**文件编码为 GBK（CRLF）**，Windows 控制台代码页 936 下中文才不乱码；修改时请保持编码，不要加 BOM。
- `npm run build:installer` — 生成 Windows 安装包 `installer/output/OAI-Setup-<version>.exe`（需本机装 Inno Setup 6；脚本 `scripts/build-installer.mjs` 会构建前端、在 `.build/install` 组装运行时目录并安装生产依赖、在 3199 端口冒烟验证后调用 ISCC）。安装版与 `start.bat`/`npm start` 不能同时运行（都占 3000 端口）。
- `npm run dev` — 启动本机 HTTPS 服务（开发模式，Vite 热更新），任务窗格地址 `https://localhost:3000/taskpane.html`
- `npm run build` → `npm start` — 构建并以正式模式启动（托管 `dist/`）
- `npm test` — Vitest 单元测试（`tests/`）
- `npm run typecheck` — TypeScript 类型检查
- `npm run validate:manifest` — 校验 `manifest.xml`
- `npm run sideload` / `npm run sideload:stop` — 用 office-addin-debugging 带插件启动/停止 Outlook 桌面版
- `npm run certs:install` — 安装本机受信任 localhost 证书（首次，服务启动时也会自动安装）
- `node scripts/gen-icons.mjs` — 重新生成 `public/assets/icon-*.png`

## 架构

- `README.md` — 面向用户的说明：3 步安装（安装包 → 用 `https://aka.ms/olksideload` 网页对话框添加 `manifest.xml` → 设置 API Key）、功能与常见问题。
- `manifest.xml` — Outlook 经典 XML 加载项清单：Mailbox 1.3、`ReadWriteItem`、阅读态与撰写态功能区按钮，任务窗格地址 `https://localhost:3000/taskpane.html`。
- `installer/` — `oai.iss`（Inno Setup 脚本：默认装到 `{localappdata}\Programs\OAI`，检测 Node.js ≥ 24，开机自启快捷方式，升级/卸载时调用 `stop-service.ps1`，保留 `config/providers.json`）、`ChineseSimplified.isl`、`oai.ico`（由 `scripts/gen-icons.mjs` 生成）、`output/`（构建产物，git 忽略）。
- `scripts/launch-hidden.vbs` / `scripts/stop-service.ps1` — 安装版后台启动服务（日志写到 `logs\server.log`）与按安装目录精准停止服务。
- `scripts/outlook-search.ps1` — 通过本机经典版 Outlook COM（只读）搜索收件箱+已发送的近期邮件；UTF-8 BOM 编码，输入/输出均为 UTF-8 JSON 文件（避免中文参数乱码）。
- `taskpane.html` — 任务窗格入口（加载 Office.js CDN + `src/taskpane/main.tsx`）。
- `src/taskpane/` — React 界面：`App.tsx`（标签页、模型选择）、`api.ts`（请求本机服务）、`components/ChatPanel.tsx`（阅读/撰写快捷动作、预览卡片）、`components/SettingsPanel.tsx`（模型提供方设置）、`presets.ts`。
- `src/office/outlook.ts` — Outlook 适配层：判断阅读/撰写模式，读取邮件上下文（`readEmailContext`、`readComposeContext`），写回（`displayReplyDraft`、`applyDraftToMail`、`replaceBodyText`、`replaceSelectedText`）。
- `src/shared/` — 纯逻辑（可单测）：`types.ts`、`sse.ts`（SSE 解析）、`email.ts`（邮件上下文/引用分段与日期线索/提示词：结构化总结+待查点、中英文回复、翻译、去 AI 味、纯文本转 HTML）、`style.ts`（语言/正式口语/内外部风格检测）、`background.ts`（待查点解析、背景下拉提示词、本地引用历史来源）、`compose.ts`（起草与编辑提示词、草稿解析；含校对/更正式/更口语）。
- `src/server/index.ts` — 本机 HTTPS 入口：用 `office-addin-dev-certs` 取受信任证书；`--prod` 时托管 `dist/`，否则把 Vite 挂成中间件（同一端口、同源，避免 CORS 与混合内容问题）。
- `src/server/app.ts` — `createApp()`：API 路由（`/api/health`、`/api/providers`、`/api/providers/test`、`/api/chat`、`/api/mail/search`）与可选静态托管；测试时直接挂临时 HTTP 服务（可注入 `outlookSearch` 替身）。
- `src/server/providers.ts` / `chat.ts` / `outlookSearch.ts` — 提供方配置读写（Key 不回传前端，编辑时留空沿用旧 Key）、OpenAI 兼容流式转发（对外统一事件：`delta` / `error` / `done` / `truncated`）、通过 PowerShell 脚本调用 Outlook COM 搜索近期邮件。
- `config/providers.example.json` — 提供方示例；实际配置为 `config/providers.json`（git 忽略，含 API Key）。
- `docs/使用说明.md` — 安装、加载项加载、模型配置与使用说明。
- `tests/` — Vitest 单元测试（node 环境 + jsdom 组件交互测试，15 个文件）：服务端/配置/SSE/提示词/风格检测/背景调查/待查点解析/Outlook 适配层/界面状态机。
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
