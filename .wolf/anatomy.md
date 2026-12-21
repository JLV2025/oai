# anatomy.md

> Auto-maintained by OpenWolf. Last scanned: 2026-12-21T05:15:08.946Z
> Files: 104 tracked | Anatomy hits: 0 | Misses: 0

## ../.wolf/

- `anatomy.md` — anatomy.md (~8521 tok)
- `cerebrum.md` — Cerebrum (~2330 tok)

## ./

- `.gitignore` — Git ignore rules (~17 tok)
- `CLAUDE.md` — CLAUDE.md (~1781 tok)
- `manifest-office.xml` (~1719 tok)
- `manifest.xml` (~1456 tok)
- `package-lock.json` — npm lock file (~100226 tok)
- `package.json` — Node.js package manifest (~403 tok)
- `README.md` — Project documentation (~1615 tok)
- `start.bat` (~264 tok)
- `taskpane.html` — AI 助手 (~120 tok)
- `tsconfig.json` — TypeScript configuration (~162 tok)
- `vite.config.ts` — Vite build configuration (~109 tok)
- `vitest.config.ts` — Vitest test configuration (~61 tok)

## .build/

- `close-compose.ps1` (~419 tok)
- `crop.ps1` (~205 tok)
- `dismiss-word-start.ps1` — Declares W32b (~832 tok)
- `excel-click-addins.ps1` — Declares W32m (~553 tok)
- `excel-click-advanced.ps1` — W32n: Click (~431 tok)
- `excel-open-ai.ps1` — Declares W32s (~641 tok)
- `excel-open-ai2.ps1` — Declares W32t (~602 tok)
- `excel-open-blank.ps1` (~533 tok)
- `front-word.ps1` — Declares W32 (~442 tok)
- `ppt-move-front.ps1` — Declares W32v (~327 tok)
- `ppt-open-blank.ps1` (~538 tok)
- `shot2.ps1` (~153 tok)
- `uia-test-dialog.ps1` — W32probe2: Click (~555 tok)
- `uia-test-dialog2.ps1` — W32probe3: Click (~1215 tok)
- `uia-test-flyout.ps1` — Declares W32probe (~1006 tok)
- `word-addins-group.ps1` (~334 tok)
- `word-click-addins.ps1` — Declares W32e (~713 tok)
- `word-click-advanced.ps1` — W32h: Click (~582 tok)
- `word-click-ai.ps1` — Declares W32f (~619 tok)
- `word-click-blank.ps1` — Declares W32c (~668 tok)
- `word-click-installed-ai.ps1` — Declares W32ac (~746 tok)
- `word-dump.ps1` (~255 tok)
- `word-open-addins.ps1` — Declares W32d (~547 tok)
- `word-open-ai-by-coords.ps1` — W32g: Click (~747 tok)
- `word-restart-check.ps1` (~543 tok)
- `word-restart2.ps1` — Declares W32ae (~566 tok)
- `word-shared-add.ps1` — W32i: Click (~334 tok)
- `word-shared-add2.ps1` — W32j: Click (~302 tok)

## .claude/

- `settings.json` (~441 tok)

## .claude/rules/

- `openwolf.md` (~313 tok)

## config/

- `providers.example.json` (~242 tok)

## docs/

- `AI安装说明.md` — AI 助手安装 / 修复说明（给会执行命令的 AI 助手） (~1243 tok)
- `使用说明.md` — 本机 Office AI 助手 · 使用说明 (~3204 tok)

## docs/superpowers/plans/

- `2026-12-21-office-suite.md` — Word / Excel / PowerPoint AI 助手（v0.3.0）实施计划 (~1040 tok)

## installer/

- `oai.iss` — CatalogGuid: GetTrustedCatalogKey, GetCatalogUrl (~1354 tok)

## public/

- `setup.html` — 安装向导 · 本机 AI 助手 (~3597 tok)

## scripts/

- `build-installer.mjs` — 冒烟测试使用的临时端口，避免与正在运行的本机服务（3000）冲突 (~1633 tok)
- `gen-icons.mjs` — 预计算 CRC32 查表，用于 PNG 块校验 (~1333 tok)
- `install-office-addins.ps1` — Declares Add (~4388 tok)

## src/office/

- `excel.ts` — 确认处于 Excel 环境并返回 Excel 全局命名空间 (~1450 tok)
- `host.ts` — 支持的 Office 宿主类型；none 表示不在 Office 环境中（例如普通浏览器预览） (~378 tok)
- `outlook.ts` — 当前 Outlook 宿主状态：阅读邮件 / 撰写邮件 / 非 Outlook 宿主或没有当前邮件 (~1856 tok)
- `powerpoint.ts` — 可能包含文本的形状类型（图片、线条、表格、图表等不读取文本，避免 textFrame 报错） (~1710 tok)
- `word.ts` — 确认处于 Word 环境并返回 Word 全局命名空间 (~527 tok)

## src/server/

- `app.ts` — 邮件搜索函数类型（便于测试时注入替身） (~2828 tok)
- `chat.ts` — 把底层网络错误整理成中文提示 (~1467 tok)
- `index.ts` — 服务端口：manifest.xml 中的任务窗格地址固定为 https://localhost:3000 (~481 tok)
- `outlookSearch.ts` — 邮件搜索请求参数 (~1006 tok)
- `providers.ts` — 配置文件结构：{ "providers": [ ... ] } (~900 tok)
- `setup.ts` — 支持的三个文档类 Office 应用 (~1664 tok)

## src/shared/

- `background.ts` — 背景调查引用的一封参考邮件 (~1516 tok)
- `compose.ts` — 撰写模式全文编辑的最大字数；超过时提示用户改用选区，避免输出被模型截断 (~1158 tok)
- `document.ts` — 发给模型的文档/表格/幻灯片正文默认最大字符数（与邮件正文上限一致） (~245 tok)
- `email.ts` — 从当前邮件读取到的上下文快照 (~3136 tok)
- `excel.ts` — 读取 Excel 选区时最多读取的行数与列数，避免超大选区拖慢读取或撑爆模型上下文 (~3267 tok)
- `powerpoint.ts` — 幻灯片上的一个可编辑文本形状 (~2237 tok)
- `sse.ts` — 逐条读取 SSE 流里的 data 行内容（适用于 OpenAI 风格的“单行 data”事件）。 (~326 tok)
- `style.ts` — 回复语言：简体中文 / 英文 (~1254 tok)
- `types.ts` — 与 OpenAI Chat Completions 一致的聊天消息结构 (~204 tok)
- `word.ts` — 从 Word 读取到的上下文快照 (~663 tok)

## src/taskpane/

- `api.ts` — 从非 2xx 响应中尽量读出服务端给出的中文错误信息 (~1161 tok)
- `App.tsx` — 当前标签页：模型对话或设置 (~1810 tok)
- `main.tsx` — 挂载 React 任务窗格到 taskpane.html 中的 #root 节点 (~82 tok)
- `presets.ts` — 常见模型提供方的预填模板：只需再补上模型名与 API Key 即可使用 (~297 tok)
- `styles.css` — Styles: 74 rules (~2310 tok)

## src/taskpane/components/

- `ChatPanel.tsx` — 对话区里的一条消息；error 为 true 表示这是错误提示（红色显示） (~8827 tok)
- `OfficePanel.tsx` — 对话区里的一条消息；error 为 true 表示错误提示（红色显示） (~9779 tok)
- `SettingsPanel.tsx` — 设置页里可编辑的一行：apiKeyInput 为空表示不修改（沿用已保存的 Key） (~1841 tok)

## tests/

- `api.test.ts` — 用文本分片拼出可被 streamChat 读取的 SSE 响应 (~1450 tok)
- `background.test.ts` — Declares BackgroundEmail (~1098 tok)
- `chat.test.ts` — 启动一个模拟的 OpenAI 兼容上游服务，记录收到的请求体以便断言 (~2041 tok)
- `compose.test.ts` — Declares messages (~695 tok)
- `email.test.ts` — 构造一封测试邮件上下文 (~2041 tok)
- `excel.test.ts` — 构造一个测试用的 Excel 选区上下文 (~3932 tok)
- `host.test.ts` — Declares isSetSupported (~423 tok)
- `mail-search.test.ts` — 启动带注入搜索实现的被测应用（不调用真实 Outlook COM） (~1092 tok)
- `manifest-office.test.ts` — 读取仓库根目录下的 Word/Excel/PowerPoint 共用清单 XML，校验关键声明未被误改。 (~474 tok)
- `manifest.test.ts` — 读取仓库根目录下的 Outlook 加载项清单 XML，校验关键声明未被误改。 (~254 tok)
- `office-ui.test.tsx` — 渲染指定宿主的 OfficePanel (~4552 tok)
- `outlook-compose.test.ts` — 构造一个模拟的 Office 全局对象：撰写模式，记录所有写操作 (~1133 tok)
- `outlook-search.test.ts` — Declares dir (~672 tok)
- `outlook.test.ts` — 构造一个模拟的 Office 全局对象：默认处于阅读模式，可改写为撰写模式 (~854 tok)
- `powerpoint.test.ts` — 两个文本形状的幻灯片上下文 (~3836 tok)
- `providers.test.ts` — 每个用例一个独立临时目录，互不影响 (~819 tok)
- `server.test.ts` — 启动一个临时 HTTP 服务，返回基地址与关闭函数。 (~560 tok)
- `setup.test.ts` — 启动一个使用临时目录的测试服务 (~2333 tok)
- `sse.test.ts` — 把若干字符串块封装成 ReadableStream，模拟网络分片 (~604 tok)
- `style.test.ts` — 构造一封用于风格检测的最小邮件 (~757 tok)
- `ui.test.tsx` — 渲染撰写模式下的 ChatPanel，可按需覆盖 props (~3853 tok)
- `word.test.ts` — 构造模拟的 Word 全局对象：记录 insertText 调用与写入位置 (~1355 tok)
