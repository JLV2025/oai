# Outlook AI 助手（本机版）

在 Outlook 里直接用中文 AI 帮你阅读和撰写邮件：总结邮件、提取待办、生成回复草稿；起草邮件，润色 / 改写 / 扩写 / 缩短 / 翻译（优先处理选中文字）。
模型可接云端（DeepSeek、通义千问、Kimi、智谱 GLM 等 OpenAI 兼容接口）或本地 Ollama；API Key 与配置只保存在本机。

已验证环境：Windows 10/11 + **Outlook 网页版**（outlook.office365.com）与 **经典版 Outlook 桌面版**（加载项随同一邮箱账户同步）。

## 安装（3 步）

### 第 1 步：安装本机服务

1. 先安装 [Node.js](https://nodejs.org/) **24 或更高版本**（安装包会检测，没有或版本过低会提示）。
2. 运行安装包 `OAI-Setup-0.2.0.exe`（`installer/output/` 或 Releases）。默认装到 `%LOCALAPPDATA%\Programs\OAI`，向导里也可以改到例如 `D:\Programs\OAI`，不需要管理员权限。
3. 安装完成后本机服务会自动启动，并设置为登录 Windows 后自动启动；桌面/开始菜单有「AI 助手服务」。**记住安装目录里的 `manifest.xml` 路径**（下一步要用）。

### 第 2 步：把插件添加到 Outlook（只需一次）

**推荐用网页版加载项对话框**（桌面版 Outlook 找不到入口时也用它）：

1. 浏览器打开 **https://aka.ms/olksideload**（会跳转到 `https://outlook.office365.com/mail/inclientstore` 并自动弹出 **Add-Ins for Outlook** 窗口；需先登录你的 Outlook 邮箱账户）。
   - 也可以在 Outlook 网页版里打开任意一封邮件 → 阅读窗格右上角 **…（更多操作）→ Get Add-ins / 获取加载项**，弹出同一个窗口。
2. 点弹窗左侧 **My add-ins** → 拉到最底部 **Custom Add-ins**（自定义加载项）区域 → **Add a custom add-in** → **Add from File…**。
3. 选择安装目录里的 `manifest.xml`（例如 `D:\Programs\OAI\manifest.xml`）→ **Install**。
4. 关掉窗口，重启桌面版 Outlook（网页版刷新即可）。打开任意邮件或新建邮件，功能区会出现「**AI 助手**」按钮。添加一次后，网页版和桌面版都会同步出现。

> 常见坑：
> - **不要**走 `File → Options → Add-ins → Manage: COM Add-ins → Go/Add`，那是 COM/VSTO 插件入口，选 `manifest.xml` 会报 “not a valid Office add-in”。
> - 桌面版 Outlook 找不到 Get Add-ins 入口、或只打开 `https://outlook.office365.com` 首页没有弹窗时，直接访问 **https://aka.ms/olksideload**。
> - 以后升级只要重装新的安装包即可（会保留配置和 API Key），**不需要**重新添加加载项。

### 第 3 步：配置 LLM

点功能区「**AI 助手**」打开任务窗格 →「**设置**」标签页：

1. 在已预置的提供方卡片里选一个（用不到的可以点「删除」）；
2. 填 **API Key**（本地 Ollama 可留空），核对 **Base URL** 和 **模型名**；
3. 点「**测试连接**」显示连接成功 → 点「**保存设置**」；
4. 切回「对话」标签页，在顶部「模型」下拉里选择它即可使用。

| 提供方 | Base URL | 模型名示例 |
|---|---|---|
| DeepSeek | `https://api.deepseek.com/v1` | `deepseek-chat` |
| 通义千问 | `https://dashscope.aliyuncs.com/compatible-mode/v1` | `qwen-plus` |
| Kimi | `https://api.moonshot.cn/v1` | `moonshot-v1-8k` |
| 智谱 GLM | `https://open.bigmodel.cn/api/paas/v4` | `glm-4-flash` |
| Ollama（本地，免 Key） | `http://localhost:11434/v1` | `qwen2.5:7b` |

模型名以各厂商控制台当前提供的为准；任意 OpenAI 兼容接口都可以按上面的格式填写。

## 功能

- **阅读邮件**：
  - 「总结邮件」输出结构化结果：当前状态 / 时间线（按日期升序）/ 变更与更正（标出来源）/ 待办 / **待查点**（需要核实的客观问题，附依据与关键词）。
  - 每个待查点带「背景调查」按钮：自动带入关键词，调用本机经典版 Outlook（只读）搜索近 7/30/90 天的收件箱+已发送，勾选参考邮件后生成「结论 / 证据 / 建议下一步」；也可直接点「背景调查」自己输入关键词，或「仅用当前邮件分析」不依赖 Outlook 搜索。
  - 「中文回复」「English reply」两个按钮；自动检测来信风格（英文/中文、正式商务/同事口语、内部/外部往来）并匹配语气，提示词去套话、去 AI 味；回复草稿可一键填入 Outlook 回复窗。
  - 「提取待办」「翻译」（中英互译）；可勾选「忽略引用的历史邮件」。
- **撰写邮件**：「起草邮件」（写一句要求 → 预览主题+正文 → 应用到邮件）；「润色 / 校对 / 更正式 / 更口语 / 改写 / 扩写 / 缩短 / 翻译」（有选中文字只改选中部分，否则改全文；先预览，点「应用到邮件」才写回）。
- **切换邮件自动刷新**：在 Outlook 里切换到另一封邮件时自动重新读取并清空旧对话（旧版本不支持时可点上下文条上的「刷新」）。
- **背景调查前提**：搜索近期邮件需要本机开着经典版 Outlook 并登录邮箱；只读，不会修改或发送任何邮件；参考邮件正文按长度截断后才会发给所选模型，可取消勾选不想参考的邮件。

详细使用、排错与已知限制见 [docs/使用说明.md](docs/使用说明.md)。

## 常见问题

- **任务窗格空白 / 打不开**：本机服务没运行。开始菜单点「启动 AI 助手服务」，或确认浏览器能打开 `https://localhost:3000/taskpane.html`；若提示证书不受信任，在源码目录运行 `npm run certs:install`。
- **看不到「AI 助手」按钮**：按第 2 步添加 `manifest.xml` 后重启 Outlook；确认桌面版和网页版登录的是同一个邮箱账户。
- **测试连接失败**：检查 API Key、Base URL（通常以 `/v1` 结尾）和模型名；401 多为 Key 错误，404 / “模型不存在”多为模型名或地址错误。
- **网页版能用、桌面版看不到**：关闭并重新打开桌面版 Outlook，加载项会随账户同步。
- **日志**：安装目录下 `logs\server.log`。

## 从源码运行 / 开发

需要 Node.js 24+。命令与架构说明见 [CLAUDE.md](CLAUDE.md)，详细步骤见 [docs/使用说明.md](docs/使用说明.md)。

```bash
npm install
npm run dev                  # 开发模式（热更新），https://localhost:3000/taskpane.html
npm run build && npm start   # 正式模式
npm test                     # 单元测试 + 界面交互测试
npm run build:installer      # 生成 Windows 安装包（需 Inno Setup 6）
```
