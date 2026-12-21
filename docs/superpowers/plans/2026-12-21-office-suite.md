# Word / Excel / PowerPoint AI 助手（v0.3.0）实施计划

> 用户已确认「Word → Excel → PowerPoint」顺序与「三端共用一个清单」。本计划按任务推进，每个任务先写失败测试再实现。

**Goal:** 在现有 Outlook 加载项基础上，用同一任务窗格与本机服务为 Word、Excel、PowerPoint 提供首批 Copilot 类功能。

**Architecture:** 新增 `manifest-office.xml`（TaskPaneApp，宿主 Document/Workbook/Presentation，同一个 `taskpane.html`）。前端按 `Office.onReady` 的 `info.host` 分派：Outlook 继续用 `ChatPanel`；Word/Excel/PowerPoint 用新的 `OfficePanel`，通过 `src/office/{word,excel,powerpoint}.ts` 适配层读写文档；提示词与解析逻辑放在 `src/shared/{word,excel,powerpoint}.ts`（纯函数可单测）。本机 Node 服务与设置页不改。

**Tech Stack:** React 19 + TypeScript + Office.js（WordApi 1.1 / ExcelApi 1.1 / PowerPointApi 1.5）+ Vitest。

## 全局约束

- 简体中文注释：公共类型/方法写 XML 文档注释，业务规则写行内注释。
- Node 24 原生 TS：相对导入带 `.ts`；只用 `import type`；不用 enum/namespace。
- 所有写回操作必须先在对话区展示预览，用户点应用按钮后才写入文档；写回后提示可用 Ctrl+Z 撤销。
- 长内容必须截断并提示；不编造数据；不破坏原数据（Excel 清洗结果写入新工作表）。
- 保持现有 Outlook 功能与 89 个测试全部通过。

## 任务拆分

### Task 1：多宿主清单与宿主识别
- 新建 `manifest-office.xml`：TaskPaneApp，Hosts=Document/Workbook/Presentation，权限 ReadWriteDocument，VersionOverrides 为三个宿主各加一个「AI 助手」功能区按钮（ShowTaskpane → taskpane.html）。
- 新建 `src/office/host.ts`：`OfficeHostKind`、`resolveHostKind(host)`、`HOST_LABELS`、`isRequirementSupported(name, version)`。
- `package.json` 的 `validate:manifest` 同时校验两个清单；`scripts/build-installer.mjs` 把 `manifest-office.xml` 打进运行时目录。
- 测试：`tests/manifest-office.test.ts`、`tests/host.test.ts`。

### Task 2：共享提示词与解析（纯函数）
- `src/shared/document.ts`：Office 通用系统提示词、文档上下文构造辅助、`MAX_DOC_CHARS = 6000`。
- `src/shared/compose.ts`：`buildEditMessages` 增加可选 `textKind`（默认“邮件文字”，保持 Outlook 行为不变），导出 `getEditInstruction(action, textKind)`。
- `src/shared/word.ts`：`formatWordContextBlock`、`buildWordSummaryMessages`、`buildWordDraftInsertMessages`、`buildWordSystemPrompt`。
- `src/shared/excel.ts`：选区表格化（列字母+行号+制表符）、`formatExcelContextBlock`、`buildExcelAnalysisMessages`、`buildExcelFormulaMessages`、`extractExcelFormula`、`buildExcelExplainFormulaMessages`、`buildExcelCleanMessages`、`parseTsvResponse`（行列数必须与选区一致）、`coerceCleanValues`、`collectExcelFormulas`、`buildExcelSystemPrompt`。
- `src/shared/powerpoint.ts`：形状分段格式化、`buildPptEditMessages`、`parsePptShapeEdits`、`buildPptNewSlideMessages`、`parsePptNewSlideResponse`、`buildPptSummarizeMessages`、`buildPptSystemPrompt`。
- 测试：`tests/word.test.ts`、`tests/excel.test.ts`、`tests/powerpoint.test.ts` 中的纯函数部分。

### Task 3：三端 Office 适配层
- `src/office/word.ts`：`readWordContext`、`replaceWordSelection`、`replaceWordBody`、`insertWordTextAtCursor`。
- `src/office/excel.ts`：`readExcelContext`（读取选区、活动单元格、工作表名，最多 100 行×20 列）、`writeExcelFormula`（活动单元格）、`writeExcelCleanResult`（新建工作表写入）。
- `src/office/powerpoint.ts`：`readPowerPointContext`（当前选中/活动幻灯片文本形状与选中形状 id，要求 PowerPointApi 1.5）、`readPresentationText`（全部幻灯片文本）、`writePowerPointShapeTexts`（按形状 id 写回）、`addPowerPointSlide`（新建页 + 标题/要点文本框）。
- 测试：用假 `Word`/`Excel`/`PowerPoint` 全局对象验证调用参数与错误信息。

### Task 4：Office 任务窗格（OfficePanel）
- `src/taskpane/components/OfficePanel.tsx`：上下文条（刷新）、按宿主的快捷动作、流式对话、停止、预览卡片（应用到 Word / 写入公式 / 写入新工作表 / 应用到 PowerPoint / 新建幻灯片）、通用提问带当前上下文。
- 快捷动作：
  - Word：总结文档、起草并插入（输入框写要求）、润色/校对/更正式/更口语/改写/扩写/缩短/翻译（优先选区，否则全文，全文超 6000 字要求先选段落）。
  - Excel：分析选区、生成公式（输入框写要求）、解释公式、清洗数据（写入新工作表）。
  - PowerPoint：总结当前页、总结演示文稿、编辑动作（选中的文本框优先，否则当前页文本形状；多形状按 `【文本框N】` 分段解析）、生成新幻灯片（输入框写要求）。
- `src/taskpane/styles.css` 补充必要样式。
- 测试：`tests/office-ui.test.tsx`（jsdom，mock 适配层与 api）。

### Task 5：App 接入多宿主
- `src/taskpane/App.tsx`：按 `info.host` 解析宿主；Outlook/无宿主用 ChatPanel，Word/Excel/PowerPoint 用 OfficePanel；头部徽标显示宿主名；ItemChanged 仅 Outlook 注册。
- 测试：`tests/office-ui.test.tsx` 增加 App 宿主分派用例。

### Task 6：版本、文档与安装包
- `package.json` 0.3.0；`installer/oai.iss` 0.2.0→0.3.0，更新安装完成提示与快捷方式说明（同时说明 Word/Excel/PPT 加载方式）。
- 更新 `README.md`、`docs/使用说明.md`、`CLAUDE.md`。
- 全量 `npm test`、`npm run typecheck`、`npm run build`、`npm run validate:manifest`、`npm run build:installer` 验证；更新 `.wolf` 上下文并提交。

## Review Focus

- Word 无选区时误替换整篇：>6000 字必须拒绝并提示先选中段落；选区为空时清洗/编辑不可写入错误范围。
- Excel 选区包含空单元格 / 公式 / 大选区：表格化不崩溃、截断有提示、公式写入只写活动单元格、清洗结果不覆盖原数据且行列数不匹配时拒绝预览。
- PowerPoint 当前页有图片等非文本形状：读取时不因 `textFrame` 报错中断；多文本框模型输出缺段时不写回并提示复制。
- 模型输出带代码块/加粗/多余解释：所有解析器需容忍，解析失败不产生写回预览。
- 用户切换选区/文档/幻灯片后点快捷动作：以点击时最新读取的上下文为准；预览应用后刷新上下文。
