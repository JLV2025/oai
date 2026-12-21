import type { ChatMessage } from './types.ts';
import { truncateForModel } from './email.ts';
import {
  MAX_DOC_CHARS,
  buildDocumentSystemPrompt,
  documentSystemMessage,
} from './document.ts';

/** 读取 Excel 选区时最多读取的行数与列数，避免超大选区拖慢读取或撑爆模型上下文 */
export const MAX_EXCEL_ROWS = 100;
export const MAX_EXCEL_COLS = 20;

/** Excel 选区中允许的单元格值类型 */
export type ExcelCellValue = string | number | boolean | null | undefined;

/** 写入工作表时允许的值类型（清洗结果只包含文本与数字） */
export type ExcelWriteValue = string | number;

/** 工作表已用区域的数据预览（仅当用户只选中一个单元格时额外读取，供公式生成与问答参考） */
export interface ExcelSheetPreview {
  /** 已用区域地址（例如 Sheet1!A1:D20） */
  address: string;
  /** 已用区域原始行数 */
  rowCount: number;
  /** 已用区域原始列数 */
  columnCount: number;
  /** 实际读取的行数 */
  loadedRowCount: number;
  /** 实际读取的列数 */
  loadedColumnCount: number;
  /** 已读取的单元格值 */
  values: ExcelCellValue[][];
}

/** 从 Excel 读取到的选区上下文快照 */
export interface ExcelContext {
  /** 工作表名称 */
  sheetName: string;
  /** 选区地址（例如 Sheet1!A1:D20） */
  address: string;
  /** 选区原始行数 */
  rowCount: number;
  /** 选区原始列数 */
  columnCount: number;
  /** 实际读取到的行数（不超过 MAX_EXCEL_ROWS） */
  loadedRowCount: number;
  /** 实际读取到的列数（不超过 MAX_EXCEL_COLS） */
  loadedColumnCount: number;
  /** 已读取的单元格值（行优先二维数组） */
  values: ExcelCellValue[][];
  /** 已读取单元格中的公式（非公式单元格为空字符串） */
  formulas: string[][];
  /** 活动单元格地址（生成公式时的目标单元格） */
  activeCell: string;
  /** 选区为单个单元格时额外读取的工作表已用区域 */
  sheetPreview?: ExcelSheetPreview;
}

/** 单个单元格在提示词里最多显示的字符数 */
const MAX_CELL_CHARS = 200;

/** 列号（从 0 开始）转 Excel 列字母：0→A、25→Z、26→AA */
export function columnIndexToLetter(index: number): string {
  let n = Math.floor(index) + 1;
  let letters = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters;
}

/** 列字母转列号（从 0 开始）；非法输入返回 -1 */
export function columnLetterToIndex(letters: string): number {
  if (!/^[A-Za-z]+$/.test(letters)) return -1;
  let n = 0;
  for (const ch of letters.toUpperCase()) {
    n = n * 26 + (ch.charCodeAt(0) - 64);
  }
  return n - 1;
}

/**
 * 解析选区地址的起始单元格（例如 Sheet1!B3:D10 → 列 1、行 3）。
 * 兼容带引号的工作表名与带 $ 的绝对引用；解析失败返回 null。
 */
export function parseRangeStart(address: string): { startCol: number; startRow: number } | null {
  const cellPart = address.includes('!') ? address.slice(address.lastIndexOf('!') + 1) : address;
  const m = cellPart.match(/^\$?([A-Za-z]+)\$?(\d+)/);
  if (!m) return null;
  const startCol = columnLetterToIndex(m[1]);
  const startRow = Number(m[2]);
  if (startCol < 0 || !Number.isFinite(startRow) || startRow < 1) return null;
  return { startCol, startRow };
}

/** 把单元格值格式化为适合放进提示词的单行文本（空值→空串，去掉换行与制表符，过长截断） */
function formatCellValue(value: ExcelCellValue): string {
  if (value === null || value === undefined) return '';
  let text = String(value).replace(/\r?\n/g, ' ').replace(/\t/g, ' ').trim();
  if (text.length > MAX_CELL_CHARS) text = `${text.slice(0, MAX_CELL_CHARS)}…`;
  return text;
}

/**
 * 把选区值格式化成带列字母与行号的制表符表格，方便模型准确引用单元格。
 * 例如：
 *   行\列  A      B
 *   1     产品   数量
 *   2     螺丝   10
 * 无法解析起始单元格时退回不带表头的 TSV。
 */
export function formatSelectionTable(
  ctx: Pick<ExcelContext, 'address' | 'values' | 'loadedColumnCount'>,
): string {
  const rows = ctx.values;
  if (rows.length === 0) return '';
  const start = parseRangeStart(ctx.address);
  if (!start) {
    return rows.map((row) => row.map(formatCellValue).join('\t')).join('\n');
  }
  const colCount = Math.max(
    ctx.loadedColumnCount,
    ...rows.map((row) => row.length),
  );
  const header = [
    '行\\列',
    ...Array.from({ length: colCount }, (_, i) => columnIndexToLetter(start.startCol + i)),
  ].join('\t');
  const body = rows.map((row, r) => {
    const rowNumber = start.startRow + r;
    const cells = Array.from({ length: colCount }, (_, c) => formatCellValue(row[c]));
    return [String(rowNumber), ...cells].join('\t');
  });
  return [header, ...body].join('\n');
}

/** 把二维数组格式化成纯 TSV（不含行号与列字母表头），用于清洗任务的输入与预览 */
export function formatPlainTsv(values: ExcelCellValue[][]): string {
  return values.map((row) => row.map(formatCellValue).join('\t')).join('\n');
}

/** 选区数据是否因为超过读取上限而被截断 */
export function isExcelSelectionTruncated(
  ctx: Pick<ExcelContext, 'rowCount' | 'columnCount' | 'loadedRowCount' | 'loadedColumnCount'>,
): boolean {
  return ctx.rowCount > ctx.loadedRowCount || ctx.columnCount > ctx.loadedColumnCount;
}

/** 选区里是否至少有一个非空单元格 */
export function hasSelectionData(ctx: { values: ExcelCellValue[][] }): boolean {
  return ctx.values.some((row) =>
    row.some((value) => value !== null && value !== undefined && String(value).trim() !== ''),
  );
}

/** 把 Excel 上下文整理成给模型看的文本块（含选区地址、活动单元格与带行列标的数据表） */
export function formatExcelContextBlock(ctx: ExcelContext, maxChars = MAX_DOC_CHARS): string {
  const lines: string[] = [];
  lines.push(`工作表：${ctx.sheetName || '（当前工作表）'}`);
  lines.push(`选区：${ctx.address || '（未知）'}（${ctx.rowCount} 行 × ${ctx.columnCount} 列）`);
  if (isExcelSelectionTruncated(ctx)) {
    lines.push(
      `[选区较大，仅读取前 ${ctx.loadedRowCount} 行 × ${ctx.loadedColumnCount} 列]`,
    );
  }
  if (ctx.activeCell) lines.push(`活动单元格：${ctx.activeCell}`);

  const table = truncateForModel(formatSelectionTable(ctx), maxChars);
  lines.push('选区数据（制表符分隔；第一列是行号，第一行是列字母）：');
  lines.push(table.text || '（空）');
  if (table.truncated) {
    lines.push(
      `[选区数据过长，已截断：显示前 ${maxChars} 字，原文共 ${table.originalLength} 字]`,
    );
  }

  const preview = ctx.sheetPreview;
  if (preview && hasSelectionData(preview)) {
    lines.push('');
    lines.push(
      `工作表已用区域：${preview.address}（${preview.rowCount} 行 × ${preview.columnCount} 列）`,
    );
    if (
      preview.rowCount > preview.loadedRowCount ||
      preview.columnCount > preview.loadedColumnCount
    ) {
      lines.push(
        `[已用区域较大，仅读取前 ${preview.loadedRowCount} 行 × ${preview.loadedColumnCount} 列]`,
      );
    }
    const previewTable = truncateForModel(formatSelectionTable(preview), maxChars);
    lines.push(previewTable.text || '（空）');
    if (previewTable.truncated) {
      lines.push(`[已用区域数据过长，已截断：显示前 ${maxChars} 字]`);
    }
  }
  return lines.join('\n');
}

/** 普通对话的系统提示词：附上当前选区数据（有的话） */
export function buildExcelSystemPrompt(ctx: ExcelContext | null): string {
  return buildDocumentSystemPrompt('Excel', ctx ? formatExcelContextBlock(ctx) : undefined);
}

/** 「分析选区」提示词：数据概览、关键发现、异常与缺失、建议 */
export function buildExcelAnalysisMessages(ctx: ExcelContext): ChatMessage[] {
  const instruction = [
    '请分析下面 Excel 选区中的数据，用简体中文，按以下要点简洁输出（没有发现的项目写“无明显发现”）：',
    '1. 数据概览：行列含义、记录数与主要字段（根据表头和内容推断，推断要说明是推断）；',
    '2. 关键发现：合计、平均、最大最小或趋势等值得注意的信息（只在数据足够计算时给出，不要编造数字）；',
    '3. 异常与缺失：空值、重复、明显异常值或格式不一致；',
    '4. 建议：1-3 条可操作的建议。',
    '要求：只依据给出的表格内容，计算要准确；需要更多数据时请明确说明。',
    '',
    formatExcelContextBlock(ctx),
  ].join('\n');
  return [documentSystemMessage('Excel'), { role: 'user', content: instruction }];
}

/** 「生成公式」提示词：根据选区数据与用户要求生成一个可直接写入活动单元格的公式 */
export function buildExcelFormulaMessages(ctx: ExcelContext, instruction: string): ChatMessage[] {
  const target = ctx.activeCell || ctx.address || '当前活动单元格';
  const lines = [
    `请根据我的要求生成一个 Excel 公式，写入活动单元格（${target}）。`,
    '要求：',
    '- 只输出一个公式，必须以半角等号“=”开头；',
    '- 函数名使用英文（例如 SUM、IF、VLOOKUP、XLOOKUP），参数之间用英文逗号分隔；',
    '- 不要输出解释、Markdown、代码块或引号；',
    '- 引用单元格时结合下面的选区地址、列字母和行号。',
  ];
  if (isExcelSelectionTruncated(ctx)) {
    lines.push('- 注意：选区较大，下面只给出了前若干行数据，公式请按我的文字要求引用整列或整行。');
  }
  lines.push(
    '',
    '选区信息与数据：',
    formatExcelContextBlock(ctx),
    '',
    `我的要求：${instruction.trim()}`,
  );
  return [documentSystemMessage('Excel'), { role: 'user', content: lines.join('\n') }];
}

/**
 * 从模型输出中提取 Excel 公式：去掉代码块、Markdown 加粗与行内代码，
 * 取第一行以 “=” 开头的内容（兼容“公式：=...”前缀与全角＝）；找不到返回 null。
 */
export function extractExcelFormula(raw: string): string | null {
  const cleaned = raw
    .replace(/```[a-zA-Z]*/g, '')
    .replace(/\*\*/g, '')
    .replace(/`/g, '');
  for (const line of cleaned.split(/\r?\n/)) {
    let text = line.trim();
    text = text.replace(/^(?:公式|formula)\s*[:：]\s*/i, '').trim();
    if (text.startsWith('＝')) text = `=${text.slice(1)}`;
    if (text.startsWith('=') && text.length > 1) return text;
  }
  return null;
}

/** 选区中带公式的单元格列表（按行列顺序） */
export function collectExcelFormulas(
  ctx: Pick<ExcelContext, 'address' | 'formulas'>,
): Array<{ cell: string; formula: string }> {
  const result: Array<{ cell: string; formula: string }> = [];
  const start = parseRangeStart(ctx.address);
  ctx.formulas.forEach((row, r) => {
    row.forEach((raw, c) => {
      const formula = typeof raw === 'string' ? raw.trim() : '';
      if (!formula.startsWith('=')) return;
      const cell = start
        ? `${columnIndexToLetter(start.startCol + c)}${start.startRow + r}`
        : `R${r + 1}C${c + 1}`;
      result.push({ cell, formula });
    });
  });
  return result;
}

/** 「解释公式」提示词：逐条解释选中区域内公式的作用与计算逻辑 */
export function buildExcelExplainFormulaMessages(
  ctx: ExcelContext,
  formulas: Array<{ cell: string; formula: string }>,
): ChatMessage[] {
  const formulaLines = formulas.map((f) => `- ${f.cell}：${f.formula}`);
  const instruction = [
    '请解释下面 Excel 选区中公式的含义与计算逻辑，用简体中文逐条说明：',
    '1. 公式的用途（一句话）；',
    '2. 引用的单元格/区域与计算步骤；',
    '3. 如有明显风险或可优化之处可简短指出（可选）。',
    '要求：只依据给出的公式与数据，不要编造不存在的列或数字。',
    '',
    '公式列表：',
    ...formulaLines,
    '',
    '当前选区与数据：',
    formatExcelContextBlock(ctx),
  ].join('\n');
  return [documentSystemMessage('Excel'), { role: 'user', content: instruction }];
}

/**
 * 「清洗数据」提示词：要求模型按相同行列结构返回制表符分隔的清洗结果，
 * 便于 parseTsvResponse 严格校验后写入新工作表（不覆盖原数据）。
 */
export function buildExcelCleanMessages(ctx: ExcelContext): ChatMessage[] {
  const rows = ctx.values.length;
  const cols = Math.max(ctx.loadedColumnCount, ...ctx.values.map((row) => row.length), 0);
  const lines = [
    '请对下面 Excel 选区中的数据做基础清洗，并用制表符（Tab）分隔返回清洗后的完整表格。',
    '清洗要求：',
    '- 去除每个单元格首尾的多余空格，合并连续空格；',
    '- 统一明显不一致的日期或数字格式，但不要编造缺失数据；',
    '- 空值保持为空，不要自行填充；',
    `- 严格保持原有的行数与列数不变（${rows} 行 × ${cols} 列），不增删行列，不改写表头含义；`,
    '- 只输出清洗后的表格本身：每行一行、列之间用制表符分隔；不要行号、列字母、代码块或解释。',
    '',
    `原始数据（制表符分隔，${rows} 行 × ${cols} 列）：`,
    formatPlainTsv(ctx.values),
  ];
  return [documentSystemMessage('Excel'), { role: 'user', content: lines.join('\n') }];
}

/**
 * 解析模型返回的 TSV 表格。允许整体被代码块围栏包裹；
 * 行数或列数必须与原始选区完全一致，否则返回 null（宁可不写回也不写错数据）。
 */
export function parseTsvResponse(
  raw: string,
  expectedRows: number,
  expectedCols: number,
): string[][] | null {
  let text = raw.trim();
  const fence = text.match(/^```[a-zA-Z]*\s*\n?([\s\S]*?)\n?```$/);
  if (fence) text = fence[1].trim();
  if (!text) return null;
  const lines = text.split(/\r?\n/);
  if (lines.length !== expectedRows) return null;
  const rows: string[][] = [];
  for (const line of lines) {
    const cells = line.split('\t').map((cell) => cell.trim());
    if (cells.length !== expectedCols) return null;
    rows.push(cells);
  }
  return rows;
}

/** 清洗后的文本转成写入值：纯数字（不含前导零的整数或小数）转成 number，其余保持字符串 */
export function coerceCleanValue(text: string): ExcelWriteValue {
  const t = text.trim();
  if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(t) && t.length <= 15) {
    const n = Number(t);
    if (Number.isFinite(n)) return n;
  }
  return t;
}

/** 把清洗后的二维文本转成可写入工作表的值（数字转 number，其他保持 string） */
export function coerceCleanValues(values: string[][]): ExcelWriteValue[][] {
  return values.map((row) => row.map(coerceCleanValue));
}
