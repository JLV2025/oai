import type {
  ExcelCellValue,
  ExcelContext,
  ExcelSheetPreview,
  ExcelWriteValue,
} from '../shared/excel.ts';
import { MAX_EXCEL_COLS, MAX_EXCEL_ROWS } from '../shared/excel.ts';

/** 确认处于 Excel 环境并返回 Excel 全局命名空间 */
function requireExcel(): typeof Excel {
  if (typeof Excel === 'undefined') {
    throw new Error('当前不在 Excel 环境中');
  }
  return Excel;
}

/** 把 Office.js 返回的 values 规范化为允许的单元格值类型 */
function normalizeValues(raw: unknown[][]): ExcelCellValue[][] {
  return (raw ?? []).map((row) =>
    (row ?? []).map((cell) => {
      if (cell === null || cell === undefined) return cell as null | undefined;
      if (typeof cell === 'string' || typeof cell === 'number' || typeof cell === 'boolean') {
        return cell;
      }
      return String(cell);
    }),
  );
}

/** 把 range.formulas 返回值规范化：只有公式单元格保留公式文本，其余置为空字符串 */
function normalizeFormulas(raw: unknown[][]): string[][] {
  return (raw ?? []).map((row) =>
    (row ?? []).map((cell) =>
      typeof cell === 'string' && cell.trim().startsWith('=') ? cell.trim() : '',
    ),
  );
}

/** 二维值数组中是否至少有一个非空单元格 */
function hasData(values: ExcelCellValue[][]): boolean {
  return values.some((row) =>
    row.some((value) => value !== null && value !== undefined && String(value).trim() !== ''),
  );
}

/**
 * 读取当前 Excel 选区上下文：工作表名、选区地址、活动单元格、值与公式。
 * 选区超过 100 行或 20 列时只读取左上角部分并标记截断；
 * 只选中一个单元格时额外读取工作表已用区域（最多同样上限），方便生成公式与问答。
 */
export async function readExcelContext(): Promise<ExcelContext> {
  const E = requireExcel();
  try {
    return await E.run(async (context) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    sheet.load('name');
    const range = context.workbook.getSelectedRange();
    range.load('address,rowCount,columnCount');
    const activeCell = context.workbook.getActiveCell();
    activeCell.load('address');
    await context.sync();

    const rows = Math.max(1, Math.min(range.rowCount, MAX_EXCEL_ROWS));
    const cols = Math.max(1, Math.min(range.columnCount, MAX_EXCEL_COLS));
    const sub = range.getCell(0, 0).getResizedRange(rows - 1, cols - 1);
    sub.load('values,formulas');

    // 只选中单个单元格时，再读取工作表已用区域作为上下文
    const isSingleCell = range.rowCount === 1 && range.columnCount === 1;
    let usedRange: Excel.Range | null = null;
    if (isSingleCell) {
      usedRange = sheet.getUsedRange();
      usedRange.load('address,rowCount,columnCount');
    }
    await context.sync();

    const values = normalizeValues(sub.values);
    const formulas = normalizeFormulas(sub.formulas);
    let sheetPreview: ExcelSheetPreview | undefined;

    if (usedRange && usedRange.address && usedRange.address !== range.address) {
      const pRows = Math.max(1, Math.min(usedRange.rowCount, MAX_EXCEL_ROWS));
      const pCols = Math.max(1, Math.min(usedRange.columnCount, MAX_EXCEL_COLS));
      const previewRange = usedRange.getCell(0, 0).getResizedRange(pRows - 1, pCols - 1);
      previewRange.load('values');
      await context.sync();
      const previewValues = normalizeValues(previewRange.values);
      if (hasData(previewValues)) {
        sheetPreview = {
          address: usedRange.address,
          rowCount: usedRange.rowCount,
          columnCount: usedRange.columnCount,
          loadedRowCount: pRows,
          loadedColumnCount: pCols,
          values: previewValues,
        };
      }
    }

    return {
      sheetName: sheet.name ?? '',
      address: range.address ?? '',
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      loadedRowCount: rows,
      loadedColumnCount: cols,
      values,
      formulas,
      activeCell: activeCell.address ?? '',
      ...(sheetPreview ? { sheetPreview } : {}),
    };
    });
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    // 同时选中多个不连续区域时 getSelectedRange 会抛错，换成更易懂的中文提示
    if (/multiple|多个/i.test(message)) {
      throw new Error('暂不支持同时选中多个不连续的单元格区域，请只选中一个连续区域。');
    }
    throw new Error(`读取 Excel 选区失败：${message}`);
  }
}

/** 把公式写入当前活动单元格（formulas 使用英文函数名与英文逗号），返回写入的单元格地址 */
export async function writeExcelFormula(formula: string): Promise<string> {
  const E = requireExcel();
  return E.run(async (context) => {
    const cell = context.workbook.getActiveCell();
    cell.load('address');
    cell.formulas = [[formula]];
    await context.sync();
    return cell.address ?? '';
  });
}

/**
 * 把清洗后的数据写入一张新建的工作表（从 A1 开始），不修改原数据。
 * 返回新工作表名称；列数不一致或空数据时直接拒绝写入。
 */
export async function writeExcelCleanResult(values: ExcelWriteValue[][]): Promise<string> {
  if (values.length === 0 || values[0].length === 0) {
    throw new Error('没有可写入的清洗结果');
  }
  const colCount = values[0].length;
  if (values.some((row) => row.length !== colCount)) {
    throw new Error('清洗结果列数不一致，无法写入工作表');
  }
  const E = requireExcel();
  return E.run(async (context) => {
    const sheet = context.workbook.worksheets.add();
    sheet.load('name');
    const range = sheet.getRangeByIndexes(0, 0, values.length, colCount);
    range.values = values;
    await context.sync();
    return sheet.name ?? '';
  });
}
