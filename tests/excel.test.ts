import { describe, it, expect, vi, afterEach } from 'vitest';
import {
  columnIndexToLetter,
  columnLetterToIndex,
  parseRangeStart,
  formatSelectionTable,
  formatPlainTsv,
  isExcelSelectionTruncated,
  hasSelectionData,
  formatExcelContextBlock,
  buildExcelAnalysisMessages,
  buildExcelFormulaMessages,
  extractExcelFormula,
  collectExcelFormulas,
  buildExcelExplainFormulaMessages,
  buildExcelCleanMessages,
  parseTsvResponse,
  coerceCleanValues,
  buildExcelSystemPrompt,
  type ExcelContext,
} from '../src/shared/excel.ts';
import {
  readExcelContext,
  writeExcelFormula,
  writeExcelCleanResult,
} from '../src/office/excel.ts';

/** 构造一个测试用的 Excel 选区上下文 */
function sampleCtx(overrides: Partial<ExcelContext> = {}): ExcelContext {
  return {
    sheetName: 'Sheet1',
    address: 'Sheet1!B2:C3',
    rowCount: 2,
    columnCount: 2,
    loadedRowCount: 2,
    loadedColumnCount: 2,
    values: [
      ['产品', '数量'],
      ['螺丝', 10],
    ],
    formulas: [['', ''], ['', '']],
    activeCell: 'Sheet1!D2',
    ...overrides,
  };
}

describe('Excel 表格化与地址解析', () => {
  it('列号与列字母互相转换', () => {
    expect(columnIndexToLetter(0)).toBe('A');
    expect(columnIndexToLetter(25)).toBe('Z');
    expect(columnIndexToLetter(26)).toBe('AA');
    expect(columnLetterToIndex('A')).toBe(0);
    expect(columnLetterToIndex('z')).toBe(25);
    expect(columnLetterToIndex('AA')).toBe(26);
    expect(columnLetterToIndex('12')).toBe(-1);
  });

  it('parseRangeStart 解析普通地址、带引号工作表名与绝对引用', () => {
    expect(parseRangeStart('Sheet1!B3:D10')).toEqual({ startCol: 1, startRow: 3 });
    expect(parseRangeStart("'My Sheet'!AA10")).toEqual({ startCol: 26, startRow: 10 });
    expect(parseRangeStart('$C$5:E9')).toEqual({ startCol: 2, startRow: 5 });
    expect(parseRangeStart('无效地址')).toBeNull();
  });

  it('formatSelectionTable 输出带列字母与行号的制表符表格', () => {
    const table = formatSelectionTable(sampleCtx());
    expect(table).toBe(['行\\列\tB\tC', '2\t产品\t数量', '3\t螺丝\t10'].join('\n'));
  });

  it('formatSelectionTable 无法解析地址时退回无表头 TSV，空值按空串处理', () => {
    const table = formatSelectionTable({
      address: '???',
      values: [['a', null, undefined]],
      loadedColumnCount: 3,
    });
    expect(table).toBe('a\t\t');
  });

  it('formatPlainTsv 只输出单元格内容并用制表符分隔', () => {
    expect(formatPlainTsv([[' 产品 ', 3], ['螺丝', null]])).toBe('产品\t3\n螺丝\t');
  });

  it('isExcelSelectionTruncated 与 hasSelectionData 判断截断与空选区', () => {
    expect(isExcelSelectionTruncated(sampleCtx())).toBe(false);
    expect(
      isExcelSelectionTruncated(sampleCtx({ rowCount: 200, loadedRowCount: 100 })),
    ).toBe(true);
    expect(hasSelectionData(sampleCtx())).toBe(true);
    expect(hasSelectionData({ values: [[null, '  ']] })).toBe(false);
  });

  it('formatExcelContextBlock 包含工作表、选区、活动单元格、数据表与截断提示', () => {
    const block = formatExcelContextBlock(
      sampleCtx({
        rowCount: 200,
        loadedRowCount: 2,
        sheetPreview: {
          address: 'Sheet1!A1:C3',
          rowCount: 3,
          columnCount: 3,
          loadedRowCount: 3,
          loadedColumnCount: 3,
          values: [['ID', '名称', '备注'], [1, 'A', ''], [2, 'B', '']],
        },
      }),
    );
    expect(block).toContain('工作表：Sheet1');
    expect(block).toContain('选区：Sheet1!B2:C3（200 行 × 2 列）');
    expect(block).toContain('仅读取前 2 行 × 2 列');
    expect(block).toContain('活动单元格：Sheet1!D2');
    expect(block).toContain('行\\列\tB\tC');
    expect(block).toContain('工作表已用区域：Sheet1!A1:C3');
  });
});

describe('Excel 提示词与解析', () => {
  it('分析选区提示词要求数据概览、关键发现、异常与建议', () => {
    const messages = buildExcelAnalysisMessages(sampleCtx());
    expect(messages[0].content).toContain('Excel');
    expect(messages[1].content).toContain('数据概览');
    expect(messages[1].content).toContain('异常');
    expect(messages[1].content).toContain('螺丝');
  });

  it('生成公式提示词要求只输出以 = 开头的英文函数公式并指明目标单元格', () => {
    const messages = buildExcelFormulaMessages(sampleCtx(), '计算每行数量总和');
    const prompt = messages[1].content;
    expect(prompt).toContain('Sheet1!D2');
    expect(prompt).toContain('以半角等号');
    expect(prompt).toContain('函数名使用英文');
    expect(prompt).toContain('计算每行数量总和');
  });

  it('extractExcelFormula 从各种模型输出中提取公式', () => {
    expect(extractExcelFormula('=SUM(B2:B10)')).toBe('=SUM(B2:B10)');
    expect(extractExcelFormula('```excel\n=SUM(B2:B10)\n```')).toBe('=SUM(B2:B10)');
    expect(extractExcelFormula('公式：**=IF(C2>0,"有","无")**')).toBe('=IF(C2>0,"有","无")');
    expect(extractExcelFormula('＝A1+B1')).toBe('=A1+B1');
    expect(extractExcelFormula('这个需求可以用 SUM 函数完成')).toBeNull();
    expect(extractExcelFormula('=')).toBeNull();
  });

  it('collectExcelFormulas 按选区地址推算单元格并只收集公式', () => {
    const formulas = collectExcelFormulas(
      sampleCtx({
        address: 'Sheet1!B2:C3',
        formulas: [['', '=D2*E2'], ['', '']],
      }),
    );
    expect(formulas).toEqual([{ cell: 'C2', formula: '=D2*E2' }]);
  });

  it('解释公式提示词逐条列出单元格与公式并附上数据', () => {
    const messages = buildExcelExplainFormulaMessages(sampleCtx(), [
      { cell: 'C2', formula: '=D2*E2' },
    ]);
    expect(messages[1].content).toContain('- C2：=D2*E2');
    expect(messages[1].content).toContain('公式列表');
    expect(messages[1].content).toContain('螺丝');
  });

  it('清洗提示词要求保持行列数且只输出制表符表格', () => {
    const messages = buildExcelCleanMessages(sampleCtx());
    const prompt = messages[1].content;
    expect(prompt).toContain('2 行 × 2 列');
    expect(prompt).toContain('制表符');
    expect(prompt).toContain('不要行号');
    expect(prompt).toContain('产品\t数量');
  });

  it('parseTsvResponse 校验行列数并兼容代码块围栏与首尾空格', () => {
    expect(parseTsvResponse('a\tb\nc\td', 2, 2)).toEqual([['a', 'b'], ['c', 'd']]);
    expect(parseTsvResponse('```tsv\n a \t b \n c \t d \n```', 2, 2)).toEqual([
      ['a', 'b'],
      ['c', 'd'],
    ]);
    expect(parseTsvResponse('a\tb', 2, 2)).toBeNull();
    expect(parseTsvResponse('a\tb\nc', 2, 2)).toBeNull();
    expect(parseTsvResponse('', 2, 2)).toBeNull();
  });

  it('coerceCleanValues 把纯数字转成 number，保留前导零与文本', () => {
    expect(coerceCleanValues([[' 12 ', '0012', '3.5', 'abc', '', '-7']])).toEqual([
      [12, '0012', 3.5, 'abc', '', -7],
    ]);
  });

  it('buildExcelSystemPrompt 附带选区数据', () => {
    expect(buildExcelSystemPrompt(sampleCtx())).toContain('螺丝');
    expect(buildExcelSystemPrompt(null)).toContain('Microsoft Excel');
  });
});

/** 构造模拟的 Excel 全局对象：记录公式写入、新工作表写入与范围读取参数 */
function createFakeExcel(options: {
  sheetName?: string;
  selection: {
    address: string;
    rowCount: number;
    columnCount: number;
    values: unknown[][];
    formulas?: unknown[][];
  };
  activeCell?: string;
  usedRange?: { address: string; rowCount: number; columnCount: number; values: unknown[][] };
}) {
  const calls = {
    resized: [] as Array<[number, number]>,
    formulas: [] as string[][][],
    addedSheets: [] as string[],
    written: [] as Array<{ sheet: string; rows: number; cols: number; values: unknown[][] }>,
    usedRangeReads: 0,
  };

  const selectedRange = {
    address: options.selection.address,
    rowCount: options.selection.rowCount,
    columnCount: options.selection.columnCount,
    load() {},
    getCell() {
      return selectedRange;
    },
    getResizedRange(deltaRows: number, deltaCols: number) {
      calls.resized.push([deltaRows, deltaCols]);
      const rows = deltaRows + 1;
      const cols = deltaCols + 1;
      return {
        load() {},
        values: options.selection.values.slice(0, rows).map((row) => row.slice(0, cols)),
        formulas: (options.selection.formulas ?? options.selection.values)
          .slice(0, rows)
          .map((row) => row.slice(0, cols)),
      };
    },
  };

  const activeCell = {
    address: options.activeCell ?? options.selection.address,
    load() {},
    get formulas() {
      return [] as string[][];
    },
    set formulas(value: string[][]) {
      calls.formulas.push(value);
    },
  };

  const activeSheet = {
    name: options.sheetName ?? 'Sheet1',
    load() {},
    getUsedRange() {
      calls.usedRangeReads += 1;
      const used = options.usedRange;
      if (!used) throw new Error('测试未提供 usedRange');
      const usedRange = {
        address: used.address,
        rowCount: used.rowCount,
        columnCount: used.columnCount,
        load() {},
        getCell() {
          return usedRange;
        },
        getResizedRange(deltaRows: number, deltaCols: number) {
          const rows = deltaRows + 1;
          const cols = deltaCols + 1;
          return {
            load() {},
            values: used.values.slice(0, rows).map((row) => row.slice(0, cols)),
          };
        },
      };
      return usedRange;
    },
  };

  let addedCount = 0;
  const workbook = {
    worksheets: {
      getActiveWorksheet() {
        return activeSheet;
      },
      add() {
        addedCount += 1;
        const name = `Sheet${addedCount + 1}`;
        calls.addedSheets.push(name);
        return {
          name,
          load() {},
          getRangeByIndexes(_startRow: number, _startCol: number, rowCount: number, colCount: number) {
            return {
              set values(value: unknown[][]) {
                calls.written.push({ sheet: name, rows: rowCount, cols: colCount, values: value });
              },
            };
          },
        };
      },
    },
    getSelectedRange() {
      return selectedRange;
    },
    getActiveCell() {
      return activeCell;
    },
  };

  const context = { workbook, async sync() {} };
  return {
    calls,
    excel: {
      async run<T>(callback: (ctx: typeof context) => Promise<T>): Promise<T> {
        return callback(context);
      },
    },
  };
}

describe('Excel 适配层', () => {
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it('不在 Excel 环境时给出中文错误', async () => {
    await expect(readExcelContext()).rejects.toThrow('当前不在 Excel 环境中');
  });

  it('readExcelContext 读取选区、公式与活动单元格', async () => {
    const fake = createFakeExcel({
      sheetName: '数据表',
      selection: {
        address: '数据表!A1:B2',
        rowCount: 2,
        columnCount: 2,
        values: [['名称', '数量'], ['螺丝', 10]],
        formulas: [['名称', '数量'], ['螺丝', '=B1*2']],
      },
      activeCell: '数据表!C2',
    });
    vi.stubGlobal('Excel', fake.excel);
    const ctx = await readExcelContext();
    expect(ctx.sheetName).toBe('数据表');
    expect(ctx.address).toBe('数据表!A1:B2');
    expect(ctx.loadedRowCount).toBe(2);
    expect(ctx.values).toEqual([['名称', '数量'], ['螺丝', 10]]);
    expect(ctx.formulas).toEqual([['', ''], ['', '=B1*2']]);
    expect(ctx.activeCell).toBe('数据表!C2');
    expect(ctx.sheetPreview).toBeUndefined();
    expect(fake.calls.resized).toEqual([[1, 1]]);
    expect(fake.calls.usedRangeReads).toBe(0);
  });

  it('选区过大时只读取前 100 行 × 20 列并标记截断', async () => {
    const values = Array.from({ length: 150 }, (_, r) => [r, 'x']);
    const fake = createFakeExcel({
      selection: { address: 'Sheet1!A1:B150', rowCount: 150, columnCount: 2, values },
    });
    vi.stubGlobal('Excel', fake.excel);
    const ctx = await readExcelContext();
    expect(ctx.rowCount).toBe(150);
    expect(ctx.loadedRowCount).toBe(100);
    expect(ctx.values).toHaveLength(100);
    expect(fake.calls.resized).toEqual([[99, 1]]);
    expect(isExcelSelectionTruncated(ctx)).toBe(true);
  });

  it('只选中单个单元格时额外读取工作表已用区域作为上下文', async () => {
    const fake = createFakeExcel({
      selection: {
        address: 'Sheet1!D2',
        rowCount: 1,
        columnCount: 1,
        values: [['']],
        formulas: [['']],
      },
      activeCell: 'Sheet1!D2',
      usedRange: {
        address: 'Sheet1!A1:C3',
        rowCount: 3,
        columnCount: 3,
        values: [['名称', '数量', '单价'], ['螺丝', 10, 2], ['螺母', 20, 1]],
      },
    });
    vi.stubGlobal('Excel', fake.excel);
    const ctx = await readExcelContext();
    expect(ctx.sheetPreview).toEqual({
      address: 'Sheet1!A1:C3',
      rowCount: 3,
      columnCount: 3,
      loadedRowCount: 3,
      loadedColumnCount: 3,
      values: [['名称', '数量', '单价'], ['螺丝', 10, 2], ['螺母', 20, 1]],
    });
    expect(fake.calls.usedRangeReads).toBe(1);
  });

  it('writeExcelFormula 把公式写入活动单元格并返回地址', async () => {
    const fake = createFakeExcel({
      selection: { address: 'Sheet1!A1', rowCount: 1, columnCount: 1, values: [['']] },
      activeCell: 'Sheet1!E2',
    });
    vi.stubGlobal('Excel', fake.excel);
    const address = await writeExcelFormula('=SUM(B2:D2)');
    expect(address).toBe('Sheet1!E2');
    expect(fake.calls.formulas).toEqual([[['=SUM(B2:D2)']]]);
  });

  it('writeExcelCleanResult 新建工作表并从 A1 写入数据，返回新表名', async () => {
    const fake = createFakeExcel({
      selection: { address: 'Sheet1!A1', rowCount: 1, columnCount: 1, values: [['a']] },
    });
    vi.stubGlobal('Excel', fake.excel);
    const name = await writeExcelCleanResult([[' 名称 ', '数量'], ['螺丝', 10]]);
    expect(name).toBe('Sheet2');
    expect(fake.calls.written).toEqual([
      {
        sheet: 'Sheet2',
        rows: 2,
        cols: 2,
        values: [[' 名称 ', '数量'], ['螺丝', 10]],
      },
    ]);
  });

  it('同时选中多个不连续区域时给出易懂的中文提示', async () => {
    vi.stubGlobal('Excel', {
      async run(): Promise<never> {
        throw new Error('The request failed because multiple ranges are selected.');
      },
    });
    await expect(readExcelContext()).rejects.toThrow('暂不支持同时选中多个不连续的单元格区域');
  });

  it('writeExcelCleanResult 拒绝空数据与列数不一致的数据', async () => {
    vi.stubGlobal('Excel', createFakeExcel({
      selection: { address: 'Sheet1!A1', rowCount: 1, columnCount: 1, values: [['a']] },
    }).excel);
    await expect(writeExcelCleanResult([])).rejects.toThrow('没有可写入');
    await expect(writeExcelCleanResult([['a', 'b'], ['c']])).rejects.toThrow('列数不一致');
  });
});
