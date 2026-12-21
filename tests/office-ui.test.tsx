// @vitest-environment jsdom
import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { render, screen, fireEvent, waitFor, cleanup } from '@testing-library/react';
import type { SafeProvider } from '../src/shared/types.ts';
import type { ExcelContext } from '../src/shared/excel.ts';
import type { PowerPointContext } from '../src/shared/powerpoint.ts';

vi.mock('../src/taskpane/api.ts', () => ({
  fetchProviders: vi.fn(),
  saveProviders: vi.fn(),
  testProviderConnection: vi.fn(),
  streamChat: vi.fn(),
  searchMail: vi.fn(),
}));

vi.mock('../src/office/outlook.ts', () => ({
  getOutlookMode: vi.fn(() => 'none'),
  getUserEmailAddress: vi.fn(() => ''),
  readEmailContext: vi.fn(),
  readComposeContext: vi.fn(),
  displayReplyDraft: vi.fn(),
  applyDraftToMail: vi.fn(),
  replaceBodyText: vi.fn(),
  replaceSelectedText: vi.fn(),
}));

vi.mock('../src/office/word.ts', () => ({
  readWordContext: vi.fn(),
  replaceWordSelection: vi.fn(),
  replaceWordBody: vi.fn(),
  insertWordTextAtCursor: vi.fn(),
}));

vi.mock('../src/office/excel.ts', () => ({
  readExcelContext: vi.fn(),
  writeExcelFormula: vi.fn(),
  writeExcelCleanResult: vi.fn(),
}));

vi.mock('../src/office/powerpoint.ts', () => ({
  readPowerPointContext: vi.fn(),
  readPresentationText: vi.fn(),
  writePowerPointShapeTexts: vi.fn(),
  addPowerPointSlide: vi.fn(),
}));

import { OfficePanel } from '../src/taskpane/components/OfficePanel.tsx';
import { App } from '../src/taskpane/App.tsx';
import * as api from '../src/taskpane/api.ts';
import * as word from '../src/office/word.ts';
import * as excel from '../src/office/excel.ts';
import * as powerpoint from '../src/office/powerpoint.ts';

const provider: SafeProvider = {
  id: 'mock',
  name: '模拟模型',
  baseUrl: 'http://127.0.0.1:1/v1',
  model: 'm',
  hasApiKey: true,
};

const wordCtx = { selectionText: '选中段落', fullText: '文档全文内容' };

const excelCtx: ExcelContext = {
  sheetName: '数据表',
  address: '数据表!A1:B2',
  rowCount: 2,
  columnCount: 2,
  loadedRowCount: 2,
  loadedColumnCount: 2,
  values: [
    ['名称', '数量'],
    ['螺丝', 10],
  ],
  formulas: [
    ['', ''],
    ['', ''],
  ],
  activeCell: '数据表!C2',
};

const pptOneShape: PowerPointContext = {
  slideIndex: 1,
  slideCount: 5,
  shapes: [{ shapeIndex: 0, shapeId: 's-title', name: '标题 1', text: '项目周报' }],
  selectedShapeIds: [],
};

const pptTwoShapes: PowerPointContext = {
  ...pptOneShape,
  shapes: [
    { shapeIndex: 0, shapeId: 's-title', name: '标题 1', text: '项目周报' },
    { shapeIndex: 1, shapeId: 's-body', name: '内容占位符 2', text: '完成 A\n风险 B' },
  ],
};

/** 渲染指定宿主的 OfficePanel */
function renderPanel(host: 'word' | 'excel' | 'powerpoint') {
  return render(
    <OfficePanel
      host={host}
      providers={[provider]}
      providerId="mock"
      onProviderChange={() => {}}
      onOpenSettings={() => {}}
      itemVersion={0}
      onRefresh={() => {}}
    />,
  );
}

/** 让 streamChat 立即返回固定文本 */
function mockStream(text: string) {
  vi.mocked(api.streamChat).mockImplementation(async (opts) => {
    opts.onDelta(text);
    return text;
  });
}

describe('Word 文档面板', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(word.readWordContext).mockResolvedValue(wordCtx);
  });

  afterEach(() => {
    cleanup();
    vi.unstubAllGlobals();
  });

  it('展示选区与全文字数；润色先预览，点「应用到 Word」才替换选区', async () => {
    mockStream('润色后的选区');
    renderPanel('word');

    expect(await screen.findByText(/已选中 4 字/)).toBeTruthy();
    expect(screen.getByText(/全文 6 字/)).toBeTruthy();

    fireEvent.click(screen.getByRole('button', { name: '润色' }));
    expect(await screen.findByText('选中文字（润色）预览')).toBeTruthy();
    expect(word.replaceWordSelection).not.toHaveBeenCalled();

    const prompt = vi.mocked(api.streamChat).mock.calls[0][0].messages[1].content;
    expect(prompt).toContain('文档文字');
    expect(prompt).not.toContain('邮件文字');

    fireEvent.click(screen.getByRole('button', { name: '应用到 Word' }));
    await waitFor(() => expect(word.replaceWordSelection).toHaveBeenCalledWith('润色后的选区'));
  });

  it('没有选区且全文超过 6000 字时拒绝润色并提示先选中段落', async () => {
    vi.mocked(word.readWordContext).mockResolvedValue({
      selectionText: '',
      fullText: '甲'.repeat(6001),
    });
    renderPanel('word');
    expect(await screen.findByText(/全文 6001 字/)).toBeTruthy();

    fireEvent.click(screen.getByRole('button', { name: '润色' }));
    expect(await screen.findByText(/文档较长/)).toBeTruthy();
    expect(api.streamChat).not.toHaveBeenCalled();
  });

  it('没有选区时编辑全文：预览后点应用调用 replaceWordBody', async () => {
    vi.mocked(word.readWordContext).mockResolvedValue({ selectionText: '', fullText: '旧的全文' });
    mockStream('新的全文');
    renderPanel('word');
    expect(await screen.findByText(/未选中文字/)).toBeTruthy();

    fireEvent.click(screen.getByRole('button', { name: '改写' }));
    expect(await screen.findByText('全文（改写）预览')).toBeTruthy();
    fireEvent.click(screen.getByRole('button', { name: '应用到 Word' }));
    await waitFor(() => expect(word.replaceWordBody).toHaveBeenCalledWith('新的全文'));
  });

  it('起草并插入：输入要求生成预览，应用后插入光标处', async () => {
    mockStream('这是起草好的段落。');
    renderPanel('word');
    expect(await screen.findByText(/已选中 4 字/)).toBeTruthy();

    fireEvent.change(screen.getByRole('textbox'), { target: { value: '补一段项目风险说明' } });
    fireEvent.click(screen.getByRole('button', { name: '起草并插入' }));

    expect(await screen.findByText('插入内容预览')).toBeTruthy();
    const prompt = vi.mocked(api.streamChat).mock.calls[0][0].messages[1].content;
    expect(prompt).toContain('补一段项目风险说明');
    expect(word.insertWordTextAtCursor).not.toHaveBeenCalled();

    fireEvent.click(screen.getByRole('button', { name: '应用到 Word' }));
    await waitFor(() =>
      expect(word.insertWordTextAtCursor).toHaveBeenCalledWith('这是起草好的段落。'),
    );
  });

  it('总结文档：提示词包含概要与待办结构，不生成写回预览', async () => {
    mockStream('## 概要\n总结内容');
    renderPanel('word');
    expect(await screen.findByText(/已选中 4 字/)).toBeTruthy();

    fireEvent.click(screen.getByRole('button', { name: '总结文档' }));
    await waitFor(() => expect(api.streamChat).toHaveBeenCalledTimes(1));
    const prompt = vi.mocked(api.streamChat).mock.calls[0][0].messages[1].content;
    expect(prompt).toContain('## 概要');
    expect(prompt).toContain('## 关键要点');
    expect(prompt).toContain('## 待办');
    expect(prompt).toContain('文档全文内容');
    expect(await screen.findByText(/总结内容/)).toBeTruthy();
  });
});

describe('Excel 面板', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(excel.readExcelContext).mockResolvedValue(excelCtx);
    vi.mocked(excel.writeExcelFormula).mockResolvedValue('数据表!C2');
    vi.mocked(excel.writeExcelCleanResult).mockResolvedValue('Sheet2');
  });

  afterEach(() => {
    cleanup();
    vi.unstubAllGlobals();
  });

  it('展示工作表与选区信息；分析选区发送带数据的提示词', async () => {
    mockStream('数据概览：共 1 条记录。');
    renderPanel('excel');

    expect(await screen.findByText(/Excel · 数据表/)).toBeTruthy();
    expect(screen.getByText(/选区 数据表!A1:B2（2 行 × 2 列）/)).toBeTruthy();

    fireEvent.click(screen.getByRole('button', { name: '分析选区' }));
    await waitFor(() => expect(api.streamChat).toHaveBeenCalledTimes(1));
    const prompt = vi.mocked(api.streamChat).mock.calls[0][0].messages[1].content;
    expect(prompt).toContain('数据概览');
    expect(prompt).toContain('螺丝');
  });

  it('生成公式：提取公式并预览，点「写入公式」写入活动单元格', async () => {
    mockStream('```\n=SUM(B2:B2)\n```');
    renderPanel('excel');
    expect(await screen.findByText(/Excel · 数据表/)).toBeTruthy();

    fireEvent.change(screen.getByRole('textbox'), {
      target: { value: '计算 B 列数量总和' },
    });
    fireEvent.click(screen.getByRole('button', { name: '生成公式' }));

    expect(await screen.findByText('公式预览')).toBeTruthy();
    expect(screen.getByText('目标单元格：数据表!C2')).toBeTruthy();
    expect(screen.getByText('=SUM(B2:B2)')).toBeTruthy();
    const prompt = vi.mocked(api.streamChat).mock.calls[0][0].messages[1].content;
    expect(prompt).toContain('计算 B 列数量总和');
    expect(prompt).toContain('函数名使用英文');

    fireEvent.click(screen.getByRole('button', { name: '写入公式' }));
    await waitFor(() => expect(excel.writeExcelFormula).toHaveBeenCalledWith('=SUM(B2:B2)'));
  });

  it('解释公式：从选区公式中提取单元格并发送提示词', async () => {
    vi.mocked(excel.readExcelContext).mockResolvedValue({
      ...excelCtx,
      formulas: [
        ['', ''],
        ['', '=B2*2'],
      ],
    });
    mockStream('该公式把数量乘以 2。');
    renderPanel('excel');
    expect(await screen.findByText(/Excel · 数据表/)).toBeTruthy();

    fireEvent.click(screen.getByRole('button', { name: '解释公式' }));
    await waitFor(() => expect(api.streamChat).toHaveBeenCalledTimes(1));
    const prompt = vi.mocked(api.streamChat).mock.calls[0][0].messages[1].content;
    expect(prompt).toContain('- B2：=B2*2');
  });

  it('选区没有公式时点「解释公式」给出提示且不调用模型', async () => {
    renderPanel('excel');
    expect(await screen.findByText(/Excel · 数据表/)).toBeTruthy();
    fireEvent.click(screen.getByRole('button', { name: '解释公式' }));
    expect(await screen.findByText(/没有公式/)).toBeTruthy();
    expect(api.streamChat).not.toHaveBeenCalled();
  });

  it('清洗数据：解析同尺寸 TSV 并预览，确认后写入新工作表', async () => {
    mockStream('名称\t数量\n 螺丝 \t10');
    renderPanel('excel');
    expect(await screen.findByText(/Excel · 数据表/)).toBeTruthy();

    fireEvent.click(screen.getByRole('button', { name: '清洗数据' }));
    expect(await screen.findByText('清洗结果预览')).toBeTruthy();
    expect(screen.getByText('将写入新工作表（原数据不变），共 2 行 × 2 列')).toBeTruthy();
    expect(excel.writeExcelCleanResult).not.toHaveBeenCalled();

    fireEvent.click(screen.getByRole('button', { name: '写入新工作表' }));
    await waitFor(() =>
      expect(excel.writeExcelCleanResult).toHaveBeenCalledWith([
        ['名称', '数量'],
        ['螺丝', 10],
      ]),
    );
  });

  it('清洗结果行列数不一致时不生成预览也不写入', async () => {
    mockStream('只有一列\t多出来的列\t第三列\n第二行\t数据\t更多');
    renderPanel('excel');
    expect(await screen.findByText(/Excel · 数据表/)).toBeTruthy();
    fireEvent.click(screen.getByRole('button', { name: '清洗数据' }));
    expect(await screen.findByText(/与选区（2 行 × 2 列）不一致/)).toBeTruthy();
    expect(screen.queryByText('清洗结果预览')).toBeNull();
    expect(excel.writeExcelCleanResult).not.toHaveBeenCalled();
  });
});

describe('PowerPoint 面板', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(powerpoint.readPowerPointContext).mockResolvedValue(pptOneShape);
    vi.mocked(powerpoint.writePowerPointShapeTexts).mockResolvedValue(undefined);
    vi.mocked(powerpoint.addPowerPointSlide).mockResolvedValue(3);
    vi.mocked(powerpoint.readPresentationText).mockResolvedValue({
      slideCount: 2,
      slides: [
        {
          slideIndex: 0,
          shapes: [{ shapeIndex: 0, shapeId: 'a', name: '标题 1', text: '第一页内容' }],
        },
        { slideIndex: 1, shapes: [] },
      ],
    });
  });

  afterEach(() => {
    cleanup();
    vi.unstubAllGlobals();
  });

  it('展示页码与文本形状数量；单文本框润色预览后按形状 id 写回', async () => {
    mockStream('项目周报（润色）');
    renderPanel('powerpoint');

    expect(await screen.findByText('第 2 页 / 共 5 页')).toBeTruthy();
    expect(screen.getByText(/可编辑文本形状 1 个/)).toBeTruthy();

    fireEvent.click(screen.getByRole('button', { name: '润色' }));
    expect(await screen.findByText('文本框（润色）预览')).toBeTruthy();
    expect(powerpoint.writePowerPointShapeTexts).not.toHaveBeenCalled();

    fireEvent.click(screen.getByRole('button', { name: '应用到 PowerPoint' }));
    await waitFor(() =>
      expect(powerpoint.writePowerPointShapeTexts).toHaveBeenCalledWith([
        { shapeId: 's-title', text: '项目周报（润色）' },
      ]),
    );
  });

  it('多个文本框按【文本框N】分段解析后分别写回', async () => {
    vi.mocked(powerpoint.readPowerPointContext).mockResolvedValue(pptTwoShapes);
    mockStream('【文本框1】\n新标题\n\n【文本框2】\n新要点一\n新要点二');
    renderPanel('powerpoint');
    expect(await screen.findByText(/可编辑文本形状 2 个/)).toBeTruthy();

    fireEvent.click(screen.getByRole('button', { name: '改写' }));
    expect(await screen.findByText('当前页 2 个文本框（改写）预览')).toBeTruthy();
    const prompt = vi.mocked(api.streamChat).mock.calls[0][0].messages[1].content;
    expect(prompt).toContain('不要合并或拆分文本框');

    fireEvent.click(screen.getByRole('button', { name: '应用到 PowerPoint' }));
    await waitFor(() =>
      expect(powerpoint.writePowerPointShapeTexts).toHaveBeenCalledWith([
        { shapeId: 's-title', text: '新标题' },
        { shapeId: 's-body', text: '新要点一\n新要点二' },
      ]),
    );
  });

  it('多文本框输出缺少分段标记时提示无法写回且不生成预览', async () => {
    vi.mocked(powerpoint.readPowerPointContext).mockResolvedValue(pptTwoShapes);
    mockStream('这是一段没有分段的普通文字');
    renderPanel('powerpoint');
    expect(await screen.findByText(/可编辑文本形状 2 个/)).toBeTruthy();

    fireEvent.click(screen.getByRole('button', { name: '润色' }));
    expect(await screen.findByText(/没有按要求的文本框格式输出/)).toBeTruthy();
    expect(screen.queryByText(/文本框（润色）预览/)).toBeNull();
    expect(powerpoint.writePowerPointShapeTexts).not.toHaveBeenCalled();
  });

  it('生成新幻灯片：解析标题与要点，确认后新建页', async () => {
    mockStream('标题：项目进展\n要点：\n- 完成 A\n- 风险 B');
    renderPanel('powerpoint');
    expect(await screen.findByText('第 2 页 / 共 5 页')).toBeTruthy();

    fireEvent.change(screen.getByRole('textbox'), {
      target: { value: '生成项目进展页' },
    });
    fireEvent.click(screen.getByRole('button', { name: '生成新幻灯片' }));

    expect(await screen.findByText('新幻灯片预览')).toBeTruthy();
    expect(screen.getByText('标题：项目进展')).toBeTruthy();
    expect(powerpoint.addPowerPointSlide).not.toHaveBeenCalled();

    fireEvent.click(screen.getByRole('button', { name: '新建幻灯片' }));
    await waitFor(() =>
      expect(powerpoint.addPowerPointSlide).toHaveBeenCalledWith('项目进展', ['完成 A', '风险 B']),
    );
  });

  it('总结当前页与总结演示文稿发送对应文字内容', async () => {
    mockStream('## 总体概要\n总结');
    renderPanel('powerpoint');
    expect(await screen.findByText('第 2 页 / 共 5 页')).toBeTruthy();

    fireEvent.click(screen.getByRole('button', { name: '总结当前页' }));
    await waitFor(() => expect(api.streamChat).toHaveBeenCalledTimes(1));
    expect(vi.mocked(api.streamChat).mock.calls[0][0].messages[1].content).toContain('项目周报');

    fireEvent.click(screen.getByRole('button', { name: '总结演示文稿' }));
    await waitFor(() => expect(api.streamChat).toHaveBeenCalledTimes(2));
    const deckPrompt = vi.mocked(api.streamChat).mock.calls[1][0].messages[1].content;
    expect(deckPrompt).toContain('共 2 页');
    expect(deckPrompt).toContain('第一页内容');
    expect(deckPrompt).toContain('（本页无文字）');
  });
});

describe('App 多宿主分派', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(api.fetchProviders).mockResolvedValue([provider]);
    vi.mocked(word.readWordContext).mockResolvedValue(wordCtx);
    vi.mocked(powerpoint.readPowerPointContext).mockResolvedValue(pptOneShape);
  });

  afterEach(() => {
    cleanup();
    vi.unstubAllGlobals();
  });

  it('Word 宿主下渲染文档面板（总结文档）并显示 Word 徽标', async () => {
    vi.stubGlobal('Office', {
      HostType: { Outlook: 'Outlook', Word: 'Word', Excel: 'Excel', PowerPoint: 'PowerPoint' },
      onReady: (cb: (info: { host: string }) => void) => cb({ host: 'Word' }),
      context: {},
    });
    render(<App />);

    expect(await screen.findByRole('button', { name: '总结文档' })).toBeTruthy();
    expect(screen.queryByRole('button', { name: '总结邮件' })).toBeNull();
    expect(screen.getByText('Word', { selector: '.host-badge' })).toBeTruthy();
  });

  it('PowerPoint 宿主下渲染幻灯片快捷动作', async () => {
    vi.stubGlobal('Office', {
      HostType: { Outlook: 'Outlook', Word: 'Word', Excel: 'Excel', PowerPoint: 'PowerPoint' },
      onReady: (cb: (info: { host: string }) => void) => cb({ host: 'PowerPoint' }),
      context: {},
    });
    render(<App />);

    expect(await screen.findByRole('button', { name: '总结演示文稿' })).toBeTruthy();
    expect(screen.getByRole('button', { name: '生成新幻灯片' })).toBeTruthy();
    expect(screen.getByText('PowerPoint', { selector: '.host-badge' })).toBeTruthy();
  });
});
