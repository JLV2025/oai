import { describe, it, expect, vi, afterEach } from 'vitest';
import {
  formatShapeList,
  selectPptEditTargets,
  buildPptEditMessages,
  parsePptShapeEdits,
  buildPptNewSlideMessages,
  parsePptNewSlideResponse,
  buildPptSummarizeSlideMessages,
  buildPptSummarizeDeckMessages,
  buildPptSystemPrompt,
  type PowerPointContext,
  type PptTextShape,
} from '../src/shared/powerpoint.ts';
import {
  readPowerPointContext,
  readPresentationText,
  writePowerPointShapeTexts,
  addPowerPointSlide,
} from '../src/office/powerpoint.ts';

/** 两个文本形状的幻灯片上下文 */
function samplePptCtx(overrides: Partial<PowerPointContext> = {}): PowerPointContext {
  return {
    slideIndex: 1,
    slideCount: 5,
    shapes: [
      { shapeIndex: 0, shapeId: 's-title', name: '标题 1', text: '项目周报' },
      { shapeIndex: 1, shapeId: 's-body', name: '内容占位符 2', text: '完成 A\n风险 B' },
    ],
    selectedShapeIds: [],
    ...overrides,
  };
}

describe('PowerPoint 共享提示词与解析', () => {
  it('formatShapeList 使用【文本框N】标记并带形状名称', () => {
    const text = formatShapeList(samplePptCtx().shapes);
    expect(text).toBe(
      '【文本框1】（标题 1）\n项目周报\n\n【文本框2】（内容占位符 2）\n完成 A\n风险 B',
    );
  });

  it('selectPptEditTargets 选中形状优先，未选中用全部，选中的不是文本形状时返回空', () => {
    expect(selectPptEditTargets(samplePptCtx())).toHaveLength(2);
    expect(
      selectPptEditTargets(samplePptCtx({ selectedShapeIds: ['s-body'] })).map((s) => s.shapeId),
    ).toEqual(['s-body']);
    expect(
      selectPptEditTargets(samplePptCtx({ selectedShapeIds: ['picture-1'] })),
    ).toEqual([]);
  });

  it('单文本框编辑复用通用提示词，使用“幻灯片文字”而不是“邮件文字”', () => {
    const shapes: PptTextShape[] = [samplePptCtx().shapes[0]];
    const messages = buildPptEditMessages('polish', shapes);
    expect(messages[1].content).toContain('幻灯片文字');
    expect(messages[1].content).not.toContain('邮件文字');
    expect(messages[1].content).toContain('项目周报');
    expect(messages[1].content).toContain('只输出');
  });

  it('多文本框编辑要求按【文本框N】分段输出并附上全部文本', () => {
    const messages = buildPptEditMessages('translate', samplePptCtx().shapes, '保留项目名');
    const prompt = messages[1].content;
    expect(prompt).toContain('【文本框1】');
    expect(prompt).toContain('【文本框2】');
    expect(prompt).toContain('不要合并或拆分文本框');
    expect(prompt).toContain('保留项目名');
    expect(prompt).toContain('风险 B');
    expect(prompt).not.toContain('邮件文字');
  });

  it('parsePptShapeEdits 解析单文本框与多文本框输出（兼容加粗、[] 标记与代码块）', () => {
    expect(parsePptShapeEdits('```\n润色后的内容\n```', 1)).toEqual(['润色后的内容']);
    expect(parsePptShapeEdits('   ', 1)).toBeNull();

    const multi = [
      '```',
      '**【文本框1】**',
      '周报标题',
      '[文本框2]：',
      '完成 A',
      '风险 B（已更新）',
      '```',
    ].join('\n');
    expect(parsePptShapeEdits(multi, 2)).toEqual(['周报标题', '完成 A\n风险 B（已更新）']);
  });

  it('parsePptShapeEdits 在缺段、重复或编号越界时返回 null', () => {
    expect(parsePptShapeEdits('【文本框1】\n只有一段', 2)).toBeNull();
    expect(parsePptShapeEdits('【文本框1】\nA\n【文本框1】\nB', 2)).toBeNull();
    expect(parsePptShapeEdits('【文本框1】\nA\n【文本框3】\nB', 2)).toBeNull();
    expect(parsePptShapeEdits('【文本框1】\nA\n【文本框2】\n   ', 2)).toBeNull();
  });

  it('新幻灯片提示词要求“标题：/要点：”格式，并参考当前页内容', () => {
    const messages = buildPptNewSlideMessages('总结本期项目进展', samplePptCtx());
    expect(messages[1].content).toContain('标题：');
    expect(messages[1].content).toContain('要点：');
    expect(messages[1].content).toContain('总结本期项目进展');
    expect(messages[1].content).toContain('项目周报');
  });

  it('parsePptNewSlideResponse 解析标题与多种列表符号，兼容加粗与代码块', () => {
    const raw = [
      '```',
      '**标题：** 项目进展汇报',
      '**要点：**',
      '- 完成 A',
      '2. 风险 B',
      '• 下一步 C',
      '```',
    ].join('\n');
    expect(parsePptNewSlideResponse(raw)).toEqual({
      title: '项目进展汇报',
      bullets: ['完成 A', '风险 B', '下一步 C'],
    });
    // 缺少“要点：”标题但紧跟列表符号也能识别
    expect(parsePptNewSlideResponse('标题：测试\n- 第一点\n- 第二点')).toEqual({
      title: '测试',
      bullets: ['第一点', '第二点'],
    });
  });

  it('parsePptNewSlideResponse 缺标题或没有要点时返回 null', () => {
    expect(parsePptNewSlideResponse('要点：\n- A')).toBeNull();
    expect(parsePptNewSlideResponse('标题：只有标题')).toBeNull();
    expect(parsePptNewSlideResponse('随便一段话')).toBeNull();
  });

  it('总结当前页与总结整个演示文稿的提示词包含页信息与文字', () => {
    const slide = buildPptSummarizeSlideMessages(samplePptCtx());
    expect(slide[1].content).toContain('第 2 页');
    expect(slide[1].content).toContain('风险 B');

    const deck = buildPptSummarizeDeckMessages({
      slideCount: 2,
      slides: [
        { slideIndex: 0, shapes: samplePptCtx().shapes },
        { slideIndex: 1, shapes: [] },
      ],
    });
    expect(deck[1].content).toContain('共 2 页');
    expect(deck[1].content).toContain('第 1 页');
    expect(deck[1].content).toContain('（本页无文字）');
  });

  it('buildPptSystemPrompt 附带当前页文字', () => {
    expect(buildPptSystemPrompt(samplePptCtx())).toContain('风险 B');
    expect(buildPptSystemPrompt(null)).toContain('Microsoft PowerPoint');
  });
});

interface FakeShapeDef {
  id: string;
  name: string;
  type: string;
  text?: string;
}

/** 构造模拟的 PowerPoint 全局对象：内存中的幻灯片与形状 */
function createFakePowerPoint(options: {
  slides: Array<{ id: string; shapes: FakeShapeDef[] }>;
  selectedSlideId?: string | null;
  selectedShapeIds?: string[];
}) {
  const calls = {
    textWrites: [] as Array<{ shapeId: string; text: string }>,
    addedSlides: 0,
    addedTextBoxes: [] as Array<{ slideId: string; text: string; options: unknown }>,
  };

  function makeShape(shapeId: string, def: FakeShapeDef) {
    const textRange: { text: string; font: { size: number; bold: boolean } } = {
      text: def.text ?? '',
      font: { size: 0, bold: false },
    };
    const initialText = def.text ?? '';
    Object.defineProperty(textRange, 'text', {
      get: () => initialText,
      set: (value: string) => {
        calls.textWrites.push({ shapeId, text: value });
        Object.defineProperty(textRange, 'text', { value, writable: true, configurable: true });
      },
      configurable: true,
    });
    const shape: Record<string, unknown> = {
      id: shapeId,
      name: def.name,
      type: def.type,
      load() {},
      textFrame: { textRange },
    };
    if (def.type === 'Image') {
      // 图片等形状不应被访问 textFrame；一旦访问就抛错以验证适配层做了类型过滤
      Object.defineProperty(shape, 'textFrame', {
        get() {
          throw new Error('该形状没有 TextFrame');
        },
      });
    }
    return shape;
  }

  const slides: Array<Record<string, any>> = options.slides.map((slideDef) => {
    const shapes: Array<Record<string, any>> = slideDef.shapes.map((shapeDef) =>
      makeShape(shapeDef.id, shapeDef),
    );
    const slide: Record<string, any> = {
      id: slideDef.id,
      shapes: {
        items: shapes,
        load() {},
        getItemAt(index: number) {
          return shapes[index];
        },
        addTextBox(text: string, textBoxOptions?: unknown) {
          const shape = makeShape(`${slideDef.id}-new-${shapes.length + 1}`, {
            id: `${slideDef.id}-new-${shapes.length + 1}`,
            name: `文本框 ${shapes.length + 1}`,
            type: 'TextBox',
            text,
          });
          shapes.push(shape);
          calls.addedTextBoxes.push({ slideId: slideDef.id, text, options: textBoxOptions });
          return shape;
        },
      },
    };
    return slide;
  });

  let selectedSlideId: string | null =
    options.selectedSlideId === undefined ? (slides[0]?.id ?? null) : options.selectedSlideId;
  const selectedShapeIds = new Set(options.selectedShapeIds ?? []);

  const slideCollection = {
    items: slides,
    load() {},
    add() {
      calls.addedSlides += 1;
      const id = `slide-new-${slides.length + 1}`;
      const newShapes: Array<Record<string, any>> = [];
      const newSlide: Record<string, any> = {
        id,
        shapes: {
          items: newShapes,
          load() {},
          getItemAt(index: number) {
            return newShapes[index];
          },
          addTextBox(text: string, textBoxOptions?: unknown) {
            const shape = makeShape(`${id}-shape-${newShapes.length + 1}`, {
              id: `${id}-shape-${newShapes.length + 1}`,
              name: `文本框 ${newShapes.length + 1}`,
              type: 'TextBox',
              text,
            });
            newShapes.push(shape);
            calls.addedTextBoxes.push({ slideId: id, text, options: textBoxOptions });
            return shape;
          },
        },
      };
      slides.push(newSlide);
      selectedSlideId = id;
      return newSlide;
    },
    getCount() {
      return {
        get value() {
          return slides.length;
        },
      };
    },
    getItemAt(index: number) {
      return slides[index];
    },
  };

  const context = {
    presentation: {
      slides: slideCollection,
      getSelectedSlides() {
        return {
          items: slides.filter((slide) => slide.id === selectedSlideId),
          load() {},
        };
      },
      getSelectedShapes() {
        const current = slides.find((slide) => slide.id === selectedSlideId);
        return {
          items: (current?.shapes.items ?? []).filter((shape: Record<string, any>) =>
            selectedShapeIds.has(shape.id),
          ),
          load() {},
        };
      },
    },
    async sync() {},
  };

  return {
    calls,
    slides,
    powerpoint: {
      async run<T>(callback: (ctx: typeof context) => Promise<T>): Promise<T> {
        return callback(context);
      },
    },
  };
}

const sampleSlides = [
  {
    id: 'slide-1',
    shapes: [
      { id: 's-title', name: '标题 1', type: 'Placeholder', text: '项目周报' },
      { id: 's-body', name: '内容占位符 2', type: 'Placeholder', text: '完成 A\n风险 B' },
      { id: 's-img', name: '图片 1', type: 'Image' },
      { id: 's-empty', name: '空文本框', type: 'TextBox', text: '   ' },
    ],
  },
  {
    id: 'slide-2',
    shapes: [{ id: 's2-title', name: '标题 1', type: 'Placeholder', text: '第二页标题' }],
  },
];

describe('PowerPoint 适配层', () => {
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it('不在 PowerPoint 环境时给出中文错误', async () => {
    await expect(readPowerPointContext()).rejects.toThrow('当前不在 PowerPoint 环境中');
  });

  it('PowerPointApi 1.5 不支持时提示更新 Office', async () => {
    vi.stubGlobal('PowerPoint', createFakePowerPoint({ slides: sampleSlides }).powerpoint);
    vi.stubGlobal('Office', {
      context: { requirements: { isSetSupported: () => false } },
    });
    await expect(readPowerPointContext()).rejects.toThrow('PowerPointApi 1.5');
  });

  it('readPowerPointContext 读取当前页文本形状、页序号与选中形状（跳过图片与空文本）', async () => {
    const fake = createFakePowerPoint({
      slides: sampleSlides,
      selectedSlideId: 'slide-1',
      selectedShapeIds: ['s-body'],
    });
    vi.stubGlobal('PowerPoint', fake.powerpoint);
    const ctx = await readPowerPointContext();
    expect(ctx.slideIndex).toBe(0);
    expect(ctx.slideCount).toBe(2);
    expect(ctx.shapes).toEqual([
      { shapeIndex: 0, shapeId: 's-title', name: '标题 1', text: '项目周报' },
      { shapeIndex: 1, shapeId: 's-body', name: '内容占位符 2', text: '完成 A\n风险 B' },
    ]);
    expect(ctx.selectedShapeIds).toEqual(['s-body']);
  });

  it('没有选中的幻灯片时提示先在左侧选中一张', async () => {
    const fake = createFakePowerPoint({ slides: sampleSlides, selectedSlideId: null });
    vi.stubGlobal('PowerPoint', fake.powerpoint);
    await expect(readPowerPointContext()).rejects.toThrow('请先在左侧幻灯片列表中选中一张幻灯片');
  });

  it('readPresentationText 读取所有幻灯片的文本', async () => {
    const fake = createFakePowerPoint({
      slides: sampleSlides,
      selectedSlideId: 'slide-2',
    });
    vi.stubGlobal('PowerPoint', fake.powerpoint);
    const deck = await readPresentationText();
    expect(deck.slideCount).toBe(2);
    expect(deck.slides[0].slideIndex).toBe(0);
    expect(deck.slides[0].shapes.map((s) => s.text)).toEqual(['项目周报', '完成 A\n风险 B']);
    expect(deck.slides[1].shapes.map((s) => s.text)).toEqual(['第二页标题']);
  });

  it('writePowerPointShapeTexts 按形状 id 写回文本，找不到时拒绝写入', async () => {
    const fake = createFakePowerPoint({
      slides: sampleSlides,
      selectedSlideId: 'slide-1',
    });
    vi.stubGlobal('PowerPoint', fake.powerpoint);
    await writePowerPointShapeTexts([{ shapeId: 's-body', text: '完成 A\n风险已解决' }]);
    expect(fake.calls.textWrites).toEqual([
      { shapeId: 's-body', text: '完成 A\n风险已解决' },
    ]);
    // 写回后再次读取能拿到新文本
    const ctx = await readPowerPointContext();
    expect(ctx.shapes[1].text).toBe('完成 A\n风险已解决');

    await expect(
      writePowerPointShapeTexts([{ shapeId: 'missing', text: 'x' }]),
    ).rejects.toThrow('找不到要修改的文本框');
  });

  it('addPowerPointSlide 在末尾新建页并添加标题与要点文本框', async () => {
    const fake = createFakePowerPoint({
      slides: sampleSlides,
      selectedSlideId: 'slide-1',
    });
    vi.stubGlobal('PowerPoint', fake.powerpoint);
    const page = await addPowerPointSlide('本周进展', ['完成 A', '风险 B']);
    expect(page).toBe(3);
    expect(fake.calls.addedSlides).toBe(1);
    expect(fake.calls.addedTextBoxes).toHaveLength(2);
    expect(fake.calls.addedTextBoxes[0].text).toBe('本周进展');
    expect(fake.calls.addedTextBoxes[1].text).toBe('• 完成 A\n• 风险 B');

    const created = fake.slides[2];
    const boxes = created.shapes.items;
    expect(boxes[0].textFrame.textRange.font.size).toBe(30);
    expect(boxes[0].textFrame.textRange.font.bold).toBe(true);
    expect(boxes[1].textFrame.textRange.font.size).toBe(20);
  });
});
