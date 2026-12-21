import { describe, it, expect, vi, afterEach } from 'vitest';
import {
  formatWordContextBlock,
  buildWordSummaryMessages,
  buildWordDraftInsertMessages,
  buildWordSystemPrompt,
} from '../src/shared/word.ts';
import {
  readWordContext,
  replaceWordSelection,
  replaceWordBody,
  insertWordTextAtCursor,
} from '../src/office/word.ts';

describe('Word 共享提示词与上下文格式化', () => {
  it('formatWordContextBlock 包含选区与全文，并在全文过长时截断提示', () => {
    const block = formatWordContextBlock(
      { selectionText: '选中段落', fullText: '这是很长的文档正文内容' },
      6,
    );
    expect(block).toContain('当前选区（4 字）');
    expect(block).toContain('选中段落');
    expect(block).toContain('这是很长的');
    expect(block).toContain('已截断');
    expect(block).not.toContain('文档正文内容');
  });

  it('总结文档提示词要求“概要 / 关键要点 / 待办”并附上文档内容', () => {
    const messages = buildWordSummaryMessages({
      selectionText: '',
      fullText: '会议决定下周上线新版本。',
    });
    expect(messages[0].content).toContain('Word');
    expect(messages[0].content).not.toContain('Outlook');
    expect(messages[1].content).toContain('## 概要');
    expect(messages[1].content).toContain('## 关键要点');
    expect(messages[1].content).toContain('## 待办');
    expect(messages[1].content).toContain('会议决定下周上线新版本。');
  });

  it('起草并插入提示词要求只输出正文并参考现有文档语气', () => {
    const messages = buildWordDraftInsertMessages('补一段项目风险说明', {
      selectionText: '',
      fullText: '现有文档开头。',
    });
    expect(messages[1].content).toContain('补一段项目风险说明');
    expect(messages[1].content).toContain('只输出');
    expect(messages[1].content).toContain('现有文档内容');
    expect(messages[1].content).toContain('现有文档开头。');
  });

  it('buildWordSystemPrompt 附带当前文档内容，空上下文时只返回基础提示', () => {
   expect(buildWordSystemPrompt({ selectionText: '选区', fullText: '全文内容' })).toContain('全文内容');
    expect(buildWordSystemPrompt(null)).toContain('Microsoft Word');
  });
});

/** 构造模拟的 Word 全局对象：记录 insertText 调用与写入位置 */
function createFakeWord(initial: { selection?: string; body?: string } = {}) {
  const calls = {
    insert: [] as Array<{ target: 'selection' | 'body'; text: string; location: string }>,
  };
  let selectionText = initial.selection ?? '';
  let bodyText = initial.body ?? '';

  const context = {
    document: {
      getSelection() {
        const range = {
          text: selectionText,
          load() {},
          insertText(text: string, location: string) {
            calls.insert.push({ target: 'selection', text, location });
            if (location === 'Replace') selectionText = text;
            return range;
          },
        };
        return range;
      },
      body: {
        text: bodyText,
        load() {},
        insertText(text: string, location: string) {
          calls.insert.push({ target: 'body', text, location });
          if (location === 'Replace') bodyText = text;
          return context.document.body;
        },
      },
    },
    async sync() {},
  };
  return {
    calls,
    word: {
      InsertLocation: {
        replace: 'Replace',
        after: 'After',
        before: 'Before',
        start: 'Start',
        end: 'End',
      },
      async run<T>(callback: (ctx: typeof context) => Promise<T>): Promise<T> {
        return callback(context);
      },
    },
  };
}

describe('Word 适配层', () => {
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it('不在 Word 环境时给出中文错误', async () => {
    await expect(readWordContext()).rejects.toThrow('当前不在 Word 环境中');
  });

  it('readWordContext 读取选区文字与全文', async () => {
    vi.stubGlobal('Word', createFakeWord({ selection: '选中文字', body: '整篇文档' }).word);
    expect(await readWordContext()).toEqual({ selectionText: '选中文字', fullText: '整篇文档' });
  });

  it('replaceWordSelection 用 Replace 替换选区，replaceWordBody 替换全文', async () => {
    const fake = createFakeWord({ selection: '旧选区', body: '旧全文' });
    vi.stubGlobal('Word', fake.word);
    await replaceWordSelection('新选区');
    await replaceWordBody('新全文');
    expect(fake.calls.insert).toEqual([
      { target: 'selection', text: '新选区', location: 'Replace' },
      { target: 'body', text: '新全文', location: 'Replace' },
    ]);
  });

  it('insertWordTextAtCursor 无选区时在光标处插入，有选区时插到选区之后', async () => {
    const noSelection = createFakeWord({ selection: '' });
    vi.stubGlobal('Word', noSelection.word);
    await insertWordTextAtCursor('插入内容');
    expect(noSelection.calls.insert).toEqual([
      { target: 'selection', text: '插入内容', location: 'Replace' },
    ]);

    const withSelection = createFakeWord({ selection: '已选中' });
    vi.stubGlobal('Word', withSelection.word);
    await insertWordTextAtCursor('插入内容');
    expect(withSelection.calls.insert).toEqual([
      { target: 'selection', text: '插入内容', location: 'After' },
    ]);
  });
});
