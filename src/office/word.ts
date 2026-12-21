import type { WordContext } from '../shared/word.ts';

/** 确认处于 Word 环境并返回 Word 全局命名空间 */
function requireWord(): typeof Word {
  if (typeof Word === 'undefined') {
    throw new Error('当前不在 Word 环境中');
  }
  return Word;
}

/**
 * 读取当前 Word 文档的选区文字与全文纯文本。
 * 全文读取用于总结与文档问答；长文档由上层按字符数截断并提示。
 */
export async function readWordContext(): Promise<WordContext> {
  const W = requireWord();
  return W.run(async (context) => {
    const selection = context.document.getSelection();
    selection.load('text');
    const body = context.document.body;
    body.load('text');
    await context.sync();
    return {
      selectionText: selection.text ?? '',
      fullText: body.text ?? '',
    };
  });
}

/** 用新文本替换当前选中的文字（通常是用户选中的段落） */
export async function replaceWordSelection(text: string): Promise<void> {
  const W = requireWord();
  await W.run(async (context) => {
    const selection = context.document.getSelection();
    selection.insertText(text, W.InsertLocation.replace);
    await context.sync();
  });
}

/** 用新文本替换整篇文档的正文（仅在未选中任何文字时使用，调用前应已限制长度） */
export async function replaceWordBody(text: string): Promise<void> {
  const W = requireWord();
  await W.run(async (context) => {
    context.document.body.insertText(text, W.InsertLocation.replace);
    await context.sync();
  });
}

/**
 * 在光标处插入文本。
 * 没有选中内容时用 replace 即在光标处插入；有选中内容时插到选区之后，不破坏选中文字。
 */
export async function insertWordTextAtCursor(text: string): Promise<void> {
  const W = requireWord();
  await W.run(async (context) => {
    const selection = context.document.getSelection();
    selection.load('text');
    await context.sync();
    const hasSelection = Boolean((selection.text ?? '').trim());
    const location = hasSelection ? W.InsertLocation.after : W.InsertLocation.replace;
    selection.insertText(text, location);
    await context.sync();
  });
}
