import type { ChatMessage } from './types.ts';
import { truncateForModel } from './email.ts';
import {
  MAX_DOC_CHARS,
  buildDocumentSystemPrompt,
  documentSystemMessage,
} from './document.ts';

/** 从 Word 读取到的上下文快照 */
export interface WordContext {
  /** 当前选中的文字；没有选中内容时为空字符串 */
  selectionText: string;
  /** 文档全文纯文本 */
  fullText: string;
}

/**
 * 把 Word 上下文整理成给模型看的文本块。
 * 全文超过 maxChars 时截断并附上说明，避免挤占模型上下文。
 */
export function formatWordContextBlock(ctx: WordContext, maxChars = MAX_DOC_CHARS): string {
  const lines: string[] = [];
  const selection = ctx.selectionText.trim();
  if (selection) {
    lines.push(`当前选区（${selection.length} 字）：`, selection);
  }
  const full = truncateForModel(ctx.fullText, maxChars);
  lines.push('文档全文：', full.text || '（空）');
  if (full.truncated) {
    lines.push(`[文档过长，已截断：显示前 ${maxChars} 字，原文共 ${full.originalLength} 字]`);
  }
  return lines.join('\n');
}

/** 普通对话的系统提示词：附上当前文档内容（有的话） */
export function buildWordSystemPrompt(ctx: WordContext | null): string {
  return buildDocumentSystemPrompt('Word', ctx ? formatWordContextBlock(ctx) : undefined);
}

/** 「总结文档」提示词：概要、关键要点、待办 */
export function buildWordSummaryMessages(ctx: WordContext): ChatMessage[] {
  const instruction = [
    '请总结下面这份 Word 文档，用简体中文，严格按以下 Markdown 结构输出（没有内容的项写“无”）：',
    '',
    '## 概要',
    '<用两三句话概括文档主题和核心结论>',
    '',
    '## 关键要点',
    '- <要点>',
    '',
    '## 待办',
    '- [ ] <事项（负责人/截止时间，如文档中提到）>',
    '',
    '要求：只依据文档内容，不得编造；优先总结核心内容，不要逐句复述。',
    '',
    '文档内容：',
    formatWordContextBlock(ctx),
  ].join('\n');
  return [documentSystemMessage('Word'), { role: 'user', content: instruction }];
}

/**
 * 「起草并插入」提示词：按用户要求生成可直接插入 Word 的纯文本正文。
 * 可选传入现有文档内容，让模型参考文档语气（只截取前 2000 字）。
 */
export function buildWordDraftInsertMessages(
  instruction: string,
  ctx?: WordContext | null,
): ChatMessage[] {
  const lines = [
    '请根据下面的要求起草一段适合插入 Word 文档的中文正文。',
    '要求：只输出要插入的正文本身，不要输出解释、标题说明、Markdown 标记或代码块；语言风格尽量与现有文档一致。',
    '如果要求里包含分点内容，使用普通换行与序号（如 1. 2. 3.），不要使用 Markdown 列表符号。',
  ];
  if (ctx && ctx.fullText.trim()) {
    const full = truncateForModel(ctx.fullText, 2000);
    lines.push('', '现有文档内容（仅用于参考语气与上下文，不要复述）：', full.text);
  }
  lines.push('', `我的要求：${instruction.trim()}`);
  return [documentSystemMessage('Word'), { role: 'user', content: lines.join('\n') }];
}
