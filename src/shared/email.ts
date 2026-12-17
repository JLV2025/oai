import type { ChatMessage } from './types.ts';

/** 从当前邮件读取到的上下文快照 */
export interface EmailContext {
  /** read：阅读邮件；compose：撰写邮件 */
  mode: 'read' | 'compose';
  /** 邮件主题 */
  subject: string;
  /** 发件人（“显示名 <邮箱>”格式） */
  from: string;
  /** 收件人列表 */
  to: string[];
  /** 抄送列表 */
  cc: string[];
  /** 纯文本正文 */
  body: string;
}

/** 文本截断结果 */
export interface TruncateResult {
  /** 截断后的文本 */
  text: string;
  /** 是否发生了截断 */
  truncated: boolean;
  /** 原始文本长度（字符数） */
  originalLength: number;
}

/** 发给模型的正文默认最大字符数，避免邮件过长挤占上下文与费用 */
export const DEFAULT_MAX_BODY_CHARS = 6000;

/** 通用系统提示词（撰写模式的提示词也复用它） */
export const BASE_SYSTEM_PROMPT =
  '你是一个运行在用户本机 Outlook 里的中文办公 AI 助手。回答要准确、简洁、实用，默认使用简体中文。';

/** 把长文本截断到 maxChars 以内；超长时截断并在结果里标记 */
export function truncateForModel(text: string, maxChars: number): TruncateResult {
  const originalLength = text.length;
  if (originalLength <= maxChars) {
    return { text, truncated: false, originalLength };
  }
  return { text: text.slice(0, maxChars), truncated: true, originalLength };
}

/**
 * 去掉邮件里常见的引用历史：
 * - `>` 开头的引用行；
 * - “-----Original Message----- / 原始邮件” 分隔线及之后的内容；
 * - “在……写道：” / “On ... wrote:” / “发件人：” 这类回复头之后的内容。
 */
export function stripQuotedHistory(text: string): string {
  const separator =
    /^\s*(-{2,}\s*(?:Original Message|原始邮件)\s*-{2,}|在.+写道[:：]\s*$|On .+ wrote:\s*$|发件人[:：])/i;
  const kept: string[] = [];
  for (const line of text.split(/\r?\n/)) {
    if (separator.test(line)) break;
    if (/^\s*>/.test(line)) continue;
    kept.push(line.replace(/\s+$/, ''));
  }
  return kept.join('\n').trim();
}

/**
 * 把邮件上下文整理成给模型看的文本块；正文超长会截断并附上说明。
 */
export function formatEmailContextBlock(
  email: EmailContext,
  maxChars: number = DEFAULT_MAX_BODY_CHARS,
): string {
  const bodyResult = truncateForModel(email.body, maxChars);
  const lines = [
    `主题：${email.subject || '（无）'}`,
    `发件人：${email.from || '（无）'}`,
    `收件人：${email.to.length > 0 ? email.to.join('；') : '（无）'}`,
  ];
  if (email.cc.length > 0) {
    lines.push(`抄送：${email.cc.join('；')}`);
  }
  lines.push('正文：');
  lines.push(bodyResult.text || '（空）');
  if (bodyResult.truncated) {
    lines.push(
      `[正文过长，已截断：显示前 ${maxChars} 字，原文共 ${bodyResult.originalLength} 字]`,
    );
  }
  return lines.join('\n');
}

/** 系统提示词：有邮件上下文时附在通用提示词后面，供普通对话追问使用 */
export function buildSystemPrompt(email?: EmailContext): string {
  if (!email) return BASE_SYSTEM_PROMPT;
  return `${BASE_SYSTEM_PROMPT}\n\n当前邮件信息（供参考）：\n${formatEmailContextBlock(email)}`;
}

/** 构造基础对话消息（system 角色） */
function systemMessage(): ChatMessage {
  return { role: 'system', content: BASE_SYSTEM_PROMPT };
}

/** 快捷动作「总结邮件」的提示词 */
export function buildSummarizeMessages(email: EmailContext): ChatMessage[] {
  return [
    systemMessage(),
    {
      role: 'user',
      content:
        '请总结下面这封邮件，用简体中文，分点列出核心要点（不超过 5 条），最后用一句话说明需要我做什么（如有）。\n\n' +
        formatEmailContextBlock(email),
    },
  ];
}

/** 快捷动作「提取待办」的提示词 */
export function buildActionItemsMessages(email: EmailContext): ChatMessage[] {
  return [
    systemMessage(),
    {
      role: 'user',
      content:
        '请从下面这封邮件中提取待办事项，用简体中文，以“- [ ] 事项（负责人/截止时间，如邮件中提到）”的清单列出；' +
        '若没有待办，请明确说明“没有发现明确的待办事项”。\n\n' +
        formatEmailContextBlock(email),
    },
  ];
}

/** 快捷动作「生成回复」的提示词；extraInstruction 为用户可选的额外要求 */
export function buildReplyMessages(email: EmailContext, extraInstruction?: string): ChatMessage[] {
  const lines = [
    '请以我的身份起草一封给发件人的回复邮件。',
    '要求：只输出回复正文，不要输出主题、解释或多余说明；默认使用简体中文；语气礼貌、专业、简洁。',
  ];
  const extra = extraInstruction?.trim();
  if (extra) {
    lines.push(`我的额外要求：${extra}`);
  }
  lines.push('', '原邮件：', formatEmailContextBlock(email));
  return [systemMessage(), { role: 'user', content: lines.join('\n') }];
}

/** 把纯文本回复草稿转成可放入回复窗的简单 HTML（转义特殊字符 + 换行转 <br>） */
export function plainTextToHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;')
    .replace(/\r\n|\r|\n/g, '<br>');
}
