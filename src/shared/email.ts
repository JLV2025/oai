import type { ChatMessage } from './types.ts';
import { analyzeEmailStyle, type ReplyLanguage, type StyleAnalysis } from './style.ts';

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
  /** 邮件创建时间（ISO 字符串，可选） */
  date?: string;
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

/** 引用历史中拆分出来的一封旧邮件 */
export interface QuotedSegment {
  /** 尽量从引用头/正文中提取的日期 */
  dateHint?: string;
  /** 引用头中的发件人（如有） */
  fromHint?: string;
  /** 引用头中的主题（如有） */
  subjectHint?: string;
  /** 该段正文 */
  body: string;
}

/** 拆分当前正文与引用历史的结果 */
export interface SplitQuotedResult {
  /** 当前（最新）这封邮件的正文 */
  current: string;
  /** 引用历史（通常按越靠前越新的顺序） */
  quoted: QuotedSegment[];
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
 * 从一段文字中提取第一种能识别的日期，并尽量规范成 YYYY-MM-DD（英文日期保留原样）。
 * 解析不到返回 undefined。
 */
export function normalizeDateText(value: string): string | undefined {
  const cjkNumeric = value.match(/(\d{4})\s*[年/\-.]\s*(\d{1,2})\s*[月/\-.]\s*(\d{1,2})\s*日?/);
  if (cjkNumeric) {
    return `${cjkNumeric[1]}-${cjkNumeric[2].padStart(2, '0')}-${cjkNumeric[3].padStart(2, '0')}`;
  }
  const enMonthFirst = value.match(/([A-Z][a-z]{2,8}\.?\s+\d{1,2},\s*\d{4})/);
  if (enMonthFirst) return enMonthFirst[1];
  const enDayFirst = value.match(/(\d{1,2}\s+[A-Z][a-z]{2,8}\.?\s+\d{4})/);
  if (enDayFirst) return enDayFirst[1];
  return undefined;
}

/** 邮件头的一行：From/Sent/Date/To/Cc/Subject 及其常见中文写法 */
const HEADER_LINE =
  /^\s*(From|发件人|Sent|发送时间|Date|日期|To|收件人|Cc|抄送|Subject|主题)\s*[:：]\s*(.*)$/i;

/** 新的一封（引用）邮件开始的标志：原文分隔线，或“在…写道：/On … wrote:” */
const QUOTE_SEPARATOR =
  /^\s*(-{2,}\s*(?:Original Message|原始邮件|Forwarded message)\s*-{2,}|在\s*.+?\s*写道[:：]\s*$|On\s+.+\s+wrote[:：]?\s*$)/i;

/** 判断从 lines[i] 开始是否是一块邮件头（From/发件人 后几行内出现 Sent/发送时间 等） */
function isMailHeaderBlockStart(lines: string[], i: number): boolean {
  if (!/^\s*(From|发件人)\s*[:：]/i.test(lines[i])) return false;
  for (let j = i + 1; j < Math.min(lines.length, i + 5); j++) {
    if (/^\s*(Sent|发送时间|Date|日期|To|收件人|Subject|主题)\s*[:：]/i.test(lines[j])) return true;
    if (lines[j].trim() === '') break;
  }
  return false;
}

/**
 * 把邮件正文拆成“当前内容 + 引用历史段落”，并尽量解析每段的日期/发件人/主题。
 * 支持中文 Outlook（发件人/发送时间/主题）、英文 Outlook（From:/Sent:/Subject:）、
 * “在…写道：”、“On … wrote:” 以及 Original Message 分隔线等常见格式。
 */
export function splitQuotedSegments(text: string): SplitQuotedResult {
  interface Part {
    bodyLines: string[];
    dateHint?: string;
    fromHint?: string;
    subjectHint?: string;
  }
  const lines = text.split(/\r?\n/);
  const parts: Part[] = [{ bodyLines: [] }];
  let current = parts[0];

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];

    if (isMailHeaderBlockStart(lines, i)) {
      // 当前段已有正文时，说明遇到了新引用的邮件头，另起一段
      if (current.bodyLines.some((l) => l.trim() !== '')) {
        current = { bodyLines: [] };
        parts.push(current);
      }
      let j = i;
      while (j < lines.length && j - i < 8) {
        const m = lines[j].match(HEADER_LINE);
        if (!m) break;
        const key = m[1].toLowerCase();
        const value = m[2].trim();
        if ((key === 'from' || key === '发件人') && !current.fromHint) {
          current.fromHint = value;
        } else if (
          (key === 'sent' || key === '发送时间' || key === 'date' || key === '日期') &&
          !current.dateHint &&
          value
        ) {
          current.dateHint = normalizeDateText(value) ?? value;
        } else if ((key === 'subject' || key === '主题') && !current.subjectHint) {
          current.subjectHint = value;
        }
        j++;
      }
      // 跳过头块与正文之间的空行
      while (j < lines.length && lines[j].trim() === '') j++;
      i = j - 1;
      continue;
    }

    if (QUOTE_SEPARATOR.test(line)) {
      if (current.bodyLines.some((l) => l.trim() !== '')) {
        current = { bodyLines: [] };
        parts.push(current);
      }
      const hint = normalizeDateText(line);
      if (hint && !current.dateHint) current.dateHint = hint;
      const cnFrom = line.match(/在.+?[，,]\s*(.+?)\s*写道/);
      if (cnFrom && !current.fromHint) current.fromHint = cnFrom[1].trim();
      const enFrom = line.match(/^On\s+.+?,\s*(.+?)\s+wrote:/i);
      if (enFrom && !current.fromHint) current.fromHint = enFrom[1].trim();
      while (i + 1 < lines.length && lines[i + 1].trim() === '') i++;
      continue;
    }

    current.bodyLines.push(line);
  }

  const buildSegment = (part: Part): QuotedSegment => {
    const seg: QuotedSegment = { body: part.bodyLines.join('\n').trim() };
    if (part.dateHint) seg.dateHint = part.dateHint;
    if (part.fromHint) seg.fromHint = part.fromHint;
    if (part.subjectHint) seg.subjectHint = part.subjectHint;
    return seg;
  };

  const currentText = (parts[0]?.bodyLines ?? []).join('\n').trim();
  const quoted = parts
    .slice(1)
    .map(buildSegment)
    .filter((seg) => seg.body || seg.dateHint || seg.fromHint || seg.subjectHint);

  return { current: currentText, quoted };
}

/**
 * 去掉邮件里常见的引用历史，只保留当前正文：
 * - `>` 开头的引用行；
 * - “-----Original Message----- / 原始邮件” 分隔线及之后的内容；
 * - “在……写道：” / “On ... wrote:” / “发件人：” / 英文 From:/Sent:/Subject: 邮件头及其后的引用。
 */
export function stripQuotedHistory(text: string): string {
  const { current } = splitQuotedSegments(text);
  return current
    .split(/\r?\n/)
    .filter((line) => !/^\s*>/.test(line))
    .map((line) => line.replace(/\s+$/, ''))
    .join('\n')
    .trim();
}

/** 提取引用历史里能识别出的日期线索（去重；供总结与背景调查做时间锚点） */
export function extractQuotedDateHints(text: string): string[] {
  const { quoted } = splitQuotedSegments(text);
  const hints: string[] = [];
  for (const seg of quoted) {
    const hint = seg.dateHint ?? normalizeDateText(seg.body);
    if (hint && !hints.includes(hint)) hints.push(hint);
  }
  return hints;
}

/**
 * 把邮件上下文整理成给模型看的文本块；正文超长会截断并附上说明。
 */
export function formatEmailContextBlock(
  email: EmailContext,
  maxChars: number = DEFAULT_MAX_BODY_CHARS,
): string {
  const bodyResult = truncateForModel(email.body, maxChars);
  const lines = [`主题：${email.subject || '（无）'}`];
  if (email.date) lines.push(`日期：${email.date}`);
  lines.push(
    `发件人：${email.from || '（无）'}`,
    `收件人：${email.to.length > 0 ? email.to.join('；') : '（无）'}`,
  );
  if (email.cc.length > 0) {
    lines.push(`抄送：${email.cc.join('；')}`);
  }
  const dateHints = extractQuotedDateHints(email.body);
  if (dateHints.length > 0) {
    lines.push(`引用历史日期线索：${dateHints.join('；')}`);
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

/** 快捷动作「总结邮件」的提示词（含时间线、更正记录、待办与待查点） */
export function buildSummarizeMessages(email: EmailContext): ChatMessage[] {
  const instruction = [
    '请总结下面这封邮件，用简体中文，严格按以下 Markdown 结构输出（没有内容的项写“无”）：',
    '',
    '## 当前状态',
    '<用一两句话给出目前最新的结论或状态>',
    '',
    '## 时间线',
    '- <日期或“未注明时间”>｜<谁/来源>｜<事项或进展>',
    '（按日期从早到晚排列；只使用邮件中明确出现的日期，不得编造；没有日期就写“未注明时间”）',
    '',
    '## 变更与更正',
    '- 原说法（日期/来源）：… → 最新说法（日期/来源）：…（状态：已更正 / 待确认）',
    '（只列出确实存在前后变化或被更正过的信息；没有被更正的内容写“无”）',
    '',
    '## 待办',
    '- [ ] <事项（负责人/截止时间，如邮件中提到）>',
    '',
    '## 待查点',
    '1. 待核实：<需要向人确认或查历史邮件才能确定的客观问题> ｜ 依据：<邮件中的原句或日期> ｜ 关键词：<词1, 词2>',
    '（最多 5 条，按重要性排序；只列客观信息缺口、前后矛盾或需要核实的事项，不得臆测事实、不要评价个人；没有则写“无”）',
    '',
    '邮件内容：',
    formatEmailContextBlock(email),
  ].join('\n');
  return [systemMessage(), { role: 'user', content: instruction }];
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

/**
 * 快捷动作「生成回复」的提示词。
 * language 指定回复语言（中文 / 英文）；style 可传入预先检测好的风格，未传入时自动检测；
 * 提示词里包含“去 AI 味”的写作要求。
 */
export function buildReplyMessages(
  email: EmailContext,
  extraInstruction?: string,
  language: ReplyLanguage = 'zh',
  style?: StyleAnalysis,
): ChatMessage[] {
  const analysis = style ?? analyzeEmailStyle(email);
  const languageLine =
    language === 'en'
      ? '请用英文（English）撰写回复邮件正文，使用自然、地道的英文。'
      : '请用简体中文撰写回复邮件正文。';
  const toneLine =
    analysis.tone === 'formal'
      ? '风格判断：对方来信属于正式商务往来。请使用礼貌、正式、专业的语气，措辞得体。'
      : '风格判断：对方来信属于同事间日常讨论。请使用自然、口语化、简洁友好的语气，像真实同事之间的回复一样。';
  const scopeLine =
    analysis.scope === 'internal'
      ? '背景：内部同事往来。'
      : analysis.scope === 'external'
        ? '背景：对外商务往来。'
        : '';

  const lines = [
    '请以我的身份起草一封给发件人的回复邮件。',
    languageLine,
    toneLine,
    ...(scopeLine ? [scopeLine] : []),
    '去 AI 味要求：',
    '- 不要使用套话模板，例如“希望这封邮件能找到你”“感谢您抽出宝贵时间”“如有任何问题请随时联系我”；',
    '- 不要排比堆砌、不要过度使用形容词、不要用 emoji、不要用 Markdown（不要加粗、标题或编号列表）；',
    '- 直接回应对方提到的具体事项，不要复述原邮件；篇幅贴合对方来信的长度，不要过度扩写；',
    '- 使用纯文本，只输出回复正文，不要输出主题、解释或多余说明。',
  ];
  const extra = extraInstruction?.trim();
  if (extra) {
    lines.push(`我的额外要求：${extra}`);
  }
  lines.push('', '原邮件：', formatEmailContextBlock(email));
  return [systemMessage(), { role: 'user', content: lines.join('\n') }];
}

/** 快捷动作「翻译邮件」的提示词：中文译英文，其他语言译简体中文，只输出译文 */
export function buildTranslateEmailMessages(email: EmailContext): ChatMessage[] {
  return [
    systemMessage(),
    {
      role: 'user',
      content:
        '请翻译下面这封邮件：如果原邮件主要使用中文，就翻译成英文；否则翻译成简体中文。' +
        '只输出译文，不要解释，也不要输出原文。\n\n' +
        formatEmailContextBlock(email),
    },
  ];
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
