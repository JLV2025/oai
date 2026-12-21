import type { ChatMessage } from './types.ts';
import {
  BASE_SYSTEM_PROMPT,
  splitQuotedSegments,
  truncateForModel,
  type EmailContext,
} from './email.ts';

/** 背景调查引用的一封参考邮件 */
export interface BackgroundEmail {
  /** 日期（尽量为 YYYY-MM-DD 或 YYYY-MM-DD HH:mm；未知时可为“未注明时间”） */
  date: string;
  /** 发件人 */
  from: string;
  /** 主题 */
  subject: string;
  /** 纯文本正文 */
  body: string;
  /** 来源说明，例如“收件箱”“已发送”“当前邮件”“引用历史” */
  source?: string;
}

/** 从总结邮件里解析出来的待查点 */
export interface Checkpoint {
  /** 待核实的问题 */
  question: string;
  /** 邮件中的依据 */
  evidence: string;
  /** 建议用于背景调查检索的关键词 */
  keywords: string[];
}

/** 总结正文与待查点的拆分结果 */
export interface SummaryParseResult {
  /** 去掉“待查点”区块后的总结正文（供气泡展示） */
  summaryText: string;
  /** 解析出的待查点列表 */
  checkpoints: Checkpoint[];
}

/**
 * 解析总结邮件输出里的「## 待查点」区块：
 * 每行格式为：`1. 待核实：<问题> ｜ 依据：<依据> ｜ 关键词：<词1, 词2>`。
 * 没有该区块时原样返回全文；区块里写着“无”或无法解析时保留原文信息不丢失。
 */
export function splitSummaryAndCheckpoints(text: string): SummaryParseResult {
  const heading = /^\s{0,3}#{1,4}\s*待查点\s*$/m.exec(text);
  if (!heading) {
    return { summaryText: text.trim(), checkpoints: [] };
  }
  const before = text.slice(0, heading.index).trim();
  const after = text.slice(heading.index + heading[0].length);
  const checkpoints: Checkpoint[] = [];
  const linePattern =
    /^\s*(?:\d+[.、)）]|[-*•])\s*(?:待核实|待查)\s*[:：]\s*(.+?)\s*[｜|]\s*依据\s*[:：]\s*(.+?)\s*[｜|]\s*关键词\s*[:：]\s*(.+?)\s*$/;

  for (const rawLine of after.split(/\r?\n/)) {
    const line = rawLine.replace(/\*\*/g, '').trim();
    if (!line) continue;
    const m = line.match(linePattern);
    if (!m) continue;
    const keywords = m[3]
      .split(/[,，、;；]+/)
      .map((k) => k.trim())
      .filter(Boolean);
    checkpoints.push({
      question: m[1].trim(),
      evidence: m[2].trim(),
      keywords,
    });
  }

  if (checkpoints.length === 0) {
    const sectionText = after.replace(/\*\*/g, '').trim();
    // 如果区块里不是简单的“无”，把原文拼回去以免丢失信息
    if (sectionText && !/^无[。.]?$/.test(sectionText)) {
      return { summaryText: `${before}\n\n## 待查点\n${sectionText}`.trim(), checkpoints: [] };
    }
  }
  return { summaryText: before || text.trim(), checkpoints };
}

/**
 * 从当前邮件（含引用历史）构造零权限背景调查的参考邮件列表：
 * 第一封是当前正文，后面是把引用历史拆出的旧邮件。
 */
export function buildLocalBackgroundEmails(email: EmailContext): BackgroundEmail[] {
  const { current, quoted } = splitQuotedSegments(email.body);
  const list: BackgroundEmail[] = [];
  const currentBody = (current || email.body || '').trim();
  list.push({
    date: email.date || '未注明时间',
    from: email.from || '发件人未知',
    subject: email.subject || '（无主题）',
    body: currentBody || '（无正文）',
    source: '当前邮件',
  });

  for (const seg of quoted) {
    if (!seg.body.trim() && !seg.dateHint && !seg.fromHint) continue;
    list.push({
      date: seg.dateHint || '未注明时间',
      from: seg.fromHint || '引用邮件发件人未知',
      subject: seg.subjectHint || email.subject || '（无主题）',
      body: seg.body.trim() || '（无正文）',
      source: '引用历史',
    });
  }
  return list;
}

/** 从邮件主题生成背景调查的默认关键词（去掉 Re:/Fwd:/回复:/转发: 前缀） */
export function deriveDefaultKeywords(email: { subject: string; body: string }): string[] {
  const cleaned = email.subject.replace(/^((?:re|fw|fwd|回复|转发)\s*[:：]\s*)+/i, '').trim();
  if (cleaned) return [cleaned];
  const firstLine = email.body
    .split(/\r?\n/)
    .map((l) => l.trim())
    .find((l) => l.length > 0);
  if (firstLine) return [firstLine.slice(0, 30)];
  return [];
}

/** 背景调查提示词的输入参数 */
export interface BackgroundInput {
  /** 要重点核实的问题（来自待查点点击；可选） */
  focus?: string;
  /** 本次检索使用的关键词（可选） */
  keywords?: string[];
  /** 参考邮件列表 */
  emails: BackgroundEmail[];
  /** 参考邮件正文的总字符预算，默认 12000 */
  maxTotalChars?: number;
}

/**
 * 构造背景调查提示词：把选中的参考邮件按预算截断后交给模型，
 * 输出固定结构（结论 / 证据 / 建议下一步），并要求每条证据标明来源、不得编造。
 */
export function buildBackgroundMessages(input: BackgroundInput): ChatMessage[] {
  const budget = input.maxTotalChars ?? 12000;
  const perMailMax = Math.max(800, Math.floor(budget / Math.max(1, input.emails.length)));
  const blocks = input.emails.map((mail, index) => {
    const body = truncateForModel(mail.body, perMailMax);
    const lines = [
      `【参考邮件 ${index + 1}】`,
      `日期：${mail.date || '未注明时间'}`,
      `发件人：${mail.from || '未知'}`,
      `主题：${mail.subject || '（无主题）'}`,
    ];
    if (mail.source) lines.push(`来源：${mail.source}`);
    if (body.truncated) {
      lines.push(`正文（已截断，原文共 ${body.originalLength} 字）：`);
    } else {
      lines.push('正文：');
    }
    lines.push(body.text || '（空）');
    return lines.join('\n');
  });

  const focusLines: string[] = [];
  if (input.focus?.trim()) focusLines.push(`本次要重点核实的问题：${input.focus.trim()}`);
  if (input.keywords && input.keywords.length > 0) {
    focusLines.push(`检索关键词：${input.keywords.join('、')}`);
  }

  const content = [
    '请根据下面提供的参考邮件做一次“背景调查”，用简体中文，严格按以下 Markdown 结构输出：',
    '',
    '## 结论',
    '以“已澄清：…”“发现新信息：…”或“未找到相关依据：…”开头（可同时存在多条），说明问题当前的结论。',
    '',
    '## 证据',
    '- [日期 发件人：主题] 关键摘录或依据（只引用参考邮件中确实存在的内容，不得编造）',
    '',
    '## 建议下一步',
    '- 如果仍有不确定，写清需要向谁确认什么；没有则写“无”',
    '',
    ...(focusLines.length > 0 ? [focusLines.join('\n'), ''] : []),
    `参考邮件（共 ${input.emails.length} 封）：`,
    ...blocks,
  ].join('\n');

  return [{ role: 'system', content: BASE_SYSTEM_PROMPT }, { role: 'user', content }];
}
