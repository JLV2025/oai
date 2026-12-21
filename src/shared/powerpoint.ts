import type { ChatMessage } from './types.ts';
import { truncateForModel } from './email.ts';
import { buildEditMessages, cleanEditResponse, getEditInstruction, type EditAction } from './compose.ts';
import { buildDocumentSystemPrompt, documentSystemMessage } from './document.ts';

/** 幻灯片上的一个可编辑文本形状 */
export interface PptTextShape {
  /** 形状在所属幻灯片形状集合中的索引 */
  shapeIndex: number;
  /** 形状唯一 id（写回时按 id 匹配，避免页内形状顺序变化） */
  shapeId: string;
  /** 形状名称（如“标题 1”） */
  name: string;
  /** 形状内的纯文本 */
  text: string;
}

/** 从 PowerPoint 读取到的当前幻灯片上下文快照 */
export interface PowerPointContext {
  /** 当前幻灯片页序号（从 0 开始） */
  slideIndex: number;
  /** 演示文稿总页数 */
  slideCount: number;
  /** 当前幻灯片上所有非空文本形状 */
  shapes: PptTextShape[];
  /** 用户当前选中的形状 id 列表（可能为空） */
  selectedShapeIds: string[];
}

/** 整份演示文稿的文本快照（用于总结整个 PPT） */
export interface PresentationText {
  slideCount: number;
  slides: Array<{ slideIndex: number; shapes: PptTextShape[] }>;
}

/** 新幻灯片的内容结构 */
export interface NewSlideContent {
  title: string;
  bullets: string[];
}

/** 把文本形状列表格式化成带【文本框N】标记与名称的文本块（编辑/总结提示词共用） */
export function formatShapeList(shapes: PptTextShape[]): string {
  return shapes
    .map((shape, i) => `【文本框${i + 1}】（${shape.name || '未命名'}）\n${shape.text}`)
    .join('\n\n');
}

/** 当前幻灯片的上下文文本块（页序号、总页数与各文本框内容） */
export function formatPptContextBlock(ctx: PowerPointContext): string {
  const lines = [`第 ${ctx.slideIndex + 1} 页（共 ${ctx.slideCount} 页）`];
  if (ctx.shapes.length === 0) {
    lines.push('当前幻灯片没有可读的文本内容。');
  } else {
    lines.push(formatShapeList(ctx.shapes));
  }
  return lines.join('\n');
}

/** 普通对话的系统提示词：附上当前幻灯片文字（有的话） */
export function buildPptSystemPrompt(ctx: PowerPointContext | null): string {
  return buildDocumentSystemPrompt('PowerPoint', ctx ? formatPptContextBlock(ctx) : undefined);
}

/**
 * 决定编辑动作作用于哪些文本形状：
 * 用户选中了形状时只处理选中的形状（若选中的都不是文本形状则返回空数组，由界面提示）；
 * 没有选中任何形状时处理当前页全部文本形状。
 */
export function selectPptEditTargets(ctx: PowerPointContext): PptTextShape[] {
  if (ctx.selectedShapeIds.length > 0) {
    return ctx.shapes.filter((shape) => ctx.selectedShapeIds.includes(shape.shapeId));
  }
  return ctx.shapes;
}

/**
 * 幻灯片文本编辑提示词。
 * 只有一个文本框时复用通用编辑提示词；多个文本框时要求模型按【文本框N】分段输出，
 * 以便 parsePptShapeEdits 解析后分别写回各个文本框。
 */
export function buildPptEditMessages(
  action: EditAction,
  shapes: PptTextShape[],
  extraInstruction?: string,
): ChatMessage[] {
  if (shapes.length === 1) {
    return buildEditMessages(action, shapes[0].text, extraInstruction, '幻灯片文字');
  }
  const lines = [
    getEditInstruction(action, '幻灯片中的每个文本框文字'),
    '注意：幻灯片上有多个文本框，请分别修改每个文本框，保持每个文本框的用途、数量与顺序不变，不要合并或拆分文本框。',
    '严格按以下格式输出全部修改后的文本框，不要输出解释、前言或代码块：',
    '【文本框1】',
    '<修改后的文本>',
    '【文本框2】',
    '<修改后的文本>',
    '……（直到最后一个文本框）',
  ];
  if (extraInstruction?.trim()) {
    lines.push(`我的额外要求：${extraInstruction.trim()}`);
  }
  lines.push('', '需要处理的文本框：', formatShapeList(shapes));
  return [documentSystemMessage('PowerPoint'), { role: 'user', content: lines.join('\n') }];
}

/**
 * 解析多文本框编辑结果：按【文本框N】分段，兼容 [] 写法、Markdown 加粗与代码块围栏。
 * 单文本框直接按纯文本清理。编号缺失、重复、数量不符或内容为空时返回 null。
 */
export function parsePptShapeEdits(raw: string, expectedCount: number): string[] | null {
  if (expectedCount === 1) {
    const text = cleanEditResponse(raw);
    return text ? [text] : null;
  }
  let cleaned = raw.trim();
  const fence = cleaned.match(/^```[a-zA-Z]*\s*\n?([\s\S]*?)\n?```$/);
  if (fence) cleaned = fence[1];
  cleaned = cleaned.replace(/\*\*/g, '');
  // 兼容模型偶尔写成 [文本框1] 或 【文本框1】： 的标题行
  const normalized = cleaned.replace(
    /^\s*[\[【]\s*文本框\s*(\d+)\s*[\]】]\s*[:：]?\s*$/gm,
    '【文本框$1】',
  );
  const matches = [...normalized.matchAll(/【文本框(\d+)】/g)];
  if (matches.length !== expectedCount) return null;

  const results: string[] = new Array<string>(expectedCount).fill('');
  for (let i = 0; i < matches.length; i++) {
    const match = matches[i];
    const num = Number(match[1]);
    if (!Number.isInteger(num) || num < 1 || num > expectedCount) return null;
    if (results[num - 1] !== '') return null; // 重复编号
    const start = (match.index ?? 0) + match[0].length;
    const end = i + 1 < matches.length ? (matches[i + 1].index ?? normalized.length) : normalized.length;
    results[num - 1] = normalized.slice(start, end).trim();
  }
  return results.every((text) => text.length > 0) ? results : null;
}

/** 「生成新幻灯片」提示词：按用户要求生成标题与 3-5 条要点 */
export function buildPptNewSlideMessages(
  instruction: string,
  ctx?: PowerPointContext | null,
): ChatMessage[] {
  const lines = [
    '请根据下面的要求设计一页新的 PowerPoint 幻灯片，使用简体中文。',
    '严格按以下格式输出，不要输出解释、Markdown 加粗或代码块：',
    '标题：<幻灯片标题>',
    '要点：',
    '- <要点 1>',
    '- <要点 2>',
    '- <3 至 5 条，每条简洁>',
  ];
  if (ctx && ctx.shapes.length > 0) {
    const content = truncateForModel(formatShapeList(ctx.shapes), 1500);
    lines.push('', '参考当前幻灯片的内容与风格（不要照抄）：', content.text);
  }
  lines.push('', `我的要求：${instruction.trim()}`);
  return [documentSystemMessage('PowerPoint'), { role: 'user', content: lines.join('\n') }];
}

/** 去掉列表符号（-、*、•、1.、1、、(1) 等） */
function stripBullet(line: string): string {
  return line.replace(/^\s*(?:[-*•·]|\d+[.、)）]|[（(]\d+[)）])\s*/, '').trim();
}

/**
 * 解析“标题：/要点：”格式的新幻灯片内容。
 * 兼容代码块围栏、Markdown 加粗、多种列表符号；缺标题或没有要点时返回 null。
 */
export function parsePptNewSlideResponse(raw: string): NewSlideContent | null {
  const cleaned = raw.replace(/```[a-zA-Z]*/g, '').replace(/\*\*/g, '');
  const lines = cleaned.split(/\r?\n/);
  let title: string | null = null;
  const bullets: string[] = [];
  let inBullets = false;

  for (const line of lines) {
    if (title === null) {
      const m = line.match(/^\s*(?:标题|Title)\s*[:：]\s*(.*)$/i);
      if (m && m[1].trim()) {
        title = m[1].trim();
        continue;
      }
    }
    const header = line.match(/^\s*(?:要点|Bullets|内容)\s*[:：]\s*(.*)$/i);
    if (header) {
      inBullets = true;
      const rest = stripBullet(header[1]);
      if (rest) bullets.push(rest);
      continue;
    }
    if (/^\s*(?:要点|Bullets)\s*[:：]?\s*$/i.test(line)) {
      inBullets = true;
      continue;
    }
    const trimmed = line.trim();
    if (!trimmed) continue;
    // 有标题后，以列表符号开头的行即使缺少“要点：”也视为要点
    if (title !== null && (inBullets || /^\s*(?:[-*•·]|\d+[.、)）])/.test(trimmed))) {
      inBullets = true;
      const stripped = stripBullet(trimmed);
      if (stripped) bullets.push(stripped);
    }
  }
  if (!title || bullets.length === 0) return null;
  return { title, bullets };
}

/** 「总结当前页」提示词 */
export function buildPptSummarizeSlideMessages(ctx: PowerPointContext): ChatMessage[] {
  const instruction = [
    `请总结当前这一页幻灯片（第 ${ctx.slideIndex + 1} 页，共 ${ctx.slideCount} 页）的内容，用简体中文，按以下要点输出：`,
    '- 一句话概括主题；',
    '- 3-5 条关键信息；',
    '- 如需补充或可改进之处（可选，简短）。',
    '要求：只依据给出的幻灯片文字，不得编造。',
    '',
    '幻灯片文字：',
    formatShapeList(ctx.shapes),
  ].join('\n');
  return [documentSystemMessage('PowerPoint'), { role: 'user', content: instruction }];
}

/** 「总结演示文稿」提示词：汇总整份 PPT 各页文字（超长截断并说明） */
export function buildPptSummarizeDeckMessages(deck: PresentationText): ChatMessage[] {
  const raw = deck.slides
    .map((slide) => {
      const shapeText = formatShapeList(slide.shapes);
      return `第 ${slide.slideIndex + 1} 页：\n${shapeText || '（本页无文字）'}`;
    })
    .join('\n\n');
  const truncated = truncateForModel(raw, 12000);
  const lines = [
    `请总结下面这份演示文稿（共 ${deck.slideCount} 页），用简体中文，按以下 Markdown 结构输出：`,
    '## 总体概要',
    '<两三句话概括主题与结论>',
    '## 各页要点',
    '- 第 N 页：<该页要点>',
    '## 关键信息与待确认',
    '- <重要数字、结论或需要补充确认的内容>',
    '要求：只依据幻灯片文字，不得编造；如内容被截断请在回答中说明。',
    '',
    '演示文稿文字：',
    truncated.text || '（空）',
  ];
  if (truncated.truncated) {
    lines.push(
      `[内容过长，已截断：显示前 12000 字，原文共 ${truncated.originalLength} 字]`,
    );
  }
  return [documentSystemMessage('PowerPoint'), { role: 'user', content: lines.join('\n') }];
}
