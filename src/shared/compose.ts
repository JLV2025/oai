import type { ChatMessage } from './types.ts';
import { BASE_SYSTEM_PROMPT, DEFAULT_MAX_BODY_CHARS } from './email.ts';

/** 撰写模式全文编辑的最大字数；超过时提示用户改用选区，避免输出被模型截断 */
export const MAX_EDIT_CHARS = DEFAULT_MAX_BODY_CHARS;

/** 撰写模式下从当前邮件读取到的上下文 */
export interface ComposeContext {
  /** 邮件主题 */
  subject: string;
  /** 纯文本正文 */
  body: string;
  /** 收件人 */
  to: string[];
  /** 抄送 */
  cc: string[];
  /** 当前选中的正文文字；没有选区或选中的是主题时为空字符串 */
  selectedText: string;
}

/** 对正文的编辑动作 */
export type EditAction =
  | 'polish'
  | 'proofread'
  | 'moreFormal'
  | 'moreCasual'
  | 'rewrite'
  | 'expand'
  | 'shorten'
  | 'translate';

/** 编辑动作对应的中文名称（界面按钮与提示词共用；对象键顺序即界面按钮顺序） */
export const EDIT_ACTION_LABELS: Record<EditAction, string> = {
  polish: '润色',
  proofread: '校对',
  moreFormal: '更正式',
  moreCasual: '更口语',
  rewrite: '改写',
  expand: '扩写',
  shorten: '缩短',
  translate: '翻译',
};

/** 各编辑动作的提示词说明 */
const EDIT_INSTRUCTIONS: Record<EditAction, string> = {
  polish: '请润色下面的邮件文字：修正不通顺或口语化的表达，使语言更准确、专业，保持原意与原有语言。',
  proofread:
    '请校对下面的邮件文字：只修正错别字、标点符号、语法错误和明显病句，不改变原意、语气和格式；没有错误就原样返回。',
  moreFormal: '请把下面的邮件文字改得更正式、专业：措辞规范礼貌，保持原意与原有语言。',
  moreCasual: '请把下面的邮件文字改得更口语、自然：像同事间日常沟通，简洁友好，保持原意与原有语言。',
  rewrite: '请改写下面的邮件文字：换一种更清晰、更有条理的说法，保持原意与原有语言。',
  expand: '请扩写下面的邮件文字：补充必要的细节与说明，使内容更完整，保持原有语言。',
  shorten: '请缩短下面的邮件文字：保留关键信息，去除冗余，使表达更精炼，保持原有语言。',
  translate:
    '请翻译下面的邮件文字：如果原文主要是中文就翻译成英文，否则翻译成简体中文，只输出译文。',
};

/** 构造基础对话消息（system 角色） */
function systemMessage(): ChatMessage {
  return { role: 'system', content: BASE_SYSTEM_PROMPT };
}

/**
 * 起草邮件的提示词：要求模型严格按“主题：/正文：”格式输出，
 * 便于前端用 parseDraftResponse 解析成主题和正文分别填写。
 */
export function buildDraftMessages(instruction: string): ChatMessage[] {
  return [
    systemMessage(),
    {
      role: 'user',
      content: [
        '请根据下面的要求起草一封邮件，使用简体中文。',
        '严格按以下格式输出，不要输出任何解释、Markdown 加粗或代码块：',
        '主题：<邮件主题>',
        '正文：',
        '<邮件正文>',
        '',
        `我的要求：${instruction}`,
      ].join('\n'),
    },
  ];
}

/**
 * 解析模型返回的“主题：/正文：”格式文本。
 * 兼容代码块围栏与 Markdown 加粗；缺少主题或正文标记时返回 null。
 */
export function parseDraftResponse(raw: string): { subject: string; body: string } | null {
  const cleaned = raw.replace(/```[a-zA-Z]*/g, '').replace(/\*\*/g, '');
  const lines = cleaned.split(/\r?\n/);
  let subject: string | null = null;
  let bodyStartLine = -1;
  let bodyFirstLine = '';

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    if (subject === null) {
      const m = line.match(/^\s*(?:主题|Subject)\s*[:：]\s*(.*)$/);
      if (m) {
        subject = m[1].trim();
        continue;
      }
    }
    const b = line.match(/^\s*(?:正文|Body)\s*[:：]\s*(.*)$/);
    if (b) {
      bodyStartLine = i;
      bodyFirstLine = b[1];
      break;
    }
  }

  if (subject === null || bodyStartLine === -1) return null;
  const body = [bodyFirstLine, ...lines.slice(bodyStartLine + 1)].join('\n').trim();
  if (!body) return null;
  return { subject, body };
}

/**
 * 获取某个编辑动作的提示词说明。
 * textKind 用于替换默认的“邮件文字”，例如 Word 传“文档文字”、PowerPoint 传“幻灯片文字”。
 */
export function getEditInstruction(action: EditAction, textKind = '邮件文字'): string {
  return EDIT_INSTRUCTIONS[action].split('邮件文字').join(textKind);
}

/**
 * 编辑类动作（润色/校对/更正式/更口语/改写/扩写/缩短/翻译）的提示词。
 * 要求模型只输出修改后的正文，便于前端 cleanEditResponse 后预览与写回。
 * textKind 默认“邮件文字”（保持 Outlook 原有提示词不变），其他宿主可传入对应说法。
 */
export function buildEditMessages(
  action: EditAction,
  text: string,
  extraInstruction?: string,
  textKind = '邮件文字',
): ChatMessage[] {
  const lines = [
    getEditInstruction(action, textKind),
    '要求：只输出修改后的文字正文，不要输出解释、前后缀或代码块。',
  ];
  const extra = extraInstruction?.trim();
  if (extra) {
    lines.push(`我的额外要求：${extra}`);
  }
  lines.push('', '需要处理的文字：', text);
  return [systemMessage(), { role: 'user', content: lines.join('\n') }];
}

/** 清理模型返回的编辑结果：去掉整体的代码块围栏并裁剪首尾空白 */
export function cleanEditResponse(raw: string): string {
  let text = raw.trim();
  const fence = text.match(/^```[a-zA-Z]*\s*\n?([\s\S]*?)\n?```$/);
  if (fence) text = fence[1];
  return text.trim();
}
