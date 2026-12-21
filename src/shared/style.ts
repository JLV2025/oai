import type { EmailContext } from './email.ts';

/** 回复语言：简体中文 / 英文 */
export type ReplyLanguage = 'zh' | 'en';

/** 邮件语气：正式商务 / 同事间口语 */
export type EmailTone = 'formal' | 'casual';

/** 往来范围：内部往来 / 外部往来 / 无法判断 */
export type EmailScope = 'internal' | 'external' | 'unknown';

/** 对一封邮件的风格分析结果 */
export interface StyleAnalysis {
  /** 来信主要语言 */
  language: ReplyLanguage;
  /** 正式商务或同事间口语 */
  tone: EmailTone;
  /** 内部/外部往来 */
  scope: EmailScope;
  /** 给界面显示的一句话结论，例如“英文 · 正式商务 · 外部往来” */
  label: string;
  /** 命中的信号说明（便于测试与排查） */
  signals: string[];
}

/** 从“显示名 <邮箱>”或裸邮箱中提取小写邮箱地址；解析不到返回空字符串 */
export function extractEmailAddress(value: string): string {
  const wrapped = value.match(/<([^<>\s]+@[^<>\s]+)>/);
  if (wrapped) return wrapped[1].trim().toLowerCase();
  const bare = value.trim().toLowerCase();
  return /^[^@\s]+@[^@\s]+$/.test(bare) ? bare : '';
}

/** 取邮箱地址的域名部分（小写） */
function domainOf(address: string): string {
  const at = address.lastIndexOf('@');
  return at >= 0 ? address.slice(at + 1).trim().toLowerCase() : '';
}

/** 判断邮件主要语言：中文字符数达到拉丁字母数约 1/3 即判为中文邮件 */
function detectLanguage(text: string): { language: ReplyLanguage; signals: string[] } {
  const cjk = (text.match(/[\u4e00-\u9fff]/g) ?? []).length;
  const latin = (text.match(/[A-Za-z]/g) ?? []).length;
  if (cjk > 0 && cjk * 3 >= latin) {
    return { language: 'zh', signals: ['来信包含中文字符'] };
  }
  return { language: 'en', signals: ['来信以英文为主'] };
}

/** 英文正式/口语信号词 */
const FORMAL_EN =
  /\b(dear|sincerely|best regards|kind regards|regards|hereby|please find|attached|at your earliest convenience)\b/i;
const CASUAL_EN =
  /\b(hi|hey|hello|thanks|thank you|cheers|btw|asap|fyi|gonna|wanna|let'?s|we'?re|i'?m|can'?t|don'?t|won'?t)\b/i;

/** 中文正式/口语信号词 */
const FORMAL_ZH = /(尊敬的|此致|敬礼|特此|敬请|请查收|烦请|贵司|您)/;
const CASUAL_ZH = /(大家好|各位|辛苦了|谢谢大家|麻烦|收到|好的|咱们|我们这边|哈|啦|呀|吧)/g;

/** 判断往来范围：所有往来地址都在同一邮箱域 → 内部；出现其他域 → 外部；无法判断 → unknown */
function detectScope(
  email: Pick<EmailContext, 'from' | 'to' | 'cc'>,
  userEmail?: string,
): { scope: EmailScope; signals: string[] } {
  const userAddr = extractEmailAddress(userEmail ?? '');
  const userDomain = domainOf(userAddr);
  if (!userDomain) return { scope: 'unknown', signals: [] };

  const others = [email.from, ...email.to, ...email.cc]
    .map(extractEmailAddress)
    .filter(Boolean)
    .filter((addr) => addr !== userAddr);
  if (others.length === 0) return { scope: 'unknown', signals: [] };

  const hasExternal = others.some((addr) => domainOf(addr) !== userDomain);
  if (hasExternal) return { scope: 'external', signals: ['存在其他邮箱域的往来地址'] };
  return { scope: 'internal', signals: ['往来地址与当前用户同一邮箱域'] };
}

/**
 * 分析来信风格：语言、正式/口语、内部/外部往来。
 * 纯规则函数，不调用模型；结果用于界面提示与回复提示词。
 */
export function analyzeEmailStyle(
  email: Pick<EmailContext, 'subject' | 'body' | 'from' | 'to' | 'cc'>,
  userEmail?: string,
): StyleAnalysis {
  const text = `${email.subject}\n${email.body}`;
  const { language, signals } = detectLanguage(text);
  let formalScore = 0;
  let casualScore = 0;

  if (language === 'en') {
    if (FORMAL_EN.test(text)) {
      formalScore += 2;
      signals.push('英文正式用语');
    }
    if (CASUAL_EN.test(text)) {
      casualScore += 2;
      signals.push('英文口语/缩略表达');
    }
    if (/!/.test(text)) casualScore += 1;
  } else {
    if (FORMAL_ZH.test(text)) {
      formalScore += 2;
      signals.push('中文正式用语');
    }
    const casualHits = text.match(CASUAL_ZH)?.length ?? 0;
    if (casualHits > 0) {
      casualScore += Math.min(casualHits, 2);
      signals.push('中文口语化用语');
    }
    if (/[！!]/.test(text)) casualScore += 1;
  }

  const scopeResult = detectScope(email, userEmail);
  signals.push(...scopeResult.signals);

  let tone: EmailTone;
  if (casualScore > formalScore) {
    tone = 'casual';
  } else if (formalScore > casualScore) {
    tone = 'formal';
  } else {
    // 没有任何语气信号时：内部往来偏口语，其余默认正式
    tone = scopeResult.scope === 'internal' ? 'casual' : 'formal';
  }

  const languageName = language === 'zh' ? '中文' : '英文';
  const toneName = tone === 'formal' ? '正式商务' : '同事口语';
  const scopeName =
    scopeResult.scope === 'internal'
      ? '内部往来'
      : scopeResult.scope === 'external'
        ? '外部往来'
        : '范围未知';

  return {
    language,
    tone,
    scope: scopeResult.scope,
    label: `${languageName} · ${toneName} · ${scopeName}`,
    signals: [...new Set(signals)],
  };
}
