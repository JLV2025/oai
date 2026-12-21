import { describe, it, expect } from 'vitest';
import { analyzeEmailStyle, extractEmailAddress } from '../src/shared/style.ts';

/** 构造一封用于风格检测的最小邮件 */
function mail(overrides: Partial<{ subject: string; body: string; from: string; to: string[]; cc: string[] }> = {}) {
  return {
    subject: '关于周五设备检修',
    body: '',
    from: '同事A <a@myco.com>',
    to: ['我 <me@myco.com>'],
    cc: [],
    ...overrides,
  };
}

describe('extractEmailAddress', () => {
  it('支持“显示名 <邮箱>”和裸邮箱两种格式', () => {
    expect(extractEmailAddress('张三 <Zhang@Example.com>')).toBe('zhang@example.com');
    expect(extractEmailAddress('me@myco.com')).toBe('me@myco.com');
    expect(extractEmailAddress('没有邮箱的字符串')).toBe('');
  });
});

describe('analyzeEmailStyle', () => {
  it('英文外部正式邮件 → 英文 · 正式商务 · 外部往来', () => {
    const result = analyzeEmailStyle(
      mail({
        subject: 'Project Status',
        from: 'John <john@client.com>',
        to: ['me@myco.com'],
        body: 'Dear Jing,\n\nPlease find attached the report. Best regards,\nJohn',
      }),
      'me@myco.com',
    );
    expect(result.language).toBe('en');
    expect(result.tone).toBe('formal');
    expect(result.scope).toBe('external');
    expect(result.label).toContain('英文');
    expect(result.label).toContain('正式商务');
    expect(result.label).toContain('外部往来');
  });

  it('中文内部口语邮件 → 中文 · 同事口语 · 内部往来', () => {
    const result = analyzeEmailStyle(
      mail({
        subject: 'Re: 午饭',
        from: '李四 <lisi@myco.com>',
        to: ['我 <me@myco.com>'],
        body: '大家好，麻烦看下这个，谢谢！辛苦了',
      }),
      'me@myco.com',
    );
    expect(result.language).toBe('zh');
    expect(result.tone).toBe('casual');
    expect(result.scope).toBe('internal');
    expect(result.label).toContain('中文');
    expect(result.label).toContain('同事口语');
    expect(result.label).toContain('内部往来');
  });

  it('中文正式邮件（尊敬的/此致）判为正式商务', () => {
    const result = analyzeEmailStyle(
      mail({
        subject: '关于合同事宜',
        from: '王经理 <wang@client.com>',
        to: ['我 <me@myco.com>'],
        body: '尊敬的张先生：\n特此通知。\n此致\n敬礼',
      }),
      'me@myco.com',
    );
    expect(result.language).toBe('zh');
    expect(result.tone).toBe('formal');
    expect(result.scope).toBe('external');
  });

  it('没有用户邮箱时范围判为 unknown；无语气信号时默认正式', () => {
    const result = analyzeEmailStyle(
      mail({
        subject: 'Status update',
        from: 'someone@example.com',
        to: [],
        body: 'The report is ready for review next week.',
      }),
    );
    expect(result.scope).toBe('unknown');
    expect(result.tone).toBe('formal');
    expect(result.label).toContain('范围未知');
  });
});
