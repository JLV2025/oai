import { describe, it, expect } from 'vitest';
import {
  truncateForModel,
  stripQuotedHistory,
  splitQuotedSegments,
  extractQuotedDateHints,
  formatEmailContextBlock,
  buildSystemPrompt,
  buildSummarizeMessages,
  buildActionItemsMessages,
  buildReplyMessages,
  buildTranslateEmailMessages,
  plainTextToHtml,
  type EmailContext,
} from '../src/shared/email.ts';

/** 构造一封测试邮件上下文 */
function sampleEmail(overrides: Partial<EmailContext> = {}): EmailContext {
  return {
    mode: 'read',
    subject: '关于周五设备检修',
    from: '张三 <zhang@example.com>',
    to: ['李四 <li@example.com>'],
    cc: ['王五 <wang@example.com>'],
    body: '周五上午 9 点需要停机检修 3 号产线，请提前通知班组。\n> 之前的引用内容',
    ...overrides,
  };
}

describe('邮件上下文处理', () => {
  it('truncateForModel 不超长时原样返回，超长时截断并标记', () => {
    expect(truncateForModel('短文本', 10)).toEqual({
      text: '短文本',
      truncated: false,
      originalLength: 3,
    });
    const r = truncateForModel('1234567890', 4);
    expect(r.text).toBe('1234');
    expect(r.truncated).toBe(true);
    expect(r.originalLength).toBe(10);
  });

  it('stripQuotedHistory 去掉 > 引用行与原始邮件分隔线之后的内容', () => {
    const body = '正文第一行\n> 引用的旧邮件\n正文第二行\n-----Original Message-----\n旧的对话';
    expect(stripQuotedHistory(body)).toBe('正文第一行\n正文第二行');
    const cn = '收到，我来处理。\n\n在 2026年12月17日 10:00，张三 写道：\n> 你好';
    expect(stripQuotedHistory(cn)).toBe('收到，我来处理。');
  });

  it('formatEmailContextBlock 包含主题、发件人、收件人与正文', () => {
    const block = formatEmailContextBlock(sampleEmail());
    expect(block).toContain('主题：关于周五设备检修');
    expect(block).toContain('发件人：张三 <zhang@example.com>');
    expect(block).toContain('收件人：李四 <li@example.com>');
    expect(block).toContain('抄送：王五 <wang@example.com>');
    expect(block).toContain('周五上午 9 点需要停机检修 3 号产线');
  });

  it('formatEmailContextBlock 在正文超长时截断并附上说明', () => {
    const email = sampleEmail({ body: '甲'.repeat(100) });
    const block = formatEmailContextBlock(email, 20);
    expect(block).toContain('甲'.repeat(20));
    expect(block).not.toContain('甲'.repeat(21));
    expect(block).toContain('已截断');
    expect(block).toContain('100');
  });

  it('buildSystemPrompt 在无邮件时给通用提示，有邮件时带上邮件上下文', () => {
    const generic = buildSystemPrompt();
    expect(generic).toContain('Outlook');
    expect(generic).not.toContain('当前邮件信息');
    const withEmail = buildSystemPrompt(sampleEmail());
    expect(withEmail).toContain('当前邮件信息');
    expect(withEmail).toContain('关于周五设备检修');
  });

  it('总结邮件提示词要求中文分点总结并包含邮件内容', () => {
    const messages = buildSummarizeMessages(sampleEmail());
    expect(messages[0].role).toBe('system');
    expect(messages[1].role).toBe('user');
    expect(messages[1].content).toContain('总结');
    expect(messages[1].content).toContain('关于周五设备检修');
  });

  it('提取待办提示词要求列出待办清单并包含邮件内容', () => {
    const messages = buildActionItemsMessages(sampleEmail());
    expect(messages[1].content).toContain('待办');
    expect(messages[1].content).toContain('3 号产线');
  });

  it('生成回复提示词只输出回复正文，并支持附加要求', () => {
    const messages = buildReplyMessages(sampleEmail(), '语气正式一些');
    expect(messages[1].content).toContain('只输出回复正文');
    expect(messages[1].content).toContain('语气正式一些');
    expect(messages[1].content).toContain('关于周五设备检修');
  });

  it('回复支持中文与英文两种语言，并带上去 AI 味与风格匹配要求', () => {
    const formal: EmailContext = {
      ...sampleEmail({ subject: 'Project Status' }),
      from: 'John <john@client.com>',
      to: ['me@myco.com'],
      body: 'Dear team,\nPlease find attached the report. Best regards,\nJohn',
    };
    const en = buildReplyMessages(formal, undefined, 'en');
    expect(en[1].content).toContain('英文');
    expect(en[1].content).toContain('English');
    expect(en[1].content).toContain('正式商务');
    expect(en[1].content).toContain('套话');
    expect(en[1].content).toContain('Markdown');

    const zh = buildReplyMessages(sampleEmail(), undefined, 'zh');
    expect(zh[1].content).toContain('简体中文');
    expect(zh[1].content).toContain('只输出回复正文');
  });

  it('口语化的同事邮件会给出口语化风格指令', () => {
    const casual: EmailContext = {
      ...sampleEmail({ subject: 'Re: 午饭' }),
      from: '李四 <lisi@myco.com>',
      to: ['我 <me@myco.com>'],
      body: 'Hi 大家好，麻烦看下这个，谢谢！辛苦了',
    };
    const messages = buildReplyMessages(casual, undefined, 'zh');
    expect(messages[1].content).toContain('同事间');
    expect(messages[1].content).toContain('口语');
  });

  it('总结邮件提示词包含当前状态/时间线/变更与更正/待办/待查点结构', () => {
    const messages = buildSummarizeMessages(sampleEmail());
    const user = messages[1].content;
    for (const section of ['当前状态', '时间线', '变更与更正', '待办', '待查点', '待核实', '依据', '关键词']) {
      expect(user).toContain(section);
    }
    expect(user).toContain('不得编造');
  });

  it('阅读模式翻译提示词要求中英互译并只输出译文', () => {
    const messages = buildTranslateEmailMessages(sampleEmail());
    expect(messages[1].content).toContain('翻译');
    expect(messages[1].content).toContain('只输出译文');
    expect(messages[1].content).toContain('关于周五设备检修');
  });

  it('splitQuotedSegments 解析英文 Outlook 引文头（From:/Sent:/Subject:）并提取日期与发件人', () => {
    const body = [
      'Thanks, I will check.',
      '',
      'From: Alice <alice@client.com>',
      'Sent: Wednesday, December 10, 2025 9:00 AM',
      'To: me <me@myco.com>',
      'Subject: Report status',
      '',
      'Hi, please review the attached report.',
    ].join('\n');
    const { current, quoted } = splitQuotedSegments(body);
    expect(current).toBe('Thanks, I will check.');
    expect(quoted).toHaveLength(1);
    expect(quoted[0].fromHint).toContain('Alice');
    expect(quoted[0].dateHint).toContain('December 10, 2025');
    expect(quoted[0].subjectHint).toBe('Report status');
    expect(quoted[0].body).toContain('please review the attached report');
    expect(extractQuotedDateHints(body).join(' ')).toContain('2025');

    // 增强后的 stripQuotedHistory 也能识别英文引文头
    expect(stripQuotedHistory(body)).toBe('Thanks, I will check.');
  });

  it('splitQuotedSegments 解析“在……写道：”格式并提取中文日期', () => {
    const body = [
      '收到，我来处理。',
      '',
      '在 2026年12月17日 10:00，张三 写道：',
      '> 你好，请处理一下。',
    ].join('\n');
    const { current, quoted } = splitQuotedSegments(body);
    expect(current).toBe('收到，我来处理。');
    expect(quoted).toHaveLength(1);
    expect(quoted[0].dateHint).toBe('2026-12-17');
    expect(quoted[0].body).toContain('你好，请处理一下');
  });

  it('formatEmailContextBlock 包含日期与引用历史日期线索', () => {
    const email = sampleEmail({
      date: '2026-12-17T02:00:00.000Z',
      body: '最新进展。\n\n发件人: 张三\n发送时间: 2026年12月1日 10:00\n主题: 旧邮件\n\n旧内容',
    });
    const block = formatEmailContextBlock(email);
    expect(block).toContain('日期：2026-12-17T02:00:00.000Z');
    expect(block).toContain('引用历史日期线索');
    expect(block).toContain('2026-12-01');
  });

  it('plainTextToHtml 转义 HTML 特殊字符并把换行转为 <br>', () => {
    expect(plainTextToHtml('你好 <b>世界</b>\n第二行 & "引号"')).toBe(
      '你好 &lt;b&gt;世界&lt;/b&gt;<br>第二行 &amp; &quot;引号&quot;',
    );
  });
});
