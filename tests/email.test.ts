import { describe, it, expect } from 'vitest';
import {
  truncateForModel,
  stripQuotedHistory,
  formatEmailContextBlock,
  buildSystemPrompt,
  buildSummarizeMessages,
  buildActionItemsMessages,
  buildReplyMessages,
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

  it('plainTextToHtml 转义 HTML 特殊字符并把换行转为 <br>', () => {
    expect(plainTextToHtml('你好 <b>世界</b>\n第二行 & "引号"')).toBe(
      '你好 &lt;b&gt;世界&lt;/b&gt;<br>第二行 &amp; &quot;引号&quot;',
    );
  });
});
