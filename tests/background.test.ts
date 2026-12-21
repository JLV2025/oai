import { describe, it, expect } from 'vitest';
import {
  splitSummaryAndCheckpoints,
  buildLocalBackgroundEmails,
  deriveDefaultKeywords,
  buildBackgroundMessages,
  type BackgroundEmail,
} from '../src/shared/background.ts';
import type { EmailContext } from '../src/shared/email.ts';

describe('总结输出解析：待查点', () => {
  it('解析出待查点并从正文中分离出来', () => {
    const text = `## 当前状态
项目延期到 1 月中。

## 时间线
- 2026-12-01｜张三｜计划月底完成
- 2026-12-10｜张三｜推迟到 1 月中

## 变更与更正
- 原说法（12-01 张三）：月底完成 → 最新说法（12-10 张三）：1 月中（状态：已更正）

## 待办
- [ ] 确认新排期（李四，1 月 5 日前）

## 待查点
1. 待核实：延期的原因与最终日期 ｜ 依据：12-10 邮件只说“推迟到 1 月中” ｜ 关键词：项目A, 排期, 延期
2. 待核实：是否已通知客户 ｜ 依据：邮件未提及客户沟通 ｜ 关键词：客户, 通知`;
    const { summaryText, checkpoints } = splitSummaryAndCheckpoints(text);
    expect(summaryText).toContain('## 当前状态');
    expect(summaryText).not.toContain('待核实');
    expect(checkpoints).toHaveLength(2);
    expect(checkpoints[0]).toEqual({
      question: '延期的原因与最终日期',
      evidence: '12-10 邮件只说“推迟到 1 月中”',
      keywords: ['项目A', '排期', '延期'],
    });
    expect(checkpoints[1].keywords).toEqual(['客户', '通知']);
  });

  it('待查点写“无”时没有条目，正文保留', () => {
    const text = '## 当前状态\n正常\n\n## 待查点\n无';
    const { summaryText, checkpoints } = splitSummaryAndCheckpoints(text);
    expect(checkpoints).toEqual([]);
    expect(summaryText).toContain('正常');
    expect(summaryText).not.toContain('待查点');
  });

  it('没有待查点区块时原样返回全文', () => {
    const text = '一段普通总结，没有固定结构。';
    const { summaryText, checkpoints } = splitSummaryAndCheckpoints(text);
    expect(summaryText).toBe(text);
    expect(checkpoints).toEqual([]);
  });
});

describe('背景调查的本地来源与提示词', () => {
  const email: EmailContext = {
    mode: 'read',
    subject: '项目 A 排期',
    from: '张三 <zhang@myco.com>',
    to: ['我 <me@myco.com>'],
    cc: [],
    body: '最新：推迟到 1 月中。\n\n发件人: 张三\n发送时间: 2026年12月1日 10:00\n主题: 项目 A 排期\n\n原计划本月底完成。',
  };

  it('deriveDefaultKeywords 去掉 Re:/Fwd: 前缀并取主题', () => {
    expect(deriveDefaultKeywords({ subject: 'Re: 关于周五检修', body: '' })).toEqual(['关于周五检修']);
    expect(deriveDefaultKeywords({ subject: 'Fwd: Project X status', body: '' })).toEqual([
      'Project X status',
    ]);
    expect(deriveDefaultKeywords({ subject: '', body: '第一行内容\n第二行' }).length).toBeGreaterThan(0);
  });

  it('buildLocalBackgroundEmails 拆出当前邮件与引用历史', () => {
    const list = buildLocalBackgroundEmails(email);
    expect(list.length).toBeGreaterThanOrEqual(2);
    expect(list[0].source).toBe('当前邮件');
    expect(list[0].body).toContain('推迟到 1 月中');
    const quoted = list[1];
    expect(quoted.source).toBe('引用历史');
    expect(quoted.date).toContain('2026-12-01');
    expect(quoted.body).toContain('原计划本月底完成');
  });

  it('buildBackgroundMessages 包含焦点问题、关键词与参考邮件，并强制来源约束', () => {
    const emails: BackgroundEmail[] = [
      { date: '2026-12-01 10:00', from: '张三', subject: '排期', body: '计划本月底完成', source: '收件箱' },
      { date: '2026-12-10 09:00', from: '李四', subject: '回复: 排期', body: '推迟到 1 月中', source: '收件箱' },
    ];
    const messages = buildBackgroundMessages({
      focus: '延期的原因与最终日期',
      keywords: ['排期', '延期'],
      emails,
    });
    expect(messages).toHaveLength(2);
    const user = messages[1].content;
    expect(user).toContain('延期的原因与最终日期');
    expect(user).toContain('排期、延期');
    expect(user).toContain('2026-12-01 10:00');
    expect(user).toContain('计划本月底完成');
    expect(user).toContain('推迟到 1 月中');
    expect(user).toContain('不得编造');
    expect(user).toContain('已澄清');
  });

  it('buildBackgroundMessages 会截断过长的参考邮件正文', () => {
    const emails: BackgroundEmail[] = [
      { date: '2026-12-01', from: '张三', subject: '长邮件', body: '甲'.repeat(5000) },
    ];
    const messages = buildBackgroundMessages({ emails, maxTotalChars: 1600 });
    expect(messages[1].content).not.toContain('甲'.repeat(1700));
    expect(messages[1].content).toContain('已截断');
  });
});
