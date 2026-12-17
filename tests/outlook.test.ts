import { describe, it, expect, vi, afterEach } from 'vitest';
import { getOutlookMode, readEmailContext, displayReplyDraft } from '../src/office/outlook.ts';

/** 构造一个模拟的 Office 全局对象：默认处于阅读模式，可改写为撰写模式 */
function createFakeOffice(mode: 'read' | 'compose') {
  const replies: unknown[] = [];

  if (mode === 'read') {
    const item = {
      subject: '关于周五设备检修',
      from: { displayName: '张三', emailAddress: 'zhang@example.com' },
      to: [{ displayName: '李四', emailAddress: 'li@example.com' }],
      cc: [],
      body: {
        getAsync: (_type: unknown, cb: (r: unknown) => void) =>
          cb({ status: Office.AsyncResultStatus.Succeeded, value: '邮件正文内容' }),
      },
      displayReplyForm: (formData: unknown) => replies.push(formData),
    };
    return {
      replies,
      office: {
        AsyncResultStatus: { Succeeded: 0, Failed: 1 },
        CoercionType: { Text: 'text', Html: 'html' },
        context: { mailbox: { item } },
      },
    };
  }

  const item = {
    subject: { getAsync: (_cb: unknown) => undefined },
    body: { getAsync: (_t: unknown, cb: (r: unknown) => void) => cb({ status: 0, value: '' }) },
  };
  return {
    replies,
    office: {
      AsyncResultStatus: { Succeeded: 0, Failed: 1 },
      CoercionType: { Text: 'text', Html: 'html' },
      context: { mailbox: { item } },
    },
  };
}

describe('Outlook 适配层（阅读模式）', () => {
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it('没有 Office 全局对象时返回 none，在阅读态返回 read、撰写态返回 compose', () => {
    expect(getOutlookMode()).toBe('none');
    vi.stubGlobal('Office', createFakeOffice('read').office);
    expect(getOutlookMode()).toBe('read');
    vi.stubGlobal('Office', createFakeOffice('compose').office);
    expect(getOutlookMode()).toBe('compose');
  });

  it('readEmailContext 读取主题、发件人、收件人、抄送与纯文本正文', async () => {
    vi.stubGlobal('Office', createFakeOffice('read').office);
    const email = await readEmailContext();
    expect(email).toEqual({
      mode: 'read',
      subject: '关于周五设备检修',
      from: '张三 <zhang@example.com>',
      to: ['李四 <li@example.com>'],
      cc: [],
      body: '邮件正文内容',
    });
  });

  it('displayReplyDraft 把纯文本草稿转成 HTML 并调用 displayReplyForm', async () => {
    const fake = createFakeOffice('read');
    vi.stubGlobal('Office', fake.office);
    await displayReplyDraft('您好：\n周五可以安排检修。');
    expect(fake.replies).toEqual([{ htmlBody: '您好：<br>周五可以安排检修。' }]);
  });
});
