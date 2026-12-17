import { describe, it, expect, vi, afterEach } from 'vitest';
import {
  readComposeContext,
  applyDraftToMail,
  replaceBodyText,
  replaceSelectedText,
} from '../src/office/outlook.ts';

/** 构造一个模拟的 Office 全局对象：撰写模式，记录所有写操作 */
function createFakeComposeOffice(options: { selection?: string; sourceProperty?: string } = {}) {
  const calls = {
    setSubject: [] as string[],
    setBody: [] as Array<{ data: string; options: unknown }>,
    setSelected: [] as Array<{ data: string; options: unknown }>,
  };

  const item = {
    subject: {
      getAsync: (cb: (r: unknown) => void) => cb({ status: 0, value: '原有主题' }),
      setAsync: (value: string, _options: unknown, cb: (r: unknown) => void) => {
        calls.setSubject.push(value);
        cb({ status: 0 });
      },
    },
    body: {
      getAsync: (_type: unknown, cb: (r: unknown) => void) =>
        cb({ status: 0, value: '原有正文内容' }),
      setAsync: (data: string, options: unknown, cb: (r: unknown) => void) => {
        calls.setBody.push({ data, options });
        cb({ status: 0 });
      },
    },
    to: {
      getAsync: (cb: (r: unknown) => void) =>
        cb({ status: 0, value: [{ displayName: '李四', emailAddress: 'li@example.com' }] }),
    },
    cc: {
      getAsync: (cb: (r: unknown) => void) => cb({ status: 0, value: [] }),
    },
    getSelectedDataAsync: (type: unknown, cb: (r: unknown) => void) =>
      cb({
        status: 0,
        value: { data: options.selection ?? '', sourceProperty: options.sourceProperty ?? 'body' },
      }),
    setSelectedDataAsync: (data: string, options: unknown, cb: (r: unknown) => void) => {
      calls.setSelected.push({ data, options });
      cb({ status: 0 });
    },
  };

  return {
    calls,
    office: {
      AsyncResultStatus: { Succeeded: 0, Failed: 1 },
      CoercionType: { Text: 'text', Html: 'html' },
      context: { mailbox: { item } },
    },
  };
}

describe('Outlook 适配层（撰写模式）', () => {
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it('readComposeContext 读取主题、正文、收件人、抄送与选中文字', async () => {
    vi.stubGlobal('Office', createFakeComposeOffice({ selection: '选中段落' }).office);
    const ctx = await readComposeContext();
    expect(ctx).toEqual({
      subject: '原有主题',
      body: '原有正文内容',
      to: ['李四 <li@example.com>'],
      cc: [],
      selectedText: '选中段落',
    });
  });

  it('选中的是主题而不是正文时 selectedText 视为空', async () => {
    vi.stubGlobal(
      'Office',
      createFakeComposeOffice({ selection: '选中的主题', sourceProperty: 'subject' }).office,
    );
    const ctx = await readComposeContext();
    expect(ctx.selectedText).toBe('');
  });

  it('applyDraftToMail 依次写入主题与纯文本正文', async () => {
    const fake = createFakeComposeOffice();
    vi.stubGlobal('Office', fake.office);
    await applyDraftToMail({ subject: '新主题', body: '新正文' });
    expect(fake.calls.setSubject).toEqual(['新主题']);
    expect(fake.calls.setBody).toHaveLength(1);
    expect(fake.calls.setBody[0].data).toBe('新正文');
    expect((fake.calls.setBody[0].options as { coercionType: string }).coercionType).toBe('text');
  });

  it('replaceBodyText 替换整个正文', async () => {
    const fake = createFakeComposeOffice();
    vi.stubGlobal('Office', fake.office);
    await replaceBodyText('替换后的正文');
    expect(fake.calls.setBody[0].data).toBe('替换后的正文');
  });

  it('replaceSelectedText 替换选中的文字', async () => {
    const fake = createFakeComposeOffice();
    vi.stubGlobal('Office', fake.office);
    await replaceSelectedText('替换后的选中文字');
    expect(fake.calls.setSelected[0].data).toBe('替换后的选中文字');
  });

  it('在阅读模式下调用撰写写操作会报错', async () => {
    vi.stubGlobal('Office', {
      AsyncResultStatus: { Succeeded: 0, Failed: 1 },
      CoercionType: { Text: 'text' },
      context: {
        mailbox: {
          item: { subject: '字符串主题', body: { getAsync: () => undefined }, displayReplyForm: () => undefined },
        },
      },
    });
    await expect(replaceBodyText('x')).rejects.toThrow(/撰写/);
  });
});
