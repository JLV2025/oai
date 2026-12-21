import { plainTextToHtml, type EmailContext } from '../shared/email.ts';
import type { ComposeContext } from '../shared/compose.ts';

/** 当前 Outlook 宿主状态：阅读邮件 / 撰写邮件 / 非 Outlook 宿主或没有当前邮件 */
export type OutlookMode = 'read' | 'compose' | 'none';

/** 读取 Office 全局对象；在普通浏览器预览时为 undefined */
function getOffice(): typeof Office | undefined {
  return typeof Office === 'undefined' ? undefined : Office;
}

/** 读取当前登录用户的邮箱地址（用于判断内部/外部往来）；不可用时返回空字符串 */
export function getUserEmailAddress(): string {
  const office = getOffice();
  if (!office) return '';
  try {
    return office.context.mailbox.userProfile?.emailAddress?.trim() ?? '';
  } catch {
    return '';
  }
}

/**
 * 判断当前处于阅读态还是撰写态：
 * 阅读态 item.subject 是字符串；撰写态 item.subject 是可异步读写的对象。
 */
export function getOutlookMode(): OutlookMode {
  const office = getOffice();
  if (!office) return 'none';
  let item: Office.MessageRead | Office.MessageCompose | undefined;
  try {
    item = office.context.mailbox.item;
  } catch {
    // 不在 Outlook 中或尚未初始化上下文时，访问 mailbox 可能抛错
    return 'none';
  }
  if (!item) return 'none';
  return typeof (item as Office.MessageRead).subject === 'string' ? 'read' : 'compose';
}

/** 把联系人对象格式化成“显示名 <邮箱>”；只有一项时只保留那一项 */
function formatAddress(addr: Office.EmailAddressDetails | null | undefined): string {
  if (!addr) return '';
  const name = addr.displayName?.trim();
  const email = addr.emailAddress?.trim();
  if (name && email && name !== email) return `${name} <${email}>`;
  return email || name || '';
}

/** 用回调式 Office API 读取纯文本正文，并包装为 Promise */
function getBodyText(item: Office.MessageRead | Office.MessageCompose): Promise<string> {
  return new Promise((resolve, reject) => {
    item.body.getAsync(Office.CoercionType.Text, (result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve(result.value ?? '');
      } else {
        reject(new Error(result.error?.message || '读取邮件正文失败'));
      }
    });
  });
}

/**
 * 读取当前正在阅读的邮件（主题、发件人、收件人、抄送、日期、纯文本正文）。
 * 仅在阅读模式下可用。
 */
export async function readEmailContext(): Promise<EmailContext> {
  if (getOutlookMode() !== 'read') {
    throw new Error('当前不在邮件阅读模式，无法读取邮件');
  }
  const item = Office.context.mailbox.item as Office.MessageRead;
  const body = await getBodyText(item);
  const created = item.dateTimeCreated;
  const date = created instanceof Date && !Number.isNaN(created.getTime()) ? created.toISOString() : undefined;
  return {
    mode: 'read',
    subject: item.subject ?? '',
    from: formatAddress(item.from),
    to: (item.to ?? []).map(formatAddress).filter(Boolean),
    cc: (item.cc ?? []).map(formatAddress).filter(Boolean),
    ...(date ? { date } : {}),
    body,
  };
}

/**
 * 把纯文本回复草稿填入 Outlook 回复窗（displayReplyForm）。
 * 用户在回复窗里还能继续编辑再发送；只有阅读模式可用。
 */
export async function displayReplyDraft(draftText: string): Promise<void> {
  if (getOutlookMode() !== 'read') {
    throw new Error('只有阅读邮件时才能打开回复窗');
  }
  const item = Office.context.mailbox.item as Office.MessageRead;
  if (typeof item.displayReplyForm !== 'function') {
    throw new Error('当前 Outlook 版本不支持直接打开回复窗，请手动复制回复内容');
  }
  item.displayReplyForm({ htmlBody: plainTextToHtml(draftText) });
}

/** 把任意回调式 Office 调用包装成 Promise，失败时抛出中文错误 */
function officeCallback<T>(
  invoke: (cb: (result: Office.AsyncResult<T>) => void) => void,
): Promise<T> {
  return new Promise((resolve, reject) => {
    invoke((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve(result.value);
      } else {
        reject(new Error(result.error?.message || 'Outlook 操作失败'));
      }
    });
  });
}

/** 确认当前是撰写模式并返回可读写的邮件对象 */
function requireComposeItem(): Office.MessageCompose {
  if (getOutlookMode() !== 'compose') {
    throw new Error('当前不在邮件撰写模式，无法读写邮件内容');
  }
  return Office.context.mailbox.item as Office.MessageCompose;
}

/** 读取收件人/抄送列表；接口不可用或失败时返回空数组 */
async function readRecipients(recipients: Office.Recipients | undefined): Promise<string[]> {
  if (!recipients || typeof recipients.getAsync !== 'function') return [];
  try {
    const list = await officeCallback<Office.EmailAddressDetails[]>((cb) =>
      recipients.getAsync(cb),
    );
    return (list ?? []).map(formatAddress).filter(Boolean);
  } catch {
    return [];
  }
}

/**
 * 读取当前撰写中的邮件上下文（主题、正文、收件人、抄送、选中文字）。
 * 选中文字只在选区位于正文时返回；选中的是主题或其他字段时视为空。
 */
export async function readComposeContext(): Promise<ComposeContext> {
  const item = requireComposeItem();
  const subject = await officeCallback<string>((cb) => item.subject.getAsync(cb));
  const body = await getBodyText(item);
  const to = await readRecipients(item.to);
  const cc = await readRecipients(item.cc);

  let selectedText = '';
  // 选区接口不是所有客户端都有，做能力检测；读取失败按无选区处理
  if (typeof item.getSelectedDataAsync === 'function') {
    try {
      const selected = await officeCallback<{ data?: string; sourceProperty?: string }>((cb) =>
        item.getSelectedDataAsync(Office.CoercionType.Text, cb as never),
      );
      if (selected && selected.sourceProperty === 'body' && typeof selected.data === 'string') {
        selectedText = selected.data;
      }
    } catch {
      selectedText = '';
    }
  }

  return {
    subject: subject ?? '',
    body: body ?? '',
    to,
    cc,
    selectedText,
  };
}

/** 把起草好的主题与正文写入当前撰写邮件（正文按纯文本写入） */
export async function applyDraftToMail(draft: { subject: string; body: string }): Promise<void> {
  const item = requireComposeItem();
  await officeCallback<void>((cb) => item.subject.setAsync(draft.subject, {}, cb));
  await officeCallback<void>((cb) =>
    item.body.setAsync(draft.body, { coercionType: Office.CoercionType.Text }, cb),
  );
}

/** 用新文本替换当前邮件的整个正文（纯文本） */
export async function replaceBodyText(text: string): Promise<void> {
  const item = requireComposeItem();
  await officeCallback<void>((cb) =>
    item.body.setAsync(text, { coercionType: Office.CoercionType.Text }, cb),
  );
}

/** 用新文本替换当前选中的文字（通常是正文中的选区） */
export async function replaceSelectedText(text: string): Promise<void> {
  const item = requireComposeItem();
  if (typeof item.setSelectedDataAsync !== 'function') {
    throw new Error('当前 Outlook 版本不支持替换选中文字');
  }
  await officeCallback<void>((cb) =>
    item.setSelectedDataAsync(text, { coercionType: Office.CoercionType.Text }, cb as never),
  );
}
