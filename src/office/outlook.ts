import { plainTextToHtml, type EmailContext } from '../shared/email.ts';

/** 当前 Outlook 宿主状态：阅读邮件 / 撰写邮件 / 非 Outlook 宿主或没有当前邮件 */
export type OutlookMode = 'read' | 'compose' | 'none';

/** 读取 Office 全局对象；在普通浏览器预览时为 undefined */
function getOffice(): typeof Office | undefined {
  return typeof Office === 'undefined' ? undefined : Office;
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
 * 读取当前正在阅读的邮件（主题、发件人、收件人、抄送、纯文本正文）。
 * 仅在阅读模式下可用。
 */
export async function readEmailContext(): Promise<EmailContext> {
  if (getOutlookMode() !== 'read') {
    throw new Error('当前不在邮件阅读模式，无法读取邮件');
  }
  const item = Office.context.mailbox.item as Office.MessageRead;
  const body = await getBodyText(item);
  return {
    mode: 'read',
    subject: item.subject ?? '',
    from: formatAddress(item.from),
    to: (item.to ?? []).map(formatAddress).filter(Boolean),
    cc: (item.cc ?? []).map(formatAddress).filter(Boolean),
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
