/** 支持的 Office 宿主类型；none 表示不在 Office 环境中（例如普通浏览器预览） */
export type OfficeHostKind = 'outlook' | 'word' | 'excel' | 'powerpoint' | 'none';

/** 非 Outlook 的文档类宿主（Word / Excel / PowerPoint） */
export type DocumentHostKind = Exclude<OfficeHostKind, 'outlook' | 'none'>;

/** 各宿主在界面上的显示名 */
export const HOST_LABELS: Record<OfficeHostKind, string> = {
  outlook: 'Outlook',
  word: 'Word',
  excel: 'Excel',
  powerpoint: 'PowerPoint',
  none: '预览模式',
};

/**
 * 把 Office.onReady 给出的宿主名归一化为内部类型。
 * 不区分大小写（测试替身可能传小写，真实 Office.js 传 "Word" 等）。
 */
export function resolveHostKind(host: unknown): OfficeHostKind {
  const name = String(host ?? '').toLowerCase();
  if (name === 'outlook') return 'outlook';
  if (name === 'word') return 'word';
  if (name === 'excel') return 'excel';
  if (name === 'powerpoint') return 'powerpoint';
  return 'none';
}

/**
 * 检查当前宿主是否支持指定 Office.js 要求集版本。
 * 不在 Office 环境或无法检测时返回 true，交给实际 API 调用报出更具体的错误。
 */
export function isRequirementSupported(name: string, version: string): boolean {
  if (typeof Office === 'undefined') return true;
  try {
    const requirements = Office.context?.requirements;
    if (!requirements || typeof requirements.isSetSupported !== 'function') return true;
    return requirements.isSetSupported(name, version) === true;
  } catch {
    return true;
  }
}
