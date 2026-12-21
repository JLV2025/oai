import type { ChatMessage } from './types.ts';

/** 发给模型的文档/表格/幻灯片正文默认最大字符数（与邮件正文上限一致） */
export const MAX_DOC_CHARS = 6000;

/**
 * 构造文档类宿主（Word / Excel / PowerPoint）的基础系统提示词。
 * 与 Outlook 的提示词分开，避免把“Outlook”写进其他宿主的提示里。
 */
export function officeBaseSystemPrompt(hostName: string): string {
  return `你是一个运行在用户本机 Microsoft ${hostName} 里的中文办公 AI 助手。回答要准确、简洁、实用，默认使用简体中文。`;
}

/**
 * 构造带当前上下文的系统提示词，供普通对话追问使用。
 * contextBlock 为空时只返回基础提示词。
 */
export function buildDocumentSystemPrompt(hostName: string, contextBlock?: string): string {
  const base = officeBaseSystemPrompt(hostName);
  if (!contextBlock) return base;
  return `${base}\n\n当前 ${hostName} 内容（供参考）：\n${contextBlock}`;
}

/** 构造基础对话消息（system 角色） */
export function documentSystemMessage(hostName: string): ChatMessage {
  return { role: 'system', content: officeBaseSystemPrompt(hostName) };
}
