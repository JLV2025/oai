/** 与 OpenAI Chat Completions 一致的聊天消息结构 */
export interface ChatMessage {
  role: 'system' | 'user' | 'assistant';
  content: string;
}

/**
 * 模型提供方配置（OpenAI 兼容接口）。
 * 本地配置文件里可包含 apiKey；返回给任务窗格时必须先经过 sanitize 去掉 Key。
 */
export interface ProviderConfig {
  /** 唯一标识，前端下拉框与 /api/chat 用它选择模型 */
  id: string;
  /** 界面显示名称，例如 "DeepSeek（云端）"、"Ollama（本地）" */
  name: string;
  /** 接口基地址，例如 https://api.deepseek.com/v1 或 http://localhost:11434/v1 */
  baseUrl: string;
  /** 模型名，例如 deepseek-chat、qwen2.5:7b */
  model: string;
  /** API Key；本地 Ollama 可留空 */
  apiKey?: string;
}

/** 返回给任务窗格的安全视图：只告知是否已保存 Key，不暴露 Key 本身 */
export interface SafeProvider extends Omit<ProviderConfig, 'apiKey'> {
  hasApiKey: boolean;
}
