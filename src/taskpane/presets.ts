/** 常见模型提供方的预填模板：只需再补上模型名与 API Key 即可使用 */
export interface ProviderPreset {
  /** 预填的提供方 ID（若已有同 ID 会自动加后缀） */
  id: string;
  /** 界面显示名称 */
  name: string;
  /** OpenAI 兼容接口基地址 */
  baseUrl: string;
  /** 建议的模型名（留空表示需要用户自己填写） */
  model: string;
  /** 是否不需要 API Key（本地服务） */
  keyOptional?: boolean;
}

/** 设置页「快速添加」使用的提供方预设列表 */
export const PROVIDER_PRESETS: ProviderPreset[] = [
  {
    id: 'deepseek',
    name: 'DeepSeek（云端）',
    baseUrl: 'https://api.deepseek.com/v1',
    model: 'deepseek-chat',
  },
  {
    id: 'qwen',
    name: '通义千问（云端）',
    baseUrl: 'https://dashscope.aliyuncs.com/compatible-mode/v1',
    model: 'qwen-plus',
  },
  {
    id: 'kimi',
    name: 'Kimi（云端）',
    baseUrl: 'https://api.moonshot.cn/v1',
    model: 'moonshot-v1-8k',
  },
  {
    id: 'glm',
    name: '智谱 GLM（云端）',
    baseUrl: 'https://open.bigmodel.cn/api/paas/v4',
    model: 'glm-4-flash',
  },
  {
    id: 'ollama',
    name: 'Ollama（本地）',
    baseUrl: 'http://localhost:11434/v1',
    model: 'qwen2.5:7b',
    keyOptional: true,
  },
];
