/**
 * AI服务配置文件
 * 支持多种AI提供商的配置和管理
 */

// AI提供商配置
export const AI_PROVIDERS = {
  OPENAI: {
    id: 'openai',
    name: 'OpenAI',
    baseUrl: 'https://api.openai.com/v1',
    models: [
      { id: 'gpt-4', name: 'GPT-4', maxTokens: 8192 },
      { id: 'gpt-4-turbo', name: 'GPT-4 Turbo', maxTokens: 128000 },
      { id: 'gpt-3.5-turbo', name: 'GPT-3.5 Turbo', maxTokens: 4096 }
    ],
    requiresApiKey: true,
    headers: (apiKey) => ({
      'Authorization': `Bearer ${apiKey}`,
      'Content-Type': 'application/json'
    })
  },
  CLAUDE: {
    id: 'claude',
    name: 'Anthropic Claude',
    baseUrl: 'https://api.anthropic.com/v1',
    models: [
      { id: 'claude-3-opus-20240229', name: 'Claude 3 Opus', maxTokens: 200000 },
      { id: 'claude-3-sonnet-20240229', name: 'Claude 3 Sonnet', maxTokens: 200000 },
      { id: 'claude-3-haiku-20240307', name: 'Claude 3 Haiku', maxTokens: 200000 }
    ],
    requiresApiKey: true,
    headers: (apiKey) => ({
      'x-api-key': apiKey,
      'Content-Type': 'application/json',
      'anthropic-version': '2023-06-01'
    })
  },
  AZURE_OPENAI: {
    id: 'azure-openai',
    name: 'Azure OpenAI',
    baseUrl: '', // 需要用户配置
    models: [
      { id: 'gpt-4', name: 'GPT-4', maxTokens: 8192 },
      { id: 'gpt-35-turbo', name: 'GPT-3.5 Turbo', maxTokens: 4096 }
    ],
    requiresApiKey: true,
    requiresEndpoint: true,
    headers: (apiKey) => ({
      'api-key': apiKey,
      'Content-Type': 'application/json'
    })
  }
};

// 默认AI配置
export const DEFAULT_AI_CONFIG = {
  provider: 'openai',
  model: 'gpt-3.5-turbo',
  temperature: 0.7,
  maxTokens: 2000,
  systemPrompt: '你是一个专业的Office助手，帮助用户处理文档相关的任务。请用简洁、准确的中文回答。',
  streaming: true
};

// 配置存储键名（API密钥相关已移除）
export const CONFIG_STORAGE_KEYS = {
  AI_PROVIDER: 'ai_provider',
  AI_MODEL: 'ai_model',
  AI_TEMPERATURE: 'ai_temperature',
  AI_MAX_TOKENS: 'ai_max_tokens',
  AI_SYSTEM_PROMPT: 'ai_system_prompt',
  AI_STREAMING: 'ai_streaming'
}; // AI_API_KEY 和 AI_ENDPOINT 已移至服务器端

// 配置管理类
export class AIConfigManager {
  constructor() {
    this.config = { ...DEFAULT_AI_CONFIG };
    this.loadConfig();
  }

  /**
   * 加载配置
   */
  loadConfig() {
    try {
      // 从localStorage加载配置
      const savedProvider = localStorage.getItem(CONFIG_STORAGE_KEYS.AI_PROVIDER);
      const savedModel = localStorage.getItem(CONFIG_STORAGE_KEYS.AI_MODEL);
      const savedTemperature = localStorage.getItem(CONFIG_STORAGE_KEYS.AI_TEMPERATURE);
      const savedMaxTokens = localStorage.getItem(CONFIG_STORAGE_KEYS.AI_MAX_TOKENS);
      const savedSystemPrompt = localStorage.getItem(CONFIG_STORAGE_KEYS.AI_SYSTEM_PROMPT);
      const savedStreaming = localStorage.getItem(CONFIG_STORAGE_KEYS.AI_STREAMING);

      if (savedProvider) this.config.provider = savedProvider;
      if (savedModel) this.config.model = savedModel;
      if (savedTemperature) this.config.temperature = parseFloat(savedTemperature);
      if (savedMaxTokens) this.config.maxTokens = parseInt(savedMaxTokens);
      if (savedSystemPrompt) this.config.systemPrompt = savedSystemPrompt;
      if (savedStreaming) this.config.streaming = savedStreaming === 'true';
    } catch (error) {
      console.warn('加载AI配置失败:', error);
    }
  }

  /**
   * 保存配置
   */
  saveConfig() {
    try {
      localStorage.setItem(CONFIG_STORAGE_KEYS.AI_PROVIDER, this.config.provider);
      localStorage.setItem(CONFIG_STORAGE_KEYS.AI_MODEL, this.config.model);
      localStorage.setItem(CONFIG_STORAGE_KEYS.AI_TEMPERATURE, this.config.temperature.toString());
      localStorage.setItem(CONFIG_STORAGE_KEYS.AI_MAX_TOKENS, this.config.maxTokens.toString());
      localStorage.setItem(CONFIG_STORAGE_KEYS.AI_SYSTEM_PROMPT, this.config.systemPrompt);
      localStorage.setItem(CONFIG_STORAGE_KEYS.AI_STREAMING, this.config.streaming.toString());
    } catch (error) {
      console.error('保存AI配置失败:', error);
    }
  }

  /**
   * 获取当前配置
   */
  getConfig() {
    return { ...this.config };
  }

  /**
   * 更新配置
   */
  updateConfig(newConfig) {
    this.config = { ...this.config, ...newConfig };
    this.saveConfig();
  }

  // API密钥和端点配置已移至服务器端，前端不再处理

  /**
   * 获取当前提供商配置
   */
  getCurrentProvider() {
    return AI_PROVIDERS[this.config.provider.toUpperCase()];
  }

  /**
   * 验证配置是否完整
   * 注意：API密钥验证已移至服务器端
   */
  validateConfig() {
    const provider = this.getCurrentProvider();
    if (!provider) {
      return { valid: false, error: '未选择有效的AI提供商' };
    }

    // API密钥和端点验证已移至服务器端
    return { valid: true };
  }
}

// 导出单例实例
export const aiConfigManager = new AIConfigManager();