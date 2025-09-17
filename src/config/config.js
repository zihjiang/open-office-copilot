/**
 * 配置管理模块
 * 处理插件的各种配置选项，包括API设置、用户偏好等
 */

/**
 * 默认配置
 */
const DEFAULT_CONFIG = {
  // AI服务配置已移至服务器端环境变量
  // ai: { ... } - 配置已移除，由后端管理
  
  // 用户界面配置
  ui: {
    theme: 'light', // light, dark, auto
    language: 'zh-CN', // zh-CN, en-US, ja-JP, ko-KR
    fontSize: 'medium', // small, medium, large
    showWelcomeMessage: true,
    autoSave: true,
    animationsEnabled: true
  },
  
  // 功能配置
  features: {
    autoTranslate: false,
    smartSuggestions: true,
    contextAwareness: true,
    offlineMode: false,
    dataCollection: false // 是否允许收集使用数据
  },
  
  // 文档操作自定义提示词配置
  documentPrompts: {
    translate: '请将以下文本翻译成{targetLanguage}，保持原文的语气和风格：\n\n{text}',
    polish: '请润色以下文本，使其更加流畅、准确和专业，保持原意不变：\n\n{text}',
    expand: '请扩写以下文本，增加更多细节和内容，使其更加丰富和完整：\n\n{text}',
    proofread: '请校对以下文本，纠正语法错误、拼写错误和标点符号问题，并提供修改建议：\n\n{text}',
    format: '请对以下文本进行排版优化，改善段落结构、标点使用和格式布局：\n\n{text}',
    summarize: '请总结以下文本的主要内容和要点：\n\n{text}'
  },
  
  // 快捷键配置
  shortcuts: {
    openAssistant: 'Ctrl+Shift+A',
    quickSummarize: 'Ctrl+Shift+S',
    quickTranslate: 'Ctrl+Shift+T',
    formatText: 'Ctrl+Shift+F'
  },
  
  // 缓存配置
  cache: {
    enabled: true,
    maxSize: 50, // MB
    ttl: 3600000 // 1小时，毫秒
  },
  
  // 日志配置
  logging: {
    level: 'info', // debug, info, warn, error
    maxLogSize: 10, // MB
    enableConsoleLog: true,
    enableFileLog: false
  }
};

/**
 * 配置管理类
 */
class ConfigManager {
  constructor() {
    this.config = { ...DEFAULT_CONFIG };
    this.listeners = new Map();
    this.storageKey = 'office-copilot-config';
    this.loadConfig();
  }

  /**
   * 从本地存储加载配置
   */
  loadConfig() {
    try {
      const stored = localStorage.getItem(this.storageKey);
      if (stored) {
        const parsedConfig = JSON.parse(stored);
        this.config = this.mergeConfig(DEFAULT_CONFIG, parsedConfig);
      }
    } catch (error) {
      console.warn('加载配置失败，使用默认配置:', error);
      this.config = { ...DEFAULT_CONFIG };
    }
  }

  /**
   * 保存配置到本地存储
   */
  saveConfig() {
    try {
      localStorage.setItem(this.storageKey, JSON.stringify(this.config));
      this.notifyListeners('configSaved', this.config);
    } catch (error) {
      console.error('保存配置失败:', error);
      throw new Error('无法保存配置设置');
    }
  }

  /**
   * 深度合并配置对象
   * @param {Object} target - 目标配置
   * @param {Object} source - 源配置
   * @returns {Object} 合并后的配置
   */
  mergeConfig(target, source) {
    const result = { ...target };
    
    for (const key in source) {
      if (source.hasOwnProperty(key)) {
        if (typeof source[key] === 'object' && source[key] !== null && !Array.isArray(source[key])) {
          result[key] = this.mergeConfig(target[key] || {}, source[key]);
        } else {
          result[key] = source[key];
        }
      }
    }
    
    return result;
  }

  /**
   * 获取配置值
   * @param {string} path - 配置路径，如 'ai.apiKey' 或 'ui.theme'
   * @param {*} defaultValue - 默认值
   * @returns {*} 配置值
   */
  get(path, defaultValue = undefined) {
    const keys = path.split('.');
    let current = this.config;
    
    for (const key of keys) {
      if (current && typeof current === 'object' && key in current) {
        current = current[key];
      } else {
        return defaultValue;
      }
    }
    
    return current;
  }

  /**
   * 设置配置值
   * @param {string} path - 配置路径
   * @param {*} value - 配置值
   * @param {boolean} save - 是否立即保存
   */
  set(path, value, save = true) {
    const keys = path.split('.');
    let current = this.config;
    
    // 导航到目标位置
    for (let i = 0; i < keys.length - 1; i++) {
      const key = keys[i];
      if (!(key in current) || typeof current[key] !== 'object') {
        current[key] = {};
      }
      current = current[key];
    }
    
    // 设置值
    const lastKey = keys[keys.length - 1];
    const oldValue = current[lastKey];
    current[lastKey] = value;
    
    // 通知监听器
    this.notifyListeners('configChanged', {
      path,
      oldValue,
      newValue: value
    });
    
    // 保存配置
    if (save) {
      this.saveConfig();
    }
  }

  /**
   * 批量设置配置
   * @param {Object} updates - 配置更新对象
   * @param {boolean} save - 是否立即保存
   */
  setMultiple(updates, save = true) {
    for (const [path, value] of Object.entries(updates)) {
      this.set(path, value, false);
    }
    
    if (save) {
      this.saveConfig();
    }
  }

  /**
   * 重置配置到默认值
   * @param {string} section - 要重置的配置段，如果不指定则重置全部
   */
  reset(section = null) {
    if (section) {
      if (section in DEFAULT_CONFIG) {
        this.config[section] = { ...DEFAULT_CONFIG[section] };
      }
    } else {
      this.config = { ...DEFAULT_CONFIG };
    }
    
    this.saveConfig();
    this.notifyListeners('configReset', { section });
  }

  /**
   * 验证配置值
   * @param {string} path - 配置路径
   * @param {*} value - 要验证的值
   * @returns {boolean} 是否有效
   */
  validate(path, value) {
    const validators = {
      'ai.temperature': (v) => typeof v === 'number' && v >= 0 && v <= 2,
      'ai.maxTokens': (v) => typeof v === 'number' && v > 0 && v <= 4000,
      'ai.timeout': (v) => typeof v === 'number' && v > 0,
      'ui.theme': (v) => ['light', 'dark', 'auto'].includes(v),
      'ui.language': (v) => ['zh-CN', 'en-US', 'ja-JP', 'ko-KR'].includes(v),
      'ui.fontSize': (v) => ['small', 'medium', 'large'].includes(v),
      'cache.maxSize': (v) => typeof v === 'number' && v > 0,
      'cache.ttl': (v) => typeof v === 'number' && v > 0,
      'logging.level': (v) => ['debug', 'info', 'warn', 'error'].includes(v)
    };
    
    const validator = validators[path];
    return validator ? validator(value) : true;
  }

  /**
   * 添加配置变更监听器
   * @param {string} event - 事件类型 ('configChanged', 'configSaved', 'configReset')
   * @param {Function} callback - 回调函数
   * @returns {Function} 取消监听的函数
   */
  addListener(event, callback) {
    if (!this.listeners.has(event)) {
      this.listeners.set(event, new Set());
    }
    
    this.listeners.get(event).add(callback);
    
    // 返回取消监听的函数
    return () => {
      const eventListeners = this.listeners.get(event);
      if (eventListeners) {
        eventListeners.delete(callback);
      }
    };
  }

  /**
   * 通知监听器
   * @param {string} event - 事件类型
   * @param {*} data - 事件数据
   */
  notifyListeners(event, data) {
    const eventListeners = this.listeners.get(event);
    if (eventListeners) {
      eventListeners.forEach(callback => {
        try {
          callback(data);
        } catch (error) {
          console.error(`配置监听器执行错误 (${event}):`, error);
        }
      });
    }
  }

  /**
   * 导出配置
   * @returns {string} JSON格式的配置字符串
   */
  export() {
    return JSON.stringify(this.config, null, 2);
  }

  /**
   * 导入配置
   * @param {string} configJson - JSON格式的配置字符串
   * @param {boolean} merge - 是否与现有配置合并
   */
  import(configJson, merge = true) {
    try {
      const importedConfig = JSON.parse(configJson);
      
      if (merge) {
        this.config = this.mergeConfig(this.config, importedConfig);
      } else {
        this.config = this.mergeConfig(DEFAULT_CONFIG, importedConfig);
      }
      
      this.saveConfig();
      this.notifyListeners('configImported', { merge });
    } catch (error) {
      console.error('导入配置失败:', error);
      throw new Error('配置格式无效');
    }
  }

  /**
   * 获取完整配置对象的副本
   * @returns {Object} 配置对象副本
   */
  getAll() {
    return JSON.parse(JSON.stringify(this.config));
  }

  /**
   * 检查是否为首次运行
   * @returns {boolean} 是否为首次运行
   */
  isFirstRun() {
    return !localStorage.getItem(this.storageKey);
  }

  /**
   * 获取配置模式（开发/生产）
   * @returns {string} 配置模式
   */
  getMode() {
    return process.env.NODE_ENV || 'development';
  }

  /**
   * 检查功能是否启用
   * @param {string} feature - 功能名称
   * @returns {boolean} 功能是否启用
   */
  isFeatureEnabled(feature) {
    return this.get(`features.${feature}`, false);
  }

  /**
   * 获取本地化文本
   * @param {string} key - 文本键
   * @param {Object} params - 参数对象
   * @returns {string} 本地化文本
   */
  getText(key, params = {}) {
    const language = this.get('ui.language', 'zh-CN');
    // 这里可以集成国际化库
    // 目前返回简单的键值
    return key;
  }
}

// 创建全局配置管理器实例
const configManager = new ConfigManager();

// 导出配置管理器和默认配置
if (typeof module !== 'undefined' && module.exports) {
  module.exports = {
    configManager,
    DEFAULT_CONFIG,
    ConfigManager
  };
} else if (typeof window !== 'undefined') {
  window.configManager = configManager;
  window.DEFAULT_CONFIG = DEFAULT_CONFIG;
}

export { configManager, DEFAULT_CONFIG, ConfigManager };
export default configManager;