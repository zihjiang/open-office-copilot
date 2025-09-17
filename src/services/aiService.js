/**
 * AI服务模块
 * 通过后端代理调用AI服务，确保API密钥安全
 */

import { aiConfigManager } from '../config/aiConfig.js';

export class AIService {
  constructor() {
    this.configManager = aiConfigManager;
    this.baseUrl = window.location.origin; // 使用当前域名作为API基础URL
  }

  /**
   * 发送消息到AI（通过后端代理）
   */
  async sendMessage(message, context = '') {
    try {
      console.log('发送AI请求:', { message, context }); // 调试日志
      
      const response = await fetch(`${this.baseUrl}/api/ai/chat`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json'
        },
        body: JSON.stringify({
          message: message,
          context: {
            documentContent: context
          }
        })
      });

      if (!response.ok) {
        throw new Error(`请求失败: ${response.status}`);
      }

      // 处理流式响应
      const reader = response.body.getReader();
      const decoder = new TextDecoder();
      let fullContent = '';
      
      while (true) {
        const { done, value } = await reader.read();
        if (done) break;
        
        const chunk = decoder.decode(value);
        const lines = chunk.split('\n');
        
        for (const line of lines) {
          if (line.startsWith('data: ')) {
            const data = line.slice(6);
            if (data === '[DONE]') {
              break;
            }
            
            try {
              const parsed = JSON.parse(data);
              if (parsed.choices && parsed.choices[0] && parsed.choices[0].delta && parsed.choices[0].delta.content) {
                fullContent += parsed.choices[0].delta.content;
              }
            } catch (e) {
              // 忽略解析错误
            }
          }
        }
      }
      
      return {
        content: fullContent,
        timestamp: new Date().toISOString(),
        model: 'gpt-3.5-turbo'
      };
    } catch (error) {
      console.error('AI服务调用失败:', error);
      throw new Error(error.message || 'AI服务暂时不可用，请稍后重试');
    }
  }

  /**
   * 发送消息到AI（流式响应，通过后端代理）
   * 使用服务器端事件流(SSE)实现真正的流式响应
   */
  async sendMessageStream(messages, onChunk, onComplete, onError, context = '') {
    try {
      // 提取最后一条用户消息
      const userMessage = messages[messages.length - 1];
      if (!userMessage || userMessage.role !== 'user') {
        throw new Error('无效的消息格式');
      }

      console.log('发送流式AI请求:', { message: userMessage.content, context }); // 调试日志

      // 发送SSE请求
      const response = await fetch(`${this.baseUrl}/api/ai/chat`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'Accept': 'text/event-stream'
        },
        body: JSON.stringify({
          message: userMessage.content,
          context: {
            documentContent: context
          }
        })
      });

      if (!response.ok) {
        const errorData = await response.json().catch(() => ({}));
        throw new Error(errorData.message || `请求失败: ${response.status}`);
      }

      // 处理流式响应
      const reader = response.body.getReader();
      const decoder = new TextDecoder();
      let buffer = '';
      let fullContent = '';

      while (true) {
        const { done, value } = await reader.read();
        if (done) break;

        buffer += decoder.decode(value, { stream: true });
        const lines = buffer.split('\n');
        buffer = lines.pop() || '';

        for (const line of lines) {
          if (line.trim() === '') continue;
          if (line.startsWith('data: ')) {
            const data = line.slice(6);
            
            try {
              const parsed = JSON.parse(data);
              
              if (parsed.error) {
                throw new Error(parsed.error);
              }
              
              if (parsed.type === 'chunk' && parsed.content) {
                fullContent += parsed.content;
                onChunk(parsed.content);
              } else if (parsed.type === 'done') {
                onComplete({
                  content: parsed.content || fullContent,
                  timestamp: parsed.timestamp,
                  model: parsed.model
                });
                return;
              }
            } catch (parseError) {
              if (parseError.message.includes('Unexpected')) {
                // 忽略JSON解析错误，继续处理
                continue;
              }
              throw parseError;
            }
          }
        }
      }
      
      // 如果循环结束但没有收到完成信号，使用累积的内容
      if (fullContent) {
        onComplete({
          content: fullContent,
          timestamp: new Date().toISOString(),
          model: 'unknown'
        });
      }
      
    } catch (error) {
      console.error('流式响应错误:', error);
      onError(error);
    }
  }

  /**
   * 构建消息数组
   */
  _buildMessages(message, context = '') {
    const messages = [];
    
    // 添加系统提示
    const config = this.configManager.getConfig();
    if (config.systemPrompt) {
      messages.push({
        role: 'system',
        content: config.systemPrompt
      });
    }

    // 添加上下文信息
    if (context) {
      messages.push({
        role: 'system',
        content: `当前文档内容：\n${context}`
      });
    }

    // 添加用户消息
    messages.push({
      role: 'user',
      content: message
    });

    return messages;
  }

  /**
   * 分析文档内容
   */
  async analyzeDocument(content, analysisType = 'summary') {
    const prompts = {
      summary: '请总结以下文档的主要内容：',
      keywords: '请提取以下文档的关键词：',
      structure: '请分析以下文档的结构：'
    };

    const prompt = prompts[analysisType] || prompts.summary;
    return await this.sendMessage(`${prompt}\n\n${content}`);
  }

  /**
   * 生成内容
   */
  async generateContent(topic, contentType = 'paragraph') {
    const prompts = {
      paragraph: `请写一段关于"${topic}"的段落：`,
      outline: `请为"${topic}"创建一个大纲：`,
      list: `请列出关于"${topic}"的要点：`
    };

    const prompt = prompts[contentType] || prompts.paragraph;
    return await this.sendMessage(prompt);
  }

  /**
   * 处理Office任务
   */
  async processOfficeTask(taskType, content, options = {}) {
    const taskPrompts = {
      format: '请帮我格式化以下内容：',
      translate: `请将以下内容翻译成${options.targetLanguage || '英文'}：`,
      proofread: '请帮我校对以下内容：',
      improve: '请帮我改进以下内容的表达：'
    };

    const prompt = taskPrompts[taskType] || '请处理以下内容：';
    return await this.sendMessage(`${prompt}\n\n${content}`);
  }

  /**
   * 测试连接
   */
  async testConnection() {
    try {
      const response = await fetch(`${this.baseUrl}/api/health`);
      if (response.ok) {
        return { success: true, message: '连接正常' };
      } else {
        throw new Error('服务器响应异常');
      }
    } catch (error) {
      return { success: false, message: error.message };
    }
  }
}

// 导出单例实例
export const aiService = new AIService();