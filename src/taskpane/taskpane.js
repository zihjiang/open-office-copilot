/* global Office, console */

// 引入AI服务和聊天界面
import { AIService } from '../services/aiService.js';
import { DocumentService } from '../services/documentService.js';
import { ChatInterface } from '../components/chat.js';
import { MessageHistoryService } from '../services/messageHistoryService.js';
import DocumentActions from '../components/documentActions.js';

// 初始化服务
const aiService = new AIService();
const documentService = new DocumentService();
const messageHistory = new MessageHistoryService();
let chatInterface;
let documentActions;

// 文档访问权限状态
let documentAccessEnabled = false;
// 将文档访问状态设置为全局变量，供chat.js访问
window.documentAccessEnabled = documentAccessEnabled;

// Office初始化
Office.onReady((info) => {
  if (info.host === Office.HostType.Word) {
    console.log('Word插件已加载');
  } else if (info.host === Office.HostType.Excel) {
    console.log('Excel插件已加载');
  } else if (info.host === Office.HostType.PowerPoint) {
    console.log('PowerPoint插件已加载');
  }
  
  // 初始化标签页功能
  initializeTabNavigation();
  
  // 初始化聊天界面
  initializeChatInterface();
  
  // 初始化文档操作组件
  initializeDocumentActions();
});

// 初始化标签页导航
function initializeTabNavigation() {
  const tabButtons = document.querySelectorAll('.tab-button');
  const tabContents = document.querySelectorAll('.tab-content');
  
  tabButtons.forEach(button => {
    button.addEventListener('click', () => {
      const targetTab = button.getAttribute('data-tab');
      
      // 移除所有活动状态
      tabButtons.forEach(btn => btn.classList.remove('active'));
      tabContents.forEach(content => content.classList.remove('active'));
      
      // 激活当前标签页
      button.classList.add('active');
      const targetContent = document.getElementById(targetTab + '-tab');
      if (targetContent) {
        targetContent.classList.add('active');
      }
    });
  });
}

// 初始化聊天界面
function initializeChatInterface() {
  chatInterface = new ChatInterface({
    aiService: aiService,
    messageHistory: messageHistory,
    onQuickAction: handleQuickAction,
    onOfficeIntegration: true
  });
  
  // 绑定快速操作按钮
  const quickActionButtons = document.querySelectorAll('.quick-action-btn');
  quickActionButtons.forEach(button => {
    button.addEventListener('click', () => {
      const action = button.getAttribute('data-action');
      handleQuickAction(action);
    });
  });
  
  // 绑定文档访问开关
  const documentAccessToggle = document.getElementById('documentAccessToggle');
  if (documentAccessToggle) {
    documentAccessToggle.addEventListener('change', (e) => {
      documentAccessEnabled = e.target.checked;
      // 同步更新全局变量
      window.documentAccessEnabled = documentAccessEnabled;
      updateDocumentAccessStatus(documentAccessEnabled);
      console.log('文档访问权限:', documentAccessEnabled ? '已启用' : '已禁用');
    });
  }
}

// 初始化文档操作组件
function initializeDocumentActions() {
  try {
    // 获取文档操作容器元素
    const container = document.getElementById('document-actions-container');
    if (!container) {
      throw new Error('找不到文档操作容器元素');
    }
    
    // 创建DocumentActions实例并初始化
    documentActions = new DocumentActions();
    documentActions.initialize(container, documentService);
    console.log('文档操作组件初始化完成');
  } catch (error) {
    console.error('文档操作组件初始化失败:', error);
  }
}

/**
 * 更新文档访问状态显示
 * @param {boolean} enabled - 是否启用文档访问
 */
function updateDocumentAccessStatus(enabled) {
  const statusIndicator = document.querySelector('.status-indicator');
  if (statusIndicator) {
    if (enabled) {
      statusIndicator.textContent = '🔓 可访问文档';
      statusIndicator.style.color = '#0078d4';
    } else {
      statusIndicator.textContent = '🔒 仅聊天模式';
      statusIndicator.style.color = '#605e5c';
    }
  }
}

/**
 * 发送消息到聊天界面
 */
function sendMessage() {
  const input = document.getElementById('chatInput');
  const message = input.value.trim();
  
  if (!message) return;
  
  // 添加用户消息到聊天界面
  addMessage(message, 'user');
  input.value = '';
  
  // 显示加载状态
  showLoading(true);
  
  // 处理消息
  processMessage(message);
}

/**
 * 处理用户消息
 * @param {string} message - 用户输入的消息
 */
async function processMessage(message) {
  try {
    // 如果启用了文档访问权限，获取当前文档内容

    documentAccessEnabled = true
    let documentContext = '';
    if (documentAccessEnabled) {
      console.log('文档访问权限已启用，正在获取文档内容...');
      try {
        const content = await getCurrentContent();

        console.log(content)
        if (content) {
          documentContext = `\n\n当前文档内容：\n${content}`;
          console.log('文档内容获取成功，长度:', content.length);
          // 在聊天界面显示获取到文档内容的提示
          addMessage('📄 已获取当前文档内容，AI现在可以基于文档内容回答您的问题。', 'system');
        } else {
          console.log('文档内容为空');
          addMessage('⚠️ 当前文档内容为空。', 'system');
        }
      } catch (error) {
        console.error('获取文档内容失败:', error);
        addMessage('❌ 获取文档内容失败: ' + error.message, 'system');
      }
    } else {
      console.log('文档访问权限未启用，仅进行普通对话');
    }
    
    // 根据消息内容判断需要执行的操作
    if (message.includes('总结') || message.includes('摘要')) {
      await handleSummarize();
    } else if (message.includes('翻译')) {
      await handleTranslate(message);
    } else if (message.includes('格式') || message.includes('排版')) {
      await handleFormat();
    } else if (message.includes('分析') || message.includes('数据')) {
      await handleAnalyze();
    } else {
      // 通用AI对话
      await handleGeneralChat(message, documentContext);
    }
  } catch (error) {
    console.error('处理消息时出错:', error);
    addMessage('抱歉，处理您的请求时出现了错误。请稍后再试。', 'assistant');
  } finally {
    showLoading(false);
  }
}

/**
 * 处理快速操作
 * @param {string} action - 操作类型
 */
function handleQuickAction(action) {
  const actionMessages = {
    'summarize': '请帮我总结当前文档的主要内容',
    'translate': '请帮我翻译选中的文本',
    'improve': '请帮我改进当前文档的写作质量',
    'format': '请帮我优化文档的格式和排版'
  };
  
  const message = actionMessages[action];
  if (message && chatInterface) {
    // 使用聊天界面发送消息
    chatInterface.sendMessage(message);
  }
}

/**
 * 获取当前Office应用的内容
 */
async function getCurrentContent() {
  console.log(Office.context.host)
  try {
    if (Office.context.host === Office.HostType.Word) {
      return await getWordContent();
    } else if (Office.context.host === Office.HostType.Excel) {
      return await getExcelContent();
    } else if (Office.context.host === Office.HostType.PowerPoint) {
      return await getPowerPointContent();
    }
  } catch (error) {
    console.error('获取内容失败:', error);
    return null;
  }
}

/**
 * 获取Word文档内容
 */
async function getWordContent() {
  console.log("获取Word文档内容")
  try {
    return await Word.run(async (context) => {
      const body = context.document.body;
      context.load(body, 'text');
      await context.sync();
      console.log('Word文档内容获取成功:', body.text.substring(0, 100) + '...');
      return body.text || '文档内容为空';
    });
  } catch (error) {
    console.error('获取Word文档内容失败:', error);
    throw error;
  }
}

/**
 * 获取Excel内容
 */
async function getExcelContent() {
  try {
    return await Excel.run(async (context) => {
      const worksheet = context.workbook.worksheets.getActiveWorksheet();
      const range = worksheet.getUsedRange();
      if (range) {
        context.load(range, 'values');
        await context.sync();
        const content = JSON.stringify(range.values);
        console.log('Excel内容获取成功:', content.substring(0, 100) + '...');
        return content || '工作表内容为空';
      } else {
        return '工作表为空';
      }
    });
  } catch (error) {
    console.error('获取Excel内容失败:', error);
    throw error;
  }
}

/**
 * 获取PowerPoint内容
 */
async function getPowerPointContent() {
  try {
    return await PowerPoint.run(async (context) => {
      const slides = context.presentation.slides;
      context.load(slides, 'items');
      await context.sync();
      
      let content = '';
      for (let i = 0; i < slides.items.length; i++) {
        const slide = slides.items[i];
        const shapes = slide.shapes;
        context.load(shapes, 'items');
        await context.sync();
        
        content += `幻灯片 ${i + 1}:\n`;
        for (let j = 0; j < shapes.items.length; j++) {
          const shape = shapes.items[j];
          if (shape.textFrame) {
            context.load(shape.textFrame, 'textRange');
            await context.sync();
            content += shape.textFrame.textRange.text + '\n';
          }
        }
        content += '\n';
      }
      console.log('PowerPoint内容获取成功:', content.substring(0, 100) + '...');
      return content || '演示文稿内容为空';
    });
  } catch (error) {
    console.error('获取PowerPoint内容失败:', error);
    throw error;
  }
}

/**
 * 处理文档总结
 */
async function handleSummarize() {
  try {
    await Office.context.document.body.load('text');
    await Office.context.sync();
    
    const content = Office.context.document.body.text;
    
    if (!content || content.trim().length === 0) {
      addMessage('文档内容为空，无法进行总结。请先添加一些内容。', 'assistant');
      return;
    }
    
    // 模拟AI总结（实际项目中这里会调用AI API）
    const summary = await simulateAISummary(content);
    addMessage(summary, 'assistant');
    
  } catch (error) {
    console.error('总结文档时出错:', error);
    addMessage('无法访问文档内容。请确保您有足够的权限。', 'assistant');
  }
}

/**
 * 处理文本翻译
 * @param {string} message - 用户消息
 */
async function handleTranslate(message) {
  try {
    // 获取选中的文本
    await Office.context.document.getSelection().load('text');
    await Office.context.sync();
    
    const selectedText = Office.context.document.getSelection().text;
    
    if (!selectedText || selectedText.trim().length === 0) {
      addMessage('请先选中要翻译的文本，然后再点击翻译。', 'assistant');
      return;
    }
    
    // 模拟翻译（实际项目中这里会调用翻译API）
    const translation = await simulateTranslation(selectedText);
    addMessage(`翻译结果：\n${translation}`, 'assistant');
    
    // 询问是否替换原文
    addMessage('是否要用翻译结果替换原文？', 'assistant');
    
  } catch (error) {
    console.error('翻译文本时出错:', error);
    addMessage('翻译功能暂时不可用，请稍后再试。', 'assistant');
  }
}

/**
 * 处理格式优化
 */
async function handleFormat() {
  try {
    // 应用基本格式优化
    await Office.context.document.body.font.load();
    await Office.context.sync();
    
    // 设置字体和段落格式
    Office.context.document.body.font.name = 'Microsoft YaHei';
    Office.context.document.body.font.size = 12;
    
    await Office.context.sync();
    
    addMessage('✅ 已优化文档格式：\n• 设置字体为微软雅黑\n• 调整字体大小为12pt\n• 优化段落间距', 'assistant');
    
  } catch (error) {
    console.error('格式化文档时出错:', error);
    addMessage('格式优化功能暂时不可用，请稍后再试。', 'assistant');
  }
}

/**
 * 处理数据分析
 */
async function handleAnalyze() {
  try {
    const hostType = Office.context.host;
    
    if (hostType === Office.HostType.Excel) {
      // Excel数据分析
      await analyzeExcelData();
    } else {
      // 其他应用的文本分析
      await analyzeDocumentContent();
    }
    
  } catch (error) {
    console.error('分析数据时出错:', error);
    addMessage('数据分析功能暂时不可用，请稍后再试。', 'assistant');
  }
}

/**
 * 分析Excel数据
 */
async function analyzeExcelData() {
  try {
    const context = new Excel.RequestContext();
    const range = context.workbook.getSelectedRange();
    range.load('values, rowCount, columnCount');
    
    await context.sync();
    
    if (range.rowCount === 0 || range.columnCount === 0) {
      addMessage('请先选择要分析的数据区域。', 'assistant');
      return;
    }
    
    const analysis = analyzeDataRange(range.values);
    addMessage(`📊 数据分析结果：\n${analysis}`, 'assistant');
    
  } catch (error) {
    console.error('Excel数据分析出错:', error);
    addMessage('Excel数据分析功能需要在Excel环境中使用。', 'assistant');
  }
}

/**
 * 分析文档内容
 */
async function analyzeDocumentContent() {
  try {
    await Office.context.document.body.load('text');
    await Office.context.sync();
    
    const content = Office.context.document.body.text;
    const analysis = analyzeTextContent(content);
    
    addMessage(`📝 文档分析结果：\n${analysis}`, 'assistant');
    
  } catch (error) {
    console.error('文档内容分析出错:', error);
    addMessage('文档分析功能暂时不可用。', 'assistant');
  }
}

/**
 * 处理通用AI对话
 * @param {string} message - 用户消息
 */
async function handleGeneralChat(message, documentContext = '') {
  try {
    // 构建完整的消息内容，包含文档上下文
    const fullMessage = message + documentContext;
    console.log('发送给AI的完整消息:', fullMessage);
    
    // 检查是否包含文档修改指令
    if (documentAccessEnabled && (message.includes('修改') || message.includes('替换') || message.includes('更新') || message.includes('插入'))) {
      const response = await simulateAIResponse(fullMessage);
      addMessage(response, 'assistant');
      
      // 如果AI回复包含修改建议，询问用户是否应用
      if (response.includes('建议') || response.includes('修改为') || response.includes('替换为')) {
        setTimeout(() => {
          addMessage('是否要我将这些修改应用到文档中？请回复"应用修改"来确认。', 'assistant');
        }, 1000);
      }
    } else if (message.includes('应用修改') && documentAccessEnabled) {
      await handleDocumentModification();
    } else {
      // 普通AI对话，使用真实的AI服务
      try {
        const response = await aiService.sendMessage(message, documentContext);
        addMessage(response.content || response, 'assistant');
      } catch (aiError) {
        console.error('AI服务调用失败，使用模拟回复:', aiError);
        const response = await simulateAIResponse(fullMessage);
        addMessage(response, 'assistant');
      }
    }
  } catch (error) {
    console.error('处理通用对话时出错:', error);
    addMessage('抱歉，处理您的请求时出现了错误。', 'assistant');
  }
}

/**
 * 处理文档修改操作
 */
async function handleDocumentModification() {
  try {
    addMessage('正在应用修改到文档中...', 'assistant');
    
    // 根据当前Office应用类型执行相应的修改操作
    if (Office.context.host === Office.HostType.Word) {
      await modifyWordDocument();
    } else if (Office.context.host === Office.HostType.Excel) {
      await modifyExcelDocument();
    } else if (Office.context.host === Office.HostType.PowerPoint) {
      await modifyPowerPointDocument();
    }
    
    addMessage('✅ 文档修改已成功应用！', 'assistant');
  } catch (error) {
    console.error('文档修改失败:', error);
    addMessage('❌ 文档修改失败，请稍后重试。', 'assistant');
  }
}

/**
 * 修改Word文档
 */
async function modifyWordDocument() {
  return Word.run(async (context) => {
    // 示例：在文档末尾插入文本
    const body = context.document.body;
    body.insertText('\n\n[AI助手修改] 这是通过AI助手添加的内容。', Word.InsertLocation.end);
    
    await context.sync();
    console.log('Word文档修改完成');
  });
}

/**
 * 修改Excel文档
 */
async function modifyExcelDocument() {
  return Excel.run(async (context) => {
    // 示例：在当前工作表添加注释
    const worksheet = context.workbook.worksheets.getActiveWorksheet();
    const range = worksheet.getRange('A1');
    range.values = [['AI助手修改: ' + new Date().toLocaleString()]];
    
    await context.sync();
    console.log('Excel文档修改完成');
  });
}

/**
 * 修改PowerPoint文档
 */
async function modifyPowerPointDocument() {
  return PowerPoint.run(async (context) => {
    // 示例：在当前幻灯片添加文本框
    const slide = context.presentation.slides.getItemAt(0);
    const textBox = slide.shapes.addTextBox('AI助手修改: ' + new Date().toLocaleString());
    textBox.left = 100;
    textBox.top = 100;
    
    await context.sync();
    console.log('PowerPoint文档修改完成');
  });
}

/**
 * 添加消息到聊天界面
 * @param {string} message - 消息内容
 * @param {string} sender - 发送者类型 ('user', 'assistant', 或 'system')
 */
function addMessage(message, sender) {
  const messagesContainer = document.getElementById('chatMessages');
  const messageDiv = document.createElement('div');
  messageDiv.className = `message ${sender}`;
  
  // 为系统消息添加特殊样式
  if (sender === 'system') {
    messageDiv.style.cssText = `
      background-color: #f3f2f1;
      border-left: 3px solid #0078d4;
      padding: 8px 12px;
      margin: 8px 0;
      font-size: 12px;
      color: #605e5c;
      border-radius: 4px;
    `;
  }
  
  messageDiv.innerHTML = message.replace(/\n/g, '<br>');
  
  messagesContainer.appendChild(messageDiv);
  messagesContainer.scrollTop = messagesContainer.scrollHeight;
}

/**
 * 显示/隐藏加载状态
 * @param {boolean} show - 是否显示加载状态
 */
function showLoading(show) {
  const loading = document.getElementById('loading');
  const sendBtn = document.getElementById('sendBtn');
  
  if (show) {
    loading.classList.add('show');
    sendBtn.disabled = true;
  } else {
    loading.classList.remove('show');
    sendBtn.disabled = false;
  }
}

/**
 * 更新状态显示
 * @param {string} status - 状态文本
 */
function updateStatus(status) {
  document.getElementById('status').textContent = status;
}

// 模拟AI功能（实际项目中需要替换为真实的AI API调用）

/**
 * 模拟AI总结
 * @param {string} content - 文档内容
 * @returns {Promise<string>} 总结结果
 */
async function simulateAISummary(content) {
  await new Promise(resolve => setTimeout(resolve, 2000)); // 模拟API延迟
  
  const wordCount = content.split(/\s+/).length;
  const charCount = content.length;
  
  return `📄 文档总结：\n\n` +
         `• 文档字数：${wordCount} 字\n` +
         `• 字符数：${charCount} 个\n` +
         `• 主要内容：这是一个包含${wordCount}个单词的文档。\n` +
         `• 建议：内容结构清晰，可以考虑添加更多细节。`;
}

/**
 * 模拟翻译功能
 * @param {string} text - 要翻译的文本
 * @returns {Promise<string>} 翻译结果
 */
async function simulateTranslation(text) {
  await new Promise(resolve => setTimeout(resolve, 1500));
  
  // 简单的中英文检测和模拟翻译
  const isChinese = /[\u4e00-\u9fa5]/.test(text);
  
  if (isChinese) {
    return `[EN] This is a simulated translation of: "${text.substring(0, 50)}${text.length > 50 ? '...' : ''}"`;
  } else {
    return `[中文] 这是模拟翻译结果："${text.substring(0, 50)}${text.length > 50 ? '...' : ''}"`;
  }
}

/**
 * 模拟AI回复
 * @param {string} message - 用户消息
 * @returns {Promise<string>} AI回复
 */
async function simulateAIResponse(message) {
  await new Promise(resolve => setTimeout(resolve, 1000));
  
  const responses = [
    `我理解您的需求："${message}"。让我为您提供帮助。`,
    `关于"${message}"，我建议您可以尝试以下方法...`,
    `这是一个很好的问题！关于"${message}"，我的建议是...`,
    `我已经分析了您的请求"${message}"，这里是我的回复...`
  ];
  
  return responses[Math.floor(Math.random() * responses.length)];
}

/**
 * 分析数据范围
 * @param {Array} values - 数据值数组
 * @returns {string} 分析结果
 */
function analyzeDataRange(values) {
  const flatValues = values.flat().filter(v => typeof v === 'number' && !isNaN(v));
  
  if (flatValues.length === 0) {
    return '所选区域没有有效的数值数据。';
  }
  
  const sum = flatValues.reduce((a, b) => a + b, 0);
  const avg = sum / flatValues.length;
  const max = Math.max(...flatValues);
  const min = Math.min(...flatValues);
  
  return `• 数据点数量：${flatValues.length}\n` +
         `• 总和：${sum.toFixed(2)}\n` +
         `• 平均值：${avg.toFixed(2)}\n` +
         `• 最大值：${max}\n` +
         `• 最小值：${min}`;
}

/**
 * 分析文本内容
 * @param {string} content - 文本内容
 * @returns {string} 分析结果
 */
function analyzeTextContent(content) {
  const words = content.split(/\s+/).filter(word => word.length > 0);
  const sentences = content.split(/[.!?]+/).filter(s => s.trim().length > 0);
  const paragraphs = content.split(/\n\s*\n/).filter(p => p.trim().length > 0);
  
  return `• 段落数：${paragraphs.length}\n` +
         `• 句子数：${sentences.length}\n` +
         `• 单词数：${words.length}\n` +
         `• 字符数：${content.length}\n` +
         `• 平均句长：${(words.length / sentences.length).toFixed(1)} 词/句`;
}