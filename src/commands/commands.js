/* global Office */

// Office初始化
Office.onReady(() => {
  console.log('Office命令处理器已准备就绪');
});

/**
 * 显示任务面板
 * 这个函数会被Office调用来显示插件的任务面板
 */
function showTaskpane() {
  // 这个函数由Office自动处理，不需要额外的实现
  console.log('显示任务面板');
}

/**
 * 快速总结命令
 * 直接从功能区按钮调用的快速总结功能
 */
function quickSummarize() {
  try {
    // 获取当前文档内容并进行总结
    Office.context.document.body.load('text');
    Office.context.sync().then(() => {
      const content = Office.context.document.body.text;
      
      if (content && content.trim().length > 0) {
        // 在这里可以调用AI API进行总结
        // 目前显示一个简单的通知
        Office.context.ui.displayDialogAsync(
          'https://localhost:3000/taskpane.html',
          { height: 60, width: 40 }
        );
      } else {
        // 显示错误消息
        showNotification('文档内容为空', '请先添加一些内容再进行总结。');
      }
    });
  } catch (error) {
    console.error('快速总结出错:', error);
    showNotification('错误', '无法执行总结功能。');
  }
}

/**
 * 快速翻译命令
 * 直接从功能区按钮调用的快速翻译功能
 */
function quickTranslate() {
  try {
    // 获取选中的文本
    Office.context.document.getSelection().load('text');
    Office.context.sync().then(() => {
      const selectedText = Office.context.document.getSelection().text;
      
      if (selectedText && selectedText.trim().length > 0) {
        // 在这里可以调用翻译API
        // 目前打开任务面板
        Office.context.ui.displayDialogAsync(
          'https://localhost:3000/taskpane.html',
          { height: 60, width: 40 }
        );
      } else {
        showNotification('未选中文本', '请先选中要翻译的文本。');
      }
    });
  } catch (error) {
    console.error('快速翻译出错:', error);
    showNotification('错误', '无法执行翻译功能。');
  }
}

/**
 * 显示通知消息
 * @param {string} title - 通知标题
 * @param {string} message - 通知消息
 */
function showNotification(title, message) {
  try {
    Office.context.ui.messageParent({
      type: 'notification',
      title: title,
      message: message
    });
  } catch (error) {
    console.error('显示通知出错:', error);
    // 备用方案：使用浏览器alert
    alert(`${title}: ${message}`);
  }
}

/**
 * 插入AI生成的内容
 * @param {string} content - 要插入的内容
 */
function insertAIContent(content) {
  try {
    Office.context.document.getSelection().insertText(
      content,
      Office.InsertLocation.replace
    );
    Office.context.sync();
  } catch (error) {
    console.error('插入内容出错:', error);
    showNotification('错误', '无法插入生成的内容。');
  }
}

/**
 * 格式化选中的文本
 * @param {Object} formatOptions - 格式选项
 */
function formatSelectedText(formatOptions = {}) {
  try {
    const selection = Office.context.document.getSelection();
    
    // 应用字体格式
    if (formatOptions.fontName) {
      selection.font.name = formatOptions.fontName;
    }
    
    if (formatOptions.fontSize) {
      selection.font.size = formatOptions.fontSize;
    }
    
    if (formatOptions.bold !== undefined) {
      selection.font.bold = formatOptions.bold;
    }
    
    if (formatOptions.italic !== undefined) {
      selection.font.italic = formatOptions.italic;
    }
    
    if (formatOptions.color) {
      selection.font.color = formatOptions.color;
    }
    
    Office.context.sync();
    showNotification('格式已应用', '选中文本的格式已更新。');
    
  } catch (error) {
    console.error('格式化文本出错:', error);
    showNotification('错误', '无法应用文本格式。');
  }
}

/**
 * 获取文档统计信息
 * @returns {Promise<Object>} 文档统计信息
 */
async function getDocumentStats() {
  try {
    await Office.context.document.body.load('text');
    await Office.context.sync();
    
    const content = Office.context.document.body.text;
    const words = content.split(/\s+/).filter(word => word.length > 0);
    const characters = content.length;
    const charactersNoSpaces = content.replace(/\s/g, '').length;
    const paragraphs = content.split(/\n\s*\n/).filter(p => p.trim().length > 0);
    
    return {
      words: words.length,
      characters: characters,
      charactersNoSpaces: charactersNoSpaces,
      paragraphs: paragraphs.length
    };
  } catch (error) {
    console.error('获取文档统计出错:', error);
    return null;
  }
}

/**
 * 导出功能供其他模块使用
 */
if (typeof module !== 'undefined' && module.exports) {
  module.exports = {
    showTaskpane,
    quickSummarize,
    quickTranslate,
    showNotification,
    insertAIContent,
    formatSelectedText,
    getDocumentStats
  };
}

// 全局函数注册（供Office调用）
window.showTaskpane = showTaskpane;
window.quickSummarize = quickSummarize;
window.quickTranslate = quickTranslate;