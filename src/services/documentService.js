/**
 * 文档处理服务
 * 提供文档内容的AI处理功能，包括翻译、润色、总结等
 */

import { AIService } from './aiService.js';
import OfficeUtils from '../utils/officeUtils.js';
import { configManager } from '../config/config.js';

export class DocumentService {
  constructor() {
    this.aiService = new AIService();
    this.configManager = configManager;
  }

  /**
   * 翻译选中的文本
   * @param {string} targetLanguage - 目标语言（如：'英文'、'中文'、'日文'等）
   * @param {string} selectedText - 选中的文本（可选，如果不提供则自动获取）
   * @returns {Promise<string>} 翻译结果
   */
  async translateSelectedText(targetLanguage = '英文', selectedText = null) {
    try {
      // 如果没有提供选中文本，尝试从Office获取
      let textToTranslate = selectedText;
      if (!textToTranslate) {
        textToTranslate = await this.getSelectedText();
      }

      if (!textToTranslate || textToTranslate.trim() === '') {
        throw new Error('没有选中任何文本');
      }

      // 获取自定义翻译提示词模板
      const promptTemplate = this.configManager.get('documentPrompts.translate');
      
      // 构建翻译提示词
      const prompt = promptTemplate
        .replace('{targetLanguage}', targetLanguage)
        .replace('{text}', textToTranslate);
      
      // 调用AI服务进行翻译
      const response = await this.aiService.sendMessage(prompt);
      return response.content;
      
    } catch (error) {
      console.error('翻译失败:', error);
      throw new Error(`翻译失败: ${error.message}`);
    }
  }

  /**
   * 润色选中的文本
   * @param {string} style - 润色风格（如：'正式'、'学术'、'商务'、'简洁'等）
   * @param {string} selectedText - 选中的文本（可选，如果不提供则自动获取）
   * @returns {Promise<string>} 润色结果
   */
  async polishSelectedText(style = '正式', selectedText = null) {
    try {
      // 如果没有提供选中文本，尝试从Office获取
      let textToPolish = selectedText;
      if (!textToPolish) {
        textToPolish = await this.getSelectedText();
      }

      if (!textToPolish || textToPolish.trim() === '') {
        throw new Error('没有选中任何文本');
      }

      // 获取自定义润色提示词模板
      const promptTemplate = this.configManager.get('documentPrompts.polish');
      
      // 构建润色提示词
      const prompt = promptTemplate.replace('{text}', textToPolish);
      
      // 调用AI服务进行润色
      const response = await this.aiService.sendMessage(prompt);
      return response.content;
      
    } catch (error) {
      console.error('润色失败:', error);
      throw new Error(`润色失败: ${error.message}`);
    }
  }

  /**
   * 总结选中的文本或整个文档
   * @param {string} summaryType - 总结类型（如：'简要'、'详细'、'要点'等）
   * @param {string} selectedText - 选中的文本（可选，如果不提供则获取整个文档）
   * @returns {Promise<string>} 总结结果
   */
  async summarizeText(summaryType = '简要', selectedText = null) {
    try {
      let textToSummarize = selectedText;
      
      // 如果没有提供文本，尝试获取选中文本或整个文档
      if (!textToSummarize) {
        try {
          textToSummarize = await this.getSelectedText();
        } catch (error) {
          // 如果获取选中文本失败，尝试获取整个文档
          textToSummarize = await this.getDocumentText();
        }
      }

      if (!textToSummarize || textToSummarize.trim() === '') {
        throw new Error('没有找到可总结的文本内容');
      }

      // 获取自定义总结提示词模板
      const promptTemplate = this.configManager.get('documentPrompts.summarize');
      
      // 构建总结提示词
      const prompt = promptTemplate.replace('{text}', textToSummarize);
      
      // 调用AI服务进行总结
      const response = await this.aiService.sendMessage(prompt);
      return response.content;
      
    } catch (error) {
      console.error('总结失败:', error);
      throw new Error(`总结失败: ${error.message}`);
    }
  }

  /**
   * 替换选中的文本
   * @param {string} newText - 新文本内容
   * @returns {Promise<void>}
   */
  async replaceSelectedText(newText) {
    try {
      const currentApp = OfficeUtils.getCurrentOfficeApp();
      
      switch (currentApp) {
        case OfficeUtils.OfficeApps.WORD:
          await OfficeUtils.Word.replaceSelectedText(newText);
          break;
        case OfficeUtils.OfficeApps.EXCEL:
          await OfficeUtils.Excel.replaceSelectedText(newText);
          break;
        case OfficeUtils.OfficeApps.POWERPOINT:
          await OfficeUtils.PowerPoint.replaceSelectedText(newText);
          break;
        default:
          throw new Error('当前Office应用不支持文本替换功能');
      }
    } catch (error) {
      console.error('替换文本失败:', error);
      
      // 处理特定的Word API错误
      if (error.message && error.message.includes('0x800A16C6')) {
        throw new Error('文本替换失败：请确保已选中文本，或者尝试重新选择文本后再试');
      }
      
      // 处理其他常见错误
      if (error.message && error.message.includes('InvalidSelection')) {
        throw new Error('文本替换失败：请先选中要替换的文本');
      }
      
      throw new Error(`替换文本失败: ${error.message || '未知错误'}`);
    }
  }

  /**
   * 获取选中的文本
   * @returns {Promise<string>} 选中的文本
   */
  async getSelectedText() {
    try {
      const currentApp = OfficeUtils.getCurrentOfficeApp();
      
      switch (currentApp) {
        case OfficeUtils.OfficeApps.WORD:
          return await OfficeUtils.Word.getSelectedText();
        case OfficeUtils.OfficeApps.EXCEL:
          return await OfficeUtils.Excel.getSelectedText();
        case OfficeUtils.OfficeApps.POWERPOINT:
          return await OfficeUtils.PowerPoint.getSelectedText();
        default:
          throw new Error('当前Office应用不支持获取选中文本');
      }
    } catch (error) {
      console.error('获取选中文本失败:', error);
      throw new Error(`获取选中文本失败: ${error.message}`);
    }
  }

  /**
   * 获取Excel选中区域的详细数据（包含坐标信息）
   * @returns {Promise<Object>} 包含坐标信息的详细数据
   */
  async getExcelSelectedRangeWithCoordinates() {
    try {
      const currentApp = OfficeUtils.getCurrentOfficeApp();
      
      if (currentApp !== OfficeUtils.OfficeApps.EXCEL) {
        throw new Error('此功能仅在Excel中可用');
      }
      
      return await OfficeUtils.Excel.getSelectedRangeWithCoordinates();
    } catch (error) {
      console.error('获取Excel坐标数据失败:', error);
      throw new Error(`获取Excel坐标数据失败: ${error.message}`);
    }
  }

  /**
   * 格式化Excel数据为AI可理解的文本（包含坐标信息）
   * @param {Object} rangeData - 包含坐标的Excel数据
   * @returns {string} 格式化后的文本
   */
  formatExcelDataWithCoordinates(rangeData) {
    if (!rangeData || !rangeData.cells) {
      return '';
    }

    let formattedText = `Excel工作表: ${rangeData.worksheet.name}\n`;
    formattedText += `选中区域: ${rangeData.range.fullAddress}\n`;
    formattedText += `区域大小: ${rangeData.range.rowCount}行 × ${rangeData.range.columnCount}列\n\n`;
    
    // 按行组织数据
    const rowData = {};
    rangeData.cells.forEach(cell => {
      if (!rowData[cell.row]) {
        rowData[cell.row] = [];
      }
      rowData[cell.row].push(cell);
    });
    
    // 生成表格格式的文本
    formattedText += '数据内容:\n';
    Object.keys(rowData).sort((a, b) => parseInt(a) - parseInt(b)).forEach(row => {
      const cells = rowData[row].sort((a, b) => a.columnIndex - b.columnIndex);
      const rowText = cells.map(cell => {
        const value = cell.displayValue || '';
        const formula = cell.formula ? ` (公式: ${cell.formula})` : '';
        return `${cell.address}: ${value}${formula}`;
      }).join(' | ');
      formattedText += `第${row}行: ${rowText}\n`;
    });
    
    return formattedText;
  }

  /**
   * 获取整个文档的文本
   * @returns {Promise<string>} 文档文本
   */
  async getDocumentText() {
    try {
      const currentApp = OfficeUtils.getCurrentOfficeApp();
      
      switch (currentApp) {
        case OfficeUtils.OfficeApps.WORD:
          return await OfficeUtils.Word.getDocumentText();
        case OfficeUtils.OfficeApps.EXCEL:
          return await OfficeUtils.Excel.getWorksheetText();
        case OfficeUtils.OfficeApps.POWERPOINT:
          return await OfficeUtils.PowerPoint.getCurrentSlideText();
        default:
          throw new Error('当前Office应用不支持获取文档文本');
      }
    } catch (error) {
      console.error('获取文档文本失败:', error);
      throw new Error(`获取文档文本失败: ${error.message}`);
    }
  }

  /**
   * 流式翻译选中的文本
   * @param {string} targetLanguage - 目标语言
   * @param {Function} onChunk - 接收文本块的回调函数
   * @param {Function} onComplete - 完成时的回调函数
   * @param {Function} onError - 错误时的回调函数
   * @param {string} selectedText - 选中的文本（可选）
   */
  async translateSelectedTextStream(targetLanguage, onChunk, onComplete, onError, selectedText = null) {
    try {
      // 获取要翻译的文本
      let textToTranslate = selectedText;
      if (!textToTranslate) {
        textToTranslate = await this.getSelectedText();
      }

      if (!textToTranslate || textToTranslate.trim() === '') {
        throw new Error('没有选中任何文本');
      }

      // 获取自定义翻译提示词模板
      const promptTemplate = this.configManager.get('documentPrompts.translate');
      
      // 构建翻译提示词
      const prompt = promptTemplate.replace('{targetLanguage}', targetLanguage).replace('{text}', textToTranslate);
      
      // 构建消息格式
      const messages = [{
        role: 'user',
        content: prompt
      }];

      // 调用流式AI服务
      await this.aiService.sendMessageStream(messages, onChunk, onComplete, onError);
      
    } catch (error) {
      console.error('流式翻译失败:', error);
      onError(new Error(`翻译失败: ${error.message}`));
    }
  }

  /**
   * 流式润色选中的文本
   * @param {string} style - 润色风格
   * @param {Function} onChunk - 接收文本块的回调函数
   * @param {Function} onComplete - 完成时的回调函数
   * @param {Function} onError - 错误时的回调函数
   * @param {string} selectedText - 选中的文本（可选）
   */
  async polishSelectedTextStream(style, onChunk, onComplete, onError, selectedText = null) {
    try {
      // 获取要润色的文本
      let textToPolish = selectedText;
      if (!textToPolish) {
        textToPolish = await this.getSelectedText();
      }

      if (!textToPolish || textToPolish.trim() === '') {
        throw new Error('没有选中任何文本');
      }

      // 获取自定义润色提示词模板
      const promptTemplate = this.configManager.get('documentPrompts.polish');
      
      // 构建润色提示词
      const prompt = promptTemplate.replace('{text}', textToPolish);
      
      // 构建消息格式
      const messages = [{
        role: 'user',
        content: prompt
      }];

      // 调用流式AI服务
      await this.aiService.sendMessageStream(messages, onChunk, onComplete, onError);
      
    } catch (error) {
      console.error('流式润色失败:', error);
      onError(new Error(`润色失败: ${error.message}`));
    }
  }

  /**
   * 流式总结选中的文本
   * @param {string} summaryType - 总结类型
   * @param {Function} onChunk - 接收文本块的回调函数
   * @param {Function} onComplete - 完成时的回调函数
   * @param {Function} onError - 错误时的回调函数
   * @param {string} selectedText - 选中的文本（可选）
   */
  async summarizeSelectedTextStream(summaryType, onChunk, onComplete, onError, selectedText = null) {
    try {
      // 获取要总结的文本
      let textToSummarize = selectedText;
      if (!textToSummarize) {
        textToSummarize = await this.getSelectedText();
      }

      if (!textToSummarize || textToSummarize.trim() === '') {
        throw new Error('没有选中任何文本');
      }

      // 获取自定义总结提示词模板
      const promptTemplate = this.configManager.get('documentPrompts.summarize');
      
      // 构建总结提示词
      const prompt = promptTemplate.replace('{text}', textToSummarize);
      
      // 构建消息格式
      const messages = [{
        role: 'user',
        content: prompt
      }];

      // 调用流式AI服务
      await this.aiService.sendMessageStream(messages, onChunk, onComplete, onError);
      
    } catch (error) {
      console.error('流式总结失败:', error);
      onError(new Error(`总结失败: ${error.message}`));
    }
  }

  /**
   * 扩写选中的文本（流式处理）
   * @param {Function} onChunk - 接收数据块的回调函数
   * @param {Function} onComplete - 完成时的回调函数
   * @param {Function} onError - 错误时的回调函数
   * @param {string} selectedText - 选中的文本（可选）
   */
  async expandTextStream(onChunk, onComplete, onError, selectedText = null) {
    try {
      // 如果没有提供选中文本，尝试从Office获取
      let textToExpand = selectedText;
      if (!textToExpand) {
        textToExpand = await this.getSelectedText();
      }

      if (!textToExpand || textToExpand.trim() === '') {
        throw new Error('没有选中任何文本');
      }

      // 获取自定义扩写提示词模板
      const promptTemplate = this.configManager.get('documentPrompts.expand');
      
      // 构建扩写提示词
      const prompt = promptTemplate.replace('{text}', textToExpand);
      
      // 构建消息格式
      const messages = [{
        role: 'user',
        content: prompt
      }];

      // 调用流式AI服务
      await this.aiService.sendMessageStream(messages, onChunk, onComplete, onError);
      
    } catch (error) {
      console.error('扩写失败:', error);
      onError(new Error(`扩写失败: ${error.message}`));
    }
  }

  /**
   * 校对选中的文本（流式处理）
   * @param {Function} onChunk - 接收数据块的回调函数
   * @param {Function} onComplete - 完成时的回调函数
   * @param {Function} onError - 错误时的回调函数
   * @param {string} selectedText - 选中的文本（可选）
   */
  async proofreadTextStream(onChunk, onComplete, onError, selectedText = null) {
    try {
      // 如果没有提供选中文本，尝试从Office获取
      let textToProofread = selectedText;
      if (!textToProofread) {
        textToProofread = await this.getSelectedText();
      }

      if (!textToProofread || textToProofread.trim() === '') {
        throw new Error('没有选中任何文本');
      }

      // 获取自定义校对提示词模板
      const promptTemplate = this.configManager.get('documentPrompts.proofread');
      
      // 构建校对提示词
      const prompt = promptTemplate.replace('{text}', textToProofread);
      
      // 构建消息格式
      const messages = [{
        role: 'user',
        content: prompt
      }];

      // 调用流式AI服务
      await this.aiService.sendMessageStream(messages, onChunk, onComplete, onError);
      
    } catch (error) {
      console.error('校对失败:', error);
      onError(new Error(`校对失败: ${error.message}`));
    }
  }

  /**
   * 排版选中的文本（流式处理）
   * @param {Function} onChunk - 接收数据块的回调函数
   * @param {Function} onComplete - 完成时的回调函数
   * @param {Function} onError - 错误时的回调函数
   * @param {string} selectedText - 选中的文本（可选）
   */
  async formatTextStream(onChunk, onComplete, onError, selectedText = null) {
    try {
      // 如果没有提供选中文本，尝试从Office获取
      let textToFormat = selectedText;
      if (!textToFormat) {
        textToFormat = await this.getSelectedText();
      }

      if (!textToFormat || textToFormat.trim() === '') {
        throw new Error('没有选中任何文本');
      }

      // 获取自定义排版提示词模板
      const promptTemplate = this.configManager.get('documentPrompts.format');
      
      // 构建排版提示词
      const prompt = promptTemplate.replace('{text}', textToFormat);
      
      // 构建消息格式
      const messages = [{
        role: 'user',
        content: prompt
      }];

      // 调用流式AI服务
      await this.aiService.sendMessageStream(messages, onChunk, onComplete, onError);
      
    } catch (error) {
      console.error('排版失败:', error);
      onError(new Error(`排版失败: ${error.message}`));
    }
  }
}

// 导出单例实例
export const documentService = new DocumentService();
export default DocumentService;