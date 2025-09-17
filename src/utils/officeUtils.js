/**
 * Office工具模块
 * 提供与不同Office应用交互的通用工具函数
 */

/**
 * Office应用类型枚举
 */
const OfficeApps = {
  WORD: 'Word',
  EXCEL: 'Excel',
  POWERPOINT: 'PowerPoint',
  OUTLOOK: 'Outlook'
};

/**
 * 获取当前Office应用类型
 * @returns {string} 当前Office应用类型
 */
function getCurrentOfficeApp() {
  if (typeof Office === 'undefined') {
    return null;
  }
  
  switch (Office.context.host) {
    case Office.HostType.Word:
      return OfficeApps.WORD;
    case Office.HostType.Excel:
      return OfficeApps.EXCEL;
    case Office.HostType.PowerPoint:
      return OfficeApps.POWERPOINT;
    case Office.HostType.Outlook:
      return OfficeApps.OUTLOOK;
    default:
      return 'Unknown';
  }
}

/**
 * 检查Office是否已准备就绪
 * @returns {boolean} Office是否已准备就绪
 */
function isOfficeReady() {
  return typeof Office !== 'undefined' && Office.context && Office.context.host;
}

/**
 * Word相关工具函数
 */
const WordUtils = {
  /**
   * 获取文档全文
   * @returns {Promise<string>} 文档内容
   */
  async getDocumentText() {
    return new Promise((resolve, reject) => {
      Word.run(async (context) => {
        try {
          const body = context.document.body;
          body.load('text');
          await context.sync();
          resolve(body.text);
        } catch (error) {
          reject(error);
        }
      });
    });
  },

  /**
   * 获取选中的文本
   * @returns {Promise<string>} 选中的文本
   */
  async getSelectedText() {
    return new Promise((resolve, reject) => {
      Word.run(async (context) => {
        try {
          const selection = context.document.getSelection();
          selection.load('text');
          await context.sync();
          resolve(selection.text);
        } catch (error) {
          reject(error);
        }
      });
    });
  },

  /**
   * 插入文本到当前位置
   * @param {string} text - 要插入的文本
   * @param {string} insertLocation - 插入位置 ('Replace', 'Start', 'End', 'Before', 'After')
   * @returns {Promise<void>}
   */
  async insertText(text, insertLocation = 'Replace') {
    return new Promise((resolve, reject) => {
      Word.run(async (context) => {
        try {
          const selection = context.document.getSelection();
          
          // 处理文本格式，保持段落结构
          const processedText = this.processTextForInsertion(text);
          
          // 直接插入文本，简化操作避免API错误
          selection.insertText(processedText, insertLocation);
          
          await context.sync();
          resolve();
        } catch (error) {
          console.error('Word insertText 错误:', error);
          reject(error);
        }
      });
    });
  },

  /**
   * 处理文本以便更好地插入到Word文档中
   * @param {string} text - 原始文本
   * @returns {string} 处理后的文本
   */
  processTextForInsertion(text) {
    if (!text) return '';
    
    // 简化文本处理，避免复杂的正则表达式导致API错误
    let processedText = text
      // 确保段落间有适当的换行
      .replace(/\n\n+/g, '\n\n')
      // 移除多余的空格，但保持基本格式
      .replace(/[ \t]+/g, ' ')
      // 移除行尾空格
      .replace(/[ \t]+$/gm, '')
      // 移除行首空格（除了换行后的第一个字符）
      .replace(/^[ \t]+/gm, '');
    
    return processedText;
  },

  /**
   * 替换选中的文本
   * @param {string} newText - 新文本
   * @returns {Promise<void>}
   */
  async replaceSelectedText(newText) {
    return new Promise((resolve, reject) => {
      Word.run(async (context) => {
        try {
          const selection = context.document.getSelection();
          selection.load(['text', 'isEmpty']);
          await context.sync();
          
          // 检查是否有选中的文本
          if (selection.isEmpty || !selection.text || selection.text.trim() === '') {
            throw new Error('请先选中要替换的文本');
          }
          
          // 处理文本格式，保持段落结构
          const processedText = this.processTextForInsertion(newText);
          
          // 使用更安全的方法：先清除选中内容，再插入新文本
          selection.clear();
          await context.sync();
          
          // 获取当前光标位置并插入文本
          const currentSelection = context.document.getSelection();
          currentSelection.insertText(processedText, 'Replace');
          
          await context.sync();
          resolve();
        } catch (error) {
          console.error('Word replaceSelectedText 错误:', error);
          // 如果上述方法失败，尝试使用传统的Common API方法
          try {
            await this.fallbackReplaceText(newText);
            resolve();
          } catch (fallbackError) {
            console.error('备用替换方法也失败:', fallbackError);
            reject(error);
          }
        }
      });
    });
  },

  // 备用的文本替换方法，使用Common API
  async fallbackReplaceText(newText) {
    return new Promise((resolve, reject) => {
      // 使用Common API作为备用方案
      Office.context.document.getSelectedDataAsync(
        Office.CoercionType.Text,
        (result) => {
          if (result.status === Office.AsyncResultStatus.Failed) {
            reject(new Error('获取选中文本失败: ' + result.error.message));
            return;
          }
          
          if (!result.value || result.value.trim() === '') {
            reject(new Error('请先选中要替换的文本'));
            return;
          }
          
          // 替换选中的文本
          Office.context.document.setSelectedDataAsync(
            newText,
            { coercionType: Office.CoercionType.Text },
            (setResult) => {
              if (setResult.status === Office.AsyncResultStatus.Failed) {
                reject(new Error('替换文本失败: ' + setResult.error.message));
              } else {
                resolve();
              }
            }
          );
        }
      );
    });
  },

  /**
   * 设置选中文本的格式
   * @param {Object} formatOptions - 格式选项
   * @returns {Promise<void>}
   */
  async formatSelectedText(formatOptions) {
    return new Promise((resolve, reject) => {
      Word.run(async (context) => {
        try {
          const selection = context.document.getSelection();
          const font = selection.font;
          
          if (formatOptions.fontName) font.name = formatOptions.fontName;
          if (formatOptions.fontSize) font.size = formatOptions.fontSize;
          if (formatOptions.bold !== undefined) font.bold = formatOptions.bold;
          if (formatOptions.italic !== undefined) font.italic = formatOptions.italic;
          if (formatOptions.underline !== undefined) font.underline = formatOptions.underline;
          if (formatOptions.color) font.color = formatOptions.color;
          
          await context.sync();
          resolve();
        } catch (error) {
          reject(error);
        }
      });
    });
  },

  /**
   * 获取文档统计信息
   * @returns {Promise<Object>} 文档统计信息
   */
  async getDocumentStats() {
    return new Promise((resolve, reject) => {
      Word.run(async (context) => {
        try {
          const body = context.document.body;
          body.load('text');
          await context.sync();
          
          const text = body.text;
          const words = text.split(/\s+/).filter(word => word.length > 0);
          const characters = text.length;
          const charactersNoSpaces = text.replace(/\s/g, '').length;
          const paragraphs = text.split(/\n\s*\n/).filter(p => p.trim().length > 0);
          
          resolve({
            words: words.length,
            characters: characters,
            charactersNoSpaces: charactersNoSpaces,
            paragraphs: paragraphs.length
          });
        } catch (error) {
          reject(error);
        }
      });
    });
  }
};

/**
 * Excel相关工具函数
 */
const ExcelUtils = {
  /**
   * 获取选中区域的数据
   * @returns {Promise<Array>} 选中区域的数据
   */
  async getSelectedRange() {
    return new Promise((resolve, reject) => {
      Excel.run(async (context) => {
        try {
          const range = context.workbook.getSelectedRange();
          range.load(['values', 'formulas', 'address', 'rowCount', 'columnCount']);
          await context.sync();
          
          resolve({
            values: range.values,
            formulas: range.formulas,
            address: range.address,
            rowCount: range.rowCount,
            columnCount: range.columnCount
          });
        } catch (error) {
          reject(error);
        }
      });
    });
  },

  /**
   * 获取选中区域的详细数据（包含坐标信息）
   * @returns {Promise<Object>} 包含坐标信息的详细数据
   */
  async getSelectedRangeWithCoordinates() {
    return new Promise((resolve, reject) => {
      Excel.run(async (context) => {
        try {
          const range = context.workbook.getSelectedRange();
          const worksheet = context.workbook.worksheets.getActiveWorksheet();
          
          // 加载范围的基本信息
          range.load(['values', 'formulas', 'address', 'rowCount', 'columnCount', 'rowIndex', 'columnIndex']);
          worksheet.load(['name']);
          await context.sync();
          
          // 解析地址获取起始位置
          const address = range.address;
          const startRow = range.rowIndex + 1; // Excel行号从1开始
          const startCol = range.columnIndex;
          
          // 构建带坐标的数据结构
          const cellsWithCoordinates = [];
          const values = range.values;
          const formulas = range.formulas;
          
          for (let row = 0; row < range.rowCount; row++) {
            for (let col = 0; col < range.columnCount; col++) {
              const excelRow = startRow + row;
              const excelCol = this.numberToColumnLetter(startCol + col);
              const cellAddress = `${excelCol}${excelRow}`;
              
              cellsWithCoordinates.push({
                address: cellAddress,
                fullAddress: `${worksheet.name}!${cellAddress}`,
                row: excelRow,
                column: excelCol,
                columnIndex: startCol + col,
                value: values[row] ? values[row][col] : '',
                formula: formulas[row] ? formulas[row][col] : '',
                displayValue: values[row] ? String(values[row][col] || '') : ''
              });
            }
          }
          
          resolve({
            range: {
              address: address,
              fullAddress: `${worksheet.name}!${address}`,
              startRow: startRow,
              startColumn: this.numberToColumnLetter(startCol),
              rowCount: range.rowCount,
              columnCount: range.columnCount
            },
            worksheet: {
              name: worksheet.name
            },
            cells: cellsWithCoordinates,
            values: values,
            formulas: formulas
          });
        } catch (error) {
          reject(error);
        }
      });
    });
  },

  /**
   * 将列索引转换为Excel列字母
   * @param {number} columnIndex - 列索引（从0开始）
   * @returns {string} Excel列字母（如A, B, C, ..., AA, AB等）
   */
  numberToColumnLetter(columnIndex) {
    let result = '';
    while (columnIndex >= 0) {
      result = String.fromCharCode(65 + (columnIndex % 26)) + result;
      columnIndex = Math.floor(columnIndex / 26) - 1;
    }
    return result;
  },

  /**
   * 获取选中区域的文本内容
   * @returns {Promise<string>} 选中区域的文本内容
   */
  async getSelectedText() {
    return new Promise((resolve, reject) => {
      Excel.run(async (context) => {
        try {
          const range = context.workbook.getSelectedRange();
          range.load(['values', 'text']);
          await context.sync();
          
          // 将二维数组转换为文本字符串
          const textArray = range.text;
          const textContent = textArray.map(row => row.join('\t')).join('\n');
          resolve(textContent);
        } catch (error) {
          reject(error);
        }
      });
    });
  },

  /**
   * 替换选中区域的文本内容
   * @param {string} newText - 新的文本内容
   * @returns {Promise<void>}
   */
  async replaceSelectedText(newText) {
    return new Promise((resolve, reject) => {
      Excel.run(async (context) => {
        try {
          const range = context.workbook.getSelectedRange();
          
          // 将文本按行和列分割
          const rows = newText.split('\n');
          const values = rows.map(row => row.split('\t'));
          
          // 如果新文本只有一个单元格，直接设置
          if (values.length === 1 && values[0].length === 1) {
            range.values = [[newText]];
          } else {
            range.values = values;
          }
          
          await context.sync();
          resolve();
        } catch (error) {
          reject(error);
        }
      });
    });
  },

  /**
   * 设置选中区域的值
   * @param {Array} values - 要设置的值
   * @returns {Promise<void>}
   */
  async setSelectedRangeValues(values) {
    return new Promise((resolve, reject) => {
      Excel.run(async (context) => {
        try {
          const range = context.workbook.getSelectedRange();
          range.values = values;
          await context.sync();
          resolve();
        } catch (error) {
          reject(error);
        }
      });
    });
  },

  /**
   * 分析数值数据
   * @param {Array} data - 数据数组
   * @returns {Object} 分析结果
   */
  analyzeNumericData(data) {
    const flatData = data.flat().filter(value => 
      typeof value === 'number' && !isNaN(value)
    );
    
    if (flatData.length === 0) {
      return { error: '没有有效的数值数据' };
    }
    
    const sum = flatData.reduce((a, b) => a + b, 0);
    const mean = sum / flatData.length;
    const max = Math.max(...flatData);
    const min = Math.min(...flatData);
    const range = max - min;
    
    // 计算标准差
    const variance = flatData.reduce((acc, val) => acc + Math.pow(val - mean, 2), 0) / flatData.length;
    const standardDeviation = Math.sqrt(variance);
    
    // 计算中位数
    const sorted = [...flatData].sort((a, b) => a - b);
    const median = sorted.length % 2 === 0
      ? (sorted[sorted.length / 2 - 1] + sorted[sorted.length / 2]) / 2
      : sorted[Math.floor(sorted.length / 2)];
    
    return {
      count: flatData.length,
      sum: sum,
      mean: mean,
      median: median,
      max: max,
      min: min,
      range: range,
      standardDeviation: standardDeviation,
      variance: variance
    };
  },

  /**
   * 创建图表
   * @param {string} chartType - 图表类型
   * @param {Array} data - 数据
   * @param {Object} options - 图表选项
   * @returns {Promise<void>}
   */
  async createChart(chartType, data, options = {}) {
    return new Promise((resolve, reject) => {
      Excel.run(async (context) => {
        try {
          const worksheet = context.workbook.worksheets.getActiveWorksheet();
          const range = worksheet.getUsedRange();
          
          const chart = worksheet.charts.add(chartType, range, 'Auto');
          
          if (options.title) {
            chart.title.text = options.title;
          }
          
          if (options.position) {
            chart.top = options.position.top || 100;
            chart.left = options.position.left || 100;
          }
          
          await context.sync();
          resolve();
        } catch (error) {
          reject(error);
        }
      });
    });
  }
};

/**
 * PowerPoint相关工具函数
 */
const PowerPointUtils = {
  /**
   * 获取当前幻灯片的文本内容
   * @returns {Promise<string>} 幻灯片文本内容
   */
  async getCurrentSlideText() {
    return new Promise((resolve, reject) => {
      PowerPoint.run(async (context) => {
        try {
          const slide = context.presentation.getSelectedSlides().getItemAt(0);
          const shapes = slide.shapes;
          shapes.load('items');
          await context.sync();
          
          let allText = '';
          for (let i = 0; i < shapes.items.length; i++) {
            const shape = shapes.items[i];
            if (shape.textFrame) {
              shape.textFrame.load('textRange');
              await context.sync();
              allText += shape.textFrame.textRange.text + '\n';
            }
          }
          
          resolve(allText.trim());
        } catch (error) {
          reject(error);
        }
      });
    });
  },

  /**
   * 获取选中的文本内容
   * @returns {Promise<string>} 选中的文本内容
   */
  async getSelectedText() {
    return new Promise((resolve, reject) => {
      // 首先尝试使用Common API获取选中文本
      Office.context.document.getSelectedDataAsync(
        Office.CoercionType.Text,
        async (result) => {
          if (result.status === Office.AsyncResultStatus.Succeeded && result.value && result.value.trim() !== '') {
            // 成功获取到选中文本
            resolve(result.value);
            return;
          }
          
          // 如果Common API失败，尝试使用PowerPoint特定API
          try {
            await PowerPoint.run(async (context) => {
              // 尝试获取选中的形状
              const selection = context.presentation.getSelectedShapes();
              selection.load('items');
              await context.sync();
              
              if (selection.items.length > 0) {
                const shape = selection.items[0];
                if (shape.textFrame) {
                  shape.textFrame.load('textRange');
                  await context.sync();
                  const text = shape.textFrame.textRange.text;
                  if (text && text.trim() !== '') {
                    resolve(text);
                    return;
                  }
                }
              }
              
              // 如果都没有获取到文本，抛出错误
              reject(new Error('没有选中任何文本'));
            });
          } catch (error) {
            // PowerPoint API也失败了，抛出更友好的错误信息
            reject(new Error('获取选中文本失败，请确保已选中文本内容'));
          }
        }
      );
    });
  },

  /**
   * 替换选中的文本内容
   * @param {string} newText - 新的文本内容
   * @returns {Promise<void>}
   */
  async replaceSelectedText(newText) {
    return new Promise((resolve, reject) => {
      // 首先尝试使用Common API替换选中文本
      Office.context.document.setSelectedDataAsync(
        newText,
        { coercionType: Office.CoercionType.Text },
        async (result) => {
          if (result.status === Office.AsyncResultStatus.Succeeded) {
            // 成功替换文本
            resolve();
            return;
          }
          
          // 如果Common API失败，尝试使用PowerPoint特定API
          try {
            await PowerPoint.run(async (context) => {
              const selection = context.presentation.getSelectedShapes();
              selection.load('items');
              await context.sync();
              
              if (selection.items.length > 0) {
                const shape = selection.items[0];
                if (shape.textFrame) {
                  shape.textFrame.textRange.text = newText;
                  await context.sync();
                  resolve();
                } else {
                  reject(new Error('选中的形状不包含文本'));
                }
              } else {
                reject(new Error('没有选中的形状或文本'));
              }
            });
          } catch (error) {
            reject(new Error(`替换文本失败: ${error.message}`));
          }
        }
      );
    });
  },

  /**
   * 在当前幻灯片添加文本框
   * @param {string} text - 文本内容
   * @param {Object} position - 位置信息
   * @returns {Promise<void>}
   */
  async addTextBox(text, position = {}) {
    return new Promise((resolve, reject) => {
      PowerPoint.run(async (context) => {
        try {
          const slide = context.presentation.getSelectedSlides().getItemAt(0);
          const textBox = slide.shapes.addTextBox(text, {
            left: position.left || 100,
            top: position.top || 100,
            width: position.width || 300,
            height: position.height || 100
          });
          
          await context.sync();
          resolve();
        } catch (error) {
          reject(error);
        }
      });
    });
  },

  /**
   * 获取演示文稿统计信息
   * @returns {Promise<Object>} 演示文稿统计信息
   */
  async getPresentationStats() {
    return new Promise((resolve, reject) => {
      PowerPoint.run(async (context) => {
        try {
          const presentation = context.presentation;
          const slides = presentation.slides;
          slides.load('items');
          await context.sync();
          
          let totalTextLength = 0;
          let totalShapes = 0;
          
          for (let i = 0; i < slides.items.length; i++) {
            const slide = slides.items[i];
            const shapes = slide.shapes;
            shapes.load('items');
            await context.sync();
            
            totalShapes += shapes.items.length;
            
            for (let j = 0; j < shapes.items.length; j++) {
              const shape = shapes.items[j];
              if (shape.textFrame) {
                shape.textFrame.load('textRange');
                await context.sync();
                totalTextLength += shape.textFrame.textRange.text.length;
              }
            }
          }
          
          resolve({
            slideCount: slides.items.length,
            totalShapes: totalShapes,
            totalTextLength: totalTextLength,
            averageShapesPerSlide: Math.round(totalShapes / slides.items.length),
            averageTextPerSlide: Math.round(totalTextLength / slides.items.length)
          });
        } catch (error) {
          reject(error);
        }
      });
    });
  }
};

/**
 * 通用工具函数
 */
const CommonUtils = {
  /**
   * 显示通知消息
   * @param {string} title - 通知标题
   * @param {string} message - 通知消息
   * @param {string} type - 通知类型 ('info', 'success', 'warning', 'error')
   */
  showNotification(title, message, type = 'info') {
    try {
      if (Office.context.ui && Office.context.ui.messageParent) {
        Office.context.ui.messageParent({
          type: 'notification',
          title: title,
          message: message,
          notificationType: type
        });
      } else {
        // 备用方案：使用浏览器通知
        console.log(`${type.toUpperCase()}: ${title} - ${message}`);
        alert(`${title}\n${message}`);
      }
    } catch (error) {
      console.error('显示通知失败:', error);
      alert(`${title}\n${message}`);
    }
  },

  /**
   * 显示进度指示器
   * @param {boolean} show - 是否显示
   * @param {string} message - 进度消息
   */
  showProgress(show, message = '处理中...') {
    const progressElement = document.getElementById('loading');
    if (progressElement) {
      if (show) {
        progressElement.classList.add('show');
        progressElement.textContent = message;
      } else {
        progressElement.classList.remove('show');
      }
    }
  },

  /**
   * 格式化文件大小
   * @param {number} bytes - 字节数
   * @returns {string} 格式化后的文件大小
   */
  formatFileSize(bytes) {
    if (bytes === 0) return '0 Bytes';
    
    const k = 1024;
    const sizes = ['Bytes', 'KB', 'MB', 'GB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    
    return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
  },

  /**
   * 防抖函数
   * @param {Function} func - 要防抖的函数
   * @param {number} wait - 等待时间（毫秒）
   * @returns {Function} 防抖后的函数
   */
  debounce(func, wait) {
    let timeout;
    return function executedFunction(...args) {
      const later = () => {
        clearTimeout(timeout);
        func(...args);
      };
      clearTimeout(timeout);
      timeout = setTimeout(later, wait);
    };
  },

  /**
   * 节流函数
   * @param {Function} func - 要节流的函数
   * @param {number} limit - 限制时间（毫秒）
   * @returns {Function} 节流后的函数
   */
  throttle(func, limit) {
    let inThrottle;
    return function executedFunction(...args) {
      if (!inThrottle) {
        func.apply(this, args);
        inThrottle = true;
        setTimeout(() => inThrottle = false, limit);
      }
    };
  }
};

// 导出所有工具
const OfficeUtils = {
  OfficeApps,
  getCurrentOfficeApp,
  isOfficeReady,
  Word: WordUtils,
  Excel: ExcelUtils,
  PowerPoint: PowerPointUtils,
  Common: CommonUtils
};

// 模块导出
if (typeof module !== 'undefined' && module.exports) {
  module.exports = OfficeUtils;
} else if (typeof window !== 'undefined') {
  window.OfficeUtils = OfficeUtils;
}

export default OfficeUtils;