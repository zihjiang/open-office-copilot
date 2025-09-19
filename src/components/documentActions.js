/**
 * 文档操作组件
 * 提供文档处理功能的UI界面和交互逻辑
 */
import { marked } from 'marked';

class DocumentActions {
  constructor() {
    this.documentService = null;
    this.currentResult = null; // 保存当前处理结果
    this.currentResultForApply = null; // 保存用于应用的转换结果（主要用于排版功能）
    this.container = null;
  }

  /**
   * 将Markdown转换为纯文本
   * @param {string} markdownText - Markdown文本
   * @returns {string} 纯文本
   */
  markdownToPlainText(markdownText) {
    try {
      // 使用marked解析markdown
      const html = marked(markdownText);
      // 创建临时DOM元素来提取纯文本
      const tempDiv = document.createElement('div');
      tempDiv.innerHTML = html;
      return tempDiv.textContent || tempDiv.innerText || '';
    } catch (error) {
      console.error('Markdown转换失败:', error);
      return markdownText; // 如果转换失败，返回原文本
    }
  }

  /**
   * 获取选中文本（Excel环境下包含坐标信息）
   * @returns {Promise<Object>} 包含文本和坐标信息的对象
   */
  async getSelectedTextWithContext() {
    try {
      // 统一获取纯文本内容，不包含坐标信息
      const text = await this.documentService.getSelectedText();
      
      // 检查当前应用类型（仅用于标识，不影响数据获取）
      const { default: OfficeUtils } = await import('../utils/officeUtils.js');
      const currentApp = OfficeUtils.getCurrentOfficeApp();
      const isExcel = currentApp === OfficeUtils.OfficeApps.EXCEL;
      
      return {
        text: text,
        isExcel: isExcel,
        rangeData: null, // 不再获取坐标数据
        plainText: text
      };
    } catch (error) {
      console.error('获取选中文本失败:', error);
      throw error;
    }
  }

  /**
   * 初始化文档操作组件
   * @param {HTMLElement} container - 容器元素
   * @param {DocumentService} documentService - 文档服务实例
   */
  async initialize(container, documentService) {
    this.container = container;
    this.documentService = documentService;
    
    try {
      // 创建操作按钮
      this.createActionButtons();
      
      // 绑定事件监听器
      this.bindEventListeners();
      
      // 绑定设置相关事件
      this.bindSettingsEventListeners();
      
      console.log('文档操作组件初始化完成');
    } catch (error) {
      console.error('文档操作组件初始化失败:', error);
      throw error;
    }
  }

  /**
   * 创建操作按钮HTML
   */
  createActionButtons() {
    if (!this.container) {
      throw new Error('容器元素未设置');
    }

    this.container.innerHTML = `
      <div class="document-actions">
        <div class="action-btn-group">
          <button id="translate-btn" class="action-btn translate-btn" title="翻译选中文本">
            <span class="icon">🌐</span>
            <span class="text">翻译</span>
          </button>
          <button id="translate-settings-btn" class="settings-btn" title="翻译设置">
            <span class="icon">⚙️</span>
          </button>
        </div>
        <div class="action-btn-group">
          <button id="polish-btn" class="action-btn polish-btn" title="润色选中文本">
            <span class="icon">✨</span>
            <span class="text">润色</span>
          </button>
          <button id="polish-settings-btn" class="settings-btn" title="润色设置">
            <span class="icon">⚙️</span>
          </button>
        </div>
        <div class="action-btn-group">
          <button id="summarize-btn" class="action-btn summarize-btn" title="总结选中文本">
            <span class="icon">📝</span>
            <span class="text">总结</span>
          </button>
          <button id="summarize-settings-btn" class="settings-btn" title="总结设置">
            <span class="icon">⚙️</span>
          </button>
        </div>
        <div class="action-btn-group">
          <button id="expand-btn" class="action-btn expand-btn" title="扩写选中文本">
            <span class="icon">📈</span>
            <span class="text">扩写</span>
          </button>
          <button id="expand-settings-btn" class="settings-btn" title="扩写设置">
            <span class="icon">⚙️</span>
          </button>
        </div>
        <div class="action-btn-group">
          <button id="proofread-btn" class="action-btn proofread-btn" title="校对选中文本">
            <span class="icon">🔍</span>
            <span class="text">校对</span>
          </button>
          <button id="proofread-settings-btn" class="settings-btn" title="校对设置">
            <span class="icon">⚙️</span>
          </button>
        </div>
        <div class="action-btn-group">
          <button id="format-btn" class="action-btn format-btn" title="排版选中文本">
            <span class="icon">📐</span>
            <span class="text">排版</span>
          </button>
          <button id="format-settings-btn" class="settings-btn" title="排版设置">
            <span class="icon">⚙️</span>
          </button>
        </div>
      </div>
      
      <!-- 语言选择下拉框 -->
      <div class="language-selector" id="language-selector" style="display: none;">
        <select id="target-language">
          <option value="zh-CN">中文</option>
          <option value="en">English</option>
          <option value="ja">日本語</option>
          <option value="ko">한국어</option>
          <option value="fr">Français</option>
          <option value="de">Deutsch</option>
          <option value="es">Español</option>
          <option value="ru">Русский</option>
        </select>
        <button id="confirm-translate" class="confirm-btn">确认翻译</button>
        <button id="cancel-translate" class="cancel-btn">取消</button>
      </div>
      
      <!-- 进度指示器 -->
      <div class="progress-indicator" id="progress-indicator" style="display: none;">
        <div class="spinner"></div>
        <span class="progress-text">处理中...</span>
      </div>
      
      <!-- 结果预览 -->
      <div class="result-preview" id="result-preview" style="display: none;">
        <div class="preview-header">
          <span class="preview-title">处理结果预览</span>
          <button class="close-preview" id="close-preview">×</button>
        </div>
        <div class="preview-content" id="preview-content"></div>
        <div class="preview-actions">
          <button id="apply-result" class="apply-btn">应用到文档</button>
          <button id="copy-result" class="copy-btn">复制结果</button>
        </div>
      </div>
      
      <!-- 提示词设置弹窗 -->
      <div class="prompt-settings-modal" id="prompt-settings-modal" style="display: none;">
        <div class="modal-content">
          <div class="modal-header">
            <h3 id="modal-title">设置提示词</h3>
            <button class="close-modal" id="close-modal">×</button>
          </div>
          <div class="modal-body">
            <div class="form-group">
              <label for="custom-prompt">自定义提示词模板：</label>
              <textarea id="custom-prompt" rows="6" placeholder="输入自定义提示词模板..."></textarea>
              <div class="prompt-help">
                <p>可用变量：</p>
                <ul>
                  <li><code>{text}</code> - 选中的文本内容</li>
                  <li><code>{targetLanguage}</code> - 目标语言（仅翻译功能）</li>
                  <li><code>{style}</code> - 文本风格（仅润色功能）</li>
                </ul>
              </div>
            </div>
          </div>
          <div class="modal-footer">
            <button id="save-prompt" class="save-btn">保存</button>
            <button id="reset-prompt" class="reset-btn">重置为默认</button>
            <button id="cancel-prompt" class="cancel-btn">取消</button>
          </div>
        </div>
      </div>
    `;
  }

  /**
   * 绑定事件监听器
   */
  bindEventListeners() {
    // 翻译相关事件
    document.getElementById('translate-btn')?.addEventListener('click', () => {
      this.handleTranslateClick();
    });
    document.getElementById('translate-settings-btn')?.addEventListener('click', () => {
      this.openPromptSettings('translate', '翻译设置');
    });
    
    // 润色相关事件
    document.getElementById('polish-btn')?.addEventListener('click', () => {
      this.handlePolishClick();
    });
    document.getElementById('polish-settings-btn')?.addEventListener('click', () => {
      this.openPromptSettings('polish', '润色设置');
    });
    
    // 总结相关事件
    document.getElementById('summarize-btn')?.addEventListener('click', () => {
      this.handleSummarizeClick();
    });
    document.getElementById('summarize-settings-btn')?.addEventListener('click', () => {
      this.openPromptSettings('summarize', '总结设置');
    });
    
    // 扩写相关事件
    document.getElementById('expand-btn')?.addEventListener('click', () => {
      this.handleExpandClick();
    });
    document.getElementById('expand-settings-btn')?.addEventListener('click', () => {
      this.openPromptSettings('expand', '扩写设置');
    });
    
    // 校对相关事件
    document.getElementById('proofread-btn')?.addEventListener('click', () => {
      this.handleProofreadClick();
    });
    document.getElementById('proofread-settings-btn')?.addEventListener('click', () => {
      this.openPromptSettings('proofread', '校对设置');
    });
    
    // 排版相关事件
    document.getElementById('format-btn')?.addEventListener('click', () => {
      this.handleFormatClick();
    });
    document.getElementById('format-settings-btn')?.addEventListener('click', () => {
      this.openPromptSettings('format', '排版设置');
    });
    
    // 语言选择器事件
    document.getElementById('confirm-translate')?.addEventListener('click', () => {
      this.confirmTranslate();
    });
    document.getElementById('cancel-translate')?.addEventListener('click', () => {
      this.cancelTranslate();
    });
    
    // 结果预览事件
    document.getElementById('close-preview')?.addEventListener('click', () => {
      this.closePreview();
    });
    document.getElementById('apply-result')?.addEventListener('click', () => {
      this.applyResult();
    });
    document.getElementById('copy-result')?.addEventListener('click', () => {
      this.copyResult();
    });
  }

  /**
   * 处理翻译按钮点击
   */
  async handleTranslateClick() {
    try {
      const selectedText = await this.documentService.getSelectedText();
      if (!selectedText || selectedText.trim() === '') {
        this.showNotification('请先选中要翻译的文本', 'warning');
        return;
      }

      // 显示语言选择器
      this.showLanguageSelector();
    } catch (error) {
      console.error('获取选中文本失败:', error);
      
      // 根据当前Office应用提供具体的错误提示
      const { default: OfficeUtils } = await import('../utils/officeUtils.js');
      const currentApp = OfficeUtils.getCurrentOfficeApp();
      
      let errorMessage = '获取文本失败';
      if (currentApp === OfficeUtils.OfficeApps.POWERPOINT) {
        errorMessage = 'PPT中获取文本失败，请尝试：\n1. 双击文本框进入编辑模式后选择文本\n2. 或者选中整个文本框后再点击翻译';
      } else if (currentApp === OfficeUtils.OfficeApps.WORD) {
        errorMessage = 'Word中获取文本失败，请确保已选中文本内容';
      } else if (currentApp === OfficeUtils.OfficeApps.EXCEL) {
        errorMessage = 'Excel中获取文本失败，请选中包含文本的单元格';
      }
      
      this.showNotification(errorMessage, 'error');
    }
  }

  /**
   * 处理润色按钮点击
   */
  async handlePolishClick() {
    try {
      const textContext = await this.getSelectedTextWithContext();
      if (!textContext.text || textContext.text.trim() === '') {
        this.showNotification('请先选中要润色的文本', 'warning');
        return;
      }

      this.showProgress('正在润色文本...');
      
      // 使用流式处理
      let result = '';
      await this.documentService.polishSelectedTextStream(
        '正式', // style 参数
        (chunk) => {
          // onChunk 回调
          result += chunk;
          this.updatePreviewContent(result);
        },
        () => {
          // onComplete 回调
          this.currentResult = result;
          // 将Markdown转换为纯文本用于应用到文档
          this.currentResultForApply = this.markdownToPlainText(result);
          this.hideProgress();
          this.showResultPreview(result, '润色结果');
        },
        (error) => {
          // onError 回调
          this.hideProgress();
          console.error('润色失败:', error);
          this.showNotification('润色失败，请重试', 'error');
        },
        textContext.text
      );
    } catch (error) {
      this.hideProgress();
      console.error('润色操作失败:', error);
      
      // 根据当前Office应用提供具体的错误提示
      const { default: OfficeUtils } = await import('../utils/officeUtils.js');
      const currentApp = OfficeUtils.getCurrentOfficeApp();
      
      let errorMessage = '获取文本失败';
      if (currentApp === OfficeUtils.OfficeApps.POWERPOINT) {
        errorMessage = 'PPT中获取文本失败，请尝试：\n1. 双击文本框进入编辑模式后选择文本\n2. 或者选中整个文本框后再点击润色';
      } else if (currentApp === OfficeUtils.OfficeApps.WORD) {
        errorMessage = 'Word中获取文本失败，请确保已选中文本内容';
      } else if (currentApp === OfficeUtils.OfficeApps.EXCEL) {
        errorMessage = 'Excel中获取文本失败，请选中包含文本的单元格';
      }
      
      this.showNotification(errorMessage, 'error');
    }
  }

  /**
   * 处理总结按钮点击
   */
  async handleSummarizeClick() {
    try {
      const textContext = await this.getSelectedTextWithContext();
      if (!textContext.text || textContext.text.trim() === '') {
        this.showNotification('请先选中要总结的文本', 'warning');
        return;
      }

      this.showProgress('正在总结文本...');
      
      let result = '';
      await this.documentService.summarizeSelectedTextStream(
        '简要', // 添加缺失的summaryType参数
        (chunk) => {
          result += chunk;
          this.updatePreviewContent(result);
        },
        () => {
          this.currentResult = result;
          // 将Markdown转换为纯文本用于应用到文档
          this.currentResultForApply = this.markdownToPlainText(result);
          this.hideProgress();
          this.showResultPreview(result, '总结结果');
        },
        (error) => {
          this.hideProgress();
          console.error('总结失败:', error);
          this.showNotification('总结失败，请重试', 'error');
        },
        textContext.text
      );
    } catch (error) {
      this.hideProgress();
      console.error('总结操作失败:', error);
      this.showNotification('总结操作失败', 'error');
    }
  }

  /**
   * 处理扩写按钮点击
   */
  async handleExpandClick() {
    try {
      const textContext = await this.getSelectedTextWithContext();
      if (!textContext.text || textContext.text.trim() === '') {
        this.showNotification('请先选中要扩写的文本', 'warning');
        return;
      }

      this.showProgress('正在扩写文本...');
      
      let result = '';
      await this.documentService.expandTextStream(
        (chunk) => {
          result += chunk;
          this.updatePreviewContent(result);
        },
        () => {
          this.currentResult = result;
          // 将Markdown转换为纯文本用于应用到文档
          this.currentResultForApply = this.markdownToPlainText(result);
          this.hideProgress();
          this.showResultPreview(result, '扩写结果');
        },
        (error) => {
          this.hideProgress();
          console.error('扩写失败:', error);
          this.showNotification('扩写失败，请重试', 'error');
        },
        textContext.text
      );
    } catch (error) {
      this.hideProgress();
      console.error('扩写操作失败:', error);
      this.showNotification('扩写操作失败', 'error');
    }
  }

  /**
   * 处理校对按钮点击
   */
  async handleProofreadClick() {
    try {
      const textContext = await this.getSelectedTextWithContext();
      if (!textContext.text || textContext.text.trim() === '') {
        this.showNotification('请先选中要校对的文本', 'warning');
        return;
      }

      this.showProgress('正在校对文本...');
      
      let result = '';
      await this.documentService.proofreadTextStream(
        (chunk) => {
          result += chunk;
          this.updatePreviewContent(result);
        },
        () => {
          this.currentResult = result;
          // 将Markdown转换为纯文本用于应用到文档
          this.currentResultForApply = this.markdownToPlainText(result);
          this.hideProgress();
          this.showResultPreview(result, '校对结果');
        },
        (error) => {
          this.hideProgress();
          console.error('校对失败:', error);
          this.showNotification('校对失败，请重试', 'error');
        },
        textContext.text
      );
    } catch (error) {
      this.hideProgress();
      console.error('校对操作失败:', error);
      this.showNotification('校对操作失败', 'error');
    }
  }

  /**
   * 处理排版按钮点击
   */
  async handleFormatClick() {
    try {
      const textContext = await this.getSelectedTextWithContext();
      if (!textContext.text || textContext.text.trim() === '') {
        this.showNotification('请先选中要排版的文本', 'warning');
        return;
      }

      this.showProgress('正在排版文本...');
      
      let result = '';
      await this.documentService.formatTextStream(
        (chunk) => {
          result += chunk;
          this.updatePreviewContent(result);
        },
        () => {
          this.currentResult = result;
          // 对于排版功能，将Markdown转换为纯文本用于应用到文档
          this.currentResultForApply = this.markdownToPlainText(result);
          this.hideProgress();
          this.showResultPreview(result, '排版结果');
        },
        (error) => {
          this.hideProgress();
          console.error('排版失败:', error);
          this.showNotification('排版失败，请重试', 'error');
        },
        textContext.text
      );
    } catch (error) {
      this.hideProgress();
      console.error('排版操作失败:', error);
      this.showNotification('排版操作失败', 'error');
    }
  }

  /**
   * 确认翻译
   */
  async confirmTranslate() {
    try {
      const targetLanguage = document.getElementById('target-language').value;
      const textContext = await this.getSelectedTextWithContext();
      
      this.hideLanguageSelector();
      this.showProgress('正在翻译文本...');
      
      let result = '';
      await this.documentService.translateSelectedTextStream(
        targetLanguage,
        (chunk) => {
          result += chunk;
          this.updatePreviewContent(result);
        },
        () => {
          this.currentResult = result;
          // 将Markdown转换为纯文本用于应用到文档
          this.currentResultForApply = this.markdownToPlainText(result);
          this.hideProgress();
          this.showResultPreview(result, '翻译结果');
        },
        (error) => {
          this.hideProgress();
          console.error('翻译失败:', error);
          this.showNotification('翻译失败，请重试', 'error');
        },
        textContext.text
      );
    } catch (error) {
      this.hideProgress();
      console.error('翻译操作失败:', error);
      this.showNotification('翻译操作失败', 'error');
    }
  }

  /**
   * 取消翻译
   */
  cancelTranslate() {
    this.hideLanguageSelector();
  }

  /**
   * 应用结果到文档
   */
  async applyResult() {
    try {
      const resultContent = this.currentResultForApply || this.currentResult || document.getElementById('preview-content').textContent;
      await this.documentService.replaceSelectedText(resultContent);
      this.closePreview();
      this.showNotification('已成功应用到文档', 'success');
    } catch (error) {
      console.error('应用结果失败:', error);
      this.showNotification('应用结果失败', 'error');
    }
  }

  /**
   * 复制结果到剪贴板
   */
  async copyResult() {
    try {
      const resultContent = this.currentResult || document.getElementById('preview-content').textContent;
      await navigator.clipboard.writeText(resultContent);
      this.showNotification('已复制到剪贴板', 'success');
    } catch (error) {
      console.error('复制失败:', error);
      this.showNotification('复制失败', 'error');
    }
  }

  /**
   * 显示语言选择器
   */
  showLanguageSelector() {
    const selector = document.getElementById('language-selector');
    if (selector) {
      selector.style.display = 'block';
    }
  }

  /**
   * 隐藏语言选择器
   */
  hideLanguageSelector() {
    const selector = document.getElementById('language-selector');
    if (selector) {
      selector.style.display = 'none';
    }
  }

  /**
   * 显示进度指示器
   */
  showProgress(message = '处理中...') {
    const indicator = document.getElementById('progress-indicator');
    const text = document.querySelector('.progress-text');
    if (indicator && text) {
      text.textContent = message;
      indicator.style.display = 'block';
    }
  }

  /**
   * 隐藏进度指示器
   */
  hideProgress() {
    const indicator = document.getElementById('progress-indicator');
    if (indicator) {
      indicator.style.display = 'none';
    }
  }

  /**
   * 显示结果预览
   */
  showResultPreview(content, title = '处理结果') {
    const preview = document.getElementById('result-preview');
    const titleElement = document.querySelector('.preview-title');
    const contentElement = document.getElementById('preview-content');
    
    if (preview && titleElement && contentElement) {
      titleElement.textContent = title;
      contentElement.innerHTML = marked(content);
      preview.style.display = 'block';
    }
  }

  /**
   * 更新预览内容（流式更新）
   */
  updatePreviewContent(content) {
    const preview = document.getElementById('result-preview');
    const contentElement = document.getElementById('preview-content');
    
    if (preview && contentElement) {
      // 如果预览窗口还没显示，先显示它
      if (preview.style.display === 'none') {
        preview.style.display = 'block';
      }
      
      // 更新内容
      contentElement.innerHTML = marked(content);
      
      // 滚动到底部
      contentElement.scrollTop = contentElement.scrollHeight;
    }
  }

  /**
   * 关闭预览
   */
  closePreview() {
    const preview = document.getElementById('result-preview');
    if (preview) {
      preview.style.display = 'none';
    }
  }

  /**
   * 显示通知消息
   */
  showNotification(message, type = 'info') {
    // 创建通知元素
    const notification = document.createElement('div');
    notification.className = `notification notification-${type}`;
    notification.textContent = message;
    
    // 添加到页面
    document.body.appendChild(notification);
    
    // 3秒后自动移除
    setTimeout(() => {
      if (notification.parentNode) {
        notification.parentNode.removeChild(notification);
      }
    }, 3000);
  }

  /**
   * 绑定设置相关事件监听器
   */
  bindSettingsEventListeners() {
    // 模态框关闭事件
    document.getElementById('close-modal')?.addEventListener('click', () => {
      this.closePromptSettings();
    });
    
    document.getElementById('cancel-prompt')?.addEventListener('click', () => {
      this.closePromptSettings();
    });
    
    // 保存设置事件
    document.getElementById('save-prompt')?.addEventListener('click', () => {
      this.savePromptSettings();
    });
    
    // 重置设置事件
    document.getElementById('reset-prompt')?.addEventListener('click', () => {
      this.resetPromptSettings();
    });
    
    // 点击模态框外部关闭
    document.getElementById('prompt-settings-modal')?.addEventListener('click', (e) => {
      if (e.target.id === 'prompt-settings-modal') {
        this.closePromptSettings();
      }
    });
  }

  /**
   * 打开提示词设置
   */
  openPromptSettings(action, title) {
    const modal = document.getElementById('prompt-settings-modal');
    const modalTitle = document.getElementById('modal-title');
    const promptTextarea = document.getElementById('custom-prompt');
    
    if (modal && modalTitle && promptTextarea) {
      modalTitle.textContent = title;
      
      // 获取当前提示词模板
      const { configManager } = this.documentService;
      const currentPrompt = configManager.get(`documentPrompts.${action}`);
      promptTextarea.value = currentPrompt || '';
      
      // 保存当前操作类型
      modal.dataset.action = action;
      
      modal.style.display = 'block';
    }
  }

  /**
   * 关闭提示词设置
   */
  closePromptSettings() {
    const modal = document.getElementById('prompt-settings-modal');
    if (modal) {
      modal.style.display = 'none';
    }
  }

  /**
   * 保存提示词设置
   */
  savePromptSettings() {
    const modal = document.getElementById('prompt-settings-modal');
    const promptTextarea = document.getElementById('custom-prompt');
    
    if (modal && promptTextarea) {
      const action = modal.dataset.action;
      const customPrompt = promptTextarea.value.trim();
      
      if (customPrompt) {
        // 保存自定义提示词
        const { configManager } = this.documentService;
        configManager.set(`documentPrompts.${action}`, customPrompt);
        this.showNotification('提示词设置已保存', 'success');
      } else {
        this.showNotification('请输入有效的提示词模板', 'warning');
        return;
      }
      
      this.closePromptSettings();
    }
  }

  /**
   * 重置提示词设置
   */
  resetPromptSettings() {
    const modal = document.getElementById('prompt-settings-modal');
    const promptTextarea = document.getElementById('custom-prompt');
    
    if (modal && promptTextarea) {
      const action = modal.dataset.action;
      
      // 重置为默认提示词
      const { configManager } = this.documentService;
      configManager.resetToDefault(`documentPrompts.${action}`);
      
      // 更新文本框内容
      const defaultPrompt = configManager.get(`documentPrompts.${action}`);
      promptTextarea.value = defaultPrompt || '';
      
      this.showNotification('已重置为默认提示词', 'success');
    }
  }
}

// 导出模块
if (typeof module !== 'undefined' && module.exports) {
  module.exports = DocumentActions;
} else if (typeof window !== 'undefined') {
  window.DocumentActions = DocumentActions;
}

export default DocumentActions;