/**
 * 聊天界面JavaScript逻辑
 * 实现AI对话功能和界面交互
 */

// 导入AI服务和配置
import { AIService } from '../services/aiService.js';
import { AIConfigManager } from '../config/aiConfig.js';
import { marked } from 'marked';

class ChatInterface {
    constructor(options = {}) {
        this.aiService = options.aiService || new AIService();
        this.configManager = new AIConfigManager();
        this.messageHistory = options.messageHistory;
        this.onQuickAction = options.onQuickAction;
        this.onOfficeIntegration = options.onOfficeIntegration || false;
        this.messages = [];
        this.isConnected = false;
        this.isLoading = false;
        this.currentStreamController = null;
        this.currentSessionId = null;
        
        this.initializeElements();
        this.bindEvents();
        this.loadConfiguration();
        this.initializeSession();
        this.updateConnectionStatus();
    }

    /**
     * 初始化DOM元素引用
     */
    initializeElements() {
        // 主要元素
        this.chatMessages = document.getElementById('chatMessages');
        this.messageInput = document.getElementById('messageInput');
        this.sendButton = document.getElementById('sendButton');
        this.statusDot = document.querySelector('.status-dot');
        this.statusText = document.querySelector('.status-text');
        this.charCount = document.querySelector('.char-count');
        
        // 按钮
        this.settingsButton = document.getElementById('settingsButton');
        this.clearButton = document.getElementById('clearButton');
        
        // 模态框
        this.settingsModal = document.getElementById('settingsModal');
        this.closeModalButton = document.getElementById('closeModal');
        this.saveSettingsButton = document.getElementById('saveSettings');
        this.testConnectionButton = document.getElementById('testConnection');
        
        // AI配置表单元素已移除，配置已移至服务器端
        
        // 加载覆盖层
        this.loadingOverlay = document.getElementById('loadingOverlay');
        
        // 快捷操作按钮
        this.quickActionButtons = document.querySelectorAll('.quick-action-btn');
    }

    /**
     * 绑定事件监听器
     */
    bindEvents() {
        // 发送消息
        this.sendButton.addEventListener('click', () => this.sendMessage());
        this.messageInput.addEventListener('keydown', (e) => {
            if (e.key === 'Enter' && !e.shiftKey) {
                e.preventDefault();
                this.sendMessage();
            }
        });
        
        // 输入框字符计数
        this.messageInput.addEventListener('input', () => this.updateCharCount());
        
        // 设置按钮
        this.settingsButton.addEventListener('click', () => this.openSettings());
        this.clearButton.addEventListener('click', () => this.clearMessages());
        
        // 模态框
        this.closeModalButton.addEventListener('click', () => this.closeSettings());
        this.settingsModal.addEventListener('click', (e) => {
            if (e.target === this.settingsModal) {
                this.closeSettings();
            }
        });
        
        // 设置保存
        this.saveSettingsButton.addEventListener('click', () => this.saveSettings());
        
        // AI配置相关事件已移除，配置由服务器端管理
        
        // 测试连接按钮
        if (this.testConnectionButton) {
            this.testConnectionButton.addEventListener('click', () => this.testConnection());
        }
        
        // 快捷操作
        this.quickActionButtons.forEach(button => {
            button.addEventListener('click', () => {
                const action = button.dataset.action;
                this.handleQuickAction(action);
            });
        });
        
        // 窗口关闭时清理
        window.addEventListener('beforeunload', () => {
            if (this.currentStreamController) {
                this.currentStreamController.abort();
            }
        });
    }

    /**
     * 初始化会话
     */
    async initializeSession() {
        this.currentSessionId = 'session_' + Date.now();
        if (this.onOfficeIntegration) {
            await this.setupOfficeIntegration();
        }
    }

    /**
     * 设置Office集成
     */
    async setupOfficeIntegration() {
        try {
            // 检测Office环境
            if (typeof Office !== 'undefined') {
                await Office.onReady();
                this.showMessage('系统', 'Office集成已启用', 'system');
            }
        } catch (error) {
            console.error('Office集成设置失败:', error);
        }
    }

    /**
     * 获取Office文档内容（包含选中内容和完整文档内容）
     */
    async getOfficeDocumentContent() {
        if (typeof Office === 'undefined') {
            throw new Error('Office环境不可用');
        }

        try {
            // 同时获取选中内容和完整文档内容
            const [selectedContent, fullContent] = await Promise.all([
                this.getSelectedContent(),
                this.getFullDocumentContent()
            ]);

            // 组合选中内容和完整文档内容
            let combinedContent = '';
            
            if (selectedContent && selectedContent.trim()) {
                combinedContent += `=== 用户选中的内容 ===\n${selectedContent}\n\n`;
            }
            
            if (fullContent && fullContent.trim()) {
                combinedContent += `=== 完整文档内容 ===\n${fullContent}`;
            }
            
            console.log('获取到组合文档内容:', combinedContent.length, '字符');
            return combinedContent || '无法获取文档内容';
            
        } catch (error) {
            console.warn('获取文档内容失败:', error);
            return '获取文档内容时发生错误';
        }
    }

    /**
     * 获取选中内容（Excel环境下包含坐标信息）
     */
    async getSelectedContent() {
        // 检查是否为Excel环境
        if (Office.context.host === Office.HostType.Excel) {
            try {
                // 尝试获取带坐标的Excel选中数据
                const selectedRangeData = await this.getExcelSelectedRangeWithCoordinates();
                if (selectedRangeData && selectedRangeData.cells && selectedRangeData.cells.length > 0) {
                    const formattedText = this.formatExcelDataWithCoordinates(selectedRangeData);
                    console.log('获取到Excel选中区域（带坐标）:', formattedText.length, '字符');
                    return formattedText;
                }
            } catch (error) {
                console.warn('获取Excel坐标数据失败，回退到普通方式:', error);
            }
        }

        // 对于非Excel环境或Excel获取失败的情况，使用通用方法获取选中内容
        return new Promise((resolve) => {
            Office.context.document.getSelectedDataAsync(
                Office.CoercionType.Text,
                (result) => {
                    if (result.status === Office.AsyncResultStatus.Succeeded && result.value && result.value.trim()) {
                        console.log('获取到选中内容:', result.value.length, '字符');
                        resolve(result.value);
                    } else {
                        console.log('没有选中内容');
                        resolve('');
                    }
                }
            );
        });
    }

    /**
     * 获取Excel选中区域的详细数据（包含坐标）
     */
    async getExcelSelectedRangeWithCoordinates() {
        if (typeof Excel === 'undefined') {
            throw new Error('Excel环境不可用');
        }

        return new Promise((resolve, reject) => {
            Excel.run(async (context) => {
                try {
                    const range = context.workbook.getSelectedRange();
                    range.load(['values', 'formulas', 'address', 'rowCount', 'columnCount', 'rowIndex', 'columnIndex']);
                    await context.sync();

                    const result = {
                        values: range.values,
                        formulas: range.formulas,
                        address: range.address,
                        rowCount: range.rowCount,
                        columnCount: range.columnCount,
                        startRow: range.rowIndex,
                        startColumn: range.columnIndex,
                        cells: []
                    };

                    // 生成每个单元格的详细信息
                    for (let row = 0; row < range.rowCount; row++) {
                        for (let col = 0; col < range.columnCount; col++) {
                            const cellRow = range.rowIndex + row + 1; // Excel行号从1开始
                            const cellCol = range.columnIndex + col + 1; // Excel列号从1开始
                            const cellAddress = this.numberToColumnLetter(cellCol) + cellRow;
                            
                            result.cells.push({
                                address: cellAddress,
                                row: cellRow,
                                column: cellCol,
                                columnLetter: this.numberToColumnLetter(cellCol),
                                value: range.values[row][col],
                                formula: range.formulas[row][col]
                            });
                        }
                    }

                    resolve(result);
                } catch (error) {
                    reject(error);
                }
            }).catch(reject);
        });
    }

    /**
     * 将列索引转换为Excel列字母
     */
    numberToColumnLetter(columnNumber) {
        let result = '';
        while (columnNumber > 0) {
            columnNumber--;
            result = String.fromCharCode(65 + (columnNumber % 26)) + result;
            columnNumber = Math.floor(columnNumber / 26);
        }
        return result;
    }

    /**
     * 格式化Excel数据为包含坐标信息的文本
     */
    formatExcelDataWithCoordinates(rangeData) {
        if (!rangeData || !rangeData.cells || rangeData.cells.length === 0) {
            return '';
        }

        let formattedText = `Excel选中区域: ${rangeData.address}\n`;
        formattedText += `区域大小: ${rangeData.rowCount}行 × ${rangeData.columnCount}列\n\n`;
        
        // 添加每个单元格的详细信息
        rangeData.cells.forEach(cell => {
            formattedText += `单元格 ${cell.address} (第${cell.row}行, 第${cell.column}列): `;
            if (cell.formula && cell.formula !== cell.value) {
                formattedText += `公式=${cell.formula}, 值=${cell.value}\n`;
            } else {
                formattedText += `${cell.value}\n`;
            }
        });

        return formattedText;
    }

    async getFullDocumentContent() {
        return new Promise((resolve, reject) => {
            // 根据不同的Office应用获取内容
            if (Office.context.host === Office.HostType.Word) {
                // Word文档：获取整个文档内容
                Word.run(async (context) => {
                    const body = context.document.body;
                    body.load('text');
                    await context.sync();
                    console.log('获取到Word文档内容:', body.text.length, '字符');
                    resolve(body.text);
                }).catch(reject);
            } else if (Office.context.host === Office.HostType.Excel) {
                // Excel：获取当前工作表的使用区域
                Excel.run(async (context) => {
                    const worksheet = context.workbook.worksheets.getActiveWorksheet();
                    const usedRange = worksheet.getUsedRange();
                    usedRange.load('values');
                    await context.sync();
                    
                    // 将Excel数据转换为文本格式
                    const values = usedRange.values;
                    const textContent = values.map(row => row.join('\t')).join('\n');
                    console.log('获取到Excel内容:', textContent.length, '字符');
                    resolve(textContent);
                }).catch(reject);
            } else if (Office.context.host === Office.HostType.PowerPoint) {
                // PowerPoint：获取当前幻灯片内容
                Office.context.document.getSelectedDataAsync(
                    Office.CoercionType.Text,
                    (result) => {
                        if (result.status === Office.AsyncResultStatus.Succeeded) {
                            console.log('获取到PowerPoint内容:', result.value.length, '字符');
                            resolve(result.value || '当前幻灯片内容');
                        } else {
                            resolve('PowerPoint内容获取中...');
                        }
                    }
                );
            } else {
                resolve('不支持的Office应用类型');
            }
        });
    }

    /**
     * 加载配置
     */
    async loadConfiguration() {
        try {
            const config = await this.configManager.loadConfig();
            this.populateSettingsForm(config);
            this.updateConnectionStatus();
        } catch (error) {
            console.error('加载配置失败:', error);
            this.showMessage('系统', '配置加载失败，请检查设置', 'error');
        }
    }

    /**
     * 填充设置表单
     * 注意：AI配置表单已移除，此函数保留用于其他设置
     */
    populateSettingsForm(config) {
        // AI配置相关的表单填充已移除
        console.log('AI配置已移至服务器端，无需前端设置');
    }

    // onProviderChange函数已删除，AI提供商配置已移至服务器端

    /**
     * 发送消息
     */
    async sendMessage(messageText = null) {
        const message = messageText || this.messageInput.value.trim();
        if (!message || this.isLoading) return;

        // AI配置已移至服务器端，无需前端验证

        // 清空输入框
        if (!messageText) {
            this.messageInput.value = '';
            this.updateCharCount();
        }

        // 显示用户消息
        this.showMessage('用户', message, 'user');
        
        // 保存消息到历史记录
        if (this.messageHistory) {
            this.messageHistory.addMessage(this.currentSessionId, {
                role: 'user',
                content: message,
                timestamp: new Date().toISOString()
            });
        }
        
        // 显示加载状态
        this.setLoading(true);
        this.showTypingIndicator();
        
        try {
            // 准备消息历史
            const messageHistory = this.messages.map(msg => ({
                role: msg.type === 'user' ? 'user' : 'assistant',
                content: msg.content
            }));

            console.log("messageHistory", messageHistory)
            
            // 添加当前用户消息到历史
            messageHistory.push({
                role: 'user',
                content: message
            });
            
            let assistantMessage = '';
            let messageElement = null;
            
            // 获取文档上下文（如果启用了Office集成）
            let documentContext = '';
            console.log('调试信息 - onOfficeIntegration:', this.onOfficeIntegration);
            console.log('调试信息 - window.documentAccessEnabled:', window.documentAccessEnabled);
            if (this.onOfficeIntegration && window.documentAccessEnabled) {
                try {
                    const rawDocumentContext = await this.getOfficeDocumentContent();
                    
                    if (rawDocumentContext && rawDocumentContext.trim()) {
                        // 根据Office应用类型添加相应的提示词
                        if (typeof Office !== 'undefined' && Office.context.host === Office.HostType.Excel) {
                            documentContext = `以下是Office文档的内容，包含用户选中的部分和完整文档内容。对于Excel数据，已包含单元格坐标信息（如A1, B2等），当需要生成公式或引用特定单元格时，请使用这些坐标：\n\n${rawDocumentContext}`;
                        } else {
                            documentContext = `以下是Office文档的内容，包含用户选中的部分和完整文档内容：\n\n${rawDocumentContext}`;
                        }
                    }
                    
                    console.log('ChatInterface获取到文档内容:', documentContext ? documentContext.length : 0);
                } catch (error) {
                    console.warn('获取文档内容失败:', error);
                }
            } else {
                console.log('跳过文档内容获取 - 条件不满足');
            }
            
            // 使用流式响应方法，传递文档内容作为上下文
            await this.aiService.sendMessageStream(
                messageHistory,
                (chunk) => {
                    // onChunk - 处理流式数据块
                    if (!messageElement) {
                        this.hideTypingIndicator();
                        messageElement = this.createMessageElement('助手', '', 'assistant');
                        this.chatMessages.appendChild(messageElement);
                        this.scrollToBottom();
                    }
                    
                    assistantMessage += chunk;
                    const contentElement = messageElement.querySelector('.message-content');
                    try {
                        contentElement.innerHTML = marked.parse(assistantMessage);
                    } catch (error) {
                        console.warn('流式响应Markdown渲染失败，使用纯文本:', error);
                        contentElement.textContent = assistantMessage;
                    }
                    this.scrollToBottom();
                },
                (response) => {
                    // onComplete - 流式响应完成
                    assistantMessage = response.content || assistantMessage;
                    
                    // 更新消息内容（确保完整性）
                    if (messageElement) {
                        const contentElement = messageElement.querySelector('.message-content');
                        try {
                            contentElement.innerHTML = marked.parse(assistantMessage);
                        } catch (error) {
                            console.warn('完整响应Markdown渲染失败，使用纯文本:', error);
                            contentElement.textContent = assistantMessage;
                        }
                    }
                    
                    this.messages.push({
                        type: 'assistant',
                        content: assistantMessage,
                        timestamp: new Date()
                    });
                    
                    if (messageElement) {
                        this.updateMessageTime(messageElement);
                    }
                    
                    // 保存AI回复到历史记录
                    if (this.messageHistory) {
                        this.messageHistory.addMessage(this.currentSessionId, {
                            role: 'assistant',
                            content: assistantMessage,
                            timestamp: new Date().toISOString()
                        });
                    }
                    
                    this.updateConnectionStatus(true, '连接正常');
                },
                (error) => {
                    // onError - 处理错误
                    throw error;
                },
                documentContext // 传递文档上下文
            );
            
        } catch (error) {
            console.error('发送消息失败:', error);
            this.hideTypingIndicator();
            this.handleError(error, '发送消息失败');
        } finally {
            this.setLoading(false);
            this.currentStreamController = null;
        }
    }

    /**
     * 显示消息
     */
    showMessage(sender, content, type = 'assistant') {
        const messageElement = this.createMessageElement(sender, content, type);
        this.chatMessages.appendChild(messageElement);
        
        // 添加到消息历史
        this.messages.push({
            type: type,
            content: content,
            timestamp: new Date()
        });
        
        this.scrollToBottom();
    }

    /**
     * 创建消息元素
     */
    createMessageElement(sender, content, type) {
        const messageDiv = document.createElement('div');
        messageDiv.className = `message ${type}`;
        
        const contentDiv = document.createElement('div');
        contentDiv.className = 'message-content';
        
        // 对于助手消息，渲染Markdown；对于用户消息，使用纯文本
        if (type === 'assistant') {
            try {
                contentDiv.innerHTML = marked.parse(content);
            } catch (error) {
                console.warn('Markdown渲染失败，使用纯文本:', error);
                contentDiv.textContent = content;
            }
        } else {
            contentDiv.textContent = content;
        }
        
        const timeDiv = document.createElement('div');
        timeDiv.className = 'message-time';
        timeDiv.textContent = this.formatTime(new Date());
        
        messageDiv.appendChild(contentDiv);
        messageDiv.appendChild(timeDiv);
        
        return messageDiv;
    }

    /**
     * 将Markdown转换为纯文本
     * @param {string} markdownText - Markdown格式的文本
     * @returns {string} 纯文本
     */
    markdownToPlainText(markdownText) {
        try {
            // 使用marked渲染为HTML，然后提取纯文本
            const html = marked.parse(markdownText);
            const tempDiv = document.createElement('div');
            tempDiv.innerHTML = html;
            return tempDiv.textContent || tempDiv.innerText || '';
        } catch (error) {
            console.warn('Markdown转换失败，返回原文本:', error);
            return markdownText;
        }
    }

    /**
     * 显示打字指示器
     */
    showTypingIndicator() {
        this.hideTypingIndicator(); // 确保只有一个
        
        const typingDiv = document.createElement('div');
        typingDiv.className = 'message assistant';
        typingDiv.id = 'typingIndicator';
        
        const indicatorDiv = document.createElement('div');
        indicatorDiv.className = 'typing-indicator';
        
        for (let i = 0; i < 3; i++) {
            const dot = document.createElement('div');
            dot.className = 'typing-dot';
            indicatorDiv.appendChild(dot);
        }
        
        typingDiv.appendChild(indicatorDiv);
        this.chatMessages.appendChild(typingDiv);
        this.scrollToBottom();
    }

    /**
     * 隐藏打字指示器
     */
    hideTypingIndicator() {
        const indicator = document.getElementById('typingIndicator');
        if (indicator) {
            indicator.remove();
        }
    }

    /**
     * 设置加载状态
     */
    setLoading(loading) {
        this.isLoading = loading;
        this.sendButton.disabled = loading;
        this.messageInput.disabled = loading;
        
        if (loading) {
            this.loadingOverlay.style.display = 'flex';
        } else {
            this.loadingOverlay.style.display = 'none';
        }
    }

    /**
     * 更新字符计数
     */
    updateCharCount() {
        const count = this.messageInput.value.length;
        const maxCount = 2000;
        this.charCount.textContent = `${count}/${maxCount}`;
        
        if (count > maxCount * 0.9) {
            this.charCount.style.color = '#dc3545';
        } else {
            this.charCount.style.color = '#6c757d';
        }
        
        this.sendButton.disabled = count === 0 || count > maxCount || this.isLoading;
    }

    /**
     * 滚动到底部
     */
    scrollToBottom() {
        setTimeout(() => {
            this.chatMessages.scrollTop = this.chatMessages.scrollHeight;
        }, 100);
    }

    /**
     * 格式化时间
     */
    formatTime(date) {
        return date.toLocaleTimeString('zh-CN', {
            hour: '2-digit',
            minute: '2-digit'
        });
    }

    /**
     * 更新消息时间
     */
    updateMessageTime(messageElement) {
        const timeElement = messageElement.querySelector('.message-time');
        if (timeElement) {
            timeElement.textContent = this.formatTime(new Date());
        }
    }

    /**
     * 打开设置
     */
    openSettings() {
        this.settingsModal.style.display = 'flex';
    }

    /**
     * 关闭设置
     */
    closeSettings() {
        this.settingsModal.style.display = 'none';
    }

    /**
     * 保存设置
     */
    async saveSettings() {
        try {
            // AI配置已移至服务器端，此函数保留用于其他设置
            console.log('AI配置已移至服务器端，无需前端保存');
            
            this.updateConnectionStatus();
            this.closeSettings();
            
            this.showMessage('系统', 'AI配置已在服务器端管理', 'system');
        } catch (error) {
            console.error('设置操作失败:', error);
            alert('设置操作失败: ' + error.message);
        }
    }



    /**
     * 更新连接状态
     */
    async updateConnectionStatus(isConnected = null, statusMessage = null) {
        try {
            if (isConnected !== null) {
                this.isConnected = isConnected;
                if (isConnected) {
                    this.statusDot.className = 'status-dot connected';
                    this.statusText.textContent = statusMessage || '已连接';
                } else {
                    this.statusDot.className = 'status-dot error';
                    this.statusText.textContent = statusMessage || '连接失败';
                }
                return;
            }
            
            const config = await this.configManager.loadConfig();
            const hasConfig = config && config.provider && config.model;
            
            if (hasConfig) {
                this.statusDot.className = 'status-dot connected';
                this.statusText.textContent = '已配置';
                this.isConnected = true;
            } else {
                this.statusDot.className = 'status-dot';
                this.statusText.textContent = '未配置';
                this.isConnected = false;
            }
        } catch (error) {
            this.statusDot.className = 'status-dot error';
            this.statusText.textContent = '配置错误';
            this.isConnected = false;
        }
    }

    /**
     * 清空消息
     */
    clearMessages() {
        if (confirm('确定要清空所有消息吗？')) {
            this.messages = [];
            this.chatMessages.innerHTML = `
                <div class="welcome-message">
                    <div class="welcome-icon">🤖</div>
                    <h4>欢迎使用Office AI助手</h4>
                    <p>我可以帮助您：</p>
                    <ul>
                        <li>分析和处理Office文档内容</li>
                        <li>生成文档、表格和演示文稿</li>
                        <li>提供写作建议和格式优化</li>
                        <li>回答各种问题和提供帮助</li>
                    </ul>
                    <p>请在下方输入您的问题开始对话。</p>
                </div>
            `;
        }
    }

    /**
     * 处理快捷操作
     */
    async handleQuickAction(action) {
        if (this.onQuickAction) {
            await this.onQuickAction(action);
            return;
        }

        const quickPrompts = {
            'summarize': '请帮我总结当前文档的主要内容',
            'improve': '请帮我改进当前文档的写作质量',
            'translate': '请帮我翻译当前选中的内容',
            'format': '请帮我优化当前文档的格式'
        };
        
        let prompt = quickPrompts[action];
        
        // 如果启用了Office集成，尝试获取文档内容
        if (this.onOfficeIntegration && (action === 'summarize' || action === 'improve' || action === 'translate')) {
            try {
                const documentContent = await this.getOfficeDocumentContent();
                if (documentContent) {
                    prompt += '\n\n文档内容：\n' + documentContent;
                }
            } catch (error) {
                console.warn('获取文档内容失败:', error);
            }
        }
        
        if (prompt) {
            this.messageInput.value = prompt;
            this.updateCharCount();
            this.messageInput.focus();
        }
    }

    /**
     * 验证配置
     */
    validateConfiguration(config) {
        if (!config) {
            return false;
        }
        
        if (!config.provider || !config.model) {
            return false;
        }
        
        return true;
    }

    /**
     * 处理错误
     */
    handleError(error, context = '操作') {
        let errorMessage = '未知错误';
        
        if (error.name === 'AbortError') {
            errorMessage = '请求已取消';
        } else if (error.message) {
            errorMessage = error.message;
        } else if (typeof error === 'string') {
            errorMessage = error;
        }
        
        this.showErrorMessage(`${context}: ${errorMessage}`);
        this.updateConnectionStatus(false, '连接异常');
        
        // 记录错误日志
        console.error(`${context}失败:`, error);
    }

    /**
     * 显示错误消息
     */
    showErrorMessage(message) {
        this.showMessage('系统', message, 'error');
        
        // 显示用户友好的错误提示
        if (message.includes('配置')) {
            this.showMessage('系统', '💡 提示：请点击右上角设置按钮配置AI服务', 'system');
        } else if (message.includes('网络') || message.includes('连接')) {
            this.showMessage('系统', '💡 提示：请检查网络连接或稍后重试', 'system');
        }
    }

    /**
     * 显示成功消息
     */
    showSuccessMessage(message) {
        this.showMessage('系统', `✅ ${message}`, 'system');
    }

    /**
     * 显示警告消息
     */
    showWarningMessage(message) {
        this.showMessage('系统', `⚠️ ${message}`, 'system');
    }
}

// 页面加载完成后初始化聊天界面
// ChatInterface 由 taskpane.js 初始化，不需要在这里重复创建

// 导出供其他模块使用
export { ChatInterface };