/**
 * 消息历史管理服务
 * 负责消息的存储、检索和会话管理
 */

class MessageHistoryService {
    constructor() {
        this.storageKey = 'office-ai-chat-history';
        this.sessionKey = 'office-ai-current-session';
        this.maxMessagesPerSession = 100; // 每个会话最大消息数
        this.maxSessions = 10; // 最大会话数
        this.currentSessionId = null;
        
        this.initializeStorage();
    }

    /**
     * 初始化存储
     */
    initializeStorage() {
        try {
            // 检查localStorage是否可用
            if (!this.isStorageAvailable()) {
                console.warn('localStorage不可用，消息历史将不会被保存');
                return;
            }

            // 获取或创建当前会话ID
            this.currentSessionId = this.getCurrentSessionId();
            
            // 清理过期的会话
            this.cleanupOldSessions();
        } catch (error) {
            console.error('初始化消息历史存储失败:', error);
        }
    }

    /**
     * 检查localStorage是否可用
     */
    isStorageAvailable() {
        try {
            const test = '__storage_test__';
            localStorage.setItem(test, test);
            localStorage.removeItem(test);
            return true;
        } catch (e) {
            return false;
        }
    }

    /**
     * 获取当前会话ID
     */
    getCurrentSessionId() {
        try {
            let sessionId = localStorage.getItem(this.sessionKey);
            if (!sessionId) {
                sessionId = this.generateSessionId();
                localStorage.setItem(this.sessionKey, sessionId);
            }
            return sessionId;
        } catch (error) {
            console.error('获取会话ID失败:', error);
            return this.generateSessionId();
        }
    }

    /**
     * 生成新的会话ID
     */
    generateSessionId() {
        return `session_${Date.now()}_${Math.random().toString(36).substr(2, 9)}`;
    }

    /**
     * 创建新会话
     */
    createNewSession() {
        try {
            this.currentSessionId = this.generateSessionId();
            localStorage.setItem(this.sessionKey, this.currentSessionId);
            
            // 创建新会话记录
            const sessionData = {
                id: this.currentSessionId,
                title: '新对话',
                createdAt: new Date().toISOString(),
                updatedAt: new Date().toISOString(),
                messages: []
            };
            
            this.saveSessionData(sessionData);
            return this.currentSessionId;
        } catch (error) {
            console.error('创建新会话失败:', error);
            return null;
        }
    }

    /**
     * 添加消息到当前会话
     */
    addMessage(message) {
        try {
            if (!this.isStorageAvailable()) {
                return false;
            }

            const sessionData = this.getSessionData(this.currentSessionId) || {
                id: this.currentSessionId,
                title: this.generateSessionTitle(message),
                createdAt: new Date().toISOString(),
                updatedAt: new Date().toISOString(),
                messages: []
            };

            // 添加消息
            const messageWithId = {
                id: this.generateMessageId(),
                ...message,
                timestamp: message.timestamp || new Date().toISOString()
            };

            sessionData.messages.push(messageWithId);
            sessionData.updatedAt = new Date().toISOString();

            // 如果是第一条用户消息，更新会话标题
            if (sessionData.messages.length === 1 && message.type === 'user') {
                sessionData.title = this.generateSessionTitle(message);
            }

            // 限制消息数量
            if (sessionData.messages.length > this.maxMessagesPerSession) {
                sessionData.messages = sessionData.messages.slice(-this.maxMessagesPerSession);
            }

            this.saveSessionData(sessionData);
            return true;
        } catch (error) {
            console.error('添加消息失败:', error);
            return false;
        }
    }

    /**
     * 生成消息ID
     */
    generateMessageId() {
        return `msg_${Date.now()}_${Math.random().toString(36).substr(2, 9)}`;
    }

    /**
     * 生成会话标题
     */
    generateSessionTitle(message) {
        if (message.type === 'user' && message.content) {
            // 取前30个字符作为标题
            let title = message.content.trim().substring(0, 30);
            if (message.content.length > 30) {
                title += '...';
            }
            return title;
        }
        return '新对话';
    }

    /**
     * 获取当前会话的消息
     */
    getCurrentMessages() {
        try {
            const sessionData = this.getSessionData(this.currentSessionId);
            return sessionData ? sessionData.messages : [];
        } catch (error) {
            console.error('获取当前消息失败:', error);
            return [];
        }
    }

    /**
     * 获取会话数据
     */
    getSessionData(sessionId) {
        try {
            if (!this.isStorageAvailable() || !sessionId) {
                return null;
            }

            const allSessions = this.getAllSessions();
            return allSessions[sessionId] || null;
        } catch (error) {
            console.error('获取会话数据失败:', error);
            return null;
        }
    }

    /**
     * 保存会话数据
     */
    saveSessionData(sessionData) {
        try {
            if (!this.isStorageAvailable()) {
                return false;
            }

            const allSessions = this.getAllSessions();
            allSessions[sessionData.id] = sessionData;
            
            localStorage.setItem(this.storageKey, JSON.stringify(allSessions));
            return true;
        } catch (error) {
            console.error('保存会话数据失败:', error);
            return false;
        }
    }

    /**
     * 获取所有会话
     */
    getAllSessions() {
        try {
            if (!this.isStorageAvailable()) {
                return {};
            }

            const data = localStorage.getItem(this.storageKey);
            return data ? JSON.parse(data) : {};
        } catch (error) {
            console.error('获取所有会话失败:', error);
            return {};
        }
    }

    /**
     * 获取会话列表（用于显示历史会话）
     */
    getSessionList() {
        try {
            const allSessions = this.getAllSessions();
            return Object.values(allSessions)
                .map(session => ({
                    id: session.id,
                    title: session.title,
                    createdAt: session.createdAt,
                    updatedAt: session.updatedAt,
                    messageCount: session.messages.length
                }))
                .sort((a, b) => new Date(b.updatedAt) - new Date(a.updatedAt));
        } catch (error) {
            console.error('获取会话列表失败:', error);
            return [];
        }
    }

    /**
     * 切换到指定会话
     */
    switchToSession(sessionId) {
        try {
            const sessionData = this.getSessionData(sessionId);
            if (sessionData) {
                this.currentSessionId = sessionId;
                localStorage.setItem(this.sessionKey, sessionId);
                return sessionData.messages;
            }
            return null;
        } catch (error) {
            console.error('切换会话失败:', error);
            return null;
        }
    }

    /**
     * 删除会话
     */
    deleteSession(sessionId) {
        try {
            if (!this.isStorageAvailable()) {
                return false;
            }

            const allSessions = this.getAllSessions();
            delete allSessions[sessionId];
            
            localStorage.setItem(this.storageKey, JSON.stringify(allSessions));
            
            // 如果删除的是当前会话，创建新会话
            if (sessionId === this.currentSessionId) {
                this.createNewSession();
            }
            
            return true;
        } catch (error) {
            console.error('删除会话失败:', error);
            return false;
        }
    }

    /**
     * 清空当前会话
     */
    clearCurrentSession() {
        try {
            const sessionData = this.getSessionData(this.currentSessionId);
            if (sessionData) {
                sessionData.messages = [];
                sessionData.updatedAt = new Date().toISOString();
                this.saveSessionData(sessionData);
                return true;
            }
            return false;
        } catch (error) {
            console.error('清空当前会话失败:', error);
            return false;
        }
    }

    /**
     * 清理过期的会话
     */
    cleanupOldSessions() {
        try {
            const allSessions = this.getAllSessions();
            const sessionList = Object.values(allSessions)
                .sort((a, b) => new Date(b.updatedAt) - new Date(a.updatedAt));

            // 如果会话数超过限制，删除最旧的会话
            if (sessionList.length > this.maxSessions) {
                const sessionsToDelete = sessionList.slice(this.maxSessions);
                sessionsToDelete.forEach(session => {
                    delete allSessions[session.id];
                });
                
                localStorage.setItem(this.storageKey, JSON.stringify(allSessions));
            }
        } catch (error) {
            console.error('清理过期会话失败:', error);
        }
    }

    /**
     * 导出会话数据
     */
    exportSessionData(sessionId = null) {
        try {
            if (sessionId) {
                return this.getSessionData(sessionId);
            } else {
                return this.getAllSessions();
            }
        } catch (error) {
            console.error('导出会话数据失败:', error);
            return null;
        }
    }

    /**
     * 导入会话数据
     */
    importSessionData(data) {
        try {
            if (!this.isStorageAvailable()) {
                return false;
            }

            // 验证数据格式
            if (typeof data !== 'object' || !data) {
                throw new Error('无效的数据格式');
            }

            const allSessions = this.getAllSessions();
            
            // 如果是单个会话数据
            if (data.id && data.messages) {
                allSessions[data.id] = data;
            } else {
                // 如果是多个会话数据
                Object.assign(allSessions, data);
            }
            
            localStorage.setItem(this.storageKey, JSON.stringify(allSessions));
            return true;
        } catch (error) {
            console.error('导入会话数据失败:', error);
            return false;
        }
    }

    /**
     * 获取存储统计信息
     */
    getStorageStats() {
        try {
            const allSessions = this.getAllSessions();
            const sessionCount = Object.keys(allSessions).length;
            let totalMessages = 0;
            let totalSize = 0;
            
            Object.values(allSessions).forEach(session => {
                totalMessages += session.messages.length;
            });
            
            const dataString = JSON.stringify(allSessions);
            totalSize = new Blob([dataString]).size;
            
            return {
                sessionCount,
                totalMessages,
                totalSize,
                formattedSize: this.formatBytes(totalSize),
                currentSessionId: this.currentSessionId
            };
        } catch (error) {
            console.error('获取存储统计失败:', error);
            return {
                sessionCount: 0,
                totalMessages: 0,
                totalSize: 0,
                formattedSize: '0 B',
                currentSessionId: this.currentSessionId
            };
        }
    }

    /**
     * 格式化字节大小
     */
    formatBytes(bytes) {
        if (bytes === 0) return '0 B';
        
        const k = 1024;
        const sizes = ['B', 'KB', 'MB', 'GB'];
        const i = Math.floor(Math.log(bytes) / Math.log(k));
        
        return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
    }

    /**
     * 搜索消息
     */
    searchMessages(query, sessionId = null) {
        try {
            const sessions = sessionId ? 
                { [sessionId]: this.getSessionData(sessionId) } : 
                this.getAllSessions();
            
            const results = [];
            const queryLower = query.toLowerCase();
            
            Object.values(sessions).forEach(session => {
                if (!session || !session.messages) return;
                
                session.messages.forEach(message => {
                    if (message.content.toLowerCase().includes(queryLower)) {
                        results.push({
                            sessionId: session.id,
                            sessionTitle: session.title,
                            message: message,
                            timestamp: message.timestamp
                        });
                    }
                });
            });
            
            // 按时间排序
            return results.sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));
        } catch (error) {
            console.error('搜索消息失败:', error);
            return [];
        }
    }
}

// 导出服务类
export { MessageHistoryService };