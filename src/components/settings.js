// 设置页面的JavaScript逻辑
// 处理配置的保存、加载和各种设置功能

// 导入配置管理器
import { ConfigManager } from '../config/config.js';

// 全局变量
let configManager;
let currentShortcutTarget = null;
let isRecordingShortcut = false;

// 页面初始化
Office.onReady(() => {
    configManager = new ConfigManager();
    initializeSettings();
    bindEventListeners();
    loadCurrentSettings();
});

/**
 * 初始化设置页面
 */
function initializeSettings() {
    // 初始化滑块值显示
    updateRangeValue('temperature');
    updateRangeValue('maxTokens');
    
    // 绑定滑块事件
    document.getElementById('temperature').addEventListener('input', () => updateRangeValue('temperature'));
    document.getElementById('maxTokens').addEventListener('input', () => updateRangeValue('maxTokens'));
    
    // 绑定AI提供商变化事件
    document.getElementById('aiProvider').addEventListener('change', onProviderChange);
    
    // 绑定主题变化事件
    document.getElementById('theme').addEventListener('change', onThemeChange);
    
    // 初始化快捷键监听
    initializeShortcutListeners();
}

/**
 * 绑定事件监听器
 */
function bindEventListeners() {
    // 自动保存设置
    const autoSaveCheckbox = document.getElementById('autoSave');
    if (autoSaveCheckbox) {
        autoSaveCheckbox.addEventListener('change', (e) => {
            if (e.target.checked) {
                enableAutoSave();
            } else {
                disableAutoSave();
            }
        });
    }
    
    // 监听所有输入变化（用于自动保存）
    const inputs = document.querySelectorAll('input, select');
    inputs.forEach(input => {
        input.addEventListener('change', () => {
            if (document.getElementById('autoSave')?.checked) {
                debounce(saveSettings, 1000)();
            }
        });
    });
}

/**
 * 加载当前设置
 */
async function loadCurrentSettings() {
    try {
        const config = await configManager.getConfig();
        
        // AI服务配置已移至服务器端，无需前端配置
        
        // 用户界面配置
        document.getElementById('theme').value = config.ui.theme || 'light';
        document.getElementById('language').value = config.ui.language || 'zh-CN';
        document.getElementById('fontSize').value = config.ui.fontSize || 'medium';
        document.getElementById('showWelcomeMessage').checked = config.ui.showWelcomeMessage !== false;
        document.getElementById('animationsEnabled').checked = config.ui.animationsEnabled !== false;
        
        // 功能设置
        document.getElementById('autoTranslate').checked = config.features.autoTranslate || false;
        document.getElementById('smartSuggestions').checked = config.features.smartSuggestions !== false;
        document.getElementById('contextAwareness').checked = config.features.contextAwareness !== false;
        document.getElementById('autoSave').checked = config.features.autoSave || false;
        
        // 快捷键设置
        document.getElementById('openAssistantShortcut').textContent = config.shortcuts.openAssistant || 'Ctrl+Shift+A';
        document.getElementById('quickSummarizeShortcut').textContent = config.shortcuts.quickSummarize || 'Ctrl+Shift+S';
        document.getElementById('quickTranslateShortcut').textContent = config.shortcuts.quickTranslate || 'Ctrl+Shift+T';
        
        // 数据和隐私
        document.getElementById('dataCollection').checked = config.privacy.dataCollection || false;
        
        // 更新滑块显示
        updateRangeValue('temperature');
        updateRangeValue('maxTokens');
        

        
        // 应用主题
        applyTheme(config.ui.theme || 'light');
        
    } catch (error) {
        console.error('加载设置失败:', error);
        showAlert('加载设置失败，将使用默认设置', 'error');
    }
}

/**
 * 保存设置
 */
async function saveSettings() {
    try {
        const config = {
            // AI服务配置已移至服务器端
            ui: {
                theme: document.getElementById('theme').value,
                language: document.getElementById('language').value,
                fontSize: document.getElementById('fontSize').value,
                showWelcomeMessage: document.getElementById('showWelcomeMessage').checked,
                animationsEnabled: document.getElementById('animationsEnabled').checked
            },
            features: {
                autoTranslate: document.getElementById('autoTranslate').checked,
                smartSuggestions: document.getElementById('smartSuggestions').checked,
                contextAwareness: document.getElementById('contextAwareness').checked,
                autoSave: document.getElementById('autoSave').checked
            },
            shortcuts: {
                openAssistant: document.getElementById('openAssistantShortcut').textContent,
                quickSummarize: document.getElementById('quickSummarizeShortcut').textContent,
                quickTranslate: document.getElementById('quickTranslateShortcut').textContent
            },
            privacy: {
                dataCollection: document.getElementById('dataCollection').checked
            }
        };
        
        // 验证配置
        const validation = await configManager.validateConfig(config);
        if (!validation.isValid) {
            showAlert(`配置验证失败: ${validation.errors.join(', ')}`, 'error');
            return;
        }
        
        // 保存配置
        await configManager.saveConfig(config);
        
        showAlert('设置保存成功！', 'success');
        
        // 应用新主题
        applyTheme(config.ui.theme);
        
    } catch (error) {
        console.error('保存设置失败:', error);
        showAlert('保存设置失败，请重试', 'error');
    }
}

/**
 * 取消设置（关闭窗口或返回）
 */
function cancelSettings() {
    if (confirm('确定要取消更改吗？未保存的设置将丢失。')) {
        // 重新加载原始设置
        loadCurrentSettings();
        // 如果是在对话框中，关闭对话框
        if (window.parent && window.parent !== window) {
            window.parent.postMessage({ action: 'closeSettings' }, '*');
        }
    }
}

/**
 * 重置所有设置
 */
async function resetSettings() {
    if (confirm('确定要重置所有设置吗？这将清除所有自定义配置。')) {
        try {
            await configManager.resetConfig();
            await loadCurrentSettings();
            showAlert('设置已重置为默认值', 'success');
        } catch (error) {
            console.error('重置设置失败:', error);
            showAlert('重置设置失败，请重试', 'error');
        }
    }
}

/**
 * 更新滑块值显示
 */
function updateRangeValue(sliderId) {
    const slider = document.getElementById(sliderId);
    const valueDisplay = document.getElementById(sliderId + 'Value');
    if (slider && valueDisplay) {
        valueDisplay.textContent = slider.value;
    }
}

// AI配置相关函数已删除，配置已移至服务器端



/**
 * 主题变化处理
 */
function onThemeChange() {
    const theme = document.getElementById('theme').value;
    applyTheme(theme);
}

/**
 * 应用主题
 */
function applyTheme(theme) {
    const body = document.body;
    body.className = body.className.replace(/theme-\w+/g, '');
    
    if (theme === 'dark') {
        body.classList.add('theme-dark');
    } else if (theme === 'auto') {
        const prefersDark = window.matchMedia('(prefers-color-scheme: dark)').matches;
        if (prefersDark) {
            body.classList.add('theme-dark');
        }
    }
}





/**
 * 初始化快捷键监听
 */
function initializeShortcutListeners() {
    document.addEventListener('keydown', (e) => {
        if (isRecordingShortcut && currentShortcutTarget) {
            e.preventDefault();
            const shortcut = getShortcutString(e);
            document.getElementById(currentShortcutTarget + 'Shortcut').textContent = shortcut;
            stopRecordingShortcut();
        }
    });
}

/**
 * 开始录制快捷键
 */
function recordShortcut(target) {
    currentShortcutTarget = target;
    isRecordingShortcut = true;
    
    const display = document.getElementById(target + 'Shortcut');
    display.textContent = '按下新的快捷键...';
    display.style.background = '#fff3cd';
    display.style.color = '#856404';
    
    // 5秒后自动取消录制
    setTimeout(() => {
        if (isRecordingShortcut) {
            stopRecordingShortcut();
            loadCurrentSettings(); // 恢复原始值
        }
    }, 5000);
}

/**
 * 停止录制快捷键
 */
function stopRecordingShortcut() {
    isRecordingShortcut = false;
    currentShortcutTarget = null;
    
    // 恢复显示样式
    const displays = document.querySelectorAll('.shortcut-display');
    displays.forEach(display => {
        display.style.background = '#f8f9fa';
        display.style.color = '#333';
    });
}

/**
 * 获取快捷键字符串
 */
function getShortcutString(event) {
    const parts = [];
    
    if (event.ctrlKey || event.metaKey) parts.push('Ctrl');
    if (event.altKey) parts.push('Alt');
    if (event.shiftKey) parts.push('Shift');
    
    if (event.key && !['Control', 'Alt', 'Shift', 'Meta'].includes(event.key)) {
        parts.push(event.key.toUpperCase());
    }
    
    return parts.join('+');
}

/**
 * 清除缓存
 */
async function clearCache() {
    if (confirm('确定要清除所有缓存数据吗？')) {
        try {
            await configManager.clearCache();
            showAlert('缓存已清除', 'success');
        } catch (error) {
            console.error('清除缓存失败:', error);
            showAlert('清除缓存失败', 'error');
        }
    }
}

/**
 * 显示缓存信息
 */
async function showCacheInfo() {
    try {
        const cacheInfo = await configManager.getCacheInfo();
        const message = `缓存大小: ${formatBytes(cacheInfo.size)}\n缓存项数: ${cacheInfo.count}\n最后更新: ${new Date(cacheInfo.lastModified).toLocaleString()}`;
        alert(message);
    } catch (error) {
        console.error('获取缓存信息失败:', error);
        showAlert('获取缓存信息失败', 'error');
    }
}

/**
 * 导出配置
 */
async function exportConfig() {
    try {
        const config = await configManager.exportConfig();
        const blob = new Blob([JSON.stringify(config, null, 2)], { type: 'application/json' });
        const url = URL.createObjectURL(blob);
        
        const a = document.createElement('a');
        a.href = url;
        a.download = `office-ai-assistant-config-${new Date().toISOString().split('T')[0]}.json`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
        
        showAlert('配置导出成功', 'success');
    } catch (error) {
        console.error('导出配置失败:', error);
        showAlert('导出配置失败', 'error');
    }
}

/**
 * 导入配置
 */
async function importConfig(event) {
    const file = event.target.files[0];
    if (!file) return;
    
    try {
        const text = await file.text();
        const config = JSON.parse(text);
        
        await configManager.importConfig(config);
        await loadCurrentSettings();
        
        showAlert('配置导入成功', 'success');
    } catch (error) {
        console.error('导入配置失败:', error);
        showAlert('导入配置失败，请检查文件格式', 'error');
    }
    
    // 清除文件输入
    event.target.value = '';
}

/**
 * 启用自动保存
 */
function enableAutoSave() {
    showAlert('自动保存已启用', 'success');
}

/**
 * 禁用自动保存
 */
function disableAutoSave() {
    showAlert('自动保存已禁用', 'success');
}

/**
 * 显示提示消息
 */
function showAlert(message, type = 'success') {
    const alertContainer = document.getElementById('alertContainer');
    const alert = document.createElement('div');
    alert.className = `alert alert-${type} show`;
    alert.textContent = message;
    
    alertContainer.appendChild(alert);
    
    // 3秒后自动隐藏
    setTimeout(() => {
        alert.classList.remove('show');
        setTimeout(() => {
            if (alert.parentNode) {
                alert.parentNode.removeChild(alert);
            }
        }, 300);
    }, 3000);
}

/**
 * 格式化字节数
 */
function formatBytes(bytes) {
    if (bytes === 0) return '0 Bytes';
    const k = 1024;
    const sizes = ['Bytes', 'KB', 'MB', 'GB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
}

/**
 * 防抖函数
 */
function debounce(func, wait) {
    let timeout;
    return function executedFunction(...args) {
        const later = () => {
            clearTimeout(timeout);
            func(...args);
        };
        clearTimeout(timeout);
        timeout = setTimeout(later, wait);
    };
}

// 导出函数供HTML调用
window.saveSettings = saveSettings;
window.cancelSettings = cancelSettings;
window.resetSettings = resetSettings;

window.recordShortcut = recordShortcut;
window.clearCache = clearCache;
window.showCacheInfo = showCacheInfo;
window.exportConfig = exportConfig;
window.importConfig = importConfig;