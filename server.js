// Office AI助手 - 开发服务器
// 用于本地开发和测试的简单HTTP服务器

const express = require('express');
const path = require('path');
const fs = require('fs');
const https = require('https');
const cors = require('cors');
require('dotenv').config();

// 调试模式配置
const DEBUG = process.env.NODE_ENV !== 'production';
const debugLog = (message, data = null) => {
    if (DEBUG) {
        const timestamp = new Date().toISOString();
        console.log(`[DEBUG ${timestamp}] ${message}`);
        if (data) {
            console.log('[DEBUG DATA]', JSON.stringify(data, null, 2));
        }
    }
};

const app = express();
const PORT = process.env.PORT || 3000;
const HTTPS_PORT = process.env.HTTPS_PORT || 3443;

// 请求日志中间件
app.use((req, res, next) => {
    const startTime = Date.now();
    debugLog(`收到请求: ${req.method} ${req.url}`, {
        headers: req.headers,
        query: req.query,
        ip: req.ip || req.connection.remoteAddress
    });
    
    // 记录响应时间
    res.on('finish', () => {
        const duration = Date.now() - startTime;
        debugLog(`请求完成: ${req.method} ${req.url} - ${res.statusCode} (${duration}ms)`);
    });
    
    next();
});

// 中间件配置
app.use(cors({
    origin: ['https://localhost:3443', 'https://office.live.com', 'https://outlook.office.com', 'https://teams.microsoft.com'],
    credentials: true
}));

app.use(express.json({ limit: '10mb' }));
app.use(express.urlencoded({ extended: true, limit: '10mb' }));

// 设置正确的MIME类型
app.use(express.static(path.join(__dirname, 'dist'), {
    setHeaders: (res, path) => {
        if (path.endsWith('.css')) {
            res.setHeader('Content-Type', 'text/css');
        } else if (path.endsWith('.js')) {
            res.setHeader('Content-Type', 'application/javascript');
        } else if (path.endsWith('.html')) {
            res.setHeader('Content-Type', 'text/html');
        }
    }
}));

// 安全头设置
app.use((req, res, next) => {
    res.setHeader('X-Content-Type-Options', 'nosniff');
    res.setHeader('X-Frame-Options', 'SAMEORIGIN');
    res.setHeader('X-XSS-Protection', '1; mode=block');
    res.setHeader('Referrer-Policy', 'strict-origin-when-cross-origin');
    
    // Office插件需要的CSP设置
    res.setHeader('Content-Security-Policy', 
        "default-src 'self' https:; " +
        "script-src 'self' 'unsafe-inline' 'unsafe-eval' https://appsforoffice.microsoft.com https://ajax.aspnetcdn.com; " +
        "style-src 'self' 'unsafe-inline' https://appsforoffice.microsoft.com; " +
        "img-src 'self' data: https:; " +
        "connect-src 'self' https: wss:; " +
        "font-src 'self' https:; " +
        "frame-src 'self' https:;"
    );
    
    next();
});

// 路由配置

// 主页路由
app.get('/', (req, res) => {
    debugLog('访问主页路由');
    const filePath = path.join(__dirname, 'dist', 'taskpane.html');
    debugLog('发送文件', { filePath });
    res.sendFile(filePath);
});

// 任务面板路由
app.get('/taskpane.html', (req, res) => {
    debugLog('访问任务面板路由');
    const filePath = path.join(__dirname, 'dist', 'taskpane.html');
    debugLog('发送任务面板文件', { filePath });
    res.sendFile(filePath);
});

// 命令路由
app.get('/commands.html', (req, res) => {
    res.sendFile(path.join(__dirname, 'dist', 'commands.html'));
});

// 设置页面路由
app.get('/settings.html', (req, res) => {
    res.sendFile(path.join(__dirname, 'src', 'components', 'settings.html'));
});

// 清单文件路由
app.get('/manifest.xml', (req, res) => {
    res.setHeader('Content-Type', 'application/xml');
    res.sendFile(path.join(__dirname, 'manifest.xml'));
});

// 图标路由
app.get('/assets/:filename', (req, res) => {
    const filename = req.params.filename;
    const filePath = path.join(__dirname, 'assets', filename);
    
    if (fs.existsSync(filePath)) {
        res.sendFile(filePath);
    } else {
        res.status(404).send('File not found');
    }
});

// API路由

// 健康检查
app.get('/api/health', (req, res) => {
    res.json({
        status: 'ok',
        timestamp: new Date().toISOString(),
        version: '1.0.0'
    });
});

// 配置API
app.get('/api/config', (req, res) => {
    // 返回客户端配置（不包含敏感信息）
    res.json({
        version: '1.0.0',
        features: {
            aiChat: true,
            documentSummary: true,
            translation: true,
            formatting: true,
            dataAnalysis: true
        },
        ui: {
            theme: 'light',
            language: 'zh-CN'
        }
    });
});

// AI服务代理（用于开发测试）
// AI服务调用函数（流式响应）
async function callAIServiceStream(message, context = {}, res) {
    const apiKey = process.env.OPENAI_API_KEY;
    const baseUrl = process.env.OPENAI_API_BASE || 'https://api.openai.com/v1';
    const model = process.env.OPENAI_MODEL || 'gpt-3.5-turbo';
    const maxTokens = parseInt(process.env.OPENAI_MAX_TOKENS) || 2000;
    const temperature = parseFloat(process.env.OPENAI_TEMPERATURE) || 0.7;
    
    debugLog('AI服务配置', {
        hasApiKey: !!apiKey,
        baseUrl,
        model,
        maxTokens,
        temperature
    });
    
    if (!apiKey) {
        debugLog('AI服务配置错误：缺少API密钥');
        throw new Error('AI服务未配置，请联系管理员设置API密钥');
    }
    
    const systemPrompt = '你是一个专业的Office助手，专门帮助用户处理Word、Excel、PowerPoint等Office应用中的任务。请用中文回答。';
    
    const messages = [
        { role: 'system', content: systemPrompt },
        { role: 'user', content: message }
    ];
    
    // 如果有上下文信息，添加到消息中
    if (context.documentContent) {
        messages.splice(1, 0, {
            role: 'system',
            content: `当前文档内容：\n${context.documentContent}`
        });
    }
    
    // 设置流式响应头
    res.writeHead(200, {
        'Content-Type': 'text/event-stream',
        'Cache-Control': 'no-cache',
        'Connection': 'keep-alive',
        'Access-Control-Allow-Origin': '*',
        'Access-Control-Allow-Headers': 'Cache-Control'
    });
    
    debugLog('发送AI请求', {
        url: `${baseUrl}/chat/completions`,
        messageCount: messages.length,
        model,
        maxTokens,
        temperature
    });

    console.log(`Bearer ${apiKey}`)
    
    const response = await fetch(`${baseUrl}/chat/completions`, {
        method: 'POST',
        headers: {
            'Authorization': `Bearer ${apiKey}`,
            'Content-Type': 'application/json'
        },
        body: JSON.stringify({
            model,
            messages,
            max_tokens: maxTokens,
            temperature,
            stream: true
        })
    });
    
    if (!response.ok) {
        const errorData = await response.json().catch(() => ({}));
        debugLog('AI服务响应错误', {
            status: response.status,
            statusText: response.statusText,
            errorData
        });
        res.write(`data: ${JSON.stringify({ error: `AI服务调用失败: ${response.status} ${errorData.error?.message || response.statusText}` })}\n\n`);
        res.end();
        return;
    }
    
    const reader = response.body.getReader();
    const decoder = new TextDecoder();
    let buffer = '';
    let fullContent = '';
    
    try {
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
                    if (data === '[DONE]') {
                        // 发送完成信号
                        // debugLog('AI响应完成', { 
                        //     totalContentLength: fullContent.length,
                        //     model
                        // });
                        res.write(`data: ${JSON.stringify({ 
                            type: 'done', 
                            content: fullContent,
                            timestamp: new Date().toISOString(),
                            model: model
                        })}\n\n`);
                        res.end();
                        return;
                    }
                    
                    try {
                        const parsed = JSON.parse(data);
                        const content = parsed.choices?.[0]?.delta?.content || '';
                        if (content) {
                            fullContent += content;
                            // debugLog('AI流式响应块', { contentLength: content.length, totalLength: fullContent.length });
                            res.write(`data: ${JSON.stringify({ type: 'chunk', content })}\n\n`);
                        }
                    } catch (e) {
                        // 忽略解析错误，继续处理下一行
                    }
                }
            }
        }
        
        // 如果没有收到[DONE]信号，手动结束
        res.write(`data: ${JSON.stringify({ 
            type: 'done', 
            content: fullContent,
            timestamp: new Date().toISOString(),
            model: model
        })}\n\n`);
        res.end();
        
    } catch (error) {
        debugLog('AI流式处理错误', {
            error: error.message,
            stack: error.stack
        });
        res.write(`data: ${JSON.stringify({ error: error.message })}\n\n`);
        res.end();
    }
}

app.post('/api/ai/chat', async (req, res) => {
    try {
        const { message, context } = req.body;
        debugLog('AI聊天请求', { 
            messageLength: message?.length,
            hasContext: !!context,
            contextKeys: context ? Object.keys(context) : []
        });
        
        if (!message || typeof message !== 'string') {
            debugLog('AI聊天请求参数错误', { message: typeof message });
            return res.status(400).json({
                error: 'Bad Request',
                message: '消息内容不能为空'
            });
        }
        
        debugLog('开始AI流式响应处理');
        // 使用流式响应
        await callAIServiceStream(message, context, res);
        
    } catch (error) {
        console.error('AI Chat API Error:', error);
        debugLog('AI聊天API错误', { 
            error: error.message,
            stack: error.stack,
            headersSent: res.headersSent
        });
        
        // 如果响应还没有开始，发送错误响应
        if (!res.headersSent) {
            res.status(500).json({
                error: 'Internal Server Error',
                message: '服务器内部错误，请稍后重试'
            });
        } else {
            // 如果已经开始流式响应，发送错误事件
            res.write(`data: ${JSON.stringify({ error: '服务器内部错误，请稍后重试' })}\n\n`);
            res.end();
        }
    }
});

// 文档分析API
app.post('/api/document/analyze', (req, res) => {
    try {
        const { content, type } = req.body;
        debugLog('文档分析请求', {
            contentLength: content?.length,
            type,
            hasContent: !!content
        });
        
        if (!content) {
            debugLog('文档分析请求参数错误：缺少内容');
            return res.status(400).json({
                error: 'Bad Request',
                message: '文档内容不能为空'
            });
        }
        
        // 模拟文档分析
        const analysis = {
            wordCount: content.split(/\s+/).length,
            characterCount: content.length,
            paragraphCount: content.split(/\n\s*\n/).length,
            readingTime: Math.ceil(content.split(/\s+/).length / 200), // 假设每分钟200词
            sentiment: 'neutral',
            keyTopics: ['Office插件', 'AI助手', '文档处理'],
            summary: '这是一个关于Office插件开发的文档，包含了AI助手的相关功能介绍。'
        };
        
        debugLog('文档分析完成', analysis);
        res.json(analysis);
        
    } catch (error) {
        console.error('Document Analysis API Error:', error);
        debugLog('文档分析API错误', {
            error: error.message,
            stack: error.stack
        });
        res.status(500).json({
            error: 'Internal Server Error',
            message: '文档分析服务暂时不可用'
        });
    }
});

// 翻译API
app.post('/api/translate', (req, res) => {
    try {
        const { text, from, to } = req.body;
        debugLog('翻译请求', {
            textLength: text?.length,
            from,
            to,
            hasText: !!text
        });
        
        if (!text || !from || !to) {
            debugLog('翻译请求参数错误', { text: !!text, from, to });
            return res.status(400).json({
                error: 'Bad Request',
                message: '翻译参数不完整'
            });
        }
        
        // 模拟翻译结果
        const translations = {
            'zh-CN': {
                'en': 'This is a simulated translation result.',
                'ja': 'これは模擬翻訳結果です。',
                'ko': '이것은 시뮬레이션된 번역 결과입니다.'
            },
            'en': {
                'zh-CN': '这是一个模拟的翻译结果。',
                'ja': 'これは模擬翻訳結果です。',
                'ko': '이것은 시뮬레이션된 번역 결과입니다.'
            }
        };
        
        const result = {
            originalText: text,
            translatedText: translations[from]?.[to] || `[${to}] ${text}`,
            fromLanguage: from,
            toLanguage: to,
            confidence: 0.95
        };
        
        debugLog('翻译完成', {
            originalLength: text.length,
            translatedLength: result.translatedText.length,
            confidence: result.confidence
        });
        res.json(result);
        
    } catch (error) {
        console.error('Translation API Error:', error);
        debugLog('翻译API错误', {
            error: error.message,
            stack: error.stack
        });
        res.status(500).json({
            error: 'Internal Server Error',
            message: '翻译服务暂时不可用'
        });
    }
});

// 错误处理中间件
app.use((err, req, res, next) => {
    console.error('Server Error:', err);
    debugLog('服务器错误', {
        error: err.message,
        stack: err.stack,
        url: req.url,
        method: req.method,
        headers: req.headers
    });
    res.status(500).json({
        error: 'Internal Server Error',
        message: '服务器内部错误'
    });
});

// 404处理
app.use((req, res) => {
    debugLog('404错误', {
        url: req.url,
        method: req.method,
        headers: req.headers
    });
    res.status(404).json({
        error: 'Not Found',
        message: '请求的资源不存在'
    });
});

// HTTPS证书配置（用于Office插件开发）
function createHttpsServer() {
    try {
        // 检查是否存在SSL证书
        const keyPath = path.join(__dirname, 'certs', 'localhost-key.pem');
        const certPath = path.join(__dirname, 'certs', 'localhost.pem');
        
        debugLog('检查HTTPS证书', {
            keyPath,
            certPath,
            keyExists: fs.existsSync(keyPath),
            certExists: fs.existsSync(certPath)
        });
        
        if (fs.existsSync(keyPath) && fs.existsSync(certPath)) {
            const httpsOptions = {
                key: fs.readFileSync(keyPath),
                cert: fs.readFileSync(certPath)
            };
            
            debugLog('创建HTTPS服务器', { port: HTTPS_PORT });
            const httpsServer = https.createServer(httpsOptions, app);
            
            httpsServer.on('error', (error) => {
                debugLog('HTTPS服务器错误', {
                    error: error.message,
                    code: error.code,
                    port: HTTPS_PORT
                });
            });
            
            httpsServer.listen(HTTPS_PORT, '0.0.0.0', () => {
                debugLog('HTTPS服务器启动成功', {
                    port: HTTPS_PORT,
                    host: '0.0.0.0'
                });
                console.log(`\n🔒 HTTPS服务器运行在: https://0.0.0.0:${HTTPS_PORT}`);
                console.log(`🔒 本地HTTPS访问: https://localhost:${HTTPS_PORT}`);
                console.log(`📋 清单文件地址: https://localhost:${HTTPS_PORT}/manifest.xml`);
                console.log(`🎯 任务面板地址: https://localhost:${HTTPS_PORT}/taskpane.html`);
                console.log(`⚙️  设置页面地址: https://localhost:${HTTPS_PORT}/settings.html`);
            });
            
            return true;
        } else {
            debugLog('SSL证书不存在');
            console.log('\n⚠️  未找到SSL证书，请运行以下命令生成证书:');
            console.log('mkdir certs && cd certs');
            console.log('openssl req -x509 -newkey rsa:2048 -keyout localhost-key.pem -out localhost.pem -days 365 -nodes -subj "/CN=localhost"');
            return false;
        }
    } catch (error) {
        debugLog('HTTPS服务器启动失败', {
            error: error.message,
            stack: error.stack
        });
        console.error('HTTPS服务器启动失败:', error.message);
        return false;
    }
}

// 启动服务器
function startServer() {
    debugLog('开始启动服务器', {
        httpPort: PORT,
        httpsPort: HTTPS_PORT,
        nodeEnv: process.env.NODE_ENV,
        debugMode: DEBUG
    });
    
    // 启动HTTP服务器（用于开发）
    const httpServer = app.listen(PORT, '0.0.0.0', () => {
        debugLog('HTTP服务器启动成功', {
            port: PORT,
            host: '0.0.0.0'
        });
        console.log(`\n🚀 Office AI助手开发服务器启动成功!`);
        console.log(`📡 HTTP服务器运行在: http://0.0.0.0:${PORT}`);
        console.log(`📡 本地访问地址: http://localhost:${PORT}`);
        
        // 尝试启动HTTPS服务器（Office插件需要）
        const httpsStarted = createHttpsServer();
        
        if (httpsStarted) {
            debugLog('开发环境配置完成');
            console.log('\n✅ 开发环境配置完成!');
            console.log('\n📖 使用说明:');
            console.log('1. 在Office应用中加载清单文件进行测试');
            console.log('2. 使用HTTPS地址访问插件功能');
            console.log('3. 查看浏览器控制台获取调试信息');
        } else {
            debugLog('HTTPS服务器未启动');
            console.log('\n⚠️  HTTPS服务器未启动，Office插件功能可能受限');
        }
        
        if (DEBUG) {
            console.log('\n🐛 调试模式已启用，将显示详细日志信息');
        }
        
        console.log('\n🛑 按 Ctrl+C 停止服务器\n');
    });
    
    httpServer.on('error', (error) => {
        debugLog('HTTP服务器错误', {
            error: error.message,
            code: error.code,
            port: PORT
        });
        console.error('HTTP服务器启动失败:', error.message);
    });
}

// 优雅关闭
process.on('SIGINT', () => {
    debugLog('收到SIGINT信号，准备关闭服务器');
    console.log('\n\n👋 正在关闭服务器...');
    process.exit(0);
});

process.on('SIGTERM', () => {
    debugLog('收到SIGTERM信号，准备关闭服务器');
    console.log('\n\n👋 正在关闭服务器...');
    process.exit(0);
});

process.on('uncaughtException', (error) => {
    debugLog('未捕获的异常', {
        error: error.message,
        stack: error.stack
    });
    console.error('未捕获的异常:', error);
    process.exit(1);
});

process.on('unhandledRejection', (reason, promise) => {
    debugLog('未处理的Promise拒绝', {
        reason: reason?.message || reason,
        stack: reason?.stack
    });
    console.error('未处理的Promise拒绝:', reason);
});

// 启动服务器
startServer();

module.exports = app;