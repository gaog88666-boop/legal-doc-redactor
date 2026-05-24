const https = require('https');
const http  = require('http');
const fs    = require('fs');
const path  = require('path');
const express = require('express');

const app  = express();
const PORT = 3001;
const OLLAMA_PORT = 11434;

// JSON 请求体解析（最大 2MB，足够一份合同的 NER 请求）
app.use(express.json({ limit: '2mb' }));

// CORS — 允许 Vercel 托管的插件调用本机 API
app.use('/api', (req, res, next) => {
  res.header('Access-Control-Allow-Origin', '*');
  res.header('Access-Control-Allow-Headers', 'Content-Type');
  res.header('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
  if (req.method === 'OPTIONS') { res.sendStatus(200); return; }
  next();
});

// 静态文件
app.use(express.static(path.join(__dirname, 'src')));

app.get('/', (req, res) => {
  res.sendFile(path.join(__dirname, 'src', 'taskpane.html'));
});

/* ── Ollama 代理 ───────────────────────────────────────────── */

/**
 * GET /api/ollama-status?model=qwen2.5:7b
 * 检查 Ollama 服务是否运行，以及指定模型是否已安装
 */
app.get('/api/ollama-status', async (req, res) => {
  const modelName = req.query.model || 'qwen2.5:7b';
  try {
    const tags = await ollamaFetch('GET', '/api/tags');
    const models = (tags.models || []).map(m => m.name);
    // 匹配完整名称或基础名称（如 qwen2.5:7b 或 qwen2.5）
    const baseName = modelName.split(':')[0];
    const found = models.some(m => m === modelName || m.startsWith(baseName));
    res.json({ ok: true, modelAvailable: found, models });
  } catch (e) {
    res.json({ ok: false, error: e.message });
  }
});

/**
 * POST /api/ollama
 * 代理聊天请求到本机 Ollama，返回模型回复
 */
app.post('/api/ollama', async (req, res) => {
  try {
    const result = await ollamaFetch('POST', '/api/chat', req.body);
    res.json(result);
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

/**
 * 向本机 Ollama HTTP 服务发起请求
 */
function ollamaFetch(method, urlPath, body) {
  return new Promise((resolve, reject) => {
    const payload = body ? JSON.stringify(body) : null;
    const options = {
      hostname: '127.0.0.1',
      port: OLLAMA_PORT,
      path: urlPath,
      method,
      headers: { 'Content-Type': 'application/json' },
      timeout: 180000  // 3 分钟（大文本块处理可能较慢）
    };
    if (payload) options.headers['Content-Length'] = Buffer.byteLength(payload);

    const req = http.request(options, r => {
      let data = '';
      r.on('data', chunk => { data += chunk; });
      r.on('end', () => {
        try { resolve(JSON.parse(data)); }
        catch (e) { reject(new Error('Ollama 返回了非 JSON 内容')); }
      });
    });
    req.on('error', reject);
    req.on('timeout', () => { req.destroy(); reject(new Error('Ollama 请求超时（>3分钟）')); });
    if (payload) req.write(payload);
    req.end();
  });
}

/* ── HTTPS 服务器 ──────────────────────────────────────────── */

const localCertDir = path.join(__dirname, 'certs');
const keyFile  = path.join(localCertDir, 'localhost.key');
const certFile = path.join(localCertDir, 'localhost.crt');

if (!fs.existsSync(keyFile) || !fs.existsSync(certFile)) {
  console.error('❌ 错误：找不到 HTTPS 证书文件。');
  console.error('请运行：npx office-addin-dev-certs install');
  process.exit(1);
}

const sslOptions = {
  key:  fs.readFileSync(keyFile),
  cert: fs.readFileSync(certFile)
};

https.createServer(sslOptions, app).listen(PORT, '127.0.0.1', () => {
  console.log('');
  console.log('✅ 法律文件脱密工具服务已启动');
  console.log(`   地址：https://localhost:${PORT}`);
  console.log('   Ollama 代理：已就绪（需先启动 Ollama App）');
  console.log('');
  console.log('   请在 Word 中加载插件（manifest.xml）');
  console.log('   如需停止服务，按 Ctrl+C');
  console.log('');
});
