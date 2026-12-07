// 遗忘曲线复习插件 —— 本地 HTTPS 服务（无第三方依赖）
// 只监听 127.0.0.1，提供侧边栏页面和复习进度存取接口。
'use strict';

const https = require('https');
const fs = require('fs');
const path = require('path');

const PORT = Number(process.env.REVIEW_ADDIN_PORT) || 3417;
const HOST = '127.0.0.1';
const ROOT = __dirname;
const WEB = path.join(ROOT, 'web');
const DATA_DIR = path.join(ROOT, 'data');
const STATE_FILE = path.join(DATA_DIR, 'state.json');
const ORIGIN = `https://localhost:${PORT}`;

const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.png': 'image/png',
  '.svg': 'image/svg+xml',
  '.json': 'application/json; charset=utf-8',
  '.xml': 'application/xml; charset=utf-8',
};

function readState() {
  try {
    return JSON.parse(fs.readFileSync(STATE_FILE, 'utf8'));
  } catch (e) {
    if (e.code !== 'ENOENT') console.error('读取 state.json 失败：', e.message);
    return { version: 1, docs: {} };
  }
}

function writeState(state) {
  fs.mkdirSync(DATA_DIR, { recursive: true });
  const tmp = STATE_FILE + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(state, null, 1), 'utf8');
  // 每天保留一份备份，防止误操作
  if (fs.existsSync(STATE_FILE)) {
    const day = new Date().toISOString().slice(0, 10);
    const bak = path.join(DATA_DIR, `state.${day}.bak.json`);
    if (!fs.existsSync(bak)) fs.copyFileSync(STATE_FILE, bak);
    pruneBackups();
  }
  fs.renameSync(tmp, STATE_FILE);
}

function pruneBackups() {
  const baks = fs.readdirSync(DATA_DIR).filter((f) => /^state\.\d{4}-\d{2}-\d{2}\.bak\.json$/.test(f)).sort();
  while (baks.length > 30) fs.unlinkSync(path.join(DATA_DIR, baks.shift()));
}

function send(res, code, body, type = 'application/json; charset=utf-8') {
  res.writeHead(code, {
    'Content-Type': type,
    'Cache-Control': 'no-store',
    'X-Content-Type-Options': 'nosniff',
  });
  res.end(body);
}

// 只接受来自插件页面本身的 API 请求，挡住其它网页的跨站写入
function apiAllowed(req) {
  if (req.headers['x-review-addin'] !== '1') return false;
  const o = req.headers.origin;
  return !o || o === ORIGIN || o === `https://127.0.0.1:${PORT}`;
}

function handleApi(req, res, url) {
  if (!apiAllowed(req)) return send(res, 403, '{"error":"forbidden"}');
  const doc = (url.searchParams.get('doc') || '').slice(0, 260);
  if (!doc) return send(res, 400, '{"error":"missing doc"}');

  if (req.method === 'GET') {
    const state = readState();
    return send(res, 200, JSON.stringify(state.docs[doc] || null));
  }

  if (req.method === 'PUT') {
    let body = '';
    req.setEncoding('utf8');
    req.on('data', (c) => {
      body += c;
      if (body.length > 5e6) req.destroy();
    });
    req.on('end', () => {
      let data;
      try {
        data = JSON.parse(body);
      } catch {
        return send(res, 400, '{"error":"bad json"}');
      }
      if (!data || typeof data !== 'object') return send(res, 400, '{"error":"bad data"}');
      const state = readState();
      state.docs[doc] = data;
      try {
        writeState(state);
      } catch (e) {
        console.error('写入失败：', e);
        return send(res, 500, '{"error":"write failed"}');
      }
      send(res, 200, '{"ok":true}');
    });
    return;
  }

  send(res, 405, '{"error":"method"}');
}

function handleStatic(req, res, url) {
  let rel = decodeURIComponent(url.pathname);
  if (rel === '/' || rel === '') rel = '/taskpane.html';
  const file = path.normalize(path.join(WEB, rel));
  if (!file.startsWith(WEB + path.sep)) return send(res, 403, 'forbidden', 'text/plain');
  fs.readFile(file, (err, buf) => {
    if (err) return send(res, 404, 'not found', 'text/plain');
    res.writeHead(200, {
      'Content-Type': MIME[path.extname(file).toLowerCase()] || 'application/octet-stream',
      'Cache-Control': 'no-cache',
      'X-Content-Type-Options': 'nosniff',
    });
    res.end(buf);
  });
}

const options = {
  key: fs.readFileSync(path.join(ROOT, 'certs', 'localhost.key')),
  cert: fs.readFileSync(path.join(ROOT, 'certs', 'localhost.crt')),
};

const server = https.createServer(options, (req, res) => {
  if (process.env.REVIEW_ADDIN_LOG) console.log(new Date().toISOString(), req.method, req.url, req.headers['user-agent'] || '');
  let url;
  try {
    url = new URL(req.url, ORIGIN);
  } catch {
    return send(res, 400, 'bad url', 'text/plain');
  }
  if (url.pathname === '/api/state') return handleApi(req, res, url);
  if (url.pathname === '/api/ping') return send(res, 200, '{"ok":true}');
  if (req.method !== 'GET' && req.method !== 'HEAD') return send(res, 405, 'method', 'text/plain');
  handleStatic(req, res, url);
});

server.on('error', (e) => {
  if (e.code === 'EADDRINUSE') {
    console.log(`端口 ${PORT} 已被占用（服务可能已在运行），退出。`);
    process.exit(0);
  }
  throw e;
});

server.listen(PORT, HOST, () => console.log(`复习插件服务已启动：${ORIGIN}`));
