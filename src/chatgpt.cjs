const { createServer } = require('node:http');
const { randomBytes, randomUUID, timingSafeEqual } = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const { create, constants } = require('./vendor/chatgpt-plan.cjs');

async function openCallback({ state, signal, timeoutMs }) {
  signal?.throwIfAborted();
  let resolveReturn;
  let rejectReturn;
  let redirectUri;
  let timer;
  let settled = false;
  const result = new Promise((resolve, reject) => { resolveReturn = resolve; rejectReturn = reject; });
  // A rejected callback can arrive while the browser is still being opened.
  result.catch(() => {});
  const server = createServer((request, response) => {
    const callback = URL.parse(request.url, redirectUri);
    const returnedState = Buffer.from(callback?.searchParams.get('state') || '');
    const expected = Buffer.from(state);
    const valid = !settled && request.method === 'GET' &&
      request.headers.host === '127.0.0.1:' + server.address()?.port &&
      callback?.origin === new URL(redirectUri).origin && callback?.pathname === '/auth/callback' &&
      returnedState.length === expected.length && timingSafeEqual(returnedState, expected);
    const headers = { 'Cache-Control': 'no-store', 'Referrer-Policy': 'no-referrer', Connection: 'close' };
    if (!valid) {
      response.writeHead(400, { ...headers, 'Content-Type': 'text/plain; charset=utf-8' });
      response.end('无法验证授权回调。');
      return;
    }
    const nonce = randomBytes(18).toString('base64');
    response.writeHead(200, {
      ...headers,
      'Content-Type': 'text/html; charset=utf-8',
      'Content-Security-Policy': `default-src 'none'; script-src 'nonce-${nonce}'; base-uri 'none'`
    });
    response.end(`<!doctype html><html lang="zh-CN"><meta charset="utf-8"><title>文档工作台 授权回传</title>
<script nonce="${nonce}">history.replaceState(null, "", "/auth/received");</script>
<h1>浏览器授权结果已送回软件</h1>
<p>请切回 文档工作台。软件会验证授权并读取模型。连接状态以软件窗口为准。</p></html>`);
    finish(null, callback.href);
  });
  server.headersTimeout = 8000;
  server.requestTimeout = 10000;
  server.maxHeadersCount = 30;
  function finish(error, url) {
    if (settled) return;
    settled = true;
    clearTimeout(timer);
    signal?.removeEventListener('abort', abort);
    server.close();
    if (error) {
      server.closeAllConnections();
      rejectReturn(error);
    } else resolveReturn(url);
  }
  const abort = () => finish(new Error('已取消 ChatGPT 登录。'));
  await new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(0, '127.0.0.1', () => {
      server.removeListener('error', reject);
      resolve();
    });
  });
  redirectUri = 'http://127.0.0.1:' + server.address().port + '/auth/callback';
  server.on('error', () => finish(new Error('本机授权连接异常，请重新登录。')));
  timer = setTimeout(() => finish(new Error('等待 ChatGPT 授权超时，请重新登录。')), timeoutMs);
  signal?.addEventListener('abort', abort, { once: true });
  if (signal?.aborted) abort();
  return { redirectUri, result, close: abort };
}

async function officialRequest(http, { url, method = 'GET', body, headers, signal, timeoutMs = 25000, onChunk }) {
  const limit = 8 * 1024 * 1024;
  const timeout = AbortSignal.timeout(timeoutMs);
  try {
    const response = await http(url, {
      method, body, headers: { Accept: onChunk ? 'text/event-stream' : 'application/json', ...headers },
      signal: signal ? AbortSignal.any([signal, timeout]) : timeout,
      credentials: 'omit', redirect: 'error', cache: 'no-store'
    });
    let text = '';
    const decoder = new TextDecoder();
    const reader = response.body?.getReader();
    let size = 0;
    if (reader) {
      try {
        for (;;) {
          const chunk = await reader.read();
          if (chunk.done) break;
          size += chunk.value.byteLength;
          if (size > limit) throw new Error('ChatGPT 响应过大。');
          const value = decoder.decode(chunk.value, { stream: true });
          if (onChunk && response.ok) onChunk(value);
          else text += value;
        }
        const tail = decoder.decode();
        if (onChunk && response.ok) onChunk(tail);
        else text += tail;
      } finally {
        await reader.cancel().catch(() => {});
      }
    }
    return {
      status: response.status, text,
      webpage: /^text\/html\b/i.test(response.headers.get('content-type') || ''),
      requestId: response.headers.get('x-request-id')
    };
  } catch (error) {
    if (signal?.aborted) throw new Error('已取消 ChatGPT 请求。');
    if (timeout.aborted) throw new Error('ChatGPT 请求超时。');
    const networkCode = error?.message?.match(/\bnet::(ERR_[A-Z_]{1,80})\b/)?.[1];
    if (networkCode || error instanceof TypeError) {
      const failure = new Error('无法连接 OpenAI 官方服务。请检查网络后重试。');
      failure.networkCode = networkCode;
      throw failure;
    }
    throw error;
  }
}

function replaceFile(destination, bytes) {
  const temporary = destination + '.' + randomUUID() + '.tmp';
  try {
    fs.writeFileSync(temporary, bytes, { mode: 0o600, flag: 'wx' });
    fs.renameSync(temporary, destination);
  } finally {
    fs.rmSync(temporary, { force: true });
  }
}

function createDesktopAuth({ shell, safeStorage, userData, http }) {
  fs.mkdirSync(userData, { recursive: true, mode: 0o700 });
  const settingsFile = path.join(userData, 'chatgpt-client.json');
  const tokenFile = path.join(userData, 'chatgpt-credentials.enc');

  function requireSecureStorage() {
    if (!safeStorage.isEncryptionAvailable() || (process.platform === 'linux' && safeStorage.getSelectedStorageBackend() === 'basic_text')) {
      const error = new Error('系统安全凭据存储不可用。请启用系统钥匙串后再登录 ChatGPT。');
      error.stage = 'storage';
      throw error;
    }
  }

  function read(file, decode, fallback) {
    try { return JSON.parse(decode(fs.readFileSync(file))); }
    catch (error) {
      if (error.code === 'ENOENT') return fallback;
      throw new Error('无法读取本机 ChatGPT 设置或凭据。请检查系统钥匙串和目录权限。');
    }
  }

  const settings = () => read(settingsFile, bytes => bytes.toString('utf8'), {});
  const store = {
    async list() {
      return read(tokenFile, bytes => {
        requireSecureStorage();
        return safeStorage.decryptString(bytes);
      }, []);
    },
    async put(record) {
      requireSecureStorage();
      const records = await this.list();
      const updated = [...records.filter(item => item.client_id !== record.client_id), record];
      replaceFile(tokenFile, safeStorage.encryptString(JSON.stringify(updated)));
    }
  };
  const preferences = {
    get: key => settings()[key],
    set: (key, value) => replaceFile(settingsFile, JSON.stringify({ ...settings(), [key]: value }))
  };
  const auth = create({ store, preferences, request: options => officialRequest(http, options), openCallback, launchURL: raw => {
    const url = new URL(raw);
    if (url.origin + url.pathname !== constants.AUTHORIZE) throw new Error('无效的 ChatGPT 官方授权地址。');
    return shell.openExternal(url.href);
  } });
  return {
    ...auth,
    login: options => {
      requireSecureStorage();
      return auth.login(options);
    }
  };
}


module.exports = { createDesktopAuth };
