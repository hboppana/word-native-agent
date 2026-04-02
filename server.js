import 'dotenv/config';
import http from 'node:http';
import https from 'node:https';
import { readFileSync } from 'node:fs';
import { readFile, stat } from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const PORT = Number(process.env.PORT || 3000);
const HOST = process.env.HOST || '127.0.0.1';
const ROOT = __dirname;
const AI_BASE_URL = process.env.AI_BASE_URL || process.env.OPENAI_BASE_URL || 'https://api.openai.com/v1';
const AI_API_KEY = process.env.AI_API_KEY || process.env.OPENAI_API_KEY || '';
const AI_MODEL = process.env.AI_MODEL || process.env.OPENAI_MODEL || 'gpt-4.1-mini';
const FORCE_HTTP = process.env.WORD_AGENT_FORCE_HTTP === '1';

const MIME_TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.xml': 'application/xml; charset=utf-8',
  '.svg': 'image/svg+xml; charset=utf-8',
  '.txt': 'text/plain; charset=utf-8'
};
const STATIC_PREFIXES = ['/src/', '/assets/'];

function sendJson(response, statusCode, payload) {
  response.writeHead(statusCode, {
    'Content-Type': 'application/json; charset=utf-8',
    'Access-Control-Allow-Origin': '*',
    'Access-Control-Allow-Headers': 'Content-Type',
    'Access-Control-Allow-Methods': 'GET,POST,OPTIONS'
  });
  response.end(JSON.stringify(payload));
}

function sendText(response, statusCode, body, contentType = 'text/plain; charset=utf-8') {
  response.writeHead(statusCode, {
    'Content-Type': contentType,
    'Access-Control-Allow-Origin': '*'
  });
  response.end(body);
}

function resolveStaticFilePath(root, pathname) {
  if (!STATIC_PREFIXES.some((prefix) => pathname.startsWith(prefix))) {
    return null;
  }

  const segments = pathname.split('/').filter(Boolean);
  if (segments.some((segment) => segment === '..' || segment.startsWith('.'))) {
    return null;
  }

  const resolved = path.resolve(root, `.${pathname}`);
  const rootWithSep = root.endsWith(path.sep) ? root : `${root}${path.sep}`;
  if (!resolved.startsWith(rootWithSep)) {
    return null;
  }

  return resolved;
}

function stripCodeFences(text) {
  const trimmed = text.trim();
  if (!trimmed.startsWith('```')) {
    return trimmed;
  }

  const lines = trimmed.split(/\r?\n/);
  if (lines.length <= 2) {
    return trimmed.replace(/^```(?:json)?\s*/, '').replace(/\s*```$/, '');
  }

  return lines.slice(1, -1).join('\n').trim();
}

function buildPrompt() {
  return [
    'You edit Microsoft Word essay text.',
    'Return only valid JSON with keys "replacement" and "summary".',
    'The replacement should be ready to insert back into the selected Word range.',
    'Preserve the meaning unless the instruction requests a substantive change.',
    'Keep the output concise and avoid commentary outside the JSON.'
  ].join(' ');
}

async function rewriteWithModel(payload) {
  if (!AI_API_KEY) {
    throw new Error('Missing AI_API_KEY or OPENAI_API_KEY.');
  }

  const response = await fetch(`${AI_BASE_URL.replace(/\/$/, '')}/chat/completions`, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Authorization: `Bearer ${AI_API_KEY}`
    },
    body: JSON.stringify({
      model: AI_MODEL,
      temperature: 0.2,
      response_format: { type: 'json_object' },
      messages: [
        {
          role: 'system',
          content: buildPrompt(payload)
        },
        {
          role: 'user',
          content: JSON.stringify(payload, null, 2)
        }
      ]
    })
  });

  if (!response.ok) {
    const errorText = await response.text();
    throw new Error(`Model request failed: ${response.status} ${errorText}`);
  }

  const data = await response.json();
  const content = data?.choices?.[0]?.message?.content || '{}';
  const parsed = JSON.parse(stripCodeFences(content));

  if (!parsed.replacement || typeof parsed.replacement !== 'string') {
    throw new Error('Model response did not include a replacement string.');
  }

  return {
    replacement: parsed.replacement,
    summary: typeof parsed.summary === 'string' ? parsed.summary : ''
  };
}

async function handleRewrite(request, response) {
  let rawBody = '';
  for await (const chunk of request) {
    rawBody += chunk;
    if (rawBody.length > 1_000_000) {
      sendJson(response, 413, { error: 'Request too large.' });
      return;
    }
  }

  try {
    const body = JSON.parse(rawBody || '{}');
    const instruction = String(body.instruction || '').trim();
    const context = body.context || {};

    if (!instruction) {
      sendJson(response, 400, { error: 'Instruction is required.' });
      return;
    }

    if (!String(context.selectedText || '').trim()) {
      sendJson(response, 400, { error: 'Selected text is required.' });
      return;
    }

    const result = await rewriteWithModel({
      instruction,
      context: {
        selectedText: String(context.selectedText || ''),
        selectedHtml: String(context.selectedHtml || ''),
        paragraphTexts: Array.isArray(context.paragraphTexts) ? context.paragraphTexts : [],
        formatting: context.formatting || {}
      }
    });

    sendJson(response, 200, result);
  } catch (error) {
    const message = error instanceof Error ? error.message : 'Unknown error.';
    sendJson(response, message.includes('Unexpected token') ? 400 : 500, { error: message });
  }
}

async function serveStatic(request, response) {
  const requestUrl = new URL(request.url, `http://${request.headers.host}`);
  const pathname = requestUrl.pathname === '/' ? '/src/taskpane.html' : requestUrl.pathname;
  const filePath = resolveStaticFilePath(ROOT, pathname);

  if (!filePath) {
    sendText(response, 404, 'Not found');
    return;
  }

  try {
    const fileInfo = await stat(filePath);
    if (!fileInfo.isFile()) {
      sendText(response, 404, 'Not found');
      return;
    }

    const ext = path.extname(filePath).toLowerCase();
    const contentType = MIME_TYPES[ext] || 'application/octet-stream';
    const content = await readFile(filePath);
    response.writeHead(200, {
      'Content-Type': contentType,
      'Access-Control-Allow-Origin': '*'
    });
    response.end(content);
  } catch {
    sendText(response, 404, 'Not found');
  }
}

const requestHandler = async (request, response) => {
  if (request.method === 'OPTIONS') {
    response.writeHead(204, {
      'Access-Control-Allow-Origin': '*',
      'Access-Control-Allow-Headers': 'Content-Type',
      'Access-Control-Allow-Methods': 'GET,POST,OPTIONS'
    });
    response.end();
    return;
  }

  if (request.method === 'POST' && request.url === '/api/rewrite') {
    await handleRewrite(request, response);
    return;
  }

  if (request.method === 'GET' || request.method === 'HEAD') {
    await serveStatic(request, response);
    return;
  }

  sendText(response, 405, 'Method not allowed');
};

async function createServer() {
  if (FORCE_HTTP) {
    return { server: http.createServer(requestHandler), protocol: 'http' };
  }

  try {
    const devCerts = await import('office-addin-dev-certs');
    const options = await devCerts.default.getHttpsServerOptions();
    return { server: https.createServer(options, requestHandler), protocol: 'https' };
  } catch (error) {
    const httpsKeyPath = process.env.HTTPS_KEY_PATH;
    const httpsCertPath = process.env.HTTPS_CERT_PATH;

    if (httpsKeyPath && httpsCertPath) {
      return {
        server: https.createServer({
          key: readFileSync(httpsKeyPath),
          cert: readFileSync(httpsCertPath)
        }, requestHandler),
        protocol: 'https'
      };
    }

    console.warn(`Falling back to HTTP because trusted HTTPS setup is unavailable: ${error instanceof Error ? error.message : 'unknown error'}`);
    return { server: http.createServer(requestHandler), protocol: 'http' };
  }
}

const { server, protocol } = await createServer();
server.listen(PORT, HOST, () => {
  console.log(`Word Agent listening on ${protocol}://${HOST}:${PORT}`);
  if (protocol === 'http') {
    console.log('Run npm run bootstrap to install and trust the localhost development certificate.');
  }
});
