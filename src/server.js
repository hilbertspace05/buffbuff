// API HTTP do daemon. Sem dependências externas: node:http dá conta do
// volume local (um plugin, um cliente) e evita um install só para o draft.

import http from 'node:http';
import { SessionStore } from './sessions.js';
import { assertLiveEditor, listEditors, normalizeEditor } from './adapters.js';
import { BadRequestError, BuffbuffError } from './errors.js';

const MAX_BODY_BYTES = 1_000_000;

function corsHeaders() {
  return {
    'access-control-allow-origin': '*',
    'access-control-allow-methods': 'GET, POST, OPTIONS',
    'access-control-allow-headers': 'content-type, x-buffbuff-token',
    'access-control-max-age': '86400'
  };
}

function sendJson(res, status, payload) {
  if (res.writableEnded) return;
  const body = JSON.stringify(payload);
  res.writeHead(status, {
    'content-type': 'application/json; charset=utf-8',
    'content-length': Buffer.byteLength(body),
    'cache-control': 'no-store',
    ...corsHeaders()
  });
  res.end(body);
}

function readJson(req) {
  return new Promise((resolve, reject) => {
    let size = 0;
    const chunks = [];
    req.on('data', (chunk) => {
      size += chunk.length;
      if (size > MAX_BODY_BYTES) {
        reject(new BadRequestError('Corpo da requisição grande demais.'));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('error', reject);
    req.on('end', () => {
      const text = Buffer.concat(chunks).toString('utf8').trim();
      if (!text) return resolve({});
      try {
        resolve(JSON.parse(text));
      } catch {
        reject(new BadRequestError('JSON inválido no corpo da requisição.'));
      }
    });
  });
}

export function createServer({ store = new SessionStore(), version = '0.1.0' } = {}) {
  return http.createServer(async (req, res) => {
    try {
      if (req.method === 'OPTIONS') {
        res.writeHead(204, corsHeaders());
        res.end();
        return;
      }

      const url = new URL(req.url || '/', 'http://127.0.0.1');
      const path = url.pathname;

      if (req.method === 'GET' && path === '/health') {
        return sendJson(res, 200, { ok: true, name: 'buffbuff', version });
      }

      if (req.method === 'GET' && path === '/v1/editors') {
        return sendJson(res, 200, { editors: listEditors() });
      }

      if (req.method === 'GET' && path === '/v1/sessions') {
        return sendJson(res, 200, { sessions: store.list() });
      }

      if (req.method === 'POST' && path === '/v1/sessions') {
        const body = await readJson(req);
        const editor = normalizeEditor(body.editor || 'onlyoffice');
        // Editores sem edição ao vivo caem aqui: 501 + fallback.
        assertLiveEditor(editor);
        const session = store.create({ filePath: body.filePath, editor, title: body.title });
        return sendJson(res, 201, { session });
      }

      const match = path.match(/^\/v1\/sessions\/([^/]+)(?:\/([^/]+))?$/);
      if (match) {
        const id = decodeURIComponent(match[1]);
        const action = match[2] || '';

        if (req.method === 'GET' && !action) {
          return sendJson(res, 200, { session: store.get(id) });
        }

        if (req.method === 'POST' && action === 'plugin') {
          const body = await readJson(req);
          assertLiveEditor(store.get(id).editor);
          return sendJson(res, 200, { session: store.registerPlugin(id, body) });
        }

        if (req.method === 'POST' && action === 'heartbeat') {
          return sendJson(res, 200, { session: store.heartbeat(id) });
        }

        if (req.method === 'POST' && action === 'edits') {
          const body = await readJson(req);
          assertLiveEditor(store.get(id).editor);
          return sendJson(res, 202, store.queueEdit(id, body.operations));
        }

        if (req.method === 'GET' && action === 'next') {
          assertLiveEditor(store.get(id).editor);
          const edit = store.nextEdit(id);
          if (!edit) {
            res.writeHead(204, corsHeaders());
            res.end();
            return;
          }
          return sendJson(res, 200, { edit });
        }

        if (req.method === 'POST' && action === 'ack') {
          const body = await readJson(req);
          assertLiveEditor(store.get(id).editor);
          const session = store.ack(id, body.editId, { ok: body.ok, error: body.error });
          return sendJson(res, 200, { session });
        }
      }

      return sendJson(res, 404, {
        error: { code: 'NOT_FOUND', message: 'Rota não encontrada.' }
      });
    } catch (error) {
      const known = error instanceof BuffbuffError;
      const status = known ? error.status : 500;
      if (!known) console.error('[buffbuff]', error);
      const payload = known
        ? error.toJSON()
        : { error: { code: 'INTERNAL', message: error.message || String(error) } };
      sendJson(res, status, payload);
    }
  });
}
