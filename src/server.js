// API HTTP do daemon. Sem dependências externas: node:http dá conta do
// volume local (um plugin, um cliente) e evita um install só para o draft.

import http from 'node:http';
import { readFile, stat } from 'node:fs/promises';
import { SessionStore } from './sessions.js';
import { assertLiveEditor, listEditors, normalizeEditor } from './adapters.js';
import { readDocxParagraphs } from './docx.js';
import { BadRequestError, BuffbuffError } from './errors.js';
import { VERSION } from './version.js';

// O corpo pode trazer um .docx em base64, então é maior que o draft original.
const MAX_BODY_BYTES = 16 * 1024 * 1024;
const MAX_DOCX_BYTES = 32 * 1024 * 1024;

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

// O /sync aceita três formas, da mais simples para a mais "Matuta":
//   1. paragraphs: ["...", "..."]  — o cliente já extraiu o texto;
//   2. contentBase64: "..."        — o .docx inteiro, sem tocar no disco;
//   3. filePath: "/tmp/copia.docx" — uma cópia do .docx (nunca o arquivo
//      aberto no editor, para não brigar com o salvamento dele).
async function paragraphsFromBody(body) {
  if (Array.isArray(body.paragraphs)) {
    if (!body.paragraphs.every((paragraph) => typeof paragraph === 'string')) {
      throw new BadRequestError('"paragraphs" deve ser um array de textos.');
    }
    return body.paragraphs;
  }

  if (typeof body.contentBase64 === 'string' && body.contentBase64.trim()) {
    const raw = body.contentBase64.replace(/^data:[^;]+;base64,/, '').replace(/\s+/g, '');
    if (!raw || !/^[A-Za-z0-9+/]+={0,2}$/.test(raw)) {
      throw new BadRequestError('"contentBase64" não é um base64 válido.');
    }
    return readDocxParagraphs(Buffer.from(raw, 'base64'));
  }

  if (typeof body.filePath === 'string' && body.filePath.trim()) {
    const filePath = body.filePath;
    const info = await stat(filePath).catch(() => null);
    if (!info || !info.isFile()) {
      throw new BadRequestError(`Arquivo não encontrado: ${filePath}`);
    }
    if (info.size > MAX_DOCX_BYTES) {
      throw new BadRequestError('O .docx enviado é grande demais.');
    }
    return readDocxParagraphs(await readFile(filePath));
  }

  throw new BadRequestError('Envie "paragraphs", "contentBase64" ou "filePath".');
}

export function createServer({ store = new SessionStore(), version = VERSION } = {}) {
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
          const body = await readJson(req);
          return sendJson(res, 200, { session: store.heartbeat(id, body) });
        }

        if (req.method === 'POST' && action === 'state') {
          const body = await readJson(req);
          assertLiveEditor(store.get(id).editor);
          return sendJson(res, 200, store.reportState(id, body.paragraphs));
        }

        if (req.method === 'POST' && action === 'edits') {
          const body = await readJson(req);
          assertLiveEditor(store.get(id).editor);
          return sendJson(res, 202, store.queueEdit(id, body.operations));
        }

        if (req.method === 'POST' && action === 'sync') {
          const body = await readJson(req);
          assertLiveEditor(store.get(id).editor);
          const paragraphs = await paragraphsFromBody(body);
          return sendJson(
            res,
            202,
            store.sync(id, {
              paragraphs,
              source: body.source || 'client',
              replacements: body.replacements,
              skipped: body.skipped,
              mode: body.mode
            })
          );
        }

        // Proposta: guarda o estado desejado sem entregar nada ao editor. O
        // Matuta usa isto enquanto a edição ainda é um rascunho não aprovado.
        if (req.method === 'POST' && action === 'propose') {
          const body = await readJson(req);
          assertLiveEditor(store.get(id).editor);
          const paragraphs = await paragraphsFromBody(body);
          return sendJson(
            res,
            202,
            store.propose(id, {
              paragraphs,
              source: body.source || 'client',
              replacements: body.replacements,
              skipped: body.skipped,
              mode: body.mode
            })
          );
        }

        // Aceite da proposta: a partir daqui o diff pode ir ao editor.
        if (req.method === 'POST' && action === 'commit') {
          assertLiveEditor(store.get(id).editor);
          return sendJson(res, 200, store.commit(id));
        }

        // Recusa: esquece a proposta sem tocar no documento aberto.
        if (req.method === 'POST' && action === 'discard') {
          assertLiveEditor(store.get(id).editor);
          return sendJson(res, 200, store.discard(id));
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
          const result = store.ack(id, body.editId, {
            ok: body.ok,
            error: body.error,
            result: body.result
          });
          return sendJson(res, 200, result);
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
