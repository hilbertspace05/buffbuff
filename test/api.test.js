import { test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createServer } from '../src/server.js';
import { SessionStore } from '../src/sessions.js';
import { makeDocx, paragraphXml } from './helpers/docx.js';

let server;
let base;

before(async () => {
  server = createServer({ store: new SessionStore() });
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  base = `http://127.0.0.1:${server.address().port}`;
});

after(async () => {
  await new Promise((resolve) => server.close(resolve));
});

async function request(path, options = {}) {
  const response = await fetch(`${base}${path}`, {
    headers: { 'content-type': 'application/json', ...(options.headers || {}) },
    ...options
  });
  const text = await response.text();
  return { status: response.status, body: text ? JSON.parse(text) : null, headers: response.headers };
}

test('health responde e OPTIONS tem CORS', async () => {
  const health = await request('/health');
  assert.equal(health.status, 200);
  assert.equal(health.body.name, 'buffbuff');

  const options = await request('/v1/sessions', { method: 'OPTIONS' });
  assert.equal(options.status, 204);
  assert.equal(options.headers.get('access-control-allow-origin'), '*');
});

test('cria sessão ONLYOFFICE e recusa Word com fallback', async () => {
  const created = await request('/v1/sessions', {
    method: 'POST',
    body: JSON.stringify({ filePath: '/tmp/api.docx', editor: 'onlyoffice', title: 'api.docx' })
  });
  assert.equal(created.status, 201);
  assert.equal(created.body.session.editor, 'onlyoffice');

  const unsupported = await request('/v1/sessions', {
    method: 'POST',
    body: JSON.stringify({ filePath: '/tmp/api.docx', editor: 'word' })
  });
  assert.equal(unsupported.status, 501);
  assert.equal(unsupported.body.error.code, 'EDITOR_UNSUPPORTED');
  assert.equal(unsupported.body.error.fallback, 'save-copy');
});

test('fila, plugin, next e ack funcionam de ponta a ponta', async () => {
  const created = await request('/v1/sessions', {
    method: 'POST',
    body: JSON.stringify({ filePath: '/tmp/fluxo.docx', editor: 'onlyoffice' })
  });
  const id = created.body.session.id;

  const queued = await request(`/v1/sessions/${id}/edits`, {
    method: 'POST',
    body: JSON.stringify({ operations: [{ op: 'append', text: 'olá' }] })
  });
  assert.equal(queued.status, 202);
  assert.equal(queued.body.session.pending, 1);

  const registered = await request(`/v1/sessions/${id}/plugin`, {
    method: 'POST',
    body: JSON.stringify({ documentTitle: 'fluxo.docx' })
  });
  assert.equal(registered.status, 200);
  assert.equal(registered.body.session.plugin.documentTitle, 'fluxo.docx');

  const next = await request(`/v1/sessions/${id}/next`);
  assert.equal(next.status, 200);
  assert.equal(next.body.edit.operations[0].text, 'olá');

  const empty = await request(`/v1/sessions/${id}/next`);
  assert.equal(empty.status, 204);

  const ack = await request(`/v1/sessions/${id}/ack`, {
    method: 'POST',
    body: JSON.stringify({ editId: next.body.edit.id, ok: true })
  });
  assert.equal(ack.status, 200);
  assert.equal(ack.body.session.pending, 0);
  assert.equal(ack.body.session.applied, 1);
});

test('sessão inexistente, rota inexistente e JSON inválido', async () => {
  assert.equal((await request('/v1/sessions/nao-existe')).status, 404);
  assert.equal((await request('/v1/nada')).status, 404);

  const invalid = await request('/v1/sessions', { method: 'POST', body: '{oops' });
  assert.equal(invalid.status, 400);
  assert.equal(invalid.body.error.code, 'BAD_REQUEST');
});

test('sync por parágrafos cria diff depois que o plugin conecta', async () => {
  const created = await request('/v1/sessions', {
    method: 'POST',
    body: JSON.stringify({ filePath: '/tmp/http-sync.docx', editor: 'onlyoffice' })
  });
  const id = created.body.session.id;

  const synced = await request(`/v1/sessions/${id}/sync`, {
    method: 'POST',
    body: JSON.stringify({ paragraphs: ['Contrato', 'Valor: 1.500'] })
  });
  assert.equal(synced.status, 202);
  assert.equal(synced.body.queued, false);
  assert.equal(synced.body.reason, 'waiting-for-plugin');
  assert.equal(synced.body.session.sync.target, 2);

  const registered = await request(`/v1/sessions/${id}/plugin`, {
    method: 'POST',
    body: JSON.stringify({ paragraphs: ['Contrato', 'Valor: 1.000'] })
  });
  assert.equal(registered.body.session.pending, 1);

  const next = await request(`/v1/sessions/${id}/next`);
  assert.equal(next.body.edit.kind, 'sync');
  assert.deepEqual(next.body.edit.operations, [
    { op: 'setParagraph', index: 1, expect: 'Valor: 1.000', text: 'Valor: 1.500' }
  ]);

  const ack = await request(`/v1/sessions/${id}/ack`, {
    method: 'POST',
    body: JSON.stringify({
      editId: next.body.edit.id,
      ok: true,
      result: { ok: true, code: 'OK', applied: 1, paragraphs: ['Contrato', 'Valor: 1.500'] }
    })
  });
  assert.equal(ack.status, 200);
  assert.equal(ack.body.session.pending, 0);
  assert.equal(ack.body.session.sync, null);
  assert.equal(ack.body.session.document.paragraphs, 2);
});

test('sync aceita .docx em base64 e por filePath', async () => {
  const created = await request('/v1/sessions', {
    method: 'POST',
    body: JSON.stringify({ filePath: '/tmp/http-docx.docx', editor: 'onlyoffice' })
  });
  const id = created.body.session.id;
  await request(`/v1/sessions/${id}/plugin`, {
    method: 'POST',
    body: JSON.stringify({ paragraphs: ['antigo'] })
  });

  const docx = makeDocx(
    [paragraphXml('primeiro'), paragraphXml('segundo'), paragraphXml('terceiro')].join('\n')
  );
  const base64 = await request(`/v1/sessions/${id}/sync`, {
    method: 'POST',
    body: JSON.stringify({ contentBase64: docx.toString('base64') })
  });
  assert.equal(base64.status, 202);
  assert.equal(base64.body.queued, true);
  assert.equal(base64.body.session.sync.target, 3);

  const directory = await mkdtemp(join(tmpdir(), 'buffbuff-'));
  try {
    const path = join(directory, 'novo.docx');
    await writeFile(path, makeDocx(paragraphXml('do arquivo')));
    const fromFile = await request(`/v1/sessions/${id}/sync`, {
      method: 'POST',
      body: JSON.stringify({ filePath: path })
    });
    assert.equal(fromFile.status, 202);
    assert.equal(fromFile.body.session.sync.target, 1);
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
});

test('state do plugin destrava um alvo que esperava a base', async () => {
  const created = await request('/v1/sessions', {
    method: 'POST',
    body: JSON.stringify({ filePath: '/tmp/http-state.docx', editor: 'onlyoffice' })
  });
  const id = created.body.session.id;

  await request(`/v1/sessions/${id}/plugin`, {
    method: 'POST',
    body: JSON.stringify({ documentTitle: 'state.docx' })
  });
  const synced = await request(`/v1/sessions/${id}/sync`, {
    method: 'POST',
    body: JSON.stringify({ paragraphs: ['a', 'b'] })
  });
  assert.equal(synced.body.reason, 'waiting-for-plugin');

  const state = await request(`/v1/sessions/${id}/state`, {
    method: 'POST',
    body: JSON.stringify({ paragraphs: ['a', 'x'] })
  });
  assert.equal(state.status, 200);
  assert.equal(state.body.retried, true);
  assert.equal(state.body.session.pending, 1);

  const next = await request(`/v1/sessions/${id}/next`);
  assert.deepEqual(next.body.edit.operations, [
    { op: 'setParagraph', index: 1, expect: 'x', text: 'b' }
  ]);
});

test('proposta, commit e descarte pela API', async () => {
  const created = await request('/v1/sessions', {
    method: 'POST',
    body: JSON.stringify({ filePath: '/tmp/http-proposta.docx', editor: 'onlyoffice' })
  });
  const id = created.body.session.id;

  await request(`/v1/sessions/${id}/plugin`, {
    method: 'POST',
    body: JSON.stringify({ paragraphs: ['Contrato', 'Valor: 1.000'] })
  });

  const proposed = await request(`/v1/sessions/${id}/propose`, {
    method: 'POST',
    body: JSON.stringify({ paragraphs: ['Contrato', 'Valor: 1.500'], source: 'matuta' })
  });
  assert.equal(proposed.status, 202);
  assert.equal(proposed.body.queued, false);
  assert.equal(proposed.body.reason, 'staged');
  assert.equal(proposed.body.session.sync.staged, true);
  assert.equal((await request(`/v1/sessions/${id}/next`)).status, 204);

  const committed = await request(`/v1/sessions/${id}/commit`, { method: 'POST' });
  assert.equal(committed.status, 200);
  assert.equal(committed.body.session.sync.staged, false);
  const next = await request(`/v1/sessions/${id}/next`);
  assert.equal(next.status, 200);
  assert.equal(next.body.edit.kind, 'sync');

  const discarded = await request(`/v1/sessions/${id}/discard`, { method: 'POST' });
  assert.equal(discarded.status, 200);
  assert.equal(discarded.body.session.sync, null);
  // A edição já tinha sido entregue ao plugin; descartar não a recolhe.
  assert.equal(discarded.body.session.pending, 1);
});

test('sync com arquivo inválido responde DOCX_INVALID', async () => {
  const created = await request('/v1/sessions', {
    method: 'POST',
    body: JSON.stringify({ filePath: '/tmp/http-invalido.docx', editor: 'onlyoffice' })
  });
  const id = created.body.session.id;

  const response = await request(`/v1/sessions/${id}/sync`, {
    method: 'POST',
    body: JSON.stringify({
      contentBase64: Buffer.from('isto não é um docx').toString('base64')
    })
  });
  assert.equal(response.status, 422);
  assert.equal(response.body.error.code, 'DOCX_INVALID');
});

test('lista editores e mostra quais são ao vivo', async () => {
  const response = await request('/v1/editors');
  assert.equal(response.status, 200);
  const onlyoffice = response.body.editors.find((editor) => editor.id === 'onlyoffice');
  const word = response.body.editors.find((editor) => editor.id === 'word');
  assert.equal(onlyoffice.live, true);
  assert.equal(word.live, false);
  assert.equal(word.fallback, 'save-copy');
});
