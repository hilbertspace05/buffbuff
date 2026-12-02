import { test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from '../src/server.js';
import { SessionStore } from '../src/sessions.js';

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

test('lista editores e mostra quais são ao vivo', async () => {
  const response = await request('/v1/editors');
  assert.equal(response.status, 200);
  const onlyoffice = response.body.editors.find((editor) => editor.id === 'onlyoffice');
  const word = response.body.editors.find((editor) => editor.id === 'word');
  assert.equal(onlyoffice.live, true);
  assert.equal(word.live, false);
  assert.equal(word.fallback, 'save-copy');
});
