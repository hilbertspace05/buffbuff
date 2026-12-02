// Teste de ponta a ponta sem ONLYOFFICE: sobe o daemon de verdade e roda o
// core do plugin contra um Api falso. Cobre exatamente o protocolo que o
// editor usa (next -> callCommand -> ack), inclusive o recálculo por conflito.

import { test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';
import { createServer } from '../src/server.js';
import { SessionStore } from '../src/sessions.js';
import { createOffice, docTexts } from './helpers/fake-office.js';

const CORE_SOURCE = readFileSync(new URL('../plugin/core.js', import.meta.url), 'utf8');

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

async function api(path, options = {}) {
  const response = await fetch(`${base}${path}`, {
    headers: { 'content-type': 'application/json', ...(options.headers || {}) },
    ...options
  });
  const text = await response.text();
  return { status: response.status, body: text ? JSON.parse(text) : null };
}

function loadPlugin(office) {
  const sandbox = {
    Api: office.Api,
    Asc: { scope: {} },
    console
  };
  vm.createContext(sandbox);
  vm.runInContext(CORE_SOURCE, sandbox);
  return {
    core: sandbox.BuffbuffCore,
    run(edit) {
      sandbox.Asc.scope.buffbuffEdit = edit;
      return sandbox.BuffbuffCore.officeApplyCommand();
    }
  };
}

test('sync -> next -> plugin -> ack atualiza o documento', async () => {
  const office = createOffice(['Contrato', 'Valor: 1.500']);
  const plugin = loadPlugin(office);

  const created = await api('/v1/sessions', {
    method: 'POST',
    body: JSON.stringify({ filePath: '/tmp/e2e-fluxo.docx', editor: 'onlyoffice' })
  });
  const id = created.body.session.id;

  const read = plugin.core.officeReadCommand();
  await api(`/v1/sessions/${id}/plugin`, {
    method: 'POST',
    body: JSON.stringify({ paragraphs: read.paragraphs })
  });

  const synced = await api(`/v1/sessions/${id}/sync`, {
    method: 'POST',
    body: JSON.stringify({
      paragraphs: ['Contrato', 'Valor: 9.999', 'Nova cláusula']
    })
  });
  assert.equal(synced.status, 202);
  assert.equal(synced.body.queued, true);

  const next = await api(`/v1/sessions/${id}/next`);
  assert.equal(next.body.edit.kind, 'sync');
  const result = plugin.run(next.body.edit);
  assert.equal(result.ok, true);
  assert.deepEqual(docTexts(office), ['Contrato', 'Valor: 9.999', 'Nova cláusula']);

  const ack = await api(`/v1/sessions/${id}/ack`, {
    method: 'POST',
    body: JSON.stringify({ editId: next.body.edit.id, ok: true, result })
  });
  assert.equal(ack.status, 200);
  assert.equal(ack.body.session.sync, null);
  assert.equal(ack.body.session.pending, 0);
  assert.equal(ack.body.session.document.paragraphs, 3);
});

test('conflito: plugin aborta, daemon recalcula e aplica de novo', async () => {
  const office = createOffice(['Contrato', 'Valor: 1.500']);
  const plugin = loadPlugin(office);

  const created = await api('/v1/sessions', {
    method: 'POST',
    body: JSON.stringify({ filePath: '/tmp/e2e-conflito.docx', editor: 'onlyoffice' })
  });
  const id = created.body.session.id;

  const read = plugin.core.officeReadCommand();
  await api(`/v1/sessions/${id}/plugin`, {
    method: 'POST',
    body: JSON.stringify({ paragraphs: read.paragraphs })
  });

  // O usuário mexeu no documento depois que o daemon guardou a base.
  office.doc.elements[1].text = 'valor digitado pelo usuário';

  await api(`/v1/sessions/${id}/sync`, {
    method: 'POST',
    body: JSON.stringify({ paragraphs: ['Contrato', 'Valor: 9.999'] })
  });

  const first = await api(`/v1/sessions/${id}/next`);
  const conflict = plugin.run(first.body.edit);
  assert.equal(conflict.ok, false);
  assert.equal(conflict.code, 'CONFLICT');
  // Nada foi aplicado.
  assert.deepEqual(docTexts(office), ['Contrato', 'valor digitado pelo usuário']);

  const conflictAck = await api(`/v1/sessions/${id}/ack`, {
    method: 'POST',
    body: JSON.stringify({
      editId: first.body.edit.id,
      ok: false,
      error: conflict.error,
      result: conflict
    })
  });
  assert.equal(conflictAck.body.retried, true);
  assert.equal(conflictAck.body.session.pending, 1);

  const retry = await api(`/v1/sessions/${id}/next`);
  assert.deepEqual(retry.body.edit.operations, [
    { op: 'setParagraph', index: 1, expect: 'valor digitado pelo usuário', text: 'Valor: 9.999' }
  ]);

  const applied = plugin.run(retry.body.edit);
  assert.equal(applied.ok, true);
  assert.deepEqual(docTexts(office), ['Contrato', 'Valor: 9.999']);

  const done = await api(`/v1/sessions/${id}/ack`, {
    method: 'POST',
    body: JSON.stringify({ editId: retry.body.edit.id, ok: true, result: applied })
  });
  assert.equal(done.body.session.sync, null);
  assert.equal(done.body.session.pending, 0);
});
