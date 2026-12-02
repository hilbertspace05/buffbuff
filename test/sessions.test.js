import { test } from 'node:test';
import assert from 'node:assert/strict';
import { SessionStore } from '../src/sessions.js';
import { BadRequestError, SessionNotFoundError } from '../src/errors.js';

test('cria sessão e reaproveita a mesma para o mesmo arquivo/editor', () => {
  const store = new SessionStore();
  const first = store.create({ filePath: '/tmp/contrato.docx', editor: 'onlyoffice', title: 'contrato' });
  assert.match(first.id, /^[0-9a-f-]{36}$/);
  assert.equal(first.status, 'waiting');
  assert.equal(first.editor, 'onlyoffice');
  assert.equal(first.title, 'contrato');

  const again = store.create({ filePath: '/tmp/contrato.docx', editor: 'onlyoffice' });
  assert.equal(again.id, first.id);
  assert.equal(store.list().length, 1);
});

test('cria sessão sem filePath falha', () => {
  const store = new SessionStore();
  assert.throws(() => store.create({ editor: 'onlyoffice' }), BadRequestError);
});

test('fila acumula antes do plugin, entrega uma vez e confirma', () => {
  const store = new SessionStore();
  const { id } = store.create({ filePath: '/tmp/a.docx', editor: 'onlyoffice' });

  const queued = store.queueEdit(id, [{ op: 'append', text: 'oi' }]);
  assert.equal(queued.session.pending, 1);
  assert.equal(queued.session.status, 'waiting');

  const connected = store.registerPlugin(id, { documentTitle: 'a.docx' });
  assert.equal(connected.status, 'pending');
  assert.equal(connected.plugin.documentTitle, 'a.docx');

  const edit = store.nextEdit(id);
  assert.equal(edit.operations[0].text, 'oi');
  assert.equal(edit.redelivery, false);
  assert.equal(store.nextEdit(id), null); // já entregue, aguardando ack

  const { session } = store.ack(id, edit.id, { ok: true });
  assert.equal(session.pending, 0);
  assert.equal(session.status, 'connected');
  assert.equal(session.applied, 1);
});

test('reentrega uma edição que não foi confirmada', () => {
  let now = 1000;
  const store = new SessionStore({ now: () => now });
  const { id } = store.create({ filePath: '/tmp/b.docx', editor: 'onlyoffice' });
  store.registerPlugin(id);
  store.queueEdit(id, [{ op: 'append', text: 'retry' }]);

  const first = store.nextEdit(id);
  assert.equal(first.redelivery, false);
  now += 10_000;
  assert.equal(store.nextEdit(id), null);
  now += 21_000;
  const retry = store.nextEdit(id);
  assert.equal(retry.id, first.id);
  assert.equal(retry.redelivery, true);
});

test('ack de edição inexistente e sessão inexistente falham', () => {
  const store = new SessionStore();
  const { id } = store.create({ filePath: '/tmp/c.docx', editor: 'onlyoffice' });
  assert.throws(() => store.ack(id, 'nao-existe'), BadRequestError);
  assert.throws(() => store.get('nao-existe'), SessionNotFoundError);
});

test('view não expõe as operações da fila', () => {
  const store = new SessionStore();
  const { id } = store.create({ filePath: '/tmp/d.docx', editor: 'onlyoffice' });
  store.queueEdit(id, [{ op: 'append', text: 'segredo' }]);
  const view = store.get(id);
  assert.equal('queue' in view, false);
  assert.equal(view.pending, 1);
});
