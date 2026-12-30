import { test } from 'node:test';
import assert from 'node:assert/strict';
import { SessionStore } from '../src/sessions.js';
import { BadRequestError } from '../src/errors.js';

test('sync antes do plugin fica guardado e vira diff no connect', () => {
  const store = new SessionStore();
  const { id } = store.create({ filePath: '/tmp/sync.docx' });

  const queued = store.sync(id, { paragraphs: ['a', 'b'] });
  assert.equal(queued.queued, false);
  assert.equal(queued.reason, 'waiting-for-plugin');
  assert.equal(queued.session.sync.target, 2);
  assert.equal(queued.session.document.paragraphs, null);

  const connected = store.registerPlugin(id, { paragraphs: ['a', 'x'] });
  assert.equal(connected.pending, 1);
  assert.equal(connected.status, 'pending');
  assert.equal(connected.document.paragraphs, 2);

  const edit = store.nextEdit(id);
  assert.equal(edit.kind, 'sync');
  assert.deepEqual(edit.operations, [
    { op: 'setParagraph', index: 1, expect: 'x', text: 'b' }
  ]);

  const ack = store.ack(id, edit.id, {
    ok: true,
    result: { ok: true, code: 'OK', applied: 1, paragraphs: ['a', 'b'] }
  });
  assert.equal(ack.session.pending, 0);
  assert.equal(ack.session.sync, null);
  assert.equal(ack.session.document.paragraphs, 2);
  assert.equal(ack.retried, false);
});

test('sync sem mudanças não enfileira nada', () => {
  const store = new SessionStore();
  const { id } = store.create({ filePath: '/tmp/igual.docx' });
  store.registerPlugin(id, { paragraphs: ['a', 'b'] });

  const result = store.sync(id, { paragraphs: ['a', 'b'] });
  assert.equal(result.queued, false);
  assert.equal(result.reason, 'no-changes');
  assert.equal(result.session.pending, 0);
  assert.equal(result.session.sync, null);
});

test('conflito usa o estado reportado pelo plugin para recalcular', () => {
  const store = new SessionStore();
  const { id } = store.create({ filePath: '/tmp/conflito.docx' });
  store.registerPlugin(id, { paragraphs: ['a', 'b'] });

  const first = store.sync(id, { paragraphs: ['a', 'c'] });
  assert.equal(first.queued, true);

  const edit = store.nextEdit(id);
  assert.deepEqual(edit.operations, [
    { op: 'setParagraph', index: 1, expect: 'b', text: 'c' }
  ]);

  // O usuário tinha mudado o parágrafo: o plugin aborta com CONFLICT e manda
  // o texto real. A ponte recalcula contra esse texto.
  const conflict = store.ack(id, edit.id, {
    ok: false,
    error: 'O documento mudou',
    result: { ok: false, code: 'CONFLICT', paragraphs: ['a', 'novo'] }
  });
  assert.equal(conflict.retried, true);
  assert.equal(conflict.session.pending, 1);
  assert.equal(conflict.session.sync.attempts, 1);

  const retry = store.nextEdit(id);
  assert.deepEqual(retry.operations, [
    { op: 'setParagraph', index: 1, expect: 'novo', text: 'c' }
  ]);

  const done = store.ack(id, retry.id, {
    ok: true,
    result: { ok: true, code: 'OK', applied: 1, paragraphs: ['a', 'c'] }
  });
  assert.equal(done.session.sync, null);
  assert.equal(done.session.pending, 0);
});

test('para de tentar depois do limite de conflitos', () => {
  const store = new SessionStore({ maxSyncRetries: 1 });
  const { id } = store.create({ filePath: '/tmp/limite.docx' });
  store.registerPlugin(id, { paragraphs: ['a'] });
  store.sync(id, { paragraphs: ['b'] });

  const first = store.nextEdit(id);
  const conflict = store.ack(id, first.id, {
    ok: false,
    result: { code: 'CONFLICT', paragraphs: ['outro'] }
  });
  assert.equal(conflict.retried, true);

  const second = store.nextEdit(id);
  const exhausted = store.ack(id, second.id, {
    ok: false,
    result: { code: 'CONFLICT', paragraphs: ['outro de novo'] }
  });
  assert.equal(exhausted.retried, false);
  assert.equal(exhausted.session.pending, 0);
  assert.equal(exhausted.session.sync.attempts, 1);
});

test('um sync mais novo substitui o que ainda não foi entregue', () => {
  const store = new SessionStore();
  const { id } = store.create({ filePath: '/tmp/coalesce.docx' });
  store.registerPlugin(id, { paragraphs: ['zero'] });

  store.sync(id, { paragraphs: ['primeiro'] });
  const latest = store.sync(id, { paragraphs: ['segundo'] });

  assert.equal(latest.session.pending, 1);
  const edit = store.nextEdit(id);
  assert.deepEqual(edit.operations, [
    { op: 'setParagraph', index: 0, expect: 'zero', text: 'segundo' }
  ]);
});

test('sync vazio vira um parágrafo vazio (o editor não fica sem parágrafo)', () => {
  const store = new SessionStore();
  const { id } = store.create({ filePath: '/tmp/vazio.docx' });
  store.registerPlugin(id, { paragraphs: ['a'] });

  const result = store.sync(id, { paragraphs: [] });
  assert.equal(result.queued, true);
  const edit = store.nextEdit(id);
  assert.deepEqual(edit.operations, [
    { op: 'setParagraph', index: 0, expect: 'a', text: '' }
  ]);
});

test('edição avulsa que reporta o texto destrava um alvo pendente', () => {
  const store = new SessionStore();
  const { id } = store.create({ filePath: '/tmp/destrava.docx' });

  // O plugin conectou mas ainda não conseguiu ler o documento.
  store.registerPlugin(id);
  const pending = store.sync(id, { paragraphs: ['a', 'b'] });
  assert.equal(pending.reason, 'waiting-for-plugin');

  // Uma edição avulsa é aplicada e traz o texto real no ack.
  store.queueEdit(id, [{ op: 'append', text: 'x' }]);
  const edit = store.nextEdit(id);
  const ack = store.ack(id, edit.id, {
    ok: true,
    result: { ok: true, paragraphs: ['a', 'x'] }
  });

  assert.equal(ack.retried, true);
  assert.equal(ack.session.pending, 1);
  const next = store.nextEdit(id);
  assert.deepEqual(next.operations, [
    { op: 'setParagraph', index: 1, expect: 'x', text: 'b' }
  ]);
});

test('sync exige um array de textos', () => {
  const store = new SessionStore();
  const { id } = store.create({ filePath: '/tmp/erro.docx' });
  assert.throws(() => store.sync(id, { paragraphs: 'a' }), BadRequestError);
});

test('proposta fica parada até o commit e não vaza para o editor', () => {
  const store = new SessionStore();
  const { id } = store.create({ filePath: '/tmp/proposta.docx' });
  store.registerPlugin(id, { paragraphs: ['a', 'b'] });

  const proposed = store.propose(id, { paragraphs: ['a', 'c'], source: 'matuta' });
  assert.equal(proposed.queued, false);
  assert.equal(proposed.reason, 'staged');
  assert.equal(proposed.session.pending, 0);
  assert.equal(proposed.session.sync.target, 2);
  assert.equal(proposed.session.sync.staged, true);

  // Nem a entrega nem uma nova leitura do documento podem furar o bloqueio.
  assert.equal(store.nextEdit(id), null);
  store.reportState(id, ['a', 'b']);
  assert.equal(store.nextEdit(id), null);
  assert.equal(store.get(id).pending, 0);

  const committed = store.commit(id);
  assert.equal(committed.queued, true);
  assert.equal(committed.session.sync.staged, false);
  assert.equal(committed.session.pending, 1);
  assert.deepEqual(store.nextEdit(id).operations, [
    { op: 'setParagraph', index: 1, expect: 'b', text: 'c' }
  ]);
});

test('nova proposta substitui a anterior e o commit aplica só a última', () => {
  const store = new SessionStore();
  const { id } = store.create({ filePath: '/tmp/proposta-2.docx' });
  store.registerPlugin(id, { paragraphs: ['zero'] });

  store.propose(id, { paragraphs: ['primeiro'] });
  const latest = store.propose(id, { paragraphs: ['segundo'] });
  assert.equal(latest.session.sync.target, 1);
  assert.equal(latest.session.pending, 0);

  assert.equal(store.commit(id).queued, true);
  assert.deepEqual(store.nextEdit(id).operations, [
    { op: 'setParagraph', index: 0, expect: 'zero', text: 'segundo' }
  ]);
});

test('descartar a proposta não altera o documento nem a fila', () => {
  const store = new SessionStore();
  const { id } = store.create({ filePath: '/tmp/descarte.docx' });
  store.registerPlugin(id, { paragraphs: ['original'] });

  store.propose(id, { paragraphs: ['rascunho'], source: 'matuta' });
  const discarded = store.discard(id);
  assert.equal(discarded.discarded, true);
  assert.equal(discarded.session.sync, null);
  assert.equal(discarded.session.pending, 0);

  assert.equal(store.commit(id).reason, 'no-proposal');
  assert.equal(store.nextEdit(id), null);
});

test('sync imediato depois de uma proposta vale como aceite', () => {
  const store = new SessionStore();
  const { id } = store.create({ filePath: '/tmp/aceite.docx' });
  store.registerPlugin(id, { paragraphs: ['a'] });

  store.propose(id, { paragraphs: ['b'] });
  const applied = store.sync(id, { paragraphs: ['b'] });
  assert.equal(applied.queued, true);
  assert.equal(applied.session.sync.staged, false);
  assert.deepEqual(store.nextEdit(id).operations, [
    { op: 'setParagraph', index: 0, expect: 'a', text: 'b' }
  ]);
});

test('discardStaged esquece a proposta mas não uma edição já aceita', () => {
  const store = new SessionStore();
  const { id } = store.create({ filePath: '/tmp/abandono.docx' });
  store.registerPlugin(id, { paragraphs: ['a'] });

  store.propose(id, { paragraphs: ['b'] });
  const staged = store.discardStaged(id);
  assert.equal(staged.discarded, true);
  assert.equal(store.get(id).sync, null);

  store.sync(id, { paragraphs: ['c'] });
  assert.equal(store.discardStaged(id), null);
  assert.equal(store.get(id).sync.staged, false);
  assert.equal(store.nextEdit(id).kind, 'sync');
});

test('ack repetido é idempotente', () => {
  const store = new SessionStore();
  const { id } = store.create({ filePath: '/tmp/idem.docx' });
  store.registerPlugin(id, { paragraphs: ['a'] });
  store.queueEdit(id, [{ op: 'append', text: 'b' }]);
  const edit = store.nextEdit(id);

  store.ack(id, edit.id, { ok: true });
  const again = store.ack(id, edit.id, { ok: true });
  assert.equal(again.alreadyApplied, true);
  assert.equal(again.session.pending, 0);
});

// Plano B: texto em caixa de texto/forma não entra na lista de parágrafos do
// editor; viaja como substituição junto da edição aceita.
test('substituição pendente enfileira edição mesmo sem mudança de parágrafo', () => {
  const store = new SessionStore();
  const { id } = store.create({ filePath: '/tmp/caixa.docx' });
  store.registerPlugin(id, { paragraphs: ['a', ''] });

  const result = store.sync(id, {
    paragraphs: ['a', ''],
    replacements: [{ find: 'Placas completa', replace: 'Placas completas', matchCase: true }]
  });
  assert.equal(result.queued, true);
  assert.equal(result.fallback.replacements, 1);
  assert.equal(result.fallback.skipped, 0);

  const edit = store.nextEdit(id);
  assert.equal(edit.kind, 'sync');
  assert.deepEqual(edit.operations, [
    { op: 'replace', find: 'Placas completa', replace: 'Placas completas', matchCase: true }
  ]);

  const ack = store.ack(id, edit.id, {
    ok: true,
    result: { ok: true, code: 'OK', applied: 1, paragraphs: ['a', ''] }
  });
  assert.equal(ack.session.pending, 0);
  assert.equal(ack.session.sync, null);
});

test('proposta guarda a substituição e o commit a entrega', () => {
  const store = new SessionStore();
  const { id } = store.create({ filePath: '/tmp/caixa-staged.docx' });
  store.registerPlugin(id, { paragraphs: ['a'] });

  const proposed = store.propose(id, {
    paragraphs: ['a'],
    replacements: [{ find: 'antes', replace: 'depois' }]
  });
  assert.equal(proposed.reason, 'staged');
  assert.equal(proposed.fallback.replacements, 1);
  assert.equal(store.nextEdit(id), null);

  const committed = store.commit(id);
  assert.equal(committed.queued, true);
  const edit = store.nextEdit(id);
  assert.deepEqual(edit.operations, [{ op: 'replace', find: 'antes', replace: 'depois', matchCase: false }]);
});

test('descartar a proposta esquece as substituições', () => {
  const store = new SessionStore();
  const { id } = store.create({ filePath: '/tmp/caixa-discard.docx' });
  store.registerPlugin(id, { paragraphs: ['a'] });

  store.propose(id, {
    paragraphs: ['b'],
    replacements: [{ find: 'antes', replace: 'depois' }]
  });
  const discarded = store.discard(id);
  assert.equal(discarded.discarded, true);
  assert.equal(store.get(id).sync, null);
  assert.equal(store.nextEdit(id), null);
});

test('plugin antigo que conecta depois cai para a lista só do corpo', () => {
  const store = new SessionStore();
  const { id } = store.create({ filePath: '/tmp/antigo-tabela.docx' });

  // Proposta feita antes do plugin: alvo completo (com tabela) e alternativa
  // só do corpo.
  store.sync(id, { paragraphs: ['a', 't1', 'b'], body: ['a', 'b'] });

  // O plugin antigo conecta e reporta só o corpo: a ponte troca para a lista
  // que ele entende em vez de acusar conflito. Como a mudança era só na
  // tabela, não sobra nada para ele aplicar.
  store.registerPlugin(id, { paragraphs: ['a', 'b'] });
  const session = store.get(id);
  assert.equal(session.sync, null);
  assert.equal(session.pending, 0);
});

test('plugin antigo ainda recebe as mudanças fora da tabela', () => {
  const store = new SessionStore();
  const { id } = store.create({ filePath: '/tmp/antigo-misto.docx' });

  store.sync(id, { paragraphs: ['A', 't1', 'b'], body: ['A', 'b'] });
  store.registerPlugin(id, { paragraphs: ['a', 'b'] });

  const edit = store.nextEdit(id);
  assert.equal(edit.kind, 'sync');
  assert.deepEqual(edit.operations, [
    { op: 'setParagraph', index: 0, expect: 'a', text: 'A' }
  ]);
});
