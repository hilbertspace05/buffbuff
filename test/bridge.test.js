import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { startBridge } from '../src/bridge.js';
import { SessionStore } from '../src/sessions.js';
import { VERSION } from '../src/version.js';
import { makeDocx, paragraphXml, tableXml, textBoxXml } from './helpers/docx.js';

test('startBridge sobe, responde /health e encerra', async () => {
  const bridge = await startBridge({ port: 0 });

  try {
    assert.ok(bridge.port > 0);
    assert.match(bridge.url, /^http:\/\/127\.0\.0\.1:\d+$/);
    assert.ok(bridge.store instanceof SessionStore);

    const health = await fetch(`${bridge.url}/health`).then((response) => response.json());
    assert.equal(health.ok, true);
    assert.equal(health.version, VERSION);

    const session = bridge.store.create({ filePath: '/tmp/embed.docx', editor: 'onlyoffice' });
    assert.equal(session.status, 'waiting');

    const docx = makeDocx(
      [paragraphXml('primeiro'), paragraphXml('segundo')].join('\n')
    );
    const synced = bridge.syncDocx(session.id, docx);
    assert.equal(synced.session.sync.target, 2);
  } finally {
    await bridge.close();
  }
});

test('proposeDocx guarda o rascunho e só o commit o entrega', async () => {
  const bridge = await startBridge({ port: 0 });

  try {
    const session = bridge.store.create({ filePath: '/tmp/rascunho.docx', editor: 'onlyoffice' });
    bridge.store.registerPlugin(session.id, { paragraphs: ['antigo'] });

    const docx = makeDocx([paragraphXml('antigo'), paragraphXml('novo')].join('\n'));
    const proposed = bridge.proposeDocx(session.id, docx);
    assert.equal(proposed.reason, 'staged');
    assert.equal(proposed.session.pending, 0);
    assert.equal(bridge.store.nextEdit(session.id), null);

    const committed = bridge.commit(session.id);
    assert.equal(committed.queued, true);
    const edit = bridge.store.nextEdit(session.id);
    assert.equal(edit.kind, 'sync');

    bridge.discard(session.id);
    assert.equal(bridge.store.get(session.id).sync, null);
  } finally {
    await bridge.close();
  }
});

test('proposeDocx transforma mudança em caixa de texto em substituição', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'buffbuff-caixa-'));
  const file = join(dir, 'caixa.docx');
  // O arquivo em disco é o estado original: é dele que sai a base das caixas.
  writeFileSync(file, makeDocx([paragraphXml('corpo'), textBoxXml('Placas completa')].join('\n')));

  const bridge = await startBridge({ port: 0 });
  try {
    const session = bridge.store.create({ filePath: file, editor: 'onlyoffice' });
    bridge.store.registerPlugin(session.id, { paragraphs: ['corpo', ''] });

    const docx = makeDocx([paragraphXml('corpo'), textBoxXml('Placas completas')].join('\n'));
    const proposed = bridge.proposeDocx(session.id, docx);
    assert.equal(proposed.reason, 'staged');
    assert.equal(proposed.fallback.replacements, 1);
    assert.equal(proposed.fallback.skipped, 0);

    const committed = bridge.commit(session.id);
    assert.equal(committed.queued, true);

    const edit = bridge.store.nextEdit(session.id);
    assert.deepEqual(edit.operations, [
      { op: 'replace', find: 'Placas completa', replace: 'Placas completas', matchCase: true }
    ]);
  } finally {
    await bridge.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

test('plugin antigo (sem tabelas) mantém a leitura só do corpo', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'buffbuff-tabela-'));
  const file = join(dir, 'tabela.docx');
  const body = [paragraphXml('a'), tableXml([['t1', 't2']]), paragraphXml('b')].join('\n');
  writeFileSync(file, makeDocx(body));

  const bridge = await startBridge({ port: 0 });
  try {
    const session = bridge.store.create({ filePath: file, editor: 'onlyoffice' });
    // Plugin antigo enumera só o corpo; a contagem casa com 3 e não com 5.
    bridge.store.registerPlugin(session.id, { paragraphs: ['a', 'b'] });

    const newBody = [paragraphXml('a'), tableXml([['t1 novo', 't2']]), paragraphXml('b')].join('\n');
    const proposed = bridge.proposeDocx(session.id, makeDocx(newBody));
    assert.equal(proposed.fallback.mode, 'body-only');
    assert.equal(proposed.session.sync.target, 2);
    assert.equal(proposed.fallback.skipped, 0);
  } finally {
    await bridge.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

test('plugin novo usa a lista com tabelas', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'buffbuff-tabela-'));
  const file = join(dir, 'tabela.docx');
  const body = [paragraphXml('a'), tableXml([['t1']]), paragraphXml('b')].join('\n');
  writeFileSync(file, makeDocx(body));

  const bridge = await startBridge({ port: 0 });
  try {
    const session = bridge.store.create({ filePath: file, editor: 'onlyoffice' });
    bridge.store.registerPlugin(session.id, { paragraphs: ['a', 't1', 'b'] });

    const newBody = [paragraphXml('a'), tableXml([['t1 novo']]), paragraphXml('b')].join('\n');
    const proposed = bridge.proposeDocx(session.id, makeDocx(newBody));
    assert.equal(proposed.fallback.mode, 'full');
    assert.equal(proposed.session.sync.target, 3);
  } finally {
    await bridge.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

test('startBridge devolve erro claro quando a porta está ocupada', async () => {
  const first = await startBridge({ port: 0 });

  try {
    await assert.rejects(
      () => startBridge({ host: '127.0.0.1', port: first.port }),
      (error) => {
        assert.equal(error.code, 'BRIDGE_PORT_IN_USE');
        assert.equal(error.details.port, first.port);
        return true;
      }
    );
  } finally {
    await first.close();
  }
});

test('embed.cjs permite require no main CommonJS do Electron', async () => {
  const require = createRequire(import.meta.url);
  const { startBridge: startFromCjs } = require('../src/embed.cjs');
  const bridge = await startFromCjs({ port: 0 });

  try {
    const health = await fetch(`${bridge.url}/health`).then((response) => response.json());
    assert.equal(health.ok, true);
  } finally {
    await bridge.close();
  }
});
