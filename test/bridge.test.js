import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { startBridge } from '../src/bridge.js';
import { SessionStore } from '../src/sessions.js';
import { VERSION } from '../src/version.js';
import { makeDocx, paragraphXml } from './helpers/docx.js';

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
