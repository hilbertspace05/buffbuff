import { test } from 'node:test';
import assert from 'node:assert/strict';
import { boxReplacements, docxSyncPayload } from '../src/fallback.js';
import { makeDocx, paragraphXml, textBoxXml } from './helpers/docx.js';

test('mudança em caixa de texto vira substituição', () => {
  const { replacements, skipped } = boxReplacements(
    ['Placas completa'],
    ['Placas completas'],
    ['corpo']
  );

  assert.equal(skipped, 0);
  assert.deepEqual(replacements, [
    { find: 'Placas completa', replace: 'Placas completas', matchCase: true }
  ]);
});

test('texto repetido no documento não vira substituição', () => {
  // O SearchAndReplace trocaria as duas ocorrências: melhor avisar.
  const { replacements, skipped } = boxReplacements(
    ['Placas completa'],
    ['Placas completas'],
    ['Placas completa']
  );

  assert.equal(replacements.length, 0);
  assert.equal(skipped, 1);
});

test('parágrafo criado/removido na caixa não vira substituição', () => {
  const created = boxReplacements(['a'], ['a', 'b'], []);
  assert.equal(created.replacements.length, 0);
  assert.equal(created.skipped, 1);

  const removed = boxReplacements(['a', 'b'], ['a'], []);
  assert.equal(removed.replacements.length, 0);
  assert.equal(removed.skipped, 1);
});

test('sem base original não inventa substituição', () => {
  const result = boxReplacements(null, ['qualquer']);
  assert.deepEqual(result, { replacements: [], skipped: 0 });
});

test('docxSyncPayload separa parágrafos e caixas de texto', () => {
  const body = [
    paragraphXml('corpo'),
    textBoxXml('Placas completas')
  ].join('\n');

  const payload = docxSyncPayload(makeDocx(body), { baseline: ['Placas completa'] });
  // O parágrafo que ancora a forma entra na lista (vazio, sem texto próprio).
  assert.deepEqual(payload.paragraphs, ['corpo', '']);
  assert.deepEqual(payload.replacements, [
    { find: 'Placas completa', replace: 'Placas completas', matchCase: true }
  ]);
  assert.equal(payload.skipped, 0);
});
