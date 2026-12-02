import { test } from 'node:test';
import assert from 'node:assert/strict';
import { diffParagraphs } from '../src/diff.js';

function applyOps(paragraphs, operations) {
  const result = paragraphs.slice();
  for (const operation of operations) {
    if (operation.op === 'setParagraph') {
      assert.equal(result[operation.index], operation.expect);
      result[operation.index] = operation.text;
    } else if (operation.op === 'deleteParagraph') {
      assert.equal(result[operation.index], operation.expect);
      result.splice(operation.index, 1);
    } else if (operation.op === 'insertParagraph') {
      result.splice(operation.index, 0, operation.text);
    } else {
      assert.fail(`operação inesperada: ${operation.op}`);
    }
  }
  return result;
}

test('sem mudanças não gera operações', () => {
  assert.deepEqual(diffParagraphs(['a', 'b'], ['a', 'b']), []);
});

test('troca de texto usa setParagraph com expect', () => {
  const operations = diffParagraphs(['a', '1.500', 'c'], ['a', '9.999', 'c']);
  assert.deepEqual(operations, [
    { op: 'setParagraph', index: 1, expect: '1.500', text: '9.999' }
  ]);
});

test('inserção no meio mantém o índice correto', () => {
  const operations = diffParagraphs(['a', 'c'], ['a', 'b', 'c']);
  assert.deepEqual(operations, [{ op: 'insertParagraph', index: 1, text: 'b' }]);
  assert.deepEqual(applyOps(['a', 'c'], operations), ['a', 'b', 'c']);
});

test('remoção no meio usa deleteParagraph', () => {
  const operations = diffParagraphs(['a', 'b', 'c'], ['a', 'c']);
  assert.deepEqual(operations, [
    { op: 'deleteParagraph', index: 1, expect: 'b' }
  ]);
  assert.deepEqual(applyOps(['a', 'b', 'c'], operations), ['a', 'c']);
});

test('mudança + inserção + remoção no mesmo trecho', () => {
  const before = ['a', 'b', 'c', 'd', 'z'];
  const after = ['a', 'B', 'novo', 'd', 'z'];
  const operations = diffParagraphs(before, after);
  assert.deepEqual(applyOps(before, operations), after);
});

test('normaliza CRLF antes de comparar', () => {
  const operations = diffParagraphs(['a\r\nb'], ['a\nb']);
  assert.deepEqual(operations, []);
});

test('esvaziar o documento remove todos os parágrafos', () => {
  const operations = diffParagraphs(['a', 'b'], []);
  assert.deepEqual(applyOps(['a', 'b'], operations), []);
});

test('diff aleatório sempre chega no estado desejado', () => {
  let seed = 42;
  const random = () => {
    seed = (seed * 1103515245 + 12345) % 0x80000000;
    return seed / 0x80000000;
  };
  const words = ['a', 'b', 'c', 'd', 'e', ''];

  for (let round = 0; round < 200; round += 1) {
    const before = Array.from(
      { length: Math.floor(random() * 8) },
      () => words[Math.floor(random() * words.length)]
    );
    const after = Array.from(
      { length: Math.floor(random() * 8) },
      () => words[Math.floor(random() * words.length)]
    );

    const operations = diffParagraphs(before, after);
    assert.deepEqual(applyOps(before, operations), after, `rodada ${round}`);
  }
});
