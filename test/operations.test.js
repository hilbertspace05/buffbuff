import { test } from 'node:test';
import assert from 'node:assert/strict';
import { normalizeOperations } from '../src/operations.js';
import { BadRequestError } from '../src/errors.js';

test('normaliza operações e aplica defaults', () => {
  const operations = normalizeOperations([
    { op: 'replace', find: '1.500', replace: '9.999' },
    { op: 'append', text: 'novo' }
  ]);
  assert.deepEqual(operations, [
    { op: 'replace', find: '1.500', replace: '9.999', matchCase: false },
    { op: 'append', text: 'novo' }
  ]);

  assert.deepEqual(normalizeOperations([{ op: 'setParagraph', index: 0, text: 'x' }]), [
    { op: 'setParagraph', index: 0, expect: null, text: 'x' }
  ]);
});

test('rejeita índice inválido e op desconhecida', () => {
  assert.throws(
    () => normalizeOperations([{ op: 'setParagraph', index: -1, text: 'x' }]),
    BadRequestError
  );
  assert.throws(
    () => normalizeOperations([{ op: 'setParagraph', index: '0', text: 'x' }]),
    BadRequestError
  );
  assert.throws(() => normalizeOperations([{ op: 'explodir' }]), BadRequestError);
});

test('não mistura replace com operações por índice', () => {
  assert.throws(
    () =>
      normalizeOperations([
        { op: 'replace', find: 'a', replace: 'b' },
        { op: 'setParagraph', index: 0, text: 'x' }
      ]),
    BadRequestError
  );

  // replace + append continua valendo (o append não usa índice).
  assert.equal(
    normalizeOperations([
      { op: 'replace', find: 'a', replace: 'b' },
      { op: 'append', text: 'x' }
    ]).length,
    2
  );
});

test('exige pelo menos uma operação', () => {
  assert.throws(() => normalizeOperations([]), BadRequestError);
  assert.throws(() => normalizeOperations(undefined), BadRequestError);
});
