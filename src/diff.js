// Diff entre dois estados de parágrafos (antes/depois), em operações que o
// plugin consegue aplicar sem perder a posição dos parágrafos.
//
// Estratégia:
//   1. tira o prefixo e o sufixo iguais (o caso comum: mudou um trecho só);
//   2. no miolo, usa LCS para descobrir o que foi inserido/removido;
//   3. transforma blocos "removeu N, adicionou M" em `setParagraph` para os
//      pares e em `deleteParagraph`/`insertParagraph` para o resto.
//
// Parear as remoções com as adições é o que preserva o estilo do parágrafo:
// um parágrafo alterado continua sendo o mesmo objeto do documento, só troca
// o texto. Inserir no meio usa uma cópia do parágrafo âncora como molde.
//
// `setParagraph`/`deleteParagraph` carregam `expect` com o texto que o plugin
// deve encontrar naquele índice. Se o documento aberto tiver mudado (usuário
// editou, plugin reiniciou), o plugin aborta antes de aplicar nada e o daemon
// recalcula o diff a partir do estado real.

import { normalizeText } from './text.js';

// Acima disso o LCS fica caro demais; cai no pareamento por índice. Só
// acontece em documentos gigantes com um trecho enorme alterado.
const LCS_CELL_LIMIT = 400_000;

export function diffParagraphs(before, after) {
  const left = (before || []).map(normalizeText);
  const right = (after || []).map(normalizeText);

  let prefix = 0;
  while (prefix < left.length && prefix < right.length && left[prefix] === right[prefix]) {
    prefix += 1;
  }

  let suffix = 0;
  while (
    suffix < left.length - prefix &&
    suffix < right.length - prefix &&
    left[left.length - 1 - suffix] === right[right.length - 1 - suffix]
  ) {
    suffix += 1;
  }

  const middleLeft = left.slice(prefix, left.length - suffix);
  const middleRight = right.slice(prefix, right.length - suffix);
  if (!middleLeft.length && !middleRight.length) return [];

  if (middleLeft.length * middleRight.length > LCS_CELL_LIMIT) {
    return simpleDiff(middleLeft, middleRight, prefix);
  }

  return opsFromSequence(lcsSequence(middleLeft, middleRight), prefix);
}

function lcsSequence(left, right) {
  const rows = left.length;
  const columns = right.length;
  const table = Array.from({ length: rows + 1 }, () => new Int32Array(columns + 1));

  for (let row = rows - 1; row >= 0; row -= 1) {
    for (let column = columns - 1; column >= 0; column -= 1) {
      table[row][column] =
        left[row] === right[column]
          ? table[row + 1][column + 1] + 1
          : Math.max(table[row + 1][column], table[row][column + 1]);
    }
  }

  const sequence = [];
  let row = 0;
  let column = 0;
  while (row < rows && column < columns) {
    if (left[row] === right[column]) {
      sequence.push({ type: 'equal', value: left[row] });
      row += 1;
      column += 1;
    } else if (table[row + 1][column] >= table[row][column + 1]) {
      sequence.push({ type: 'delete', value: left[row] });
      row += 1;
    } else {
      sequence.push({ type: 'insert', value: right[column] });
      column += 1;
    }
  }
  while (row < rows) sequence.push({ type: 'delete', value: left[row++] });
  while (column < columns) sequence.push({ type: 'insert', value: right[column++] });

  return sequence;
}

function opsFromSequence(sequence, startIndex) {
  const ops = [];
  let index = startIndex;
  let cursor = 0;

  while (cursor < sequence.length) {
    if (sequence[cursor].type === 'equal') {
      index += 1;
      cursor += 1;
      continue;
    }

    const removed = [];
    const added = [];
    while (cursor < sequence.length && sequence[cursor].type !== 'equal') {
      if (sequence[cursor].type === 'delete') removed.push(sequence[cursor].value);
      else added.push(sequence[cursor].value);
      cursor += 1;
    }

    const paired = Math.min(removed.length, added.length);
    for (let offset = 0; offset < paired; offset += 1) {
      ops.push({
        op: 'setParagraph',
        index,
        expect: removed[offset],
        text: added[offset]
      });
      index += 1;
    }

    for (let offset = paired; offset < removed.length; offset += 1) {
      ops.push({
        op: 'deleteParagraph',
        index,
        expect: removed[offset]
      });
    }

    for (let offset = paired; offset < added.length; offset += 1) {
      ops.push({ op: 'insertParagraph', index, text: added[offset] });
      index += 1;
    }
  }

  return ops;
}

function simpleDiff(removed, added, startIndex) {
  const ops = [];
  const paired = Math.min(removed.length, added.length);

  for (let offset = 0; offset < paired; offset += 1) {
    if (removed[offset] === added[offset]) continue;
    ops.push({
      op: 'setParagraph',
      index: startIndex + offset,
      expect: removed[offset],
      text: added[offset]
    });
  }

  for (let offset = paired; offset < removed.length; offset += 1) {
    ops.push({
      op: 'deleteParagraph',
      index: startIndex + paired,
      expect: removed[offset]
    });
  }

  for (let offset = paired; offset < added.length; offset += 1) {
    ops.push({
      op: 'insertParagraph',
      index: startIndex + offset,
      text: added[offset]
    });
  }

  return ops;
}
