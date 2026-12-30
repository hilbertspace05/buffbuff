// Validação/normalização das operações aceitas pela fila.
//
// Ter um único lugar para isso evita que o plugin receba uma operação pela
// metade (por exemplo, `index` como string) e descubra o problema só dentro do
// editor, onde o erro é mais difícil de diagnosticar.

import { BadRequestError } from './errors.js';

export const OPERATIONS = [
  'replace',
  'append',
  'insert',
  'setParagraph',
  'insertParagraph',
  'deleteParagraph'
];

const MAX_OPERATIONS = 20_000;

function invalid(position, reason) {
  return new BadRequestError(`Operação inválida na posição ${position}: ${reason}.`, {
    position
  });
}

function normalizeIndex(value, position, name) {
  if (!Number.isInteger(value) || value < 0) {
    throw invalid(position, `"${name}" deve ser um inteiro maior ou igual a zero`);
  }
  return value;
}

function normalizeExpected(value, position) {
  if (value === undefined || value === null) return null;
  if (typeof value !== 'string') {
    throw invalid(position, '"expect" deve ser um texto');
  }
  return value;
}

export function normalizeOperations(operations) {
  if (!Array.isArray(operations) || !operations.length) {
    throw new BadRequestError('Envie "operations" com pelo menos uma operação.');
  }
  if (operations.length > MAX_OPERATIONS) {
    throw new BadRequestError('Operações demais em uma única edição.');
  }

  const normalized = operations.map((operation, position) =>
    normalizeOperation(operation, position)
  );

  // `replace` age no texto do documento e não dá para simular antes; misturar
  // com operações por índice deixaria a conferência de `expect` imprecisa.
  const hasReplace = normalized.some((operation) => operation.op === 'replace');
  const hasParagraphIndex = normalized.some((operation) =>
    ['setParagraph', 'insertParagraph', 'deleteParagraph'].includes(operation.op)
  );
  if (hasReplace && hasParagraphIndex) {
    throw new BadRequestError(
      'Não misture "replace" com operações por índice de parágrafo na mesma edição.'
    );
  }

  return normalized;
}

function normalizeOperation(operation, position) {
  if (!operation || typeof operation !== 'object' || Array.isArray(operation)) {
    throw invalid(position, 'cada operação deve ser um objeto');
  }

  switch (operation.op) {
    case 'replace': {
      const find = String(operation.find ?? '');
      if (!find) throw invalid(position, '"replace" exige "find" não vazio');
      return {
        op: 'replace',
        find,
        replace: String(operation.replace ?? ''),
        matchCase: Boolean(operation.matchCase)
      };
    }

    case 'append':
    case 'insert':
      return { op: operation.op, text: String(operation.text ?? '') };

    case 'setParagraph':
      return {
        op: 'setParagraph',
        index: normalizeIndex(operation.index, position, 'index'),
        expect: normalizeExpected(operation.expect, position),
        text: String(operation.text ?? '')
      };

    case 'insertParagraph':
      return {
        op: 'insertParagraph',
        index: normalizeIndex(operation.index, position, 'index'),
        text: String(operation.text ?? '')
      };

    case 'deleteParagraph':
      return {
        op: 'deleteParagraph',
        index: normalizeIndex(operation.index, position, 'index'),
        expect: normalizeExpected(operation.expect, position)
      };

    default:
      throw invalid(position, `operação desconhecida "${String(operation.op)}"`);
  }
}

// Substituições de texto usadas como plano B: valem para o que não aparece na
// lista de parágrafos do editor (caixa de texto/forma). Entram depois das
// operações por índice e não participam da simulação.
export function normalizeReplacements(replacements) {
  if (replacements == null) return [];
  if (!Array.isArray(replacements)) {
    throw new BadRequestError('"replacements" deve ser uma lista.');
  }
  return replacements.map((replacement, position) =>
    normalizeOperation({ ...(replacement || {}), op: 'replace' }, position)
  );
}
