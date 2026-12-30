// Plano B para o que o editor não expõe como parágrafo.
//
// O plugin enumera parágrafos de corpo e de tabela. Texto dentro de caixa de
// texto/forma não entra nessa lista, então uma edição ali nunca chegaria ao
// documento aberto. A ponte compara o estado original (o arquivo em disco
// quando a proposta nasce) com o estado desejado e transforma as mudanças em
// substituições de texto, que o plugin aplica com `SearchAndReplace`.
//
// A substituição é conservadora de propósito:
//   - só entra quando o texto antigo aparece uma única vez no documento;
//   - operações que criam/removem parágrafo na caixa não viram substituição —
//     contam como "skipped" e o cliente mostra o aviso.

import { readFileSync } from 'node:fs';
import { readDocxDocument } from './docx.js';
import { diffParagraphs } from './diff.js';
import { normalizeText } from './text.js';

// Lê o documento original (do arquivo em disco, antes de qualquer Salvar).
// Devolve `null` se o arquivo não puder ser lido (o fallback simplesmente não
// acontece).
export function readOriginalDocument(filePath) {
  if (!filePath) return null;
  try {
    return readDocxDocument(readFileSync(filePath));
  } catch {
    return null;
  }
}

// Mantido para quem só quer a lista das caixas de texto.
export function readBoxBaseline(filePath) {
  const document = readOriginalDocument(filePath);
  return document ? document.box : null;
}

// Monta o payload de sync/propose a partir de um .docx: os parágrafos que o
// plugin enumera + as substituições para o que ficou de fora. `includeTables`
// fica falso quando o plugin conectado é de uma versão que não enumera tabela.
export function docxSyncPayload(bytes, { baseline = null, includeTables = true } = {}) {
  const document = readDocxDocument(bytes, { includeTables });
  const fallback = boxReplacements(baseline, document.box, document.paragraphs);
  return {
    paragraphs: document.paragraphs,
    // Lista só do corpo: serve para reconhecer um plugin antigo que conectar
    // depois da proposta (aí o alvo cai para essa lista sem desalinhar).
    body: document.body,
    replacements: fallback.replacements,
    skipped: fallback.skipped
  };
}

export function boxReplacements(base, target, visibleParagraphs = []) {
  if (!Array.isArray(base) || !Array.isArray(target)) {
    return { replacements: [], skipped: 0 };
  }

  // Quantas vezes cada texto aparece no documento que o plugin vai editar,
  // incluindo as caixas. Texto repetido não vira substituição: o
  // SearchAndReplace trocaria todas as ocorrências.
  const occurrences = new Map();
  for (const text of [...visibleParagraphs, ...base, ...target]) {
    const key = normalizeText(text);
    occurrences.set(key, (occurrences.get(key) || 0) + 1);
  }

  const replacements = [];
  let skipped = 0;

  for (const operation of diffParagraphs(base, target)) {
    if (operation.op !== 'setParagraph' || !operation.expect) {
      skipped += 1;
      continue;
    }
    if ((occurrences.get(operation.expect) || 0) > 1) {
      skipped += 1;
      continue;
    }
    replacements.push({
      find: operation.expect,
      replace: operation.text,
      matchCase: true
    });
  }

  return { replacements, skipped };
}
