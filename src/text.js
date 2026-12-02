// Normalização de texto compartilhada pelo daemon e pelo plugin.
//
// O ONLYOFFICE usa "\r" como separador de linha dentro de um parágrafo
// (`GetText`/`SetText`), enquanto o .docx e o JSON usam "\n". Para comparar
// parágrafos sem falso negativo, todo texto que entra ou sai do daemon passa
// por aqui.

export function normalizeText(value) {
  return String(value ?? '').replace(/\r\n?/g, '\n');
}

export function normalizeParagraphs(paragraphs) {
  return paragraphs.map(normalizeText);
}

export function sameParagraphs(left, right) {
  if (!Array.isArray(left) || !Array.isArray(right)) return false;
  if (left.length !== right.length) return false;
  for (let index = 0; index < left.length; index += 1) {
    if (left[index] !== right[index]) return false;
  }
  return true;
}
