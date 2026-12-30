// Leitor mínimo de .docx, sem dependências externas.
//
// Um .docx é um zip com um XML dentro. Para o buffbuff só interessa o texto
// dos parágrafos do `word/document.xml`: é ele que o plugin consegue espelhar
// no documento aberto. O leitor é deliberadamente conservador:
//
//   - parágrafos de corpo e de célula de tabela entram (o plugin enumera os
//     mesmos com `GetElementsCount()/GetElement()` e, para tabelas,
//     `GetRow()/GetCell()/GetContent()`);
//   - caixa de texto/forma, cabeçalho, rodapé e nota ficam de fora — o
//     `GetText` do parágrafo de corpo não inclui esse conteúdo;
//   - `<w:t>` vira texto, `<w:tab/>` vira "\t" e `<w:br/>` vira "\n";
//   - entidades XML são decodificadas.
//
// A ordem é a mesma dos dois lados: o corpo na ordem dos elementos e cada
// tabela expandida em linhas → células → parágrafos (e tabelas aninhadas).

import { inflateRawSync } from 'node:zlib';
import { InvalidDocxError } from './errors.js';

const EOCD_SIGNATURE = 0x06054b50;
const CENTRAL_SIGNATURE = 0x02014b50;
const LOCAL_SIGNATURE = 0x04034b50;
const MAX_XML_BYTES = 64 * 1024 * 1024;

// `includeTables: false` mantém o comportamento antigo (só corpo), útil para
// comparar versões. O padrão é incluir tabelas, igual ao plugin.
export function readDocxParagraphs(input, { includeTables = true } = {}) {
  return readDocxDocument(input, { includeTables }).paragraphs;
}

// Separa o que o editor expõe como parágrafo (`paragraphs`: corpo + tabelas)
// do que só dá para alcançar com busca e substituição (`box`: caixa de
// texto/forma). `body` é a leitura só do corpo, usada para reconhecer um
// plugin antigo (que ainda não enumera tabelas).
export function readDocxDocument(input, { includeTables = true } = {}) {
  const buffer = Buffer.isBuffer(input) ? input : Buffer.from(input);
  if (!buffer.length) throw new InvalidDocxError('O arquivo .docx está vazio.');

  const entries = readEntries(buffer);
  const documentEntry = entries.find((entry) => entry.name.toLowerCase() === 'word/document.xml');
  if (!documentEntry) {
    throw new InvalidDocxError('O .docx não tem word/document.xml.');
  }

  const xml = readEntry(buffer, documentEntry).toString('utf8');
  const all = paragraphsWithScopeFromDocumentXml(xml);
  const body = all.filter((paragraph) => paragraph.scope === 'body').map((paragraph) => paragraph.text);
  return {
    paragraphs: includeTables
      ? all
          .filter((paragraph) => paragraph.scope === 'body' || paragraph.scope === 'table')
          .map((paragraph) => paragraph.text)
      : body,
    body,
    box: all.filter((paragraph) => paragraph.scope === 'box').map((paragraph) => paragraph.text)
  };
}

// Exportado para os testes e para quem quiser reaproveitar a extração a partir
// do XML já descompactado.
export function paragraphsFromDocumentXml(xml, { includeTables = true } = {}) {
  return paragraphsWithScopeFromDocumentXml(xml)
    .filter((paragraph) => paragraph.scope === 'body' || (includeTables && paragraph.scope === 'table'))
    .map((paragraph) => paragraph.text);
}

// Parágrafos com o escopo de onde vieram. Caixa de texto/forma aparece como
// `box` (fora do que o editor enumera); conteúdo controlado (`w:sdt`) como
// `other`. Quem consome escolhe o que aproveitar.
export function paragraphsWithScopeFromDocumentXml(xml) {
  const paragraphs = [];
  const stack = [];
  const tokens = String(xml).match(/<[^>]*>|[^<]+/g) || [];
  // Parágrafos abertos, do mais externo para o mais interno: uma caixa de
  // texto dentro de um parágrafo abre outro `w:p` antes de o de fora fechar.
  const open = [];

  for (const token of tokens) {
    if (!token.startsWith('<')) {
      // O texto só conta dentro de `<w:t>` do parágrafo aberto mais interno.
      if (open.length && stack[stack.length - 1] === 'w:t') {
        open[open.length - 1].text += decodeXml(token);
      }
      continue;
    }

    if (token.startsWith('<!--') || token.startsWith('<?') || token.startsWith('<!')) {
      continue;
    }

    const closing = token.startsWith('</');
    const selfClosing = /\/\s*>$/.test(token);
    const nameMatch = token.match(/^<\/?\s*([^\s/>]+)/);
    if (!nameMatch) continue;
    const name = nameMatch[1];

    if (closing) {
      stack.pop();
      if (name === 'w:p' && open.length && open[open.length - 1].depth === stack.length) {
        const paragraph = open.pop();
        paragraphs.push({ text: paragraph.text, scope: paragraph.scope });
      }
      continue;
    }

    if (name === 'w:p') {
      const parent = stack[stack.length - 1];
      const scope = parent === 'w:body'
        ? 'body'
        : parent === 'w:tc'
          ? 'table'
          : parent === 'w:txbxContent'
            ? 'box'
            : 'other';
      if (selfClosing) {
        if (scope !== 'other') paragraphs.push({ text: '', scope });
      } else {
        open.push({ text: '', scope, depth: stack.length });
        stack.push(name);
      }
      continue;
    }

    if (open.length) {
      // Tab/quebra só contam dentro de um run: `<w:tabs><w:tab/></w:tabs>` no
      // `w:pPr` é parada de tabulação, não texto.
      const parent = stack[stack.length - 1];
      if (parent === 'w:r') {
        if (name === 'w:tab') open[open.length - 1].text += '\t';
        else if (name === 'w:br' || name === 'w:cr') open[open.length - 1].text += '\n';
      }
    }

    if (!selfClosing) stack.push(name);
  }

  return paragraphs;
}

function readEntries(buffer) {
  const eocd = findEndOfCentralDirectory(buffer);
  const count = buffer.readUInt16LE(eocd + 10);
  const directorySize = buffer.readUInt32LE(eocd + 12);
  const directoryOffset = buffer.readUInt32LE(eocd + 16);

  if (count === 0xffff || directorySize === 0xffffffff || directoryOffset === 0xffffffff) {
    throw new InvalidDocxError('Arquivos .docx em formato zip64 ainda não são suportados.');
  }
  if (directoryOffset + directorySize > buffer.length) {
    throw new InvalidDocxError('Diretório central do .docx está fora do arquivo.');
  }

  const entries = [];
  let offset = directoryOffset;
  for (let index = 0; index < count; index += 1) {
    if (offset + 46 > buffer.length || buffer.readUInt32LE(offset) !== CENTRAL_SIGNATURE) {
      throw new InvalidDocxError('Entrada inválida no diretório central do .docx.');
    }

    const flags = buffer.readUInt16LE(offset + 8);
    const method = buffer.readUInt16LE(offset + 10);
    const compressedSize = buffer.readUInt32LE(offset + 20);
    const size = buffer.readUInt32LE(offset + 24);
    const nameLength = buffer.readUInt16LE(offset + 28);
    const extraLength = buffer.readUInt16LE(offset + 30);
    const commentLength = buffer.readUInt16LE(offset + 32);
    const localOffset = buffer.readUInt32LE(offset + 42);

    if (compressedSize === 0xffffffff || size === 0xffffffff || localOffset === 0xffffffff) {
      throw new InvalidDocxError('Entrada zip64 no .docx ainda não é suportada.');
    }
    if (offset + 46 + nameLength > buffer.length) {
      throw new InvalidDocxError('Nome de entrada truncado no .docx.');
    }

    entries.push({
      name: buffer.toString('utf8', offset + 46, offset + 46 + nameLength),
      flags,
      method,
      compressedSize,
      size,
      localOffset
    });

    offset += 46 + nameLength + extraLength + commentLength;
  }

  return entries;
}

function findEndOfCentralDirectory(buffer) {
  const minimum = Math.max(0, buffer.length - 22 - 0xffff);
  for (let offset = buffer.length - 22; offset >= minimum; offset -= 1) {
    if (buffer.readUInt32LE(offset) !== EOCD_SIGNATURE) continue;
    const commentLength = buffer.readUInt16LE(offset + 20);
    if (offset + 22 + commentLength === buffer.length) return offset;
  }
  throw new InvalidDocxError('O arquivo não parece ser um .docx (zip inválido).');
}

function readEntry(buffer, entry) {
  if (entry.flags & 1) {
    throw new InvalidDocxError('O .docx está protegido por senha.');
  }
  if (entry.size > MAX_XML_BYTES) {
    throw new InvalidDocxError('O XML do .docx é grande demais.');
  }

  const local = entry.localOffset;
  if (local + 30 > buffer.length || buffer.readUInt32LE(local) !== LOCAL_SIGNATURE) {
    throw new InvalidDocxError('Cabeçalho local inválido no .docx.');
  }
  const nameLength = buffer.readUInt16LE(local + 26);
  const extraLength = buffer.readUInt16LE(local + 28);
  const start = local + 30 + nameLength + extraLength;
  const end = start + entry.compressedSize;
  if (end > buffer.length) {
    throw new InvalidDocxError('Conteúdo truncado no .docx.');
  }
  const data = buffer.subarray(start, end);

  if (entry.method === 0) return Buffer.from(data);
  if (entry.method === 8) {
    try {
      return inflateRawSync(data, { maxOutputLength: MAX_XML_BYTES });
    } catch {
      throw new InvalidDocxError('Não consegui descompactar o conteúdo do .docx.');
    }
  }
  throw new InvalidDocxError(`Compressão não suportada no .docx (método ${entry.method}).`);
}

function decodeXml(text) {
  return text.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (whole, entity) => {
    switch (entity) {
      case 'amp':
        return '&';
      case 'lt':
        return '<';
      case 'gt':
        return '>';
      case 'quot':
        return '"';
      case 'apos':
        return "'";
      default:
        break;
    }
    if (entity[0] === '#') {
      const hex = entity[1] === 'x' || entity[1] === 'X';
      const code = Number.parseInt(entity.slice(hex ? 2 : 1), hex ? 16 : 10);
      if (Number.isFinite(code) && code >= 0 && code <= 0x10ffff) {
        try {
          return String.fromCodePoint(code);
        } catch {
          return whole;
        }
      }
    }
    return whole;
  });
}
