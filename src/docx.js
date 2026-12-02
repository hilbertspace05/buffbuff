// Leitor mínimo de .docx, sem dependências externas.
//
// Um .docx é um zip com um XML dentro. Para o buffbuff só interessa o texto
// dos parágrafos do corpo (`word/document.xml`): é ele que o plugin consegue
// espelhar no documento aberto. O leitor é deliberadamente conservador:
//
//   - só parágrafos de nível de corpo (não entra em tabelas, cabeçalhos ou
//     notas de rodapé);
//   - `<w:t>` vira texto, `<w:tab/>` vira "\t" e `<w:br/>` vira "\n";
//   - entidades XML são decodificadas.
//
// Tabelas e cabeçalhos ficam de fora por enquanto. O plugin enumera os mesmos
// parágrafos com `ApiDocument.GetElement(i)` + `GetClassType() ===
// "paragraph"`, então os dois lados usam a mesma definição de "parágrafo".

import { inflateRawSync } from 'node:zlib';
import { InvalidDocxError } from './errors.js';

const EOCD_SIGNATURE = 0x06054b50;
const CENTRAL_SIGNATURE = 0x02014b50;
const LOCAL_SIGNATURE = 0x04034b50;
const MAX_XML_BYTES = 64 * 1024 * 1024;

export function readDocxParagraphs(input) {
  const buffer = Buffer.isBuffer(input) ? input : Buffer.from(input);
  if (!buffer.length) throw new InvalidDocxError('O arquivo .docx está vazio.');

  const entries = readEntries(buffer);
  const documentEntry = entries.find((entry) => entry.name.toLowerCase() === 'word/document.xml');
  if (!documentEntry) {
    throw new InvalidDocxError('O .docx não tem word/document.xml.');
  }

  const xml = readEntry(buffer, documentEntry).toString('utf8');
  return paragraphsFromDocumentXml(xml);
}

// Exportado para os testes e para quem quiser reaproveitar a extração a partir
// do XML já descompactado.
export function paragraphsFromDocumentXml(xml) {
  const paragraphs = [];
  const stack = [];
  const tokens = String(xml).match(/<[^>]*>|[^<]+/g) || [];
  let current = null;
  let currentDepth = -1;
  // Caixas de texto/formas têm <w:p> e <w:t> próprios, mas o
  // `ApiParagraph.GetText` do ONLYOFFICE não inclui esse conteúdo. Ignoramos
  // o que está dentro de um desenho para os dois lados verem o mesmo texto.
  let skipDepth = -1;

  for (const token of tokens) {
    if (!token.startsWith('<')) {
      if (current && skipDepth < 0 && stack[stack.length - 1] === 'w:t') {
        current.text += decodeXml(token);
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
      if (skipDepth >= 0 && stack.length === skipDepth) skipDepth = -1;
      if (current && name === 'w:p' && stack.length === currentDepth) {
        paragraphs.push(current.text);
        current = null;
      }
      continue;
    }

    // Parágrafo de corpo: o pai direto é <w:body>. Parágrafos dentro de
    // <w:tbl>, <w:sdt> etc. são ignorados de propósito.
    if (name === 'w:p' && stack[stack.length - 1] === 'w:body') {
      if (selfClosing) {
        paragraphs.push('');
      } else {
        current = { text: '' };
        currentDepth = stack.length;
        stack.push(name);
      }
      continue;
    }

    if (!selfClosing && (name === 'w:drawing' || name === 'w:pict' || name === 'w:txbxContent')) {
      if (skipDepth < 0) skipDepth = stack.length;
    }

    if (current && skipDepth < 0) {
      if (name === 'w:tab') current.text += '\t';
      else if (name === 'w:br' || name === 'w:cr') current.text += '\n';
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
