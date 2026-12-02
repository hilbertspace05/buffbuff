import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readDocxParagraphs } from '../src/docx.js';
import { InvalidDocxError } from '../src/errors.js';
import { makeZip } from './helpers/zip.js';
import { makeDocx, paragraphXml } from './helpers/docx.js';

test('lê parágrafos do corpo, com tab/quebra/entidades', () => {
  const body = [
    paragraphXml('Contrato número 42'),
    '    <w:p><w:r><w:t>Valor: </w:t></w:r><w:r><w:t>1.500</w:t></w:r><w:r><w:tab/><w:t>&amp; taxa</w:t></w:r></w:p>',
    '    <w:p><w:r><w:t>linha 1</w:t><w:br/><w:t>linha 2</w:t></w:r></w:p>',
    '    <w:p/>'
  ].join('\n');

  const paragraphs = readDocxParagraphs(makeDocx(body, { deflate: false }));
  assert.deepEqual(paragraphs, ['Contrato número 42', 'Valor: 1.500\t& taxa', 'linha 1\nlinha 2', '']);
});

test('ignora parágrafos dentro de tabela (mesma regra do plugin)', () => {
  const body = [
    paragraphXml('antes'),
    `    <w:tbl>
      <w:tr><w:tc><w:p><w:r><w:t>dentro da tabela</w:t></w:r></w:p></w:tc></w:tr>
    </w:tbl>`,
    paragraphXml('depois')
  ].join('\n');

  const paragraphs = readDocxParagraphs(makeDocx(body));
  assert.deepEqual(paragraphs, ['antes', 'depois']);
});

test('ignora texto dentro de caixa de texto/forma', () => {
  const body = `    <w:p>
      <w:r><w:t>antes</w:t></w:r>
      <w:r><w:drawing><wp:inline><a:graphic><a:graphicData><w:txbxContent>
        <w:p><w:r><w:t>dentro da caixa</w:t></w:r></w:p>
      </w:txbxContent></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>
      <w:r><w:t>depois</w:t></w:r>
    </w:p>`;

  const paragraphs = readDocxParagraphs(makeDocx(body));
  assert.deepEqual(paragraphs, ['antesdepois']);
});

test('lê docx com deflate e conteúdo comprimido', () => {
  const paragraphs = readDocxParagraphs(makeDocx(paragraphXml('comprimido')));
  assert.deepEqual(paragraphs, ['comprimido']);
});

test('rejeita zip sem word/document.xml', () => {
  const zip = makeZip({ 'other.xml': '<x/>' });
  assert.throws(() => readDocxParagraphs(zip), InvalidDocxError);
});

test('rejeita arquivo que não é zip', () => {
  assert.throws(() => readDocxParagraphs(Buffer.from('não sou um docx')), InvalidDocxError);
});
