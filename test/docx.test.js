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

test('lê parágrafos de tabela na posição em que a tabela aparece', () => {
  const body = [
    paragraphXml('antes'),
    `    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>r1c1</w:t></w:r></w:p><w:p><w:r><w:t>r1c1b</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>r1c2</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>r2c1</w:t></w:r></w:p></w:tc></w:tr>
    </w:tbl>`,
    paragraphXml('depois')
  ].join('\n');

  const paragraphs = readDocxParagraphs(makeDocx(body));
  assert.deepEqual(paragraphs, ['antes', 'r1c1', 'r1c1b', 'r1c2', 'r2c1', 'depois']);
});

test('lê tabela aninhada na ordem de linhas, células e conteúdo', () => {
  const body = `    <w:tbl>
      <w:tr><w:tc>
        <w:p><w:r><w:t>fora</w:t></w:r></w:p>
        <w:tbl>
          <w:tr><w:tc><w:p><w:r><w:t>aninhada</w:t></w:r></w:p></w:tc></w:tr>
        </w:tbl>
        <w:p><w:r><w:t>depois da aninhada</w:t></w:r></w:p>
      </w:tc></w:tr>
    </w:tbl>`;

  const paragraphs = readDocxParagraphs(makeDocx(body));
  assert.deepEqual(paragraphs, ['fora', 'aninhada', 'depois da aninhada']);
});

test('includeTables: false mantém só o corpo', () => {
  const body = [
    paragraphXml('corpo'),
    `    <w:tbl><w:tr><w:tc><w:p><w:r><w:t>célula</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`
  ].join('\n');

  const paragraphs = readDocxParagraphs(makeDocx(body), { includeTables: false });
  assert.deepEqual(paragraphs, ['corpo']);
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

test('caixa de texto dentro de célula não entra na lista da tabela', () => {
  const body = `    <w:tbl><w:tr><w:tc>
      <w:p>
        <w:r><w:t>célula</w:t></w:r>
        <w:r><w:drawing><wp:inline><a:graphic><a:graphicData><w:txbxContent>
          <w:p><w:r><w:t>dentro da caixa</w:t></w:r></w:p>
        </w:txbxContent></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>
      </w:p>
    </w:tc></w:tr></w:tbl>`;

  const paragraphs = readDocxParagraphs(makeDocx(body));
  assert.deepEqual(paragraphs, ['célula']);
});

test('parada de tabulação no pPr não vira texto', () => {
  const body = `    <w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr><w:r><w:t>texto</w:t></w:r></w:p>`;
  const paragraphs = readDocxParagraphs(makeDocx(body));
  assert.deepEqual(paragraphs, ['texto']);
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
