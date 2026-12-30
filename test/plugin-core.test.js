import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';
import { createOffice, appendTable, docTexts } from './helpers/fake-office.js';
const CORE_SOURCE = readFileSync(new URL('../plugin/core.js', import.meta.url), 'utf8');

function loadCore(office) {
  const sandbox = {
    Api: office.Api,
    Asc: { scope: {} },
    console
  };
  vm.createContext(sandbox);
  vm.runInContext(CORE_SOURCE, sandbox);
  return sandbox;
}

function apply(office, edit) {
  const sandbox = loadCore(office);
  sandbox.Asc.scope.buffbuffEdit = edit;
  return sandbox.BuffbuffCore.officeApplyCommand();
}

// O callCommand serializa só o corpo da função; no contexto do editor não
// existem funções do plugin. Estes testes executam a função isolada, sem o
// resto do core, exatamente como o ONLYOFFICE faz.
function runIsolated(fn, sandbox) {
  return vm.runInNewContext(`(${fn.toString()})()`, sandbox);
}

test('troca o texto do parágrafo e devolve o estado final', () => {
  const office = createOffice(['a', '1.500', 'c']);
  const result = apply(office, {
    operations: [{ op: 'setParagraph', index: 1, expect: '1.500', text: '9.999' }]
  });

  assert.equal(result.ok, true);
  assert.equal(result.applied, 1);
  assert.deepEqual([...result.paragraphs], ['a', '9.999', 'c']);
  assert.deepEqual(docTexts(office), ['a', '9.999', 'c']);
});

test('descarta o separador de parágrafo que o GetText devolve no fim', () => {
  const target = "Deixa na soleira um copo d'água — e o sal.";
  const office = createOffice([target]);

  const result = apply(office, {
    baseCount: 1,
    operations: [{ op: 'setParagraph', index: 0, expect: target, text: target }]
  });

  assert.equal(result.ok, true);
  assert.deepEqual([...result.paragraphs], [target]);
});

test('preserva quebra de linha dentro do parágrafo', () => {
  const office = createOffice(['linha 1']);
  const result = apply(office, {
    operations: [
      { op: 'setParagraph', index: 0, expect: 'linha 1', text: 'linha 1\nlinha 2' }
    ]
  });

  assert.equal(result.ok, true);
  assert.deepEqual([...result.paragraphs], ['linha 1\nlinha 2']);
  assert.deepEqual(docTexts(office), ['linha 1\nlinha 2']);
});

test('insere no meio copiando o estilo do parágrafo âncora', () => {
  const office = createOffice(['a', 'c']);
  office.doc.elements[1].style = { bold: true };

  const result = apply(office, {
    operations: [{ op: 'insertParagraph', index: 1, text: 'b' }]
  });

  assert.equal(result.ok, true);
  assert.deepEqual(docTexts(office), ['a', 'b', 'c']);
  assert.equal(office.doc.elements[1].style.bold, true);
});

test('insere no fim quando o índice é o total de parágrafos', () => {
  const office = createOffice(['a']);
  const result = apply(office, {
    operations: [{ op: 'insertParagraph', index: 1, text: 'fim' }]
  });

  assert.equal(result.ok, true);
  assert.deepEqual(docTexts(office), ['a', 'fim']);
});

test('remove parágrafo e mantém índices seguintes', () => {
  const office = createOffice(['a', 'b', 'c']);
  const result = apply(office, {
    operations: [
      { op: 'deleteParagraph', index: 1, expect: 'b' },
      { op: 'setParagraph', index: 1, expect: 'c', text: 'C' }
    ]
  });

  assert.equal(result.ok, true);
  assert.deepEqual(docTexts(office), ['a', 'C']);
});

test('não deixa o documento sem parágrafo nenhum', () => {
  const office = createOffice(['só']);
  const result = apply(office, {
    operations: [{ op: 'deleteParagraph', index: 0, expect: 'só' }]
  });

  assert.equal(result.ok, true);
  assert.deepEqual(docTexts(office), ['']);
});

test('quantidade de parágrafos diferente da esperada também é conflito', () => {
  const office = createOffice(['a', 'b']);
  const result = apply(office, {
    baseCount: 3,
    operations: [{ op: 'setParagraph', index: 0, expect: 'a', text: 'A' }]
  });

  assert.equal(result.ok, false);
  assert.equal(result.code, 'CONFLICT');
  assert.deepEqual(docTexts(office), ['a', 'b']);
});

test('conflito aborta antes de tocar no documento', () => {
  const office = createOffice(['a', 'mudou']);
  const result = apply(office, {
    operations: [
      { op: 'setParagraph', index: 0, expect: 'a', text: 'A' },
      { op: 'setParagraph', index: 1, expect: 'esperado', text: 'X' }
    ]
  });

  assert.equal(result.ok, false);
  assert.equal(result.code, 'CONFLICT');
  assert.deepEqual([...result.paragraphs], ['a', 'mudou']);
  assert.deepEqual(docTexts(office), ['a', 'mudou']);
});

test('append e replace continuam funcionando', () => {
  const office = createOffice(['valor 1.500']);
  const result = apply(office, {
    operations: [
      { op: 'replace', find: '1.500', replace: '9.999', matchCase: false },
      { op: 'append', text: 'novo parágrafo' }
    ]
  });

  assert.equal(result.ok, true);
  assert.deepEqual(docTexts(office), ['valor 9.999', 'novo parágrafo']);
  assert.equal(office.doc.replaceCalls.length, 1);
});

test('parágrafos de tabela entram no índice na posição da tabela', () => {
  const office = createOffice(['a', 'b']);
  appendTable(office.doc, ['célula']);

  // O elemento tabela não ocupa índice; o parágrafo de dentro dela, sim.
  const result = apply(office, {
    operations: [{ op: 'setParagraph', index: 2, expect: 'célula', text: 'CÉLULA' }]
  });

  assert.equal(result.ok, true);
  assert.deepEqual(docTexts(office), ['a', 'b', 'CÉLULA']);
});

test('tabela no meio desloca os índices dos parágrafos seguintes', () => {
  const office = createOffice();
  office.doc.Push(office.Api.CreateParagraph().SetText('a'));
  appendTable(office.doc, ['meio']);
  office.doc.Push(office.Api.CreateParagraph().SetText('b'));

  const core = loadCore(office).BuffbuffCore;
  assert.deepEqual([...core.officeReadCommand().paragraphs], ['a', 'meio', 'b']);

  const result = apply(office, {
    operations: [{ op: 'setParagraph', index: 2, expect: 'b', text: 'B' }]
  });

  assert.equal(result.ok, true);
  assert.deepEqual(docTexts(office), ['a', 'meio', 'B']);
});

test('insere e remove parágrafo dentro de célula de tabela', () => {
  const office = createOffice(['a']);
  appendTable(office.doc, [['x', 'y']]);

  const result = apply(office, {
    operations: [
      { op: 'insertParagraph', index: 2, text: 'novo' },
      { op: 'deleteParagraph', index: 1, expect: 'x' }
    ]
  });

  assert.equal(result.ok, true);
  assert.deepEqual(docTexts(office), ['a', 'novo', 'y']);
});

test('insere no fim quando o último parágrafo está numa tabela', () => {
  const office = createOffice(['a']);
  appendTable(office.doc, [['x']]);

  const result = apply(office, {
    operations: [{ op: 'insertParagraph', index: 2, text: 'fim da célula' }]
  });

  assert.equal(result.ok, true);
  assert.deepEqual(docTexts(office), ['a', 'x', 'fim da célula']);
});

test('replace alcança texto dentro de tabela', () => {
  const office = createOffice(['fora']);
  appendTable(office.doc, [['Placas completa']]);

  const result = apply(office, {
    operations: [{ op: 'replace', find: 'Placas completa', replace: 'Placas completas', matchCase: true }]
  });

  assert.equal(result.ok, true);
  assert.deepEqual(docTexts(office), ['fora', 'Placas completas']);
});

test('officeReadCommand inclui parágrafos de tabela na ordem do documento', () => {
  const office = createOffice(['antes']);
  appendTable(office.doc, [['c1', 'c2']]);
  office.doc.Push(office.Api.CreateParagraph().SetText('depois'));

  const core = loadCore(office).BuffbuffCore;
  const result = core.officeReadCommand();

  assert.equal(result.ok, true);
  assert.deepEqual([...result.paragraphs], ['antes', 'c1', 'c2', 'depois']);
});

test('officeReadCommand devolve o texto com quebras normalizadas', () => {
  const office = createOffice(['linha 1\nlinha 2']);
  const core = loadCore(office).BuffbuffCore;
  const result = core.officeReadCommand();

  assert.equal(result.ok, true);
  assert.deepEqual([...result.paragraphs], ['linha 1\nlinha 2']);
});

test('officeReadCommand funciona isolado como no callCommand', () => {
  const office = createOffice(['linha', 'outra']);
  const core = loadCore(office).BuffbuffCore;

  const result = runIsolated(core.officeReadCommand, { Api: office.Api, console });

  assert.equal(result.ok, true);
  assert.deepEqual([...result.paragraphs], ['linha', 'outra']);
});

test('officeApplyCommand funciona isolado como no callCommand', () => {
  const office = createOffice(['a', 'b']);
  const core = loadCore(office).BuffbuffCore;
  const edit = {
    baseCount: 2,
    operations: [{ op: 'setParagraph', index: 1, expect: 'b', text: 'B' }]
  };

  const result = runIsolated(core.officeApplyCommand, {
    Api: office.Api,
    Asc: { scope: { buffbuffEdit: edit } },
    console
  });

  assert.equal(result.ok, true);
  assert.deepEqual(docTexts(office), ['a', 'B']);
});

// Regressão: o GetText prefixa "1.\t"/"•\t" nos parágrafos de lista, mas esse
// prefixo não existe no texto do .docx (`w:numPr`). Sem desligar `Numbering`,
// cada salvamento vira um diff com centenas de parágrafos "alterados".
test('officeReadCommand ignora o número/marcador automático do parágrafo', () => {
  const office = createOffice(['texto']);
  office.appendNumberedParagraph('1.', 'item numerado');
  office.appendNumberedParagraph('•', 'item com marcador');

  const core = loadCore(office).BuffbuffCore;
  const result = core.officeReadCommand();

  assert.equal(result.ok, true);
  assert.deepEqual([...result.paragraphs], ['texto', 'item numerado', 'item com marcador']);
});

test('apply casa o expect do parágrafo numerado sem o número automático', () => {
  const office = createOffice(['a']);
  office.appendNumberedParagraph('2.', 'item antigo');

  const result = apply(office, {
    baseCount: 2,
    operations: [{ op: 'setParagraph', index: 1, expect: 'item antigo', text: 'item novo' }]
  });

  assert.equal(result.ok, true);
  assert.equal(result.code, 'OK');
  assert.deepEqual([...result.paragraphs], ['a', 'item novo']);
  assert.deepEqual(docTexts(office), ['a', 'item novo']);
});
