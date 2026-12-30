/* global Api, Asc */
// Núcleo do plugin que roda DENTRO do contexto do ONLYOFFICE (Office API).
//
// `Asc.plugin.callCommand` serializa a função e a executa em outro contexto,
// onde `Api` existe mas o plugin não. Por isso as duas funções abaixo são
// autossuficientes: não podem chamar nada de plugin.js/core.js, só usar `Api`,
// `Asc.scope` e as funções nativas do JavaScript.
//
// Elas são carregadas por <script> e expostas em window.BuffbuffCore. O mesmo
// arquivo é usado pelos testes em Node (via vm), com um `Api` falso.

(function (root) {
  'use strict';

  // Lê os parágrafos de nível de corpo do documento.
  function officeReadCommand() {
    // Tem que ficar DENTRO da função: o callCommand serializa só este corpo e
    // executa no contexto do editor, onde funções do plugin não existem.
    function cleanParagraphText(value) {
      var text = String(value == null ? '' : value).replace(/\r\n?/g, '\n');
      if (text.slice(-1) === '\n') text = text.slice(0, -1);
      return text;
    }

    try {
      var doc = Api.GetDocument();
      var paragraphs = [];
      var count = doc.GetElementsCount();
      for (var index = 0; index < count; index += 1) {
        var element = doc.GetElement(index);
        if (
          element &&
          typeof element.GetClassType === 'function' &&
          element.GetClassType() === 'paragraph'
        ) {
          // `Numbering` vem ligado por padrão e faz o GetText prefixar "1.\t"
          // ou "•\t" nos parágrafos de lista. O .docx guarda a numeração fora
          // do texto (`w:numPr`), então o leitor da ponte não vê esse prefixo.
          // Sem desligar aqui, todo parágrafo numerado entra no diff como se
          // tivesse mudado.
          paragraphs.push(
            cleanParagraphText(
              element.GetText({ NewLineSeparator: '\n', Numbering: false })
            )
          );
        }
      }
      return { ok: true, paragraphs: paragraphs };
    } catch (error) {
      return {
        ok: false,
        code: 'READ_FAILED',
        error: error && error.message ? String(error.message) : String(error),
        paragraphs: []
      };
    }
  }

  // Aplica uma edição inteira de forma atômica (um único undo):
  //   1. lê os parágrafos atuais;
  //   2. simula as operações e confere os `expect` — se algo mudou, aborta sem
  //      tocar no documento (CONFLICT);
  //   3. aplica de verdade;
  //   4. devolve o texto final para a ponte atualizar a base.
  function officeApplyCommand() {
    var result = { ok: false, code: 'BAD_EDIT', error: '', applied: 0, paragraphs: [] };

    function messageOf(error) {
      return error && error.message ? String(error.message) : String(error);
    }

    function normalize(value) {
      return String(value == null ? '' : value).replace(/\r\n?/g, '\n');
    }

    // O parser de runs do ONLYOFFICE trata "\n" como quebra de linha e ignora
    // "\r". Então o texto vai como está (normalizado para "\n").
    function editorText(value) {
      return normalize(value);
    }

    function validIndex(value, length) {
      return typeof value === 'number' && value >= 0 && value < length;
    }

    var doc;
    try {
      doc = Api.GetDocument();
    } catch (error) {
      result.code = 'COMMAND_FAILED';
      result.error = messageOf(error);
      return result;
    }

    function collect() {
      var elements = [];
      var count = doc.GetElementsCount();
      for (var index = 0; index < count; index += 1) {
        var element = doc.GetElement(index);
        if (
          element &&
          typeof element.GetClassType === 'function' &&
          element.GetClassType() === 'paragraph'
        ) {
          elements.push(element);
        }
      }
      return elements;
    }

    function readTexts(elements) {
      var texts = [];
      for (var index = 0; index < elements.length; index += 1) {
        // Mesma regra da leitura: sem o número/marcador automático, que não
        // existe no texto do .docx.
        var text = String(
          elements[index].GetText({ NewLineSeparator: '\n', Numbering: false }) || ''
        );
        text = text.replace(/\r\n?/g, '\n');
        // Separador do parágrafo devolvido pelo GetText; o alvo não o tem.
        if (text.slice(-1) === '\n') text = text.slice(0, -1);
        texts.push(text);
      }
      return texts;
    }

    function finish(code, message) {
      result.code = code;
      result.error = message || '';
      try {
        result.paragraphs = readTexts(collect());
      } catch (error) {
        result.paragraphs = [];
      }
      return result;
    }

    var edit = Asc.scope && Asc.scope.buffbuffEdit ? Asc.scope.buffbuffEdit : null;
    if (!edit || !Array.isArray(edit.operations)) {
      return finish('BAD_EDIT', 'A edição não tem operações.');
    }
    var operations = edit.operations;

    var elements = collect();
    var texts = readTexts(elements);

    // A ponte calculou os índices com uma quantidade de parágrafos. Se o
    // documento ganhou/perdeu parágrafos desde então, os índices não valem.
    if (typeof edit.baseCount === 'number' && texts.length !== edit.baseCount) {
      return finish(
        'CONFLICT',
        'O documento tem uma quantidade de parágrafos diferente da esperada.'
      );
    }

    // Validação + simulação antes de qualquer alteração.
    var simulated = texts.slice();
    for (var check = 0; check < operations.length; check += 1) {
      var operation = operations[check] || {};

      if (operation.op === 'setParagraph') {
        if (!validIndex(operation.index, simulated.length)) {
          return finish('BAD_EDIT', 'setParagraph com índice inválido.');
        }
        if (
          operation.expect !== undefined &&
          operation.expect !== null &&
          simulated[operation.index] !== operation.expect
        ) {
          return finish('CONFLICT', 'O documento mudou desde a última sincronização.');
        }
        simulated[operation.index] = normalize(operation.text);
        continue;
      }

      if (operation.op === 'insertParagraph') {
        if (
          typeof operation.index !== 'number' ||
          operation.index < 0 ||
          operation.index > simulated.length
        ) {
          return finish('BAD_EDIT', 'insertParagraph com índice inválido.');
        }
        simulated.splice(operation.index, 0, normalize(operation.text));
        continue;
      }

      if (operation.op === 'deleteParagraph') {
        if (!validIndex(operation.index, simulated.length)) {
          return finish('BAD_EDIT', 'deleteParagraph com índice inválido.');
        }
        if (
          operation.expect !== undefined &&
          operation.expect !== null &&
          simulated[operation.index] !== operation.expect
        ) {
          return finish('CONFLICT', 'O documento mudou desde a última sincronização.');
        }
        simulated.splice(operation.index, 1);
        continue;
      }

      if (operation.op === 'append' || operation.op === 'insert') {
        simulated.push(normalize(operation.text));
        continue;
      }

      if (operation.op === 'replace') {
        // Não dá para simular sem executar a busca; aplica depois.
        continue;
      }

      return finish('BAD_EDIT', 'Operação desconhecida: ' + String(operation.op));
    }

    // Aplicação.
    var applied = 0;
    try {
      for (var index = 0; index < operations.length; index += 1) {
        var current = operations[index];

        if (current.op === 'setParagraph') {
          elements[current.index].SetText(editorText(current.text));
        } else if (current.op === 'insertParagraph') {
          if (current.index >= elements.length) {
            var created = Api.CreateParagraph();
            var createdText = editorText(current.text);
            if (createdText) created.AddText(createdText);
            doc.Push(created);
            elements.push(created);
          } else {
            var anchor = elements[current.index];
            // Copiar o parágrafo âncora preserva estilo, recuo e numeração.
            var copy = anchor.Copy();
            copy.SetText(editorText(current.text));
            var position = doc.GetElementIndex(anchor);
            if (typeof position !== 'number' || position < 0) {
              throw new Error('Não foi possível localizar o parágrafo âncora.');
            }
            doc.AddElement(position, copy);
            elements.splice(current.index, 0, copy);
          }
        } else if (current.op === 'deleteParagraph') {
          if (elements.length <= 1) {
            // O ONLYOFFICE sempre mantém pelo menos um parágrafo.
            if (elements[0]) elements[0].SetText('');
          } else {
            elements[current.index].Delete();
            elements.splice(current.index, 1);
          }
        } else if (current.op === 'append' || current.op === 'insert') {
          var paragraph = Api.CreateParagraph();
          var text = editorText(current.text);
          if (text) paragraph.AddText(text);
          doc.Push(paragraph);
          elements.push(paragraph);
        } else if (current.op === 'replace') {
          doc.SearchAndReplace({
            searchString: String(current.find == null ? '' : current.find),
            replaceString: String(current.replace == null ? '' : current.replace),
            matchCase: Boolean(current.matchCase)
          });
        }

        applied += 1;
      }
    } catch (error) {
      result.applied = applied;
      return finish('COMMAND_FAILED', messageOf(error));
    }

    result.ok = true;
    result.code = 'OK';
    result.error = '';
    result.applied = applied;
    result.paragraphs = readTexts(collect());
    return result;
  }

  root.BuffbuffCore = {
    officeReadCommand: officeReadCommand,
    officeApplyCommand: officeApplyCommand
  };
})(typeof globalThis !== 'undefined' ? globalThis : this);
