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

  // Lê os parágrafos que o editor expõe como texto de documento: os de nível
  // de corpo e os de célula de tabela, na mesma ordem em que o leitor de .docx
  // da ponte os encontra (corpo na ordem dos elementos; tabela expandida em
  // linhas → células → conteúdo, incluindo tabelas aninhadas).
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

      function walk(container) {
        var count = container.GetElementsCount();
        for (var position = 0; position < count; position += 1) {
          var element = container.GetElement(position);
          var type =
            element && typeof element.GetClassType === 'function'
              ? element.GetClassType()
              : '';
          if (type === 'paragraph') {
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
            continue;
          }
          if (type === 'table') {
            var rows = element.GetRowsCount();
            for (var rowIndex = 0; rowIndex < rows; rowIndex += 1) {
              var row = element.GetRow(rowIndex);
              var cells = row.GetCellsCount();
              for (var cellIndex = 0; cellIndex < cells; cellIndex += 1) {
                walk(row.GetCell(cellIndex).GetContent());
              }
            }
          }
        }
      }

      walk(doc);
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

    // Cada entrada guarda o parágrafo e onde ele vive (documento ou conteúdo de
    // célula), para inserir/remover também dentro de tabela.
    function collect() {
      var entries = [];

      function walk(container) {
        var count = container.GetElementsCount();
        for (var position = 0; position < count; position += 1) {
          var element = container.GetElement(position);
          var type =
            element && typeof element.GetClassType === 'function'
              ? element.GetClassType()
              : '';
          if (type === 'paragraph') {
            entries.push({ element: element, container: container, position: position });
            continue;
          }
          if (type === 'table') {
            var rows = element.GetRowsCount();
            for (var rowIndex = 0; rowIndex < rows; rowIndex += 1) {
              var row = element.GetRow(rowIndex);
              var cells = row.GetCellsCount();
              for (var cellIndex = 0; cellIndex < cells; cellIndex += 1) {
                walk(row.GetCell(cellIndex).GetContent());
              }
            }
          }
        }
      }

      walk(doc);
      return entries;
    }

    function readTexts(entries) {
      var texts = [];
      for (var index = 0; index < entries.length; index += 1) {
        // Mesma regra da leitura: sem o número/marcador automático, que não
        // existe no texto do .docx.
        var text = String(
          entries[index].element.GetText({ NewLineSeparator: '\n', Numbering: false }) || ''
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

    // Um parágrafo novo entra antes do âncora, e todo mundo que estava na mesma
    // lista a partir dali anda uma casa.
    function shiftAfter(entries, container, position) {
      for (var index = 0; index < entries.length; index += 1) {
        if (entries[index].container === container && entries[index].position >= position) {
          entries[index].position += 1;
        }
      }
    }

    var edit = Asc.scope && Asc.scope.buffbuffEdit ? Asc.scope.buffbuffEdit : null;
    if (!edit || !Array.isArray(edit.operations)) {
      return finish('BAD_EDIT', 'A edição não tem operações.');
    }
    var operations = edit.operations;

    var entries = collect();
    var texts = readTexts(entries);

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
          entries[current.index].element.SetText(editorText(current.text));
        } else if (current.op === 'insertParagraph') {
          var text = editorText(current.text);
          if (current.index < entries.length) {
            var anchor = entries[current.index];
            // Copiar o parágrafo âncora preserva estilo, recuo e numeração.
            var copy = anchor.element.Copy();
            copy.SetText(text);
            anchor.container.AddElement(anchor.position, copy);
            shiftAfter(entries, anchor.container, anchor.position);
            entries.splice(current.index, 0, {
              element: copy,
              container: anchor.container,
              position: anchor.position
            });
          } else if (entries.length) {
            // Fim da lista: entra depois do último parágrafo, na mesma célula
            // se ele estiver numa tabela.
            var last = entries[entries.length - 1];
            var appended = last.element.Copy();
            appended.SetText(text);
            last.container.AddElement(last.position + 1, appended);
            entries.push({
              element: appended,
              container: last.container,
              position: last.position + 1
            });
          } else {
            var created = Api.CreateParagraph();
            if (text) created.AddText(text);
            doc.Push(created);
            entries.push({ element: created, container: doc, position: doc.GetElementsCount() - 1 });
          }
        } else if (current.op === 'deleteParagraph') {
          if (entries.length <= 1) {
            // O ONLYOFFICE sempre mantém pelo menos um parágrafo.
            if (entries[0]) entries[0].element.SetText('');
          } else {
            var target = entries[current.index];
            target.element.Delete();
            entries.splice(current.index, 1);
            for (var rest = 0; rest < entries.length; rest += 1) {
              if (
                entries[rest].container === target.container &&
                entries[rest].position > target.position
              ) {
                entries[rest].position -= 1;
              }
            }
          }
        } else if (current.op === 'append' || current.op === 'insert') {
          var paragraph = Api.CreateParagraph();
          var appendedText = editorText(current.text);
          if (appendedText) paragraph.AddText(appendedText);
          doc.Push(paragraph);
          entries.push({ element: paragraph, container: doc, position: doc.GetElementsCount() - 1 });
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
