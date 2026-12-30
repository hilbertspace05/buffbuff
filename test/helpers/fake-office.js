// Dublê mínimo da Office API para testar plugin/core.js em Node.
//
// O documento e cada célula de tabela são "conteúdos" (ApiDocumentContent):
// uma lista de elementos que pode ter parágrafos e tabelas aninhadas. É essa
// mesma forma que o plugin percorre no editor.

function createContent() {
  return {
    elements: [],
    GetElementsCount() {
      return this.elements.length;
    },
    GetElement(index) {
      return this.elements[index];
    },
    GetElementIndex(element) {
      return this.elements.indexOf(element);
    },
    AddElement(position, element) {
      element.owner = this;
      this.elements.splice(position, 0, element);
      return true;
    },
    Push(element) {
      element.owner = this;
      this.elements.push(element);
      return true;
    }
  };
}

function createParagraph(text = '', style = { bold: false }, numbering = null) {
  return {
    type: 'paragraph',
    text,
    style,
    numbering,
    owner: null,
    GetClassType() {
      return 'paragraph';
    },
    GetText(options = {}) {
      const separator = options.NewLineSeparator ?? '\r';
      // O ONLYOFFICE inclui a numeração/marcador da lista por padrão
      // (`Numbering` default true), mas o .docx guarda isso fora do texto.
      const prefix =
        this.numbering && options.Numbering !== false
          ? `${this.numbering.marker}\t`
          : '';
      // O ONLYOFFICE devolve o texto com o separador do parágrafo no fim;
      // o .docx não inclui esse separador.
      return prefix + this.text.replace(/\n/g, separator) + separator;
    },
    SetText(value) {
      this.text = String(value);
      return this;
    },
    AddText(value) {
      this.text += String(value);
      return this;
    },
    Copy() {
      return createParagraph(
        this.text,
        { ...this.style },
        this.numbering ? { ...this.numbering } : null
      );
    },
    Delete() {
      const list = this.owner && this.owner.elements;
      const index = list ? list.indexOf(this) : -1;
      if (index >= 0) list.splice(index, 1);
      return true;
    }
  };
}

function createTable(rows = []) {
  const rowNodes = rows.map((cells) => {
    const cellNodes = cells.map((value) => {
      const content = createContent();
      const texts = Array.isArray(value) ? value : [value];
      for (const text of texts) content.Push(createParagraph(String(text ?? '')));
      return {
        type: 'cell',
        content,
        GetContent() {
          return this.content;
        }
      };
    });
    return {
      type: 'row',
      cells: cellNodes,
      GetCellsCount() {
        return this.cells.length;
      },
      GetCell(index) {
        return this.cells[index];
      }
    };
  });

  return {
    type: 'table',
    rows: rowNodes,
    GetClassType() {
      return 'table';
    },
    GetRowsCount() {
      return this.rows.length;
    },
    GetRow(index) {
      return this.rows[index];
    }
  };
}

function replaceIn(content, properties) {
  for (const element of content.elements) {
    if (element.type === 'paragraph') {
      element.text = element.text
        .split(properties.searchString)
        .join(properties.replaceString);
      continue;
    }
    if (element.type === 'table') {
      for (const row of element.rows) {
        for (const cell of row.cells) replaceIn(cell.content, properties);
      }
    }
  }
}

function textsFrom(content) {
  const texts = [];
  for (const element of content.elements) {
    if (element.type === 'paragraph') {
      texts.push(element.text.replace(/\r\n?/g, '\n'));
      continue;
    }
    if (element.type === 'table') {
      for (const row of element.rows) {
        for (const cell of row.cells) texts.push(...textsFrom(cell.content));
      }
    }
  }
  return texts;
}

export function createOffice(initialTexts = []) {
  const doc = createContent();
  doc.replaceCalls = [];
  doc.SearchAndReplace = function SearchAndReplace(properties) {
    this.replaceCalls.push(properties);
    replaceIn(this, properties);
    return true;
  };

  for (const text of initialTexts) doc.Push(createParagraph(text));

  // Parágrafo de lista: `marker` é o que o GetText prefixa ("1.", "•").
  function appendNumberedParagraph(marker, text) {
    const node = createParagraph(text, { bold: false }, { marker });
    doc.Push(node);
    return node;
  }

  const Api = {
    GetDocument() {
      return doc;
    },
    CreateParagraph() {
      return createParagraph('');
    }
  };

  return { doc, Api, appendNumberedParagraph };
}

// Uma tabela com linhas/células. `rows` pode ser uma lista de textos (uma
// linha só) ou uma lista de linhas; cada célula aceita um texto ou uma lista
// de parágrafos.
export function appendTable(content, rows = []) {
  const normalized = rows.every((row) => typeof row === 'string') ? [rows] : rows;
  const table = createTable(normalized);
  content.Push(table);
  return table;
}

export function docTexts(office) {
  return textsFrom(office.doc);
}
