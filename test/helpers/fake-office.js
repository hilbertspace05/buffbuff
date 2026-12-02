// Dublê mínimo da Office API para testar plugin/core.js em Node.

export function createOffice(initialTexts = []) {
  const doc = {
    elements: [],
    replaceCalls: [],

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
      this.elements.splice(position, 0, element);
      return true;
    },
    Push(element) {
      this.elements.push(element);
      return true;
    },
    SearchAndReplace(properties) {
      this.replaceCalls.push(properties);
      for (const element of this.elements) {
        if (element.type === 'paragraph') {
          element.text = element.text.split(properties.searchString).join(properties.replaceString);
        }
      }
      return true;
    }
  };

  const paragraph = (text = '', style = { bold: false }) => {
    const node = {
      type: 'paragraph',
      text,
      style,
      GetClassType() {
        return 'paragraph';
      },
      GetText(options = {}) {
        const separator = options.NewLineSeparator ?? '\r';
        // O ONLYOFFICE devolve o texto com o separador do parágrafo no fim;
        // o .docx não inclui esse separador.
        return this.text.replace(/\n/g, separator) + separator;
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
        return paragraph(this.text, { ...this.style });
      },
      Delete() {
        const index = doc.elements.indexOf(this);
        if (index >= 0) doc.elements.splice(index, 1);
        return true;
      }
    };
    return node;
  };

  for (const text of initialTexts) {
    doc.elements.push(paragraph(text));
  }

  const Api = {
    GetDocument() {
      return doc;
    },
    CreateParagraph() {
      return paragraph('');
    }
  };

  return { doc, Api };
}

// Um elemento que não é parágrafo, para garantir que o core filtre por
// GetClassType() em vez de usar a posição crua.
export function appendTable(doc, texts = []) {
  const table = {
    type: 'table',
    GetClassType() {
      return 'table';
    },
    cells: texts.map((text) => ({
      GetText() {
        return text;
      }
    }))
  };
  doc.elements.push(table);
  return table;
}

export function docTexts(office) {
  return office.doc.elements
    .filter((element) => element.type === 'paragraph')
    .map((element) => element.text.replace(/\r\n?/g, '\n'));
}
