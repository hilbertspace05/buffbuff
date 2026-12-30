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

  const paragraph = (text = '', style = { bold: false }, numbering = null) => {
    const node = {
      type: 'paragraph',
      text,
      style,
      numbering,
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
        return paragraph(
          this.text,
          { ...this.style },
          this.numbering ? { ...this.numbering } : null
        );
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

  // Parágrafo de lista: `marker` é o que o GetText prefixa ("1.", "•").
  function appendNumberedParagraph(marker, text) {
    const node = paragraph(text, { bold: false }, { marker });
    doc.elements.push(node);
    return node;
  }

  const Api = {
    GetDocument() {
      return doc;
    },
    CreateParagraph() {
      return paragraph('');
    }
  };

  return { doc, Api, appendNumberedParagraph };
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
