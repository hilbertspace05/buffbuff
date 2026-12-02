// Matriz de suporte por editor. O único com edição ao vivo hoje é o
// ONLYOFFICE, via plugin. Os demais existem como "casos de exceção": o daemon
// responde EDITOR_UNSUPPORTED e o cliente escolhe o fallback.

import { EditorUnsupportedError } from './errors.js';

const EDITORS = {
  onlyoffice: {
    id: 'onlyoffice',
    label: 'ONLYOFFICE Desktop/Docs',
    live: true,
    transport: 'plugin',
    fallback: null,
    note: 'Plugin instalado no editor; o daemon enfileira as edições.'
  },
  word: {
    id: 'word',
    label: 'Microsoft Word',
    live: false,
    transport: null,
    fallback: 'save-copy',
    note: 'Sem API genérica de edição ao vivo. Um adaptador COM (Windows) pode existir no futuro.'
  },
  libreoffice: {
    id: 'libreoffice',
    label: 'LibreOffice',
    live: false,
    transport: null,
    fallback: 'save-copy',
    note: 'Poderia usar a ponte UNO, mas não cobre o ONLYOFFICE.'
  },
  wps: {
    id: 'wps',
    label: 'WPS Office',
    live: false,
    transport: null,
    fallback: 'save-copy',
    note: 'Sem API pública de edição ao vivo.'
  },
  'onlyoffice-mobile': {
    id: 'onlyoffice-mobile',
    label: 'ONLYOFFICE Documents (iOS/Android)',
    live: false,
    transport: null,
    fallback: 'save-copy',
    note: 'Os apps nativos não instalam plugins. Use o fallback ou o ONLYOFFICE Docs no navegador.'
  },
  other: {
    id: 'other',
    label: 'Outro editor',
    live: false,
    transport: null,
    fallback: 'save-copy',
    note: 'Editor não reconhecido; use o fallback.'
  }
};

export function normalizeEditor(editor) {
  const id = String(editor || '').trim().toLowerCase();
  return EDITORS[id] ? id : 'other';
}

export function getEditor(editor) {
  return EDITORS[normalizeEditor(editor)];
}

export function listEditors() {
  return Object.values(EDITORS);
}

// Garante que o editor tem edição ao vivo. Para os demais, lança o erro que o
// cliente usa para cair no fallback.
export function assertLiveEditor(editor) {
  const info = getEditor(editor);
  if (!info.live) throw new EditorUnsupportedError(info.id, { fallback: info.fallback });
  return info;
}
