// Ponte embutida no processo do Matuta.
//
// Em vez de um daemon separado, o app inicia o servidor HTTP local no próprio
// main do Electron. O plugin continua fazendo polling; o Matuta pode falar
// com a sessão por HTTP ou direto pelo `store` retornado aqui.
//
// Exemplo (main do Electron, CommonJS):
//
//   const { startBridge } = require('buffbuff/embed');
//   const bridge = await startBridge();     // 127.0.0.1:47123
//   const session = bridge.store.create({ filePath, editor: 'onlyoffice' });
//   bridge.proposeDocx(session.id, rascunhoBytes); // guarda, não aplica
//   bridge.commit(session.id);                     // aceite: aplica
//   bridge.syncDocx(session.id, docxBytes);        // já aceito: aplica na hora
//
// O `npm start` do repositório usa a mesma função e serve só para
// desenvolvimento/teste do plugin.

import { createServer } from './server.js';
import { SessionStore } from './sessions.js';
import { readDocxDocument } from './docx.js';
import { readOriginalDocument, docxSyncPayload } from './fallback.js';
import { BridgePortInUseError } from './errors.js';
import { VERSION } from './version.js';

export const DEFAULT_PORT = 47123;
export const DEFAULT_HOST = '127.0.0.1';

export async function startBridge({
  host = DEFAULT_HOST,
  port = DEFAULT_PORT,
  version = VERSION,
  store = new SessionStore()
} = {}) {
  const server = createServer({ store, version });
  await listen(server, host, port);

  const address = server.address();
  const actualPort = address && typeof address === 'object' ? address.port : port;
  let closing = null;

  // O documento original (caixas de texto inclusive) sai do arquivo em disco
  // quando a primeira proposta chega — antes de qualquer Salvar. Um plugin
  // conectado de versão antiga só reporta parágrafos de corpo; nesse caso a
  // leitura cai no modo antigo, para os índices não desalinharem.
  function payloadFor(sessionId, bytes) {
    const session = store.getOrThrow(sessionId);
    if (session.originalDocument === undefined) {
      session.originalDocument = readOriginalDocument(session.filePath);
    }

    const document = readDocxDocument(bytes);
    let includeTables = true;
    if (Array.isArray(session.paragraphs)) {
      const oldPlugin =
        session.paragraphs.length === document.body.length &&
        document.paragraphs.length !== document.body.length;
      if (oldPlugin) includeTables = false;
    }

    const payload = docxSyncPayload(bytes, {
      baseline: session.originalDocument ? session.originalDocument.box : null,
      includeTables
    });
    return { ...payload, mode: includeTables ? 'full' : 'body-only' };
  }

  return {
    server,
    store,
    host,
    port: actualPort,
    url: `http://${host}:${actualPort}`,

    // Atalho para o Matuta: recebe o .docx (Buffer/Uint8Array) e faz o diff
    // com a mesma extração usada pelo plugin. Evita mandar `paragraphs` com
    // uma lista que inclua tabelas/caixas de texto. É o caminho imediato:
    // use só depois do aceite (no saveDocument).
    syncDocx(sessionId, bytes, source = 'matuta') {
      return store.sync(sessionId, { ...payloadFor(sessionId, bytes), source });
    },

    // Rascunho ainda não aprovado: guarda o estado desejado sem entregar nada
    // ao editor. `commit(sessionId)` aplica; `discard(sessionId)` esquece.
    proposeDocx(sessionId, bytes, source = 'matuta') {
      return store.propose(sessionId, { ...payloadFor(sessionId, bytes), source });
    },

    commit(sessionId) {
      return store.commit(sessionId);
    },

    discard(sessionId) {
      return store.discard(sessionId);
    },

    // Igual a `discard`, mas só age sobre propostas ainda não aceitas. Útil
    // quando o cliente abandona o rascunho sem recusar uma edição já salva.
    discardStaged(sessionId) {
      return store.discardStaged(sessionId);
    },

    close() {
      if (!closing) closing = closeServer(server);
      return closing;
    }
  };
}

function listen(server, host, port) {
  return new Promise((resolve, reject) => {
    const onError = (error) => {
      server.removeListener('listening', onListening);
      server.removeListener('error', onError);
      if (error && error.code === 'EADDRINUSE') {
        reject(new BridgePortInUseError(host, port));
        return;
      }
      reject(error);
    };

    const onListening = () => {
      server.removeListener('error', onError);
      resolve();
    };

    server.once('error', onError);
    server.once('listening', onListening);

    try {
      server.listen(port, host);
    } catch (error) {
      onError(error);
    }
  });
}

function closeServer(server) {
  return new Promise((resolve, reject) => {
    if (!server.listening) {
      resolve();
      return;
    }
    server.close((error) => (error ? reject(error) : resolve()));
    // O plugin usa keep-alive; sem isso o close pode ficar esperando.
    server.closeIdleConnections?.();
  });
}
