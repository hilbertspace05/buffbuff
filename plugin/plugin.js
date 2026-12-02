/* global Asc */
// Plugin do ONLYOFFICE. Ele não escreve no .docx: ele pede ao editor que
// aplique as operações no documento que já está aberto, usando a API oficial
// do ONLYOFFICE. O daemon do buffbuff guarda a fila.

(() => {
  const DAEMON = window.BUFFBUFF_URL || 'http://127.0.0.1:47123';
  const POLL_MS = 1000;
  const HEARTBEAT_MS = 10_000;

  const state = {
    sessionId: null,
    connected: false,
    pollTimer: null,
    heartbeatTimer: null,
    applying: false
  };

  const statusEl = document.getElementById('status');
  const dotEl = document.getElementById('dot');
  const sessionEl = document.getElementById('session');
  const logEl = document.getElementById('log');
  const connectEl = document.getElementById('connect');
  const refreshEl = document.getElementById('refresh');

  function log(message) {
    const time = new Date().toLocaleTimeString('pt-BR');
    logEl.textContent = `[${time}] ${message}\n${logEl.textContent}`;
  }

  function setStatus(message, online) {
    statusEl.textContent = message;
    dotEl.classList.toggle('on', Boolean(online));
  }

  async function api(path, options = {}) {
    const response = await fetch(`${DAEMON}${path}`, {
      headers: { 'content-type': 'application/json', ...(options.headers || {}) },
      ...options
    });
    if (response.status === 204) return null;
    const text = await response.text();
    const data = text ? JSON.parse(text) : null;
    if (!response.ok) {
      const message = data?.error?.message || `HTTP ${response.status}`;
      const error = new Error(message);
      error.code = data?.error?.code || 'HTTP_ERROR';
      error.fallback = data?.error?.fallback || null;
      throw error;
    }
    return data;
  }

  async function loadSessions() {
    try {
      const data = await api('/v1/sessions');
      const sessions = Array.isArray(data?.sessions) ? data.sessions : [];
      const previous = sessionEl.value;
      sessionEl.innerHTML = '';
      for (const session of sessions) {
        const option = document.createElement('option');
        option.value = session.id;
        option.textContent = `${session.title || session.filePath} · ${session.status} · ${session.pending} pendente(s)`;
        sessionEl.appendChild(option);
      }
      if (previous && sessions.some((session) => session.id === previous)) sessionEl.value = previous;
      else if (sessions.length === 1) sessionEl.value = sessions[0].id;

      if (!sessions.length) {
        setStatus('Nenhuma sessão. Abra o Matuta e crie uma edição para este documento.', true);
      } else {
        setStatus(`${sessions.length} sessão(ões) encontrada(s). Escolha e conecte.`, true);
      }
    } catch (error) {
      setStatus('Daemon do buffbuff não encontrado em 127.0.0.1:47123.', false);
      log(error.message);
    }
  }

  async function connect() {
    const sessionId = sessionEl.value;
    if (!sessionId) {
      setStatus('Escolha uma sessão antes de conectar.', false);
      return;
    }
    connectEl.disabled = true;
    try {
      const data = await api(`/v1/sessions/${sessionId}/plugin`, {
        method: 'POST',
        body: JSON.stringify({
          documentTitle: Asc?.plugin?.info?.editorType || 'documento'
        })
      });
      state.sessionId = sessionId;
      state.connected = true;
      setStatus(`Conectado à sessão ${sessionId.slice(0, 8)}…`, true);
      log('Conectado. Aguardando edições.');
      schedulePoll(0);
      startHeartbeat();
      if (data?.session) loadSessions().catch(() => {});
    } catch (error) {
      state.connected = false;
      setStatus(`Não conectou: ${error.message}`, false);
      log(error.message);
    } finally {
      connectEl.disabled = false;
    }
  }

  function schedulePoll(delay = POLL_MS) {
    clearTimeout(state.pollTimer);
    state.pollTimer = setTimeout(poll, delay);
  }

  async function poll() {
    if (!state.connected || !state.sessionId) return;
    try {
      const data = await api(`/v1/sessions/${state.sessionId}/next`);
      if (data?.edit) await apply(data.edit);
    } catch (error) {
      log(`poll: ${error.message}`);
      if (error.code === 'SESSION_NOT_FOUND' || error.code === 'EDITOR_UNSUPPORTED') {
        state.connected = false;
        setStatus('Sessão encerrada. Reconecte pelo Matuta.', false);
        return;
      }
    }
    schedulePoll();
  }

  async function apply(edit) {
    if (state.applying) return;
    state.applying = true;
    try {
      log(`Aplicando ${edit.operations.length} operação(ões)…`);
      for (const operation of edit.operations) {
        await applyOperation(operation);
      }
      await api(`/v1/sessions/${state.sessionId}/ack`, {
        method: 'POST',
        body: JSON.stringify({ editId: edit.id, ok: true })
      });
      log('Edição aplicada.');
    } catch (error) {
      log(`Falhou: ${error.message}`);
      try {
        await api(`/v1/sessions/${state.sessionId}/ack`, {
          method: 'POST',
          body: JSON.stringify({ editId: edit.id, ok: false, error: error.message })
        });
      } catch (ackError) {
        log(`ack: ${ackError.message}`);
      }
    } finally {
      state.applying = false;
    }
  }

  // Chama um método do editor. O callback do ONLYOFFICE nem sempre chega (por
  // exemplo, se não houver ocorrência para trocar), então há um teto de tempo
  // para não travar a fila.
  function callMethod(name, params, timeout = 4000) {
    return new Promise((resolve, reject) => {
      let settled = false;
      const done = (value) => {
        if (settled) return;
        settled = true;
        resolve(value);
      };
      try {
        Asc.plugin.executeMethod(name, params, done);
      } catch (error) {
        reject(error);
        return;
      }
      setTimeout(() => done(undefined), timeout);
    });
  }

  function callCommand(callback) {
    return new Promise((resolve, reject) => {
      let settled = false;
      const done = (value) => {
        if (settled) return;
        settled = true;
        resolve(value);
      };
      try {
        Asc.plugin.callCommand(callback, true, true, done);
      } catch (error) {
        reject(error);
        return;
      }
      setTimeout(() => done(undefined), 5000);
    });
  }

  async function applyOperation(operation) {
    switch (operation.op) {
      case 'replace':
        await callMethod('SearchAndReplace', [{
          searchString: String(operation.find ?? ''),
          replaceString: String(operation.replace ?? ''),
          matchCase: Boolean(operation.matchCase)
        }]);
        return;

      case 'append':
      case 'insert':
        Asc.scope.buffbuffText = String(operation.text ?? '');
        await callCommand(() => {
          const doc = Api.GetDocument();
          const paragraph = Api.CreateParagraph();
          paragraph.AddText(Asc.scope.buffbuffText);
          doc.InsertContent([paragraph]);
        });
        return;

      default:
        throw new Error(`Operação desconhecida: ${operation.op}`);
    }
  }

  function startHeartbeat() {
    clearInterval(state.heartbeatTimer);
    state.heartbeatTimer = setInterval(() => {
      if (!state.connected || !state.sessionId) return;
      api(`/v1/sessions/${state.sessionId}/heartbeat`, { method: 'POST' }).catch(() => {});
    }, HEARTBEAT_MS);
  }

  connectEl.addEventListener('click', () => connect().catch((error) => log(error.message)));
  refreshEl.addEventListener('click', () => loadSessions().catch((error) => log(error.message)));

  Asc.plugin.init = () => {
    log('Plugin iniciado.');
    loadSessions().catch((error) => log(error.message));
  };

  Asc.plugin.button = () => {
    state.connected = false;
    clearTimeout(state.pollTimer);
    clearInterval(state.heartbeatTimer);
  };

  window.addEventListener('beforeunload', () => {
    state.connected = false;
    clearTimeout(state.pollTimer);
    clearInterval(state.heartbeatTimer);
  });
})();
