/* global Asc */
// Plugin do ONLYOFFICE. Ele não escreve no .docx: pede ao editor que aplique
// as operações no documento que já está aberto, usando a API oficial
// (Office API dentro de Asc.plugin.callCommand). A ponte embutida no Matuta
// guarda a fila e o texto de referência.

(() => {
  const BRIDGE = window.BUFFBUFF_URL || 'http://127.0.0.1:47123';
  const POLL_MS = 800;
  const HEARTBEAT_MS = 10_000;
  const COMMAND_TIMEOUT_MS = 8_000;
  const APPLIED_KEY = 'buffbuff.applied';

  const state = {
    sessionId: null,
    connected: false,
    applying: false,
    pollTimer: null,
    heartbeatTimer: null,
    backoff: 0,
    hasBaseline: false,
    applied: new Set(),
    autoTimer: null,
    autoConnecting: false,
    bridgeOffline: false
  };

  const statusEl = document.getElementById('status');
  const dotEl = document.getElementById('dot');
  const sessionEl = document.getElementById('session');
  const statsEl = document.getElementById('stats');
  const logEl = document.getElementById('log');
  const connectEl = document.getElementById('connect');
  const refreshEl = document.getElementById('refresh');

  function log(message) {
    if (!logEl) return;
    const time = new Date().toLocaleTimeString('pt-BR');
    logEl.textContent = `[${time}] ${message}\n${logEl.textContent}`;
  }

  function setStatus(message, online) {
    if (statusEl) statusEl.textContent = message;
    if (dotEl) dotEl.classList.toggle('on', Boolean(online));
  }

  function renderSession(session) {
    if (!statsEl || !session) return;
    const paragraphs = session.document?.paragraphs;
    const pending = session.pending ?? 0;
    const sync = session.sync;
    const parts = [];
    parts.push(paragraphs == null ? 'texto do editor ainda não lido' : `${paragraphs} parágrafo(s)`);
    parts.push(`${pending} na fila`);
    if (sync?.target != null) {
      parts.push(
        sync.staged
          ? `proposta de ${sync.target} parágrafo(s), aguardando aceite`
          : `alvo com ${sync.target} parágrafo(s)`
      );
    }
    if (session.lastResult?.code === 'CONFLICT') parts.push('última edição conflitou');
    statsEl.textContent = parts.join(' · ');
  }

  async function api(path, options = {}) {
    const response = await fetch(`${BRIDGE}${path}`, {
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

  // ---------------------------------------------------------------- sessões

  function documentTitle() {
    return String(Asc?.plugin?.info?.documentTitle || '').trim();
  }

  function normalizeName(value) {
    return String(value || '').trim().toLowerCase();
  }

  function baseName(value) {
    const text = String(value || '');
    const cut = Math.max(text.lastIndexOf('/'), text.lastIndexOf('\\'));
    return cut >= 0 ? text.slice(cut + 1) : text;
  }

  // Escolhe a sessão deste documento: nome do arquivo primeiro; se só existe
  // uma sessão, ela é a candidata óbvia.
  function matchSession(sessions) {
    if (!sessions.length) return null;
    if (sessions.length === 1) return sessions[0];

    const title = normalizeName(documentTitle());
    const titleBase = normalizeName(baseName(documentTitle()));
    if (!title && !titleBase) return null;

    const matches = sessions.filter((session) => {
      const names = [
        normalizeName(session.title),
        normalizeName(baseName(session.title)),
        normalizeName(baseName(session.filePath))
      ];
      return names.includes(title) || names.includes(titleBase);
    });
    return matches.length === 1 ? matches[0] : null;
  }

  function scheduleAutoRefresh(delay = 2500) {
    if (state.connected || state.autoTimer || state.autoConnecting) return;
    state.autoTimer = setTimeout(() => {
      state.autoTimer = null;
      if (state.connected) return;
      loadSessions({ auto: true }).catch(() => {});
    }, delay);
  }

  async function loadSessions({ auto = true } = {}) {
    try {
      const data = await api('/v1/sessions');
      const sessions = Array.isArray(data?.sessions) ? data.sessions : [];
      const previous = sessionEl?.value;
      state.bridgeOffline = false;

      if (sessionEl) {
        sessionEl.innerHTML = '';
        for (const session of sessions) {
          const option = document.createElement('option');
          option.value = session.id;
          const paragraphs =
            session.document?.paragraphs == null ? 'texto ?' : `${session.document.paragraphs} par.`;
          option.textContent = `${session.title || session.filePath} · ${session.status} · ${paragraphs}`;
          sessionEl.appendChild(option);
        }
        if (previous && sessions.some((session) => session.id === previous)) {
          sessionEl.value = previous;
        } else if (sessions.length === 1) {
          sessionEl.value = sessions[0].id;
        }
      }

      const current = sessions.find((session) => session.id === state.sessionId);
      if (current) renderSession(current);

      if (state.connected) return;

      if (!sessions.length) {
        setStatus('Aguardando o Matuta criar a sessão deste documento…', true);
        scheduleAutoRefresh();
        return;
      }

      const match = auto && !state.autoConnecting ? matchSession(sessions) : null;
      if (match) {
        if (sessionEl) sessionEl.value = match.id;
        setStatus(`Conectando automaticamente a ${match.title || match.filePath}…`, true);
        connect(match.id, { auto: true }).catch((error) => log(error.message));
        return;
      }

      setStatus(
        `${sessions.length} sessão(ões) encontrada(s). Escolha a deste documento e conecte.`,
        true
      );
    } catch (error) {
      const wasOffline = state.bridgeOffline;
      state.bridgeOffline = true;
      setStatus('Aguardando a ponte do Matuta em 127.0.0.1:47123…', false);
      if (!wasOffline) log(error.message);
      if (auto) scheduleAutoRefresh();
    }
  }

  // ------------------------------------------------------- comandos no editor

  // `isClose` precisa ser false: se fosse true, o ONLYOFFICE fecharia a janela
  // do plugin a cada edição.
  function runCommand(fn, timeout = COMMAND_TIMEOUT_MS) {
    return new Promise((resolve, reject) => {
      let settled = false;
      let timer = null;

      const done = (value) => {
        if (settled) return;
        settled = true;
        if (timer) clearTimeout(timer);
        resolve(value);
      };

      timer = setTimeout(() => {
        if (settled) return;
        settled = true;
        reject(new Error('O editor não respondeu a tempo.'));
      }, timeout);

      try {
        Asc.plugin.callCommand(fn, false, true, done);
      } catch (error) {
        settled = true;
        clearTimeout(timer);
        reject(error);
      }
    });
  }

  function normalizeCommandResult(value) {
    if (typeof value === 'string') {
      try {
        return JSON.parse(value);
      } catch {
        return null;
      }
    }
    return value && typeof value === 'object' ? value : null;
  }

  async function readParagraphs() {
    const result = normalizeCommandResult(
      await runCommand(window.BuffbuffCore.officeReadCommand, 6_000)
    );
    if (!result?.ok || !Array.isArray(result.paragraphs)) {
      throw new Error(result?.error || 'Não consegui ler o texto do documento.');
    }
    state.hasBaseline = true;
    return result.paragraphs;
  }

  async function ack(editId, ok, error, result, sessionId = state.sessionId) {
    return api(`/v1/sessions/${sessionId}/ack`, {
      method: 'POST',
      body: JSON.stringify({
        editId,
        ok,
        error: error || null,
        result: result || null
      })
    });
  }

  function loadAppliedIds() {
    try {
      const raw = localStorage.getItem(APPLIED_KEY);
      const list = raw ? JSON.parse(raw) : [];
      if (Array.isArray(list)) {
        for (const id of list) if (typeof id === 'string') state.applied.add(id);
      }
    } catch {
      // localStorage pode não existir no iframe do plugin.
    }
  }

  function rememberApplied(id) {
    state.applied.add(id);
    if (state.applied.size > 500) {
      state.applied = new Set([...state.applied].slice(-200));
    }
    try {
      localStorage.setItem(APPLIED_KEY, JSON.stringify([...state.applied].slice(-200)));
    } catch {
      // sem persistência: a dedupe continua valendo nesta sessão do plugin.
    }
  }

  // ---------------------------------------------------------------- conexão

  async function connect(sessionIdArg, { auto = false } = {}) {
    const sessionId = sessionIdArg || sessionEl?.value;
    if (!sessionId) {
      setStatus('Escolha uma sessão antes de conectar.', false);
      return;
    }
    if (!window.BuffbuffCore) {
      setStatus('core.js não carregou; reinstale o plugin.', false);
      return;
    }
    if (state.connected && auto) return;

    disconnect({ silent: true });
    state.autoConnecting = true;
    if (connectEl) connectEl.disabled = true;
    state.sessionId = sessionId;
    state.hasBaseline = false;

    try {
      // O texto atual é a base do diff. Se a leitura falhar, a ponte guarda o
      // alvo e o heartbeat tenta de novo.
      let paragraphs = null;
      try {
        paragraphs = await readParagraphs();
      } catch (error) {
        log(`Ainda não consegui ler o documento: ${error.message}`);
      }

      const data = await api(`/v1/sessions/${sessionId}/plugin`, {
        method: 'POST',
        body: JSON.stringify({
          documentTitle: documentTitle() || Asc?.plugin?.info?.editorType || 'documento',
          paragraphs
        })
      });

      clearTimeout(state.autoTimer);
      state.autoTimer = null;
      state.connected = true;
      state.backoff = 0;
      state.autoConnecting = false;
      if (connectEl) connectEl.textContent = 'Reconectar';
      setStatus(
        `${auto ? 'Conectado automaticamente' : 'Conectado'} · sessão ${sessionId.slice(0, 8)}…`,
        true
      );
      log(
        `${auto ? 'Conectado automaticamente' : 'Conectado'} à sessão ${sessionId.slice(0, 8)}` +
          (paragraphs ? ` · ${paragraphs.length} parágrafo(s) lido(s).` : '.')
      );
      renderSession(data?.session);
      startHeartbeat();
      schedulePoll(0);
    } catch (error) {
      state.connected = false;
      state.autoConnecting = false;
      if (connectEl) connectEl.textContent = 'Conectar';
      setStatus(
        auto ? 'Aguardando o Matuta para conectar…' : `Não conectou: ${error.message}`,
        false
      );
      log(error.message);
      if (auto) scheduleAutoRefresh(3000);
    } finally {
      state.autoConnecting = false;
      if (connectEl) connectEl.disabled = false;
    }
  }

  function disconnect({ silent = false } = {}) {
    state.connected = false;
    clearTimeout(state.pollTimer);
    clearInterval(state.heartbeatTimer);
    clearTimeout(state.autoTimer);
    state.pollTimer = null;
    state.heartbeatTimer = null;
    state.autoTimer = null;
    if (!silent) log('Desconectado.');
  }

  // ---------------------------------------------------------------- polling

  function schedulePoll(delay = POLL_MS) {
    if (!state.connected) return;
    clearTimeout(state.pollTimer);
    state.pollTimer = setTimeout(poll, delay);
  }

  async function poll() {
    if (!state.connected || !state.sessionId) return;
    const sessionId = state.sessionId;

    try {
      const data = await api(`/v1/sessions/${sessionId}/next`);
      // O usuário pode ter conectado em outra sessão enquanto o fetch corria.
      if (!state.connected || state.sessionId !== sessionId) return;
      state.backoff = 0;
      if (data?.edit) await apply(data.edit);
    } catch (error) {
      if (error.code === 'SESSION_NOT_FOUND') {
        setStatus('Sessão encerrada. Aguardando o Matuta criar outra…', false);
        disconnect({ silent: true });
        scheduleAutoRefresh(2000);
        return;
      }
      if (error.code === 'EDITOR_UNSUPPORTED') {
        setStatus('Esta sessão não é de um editor ao vivo.', false);
        disconnect({ silent: true });
        return;
      }
      state.backoff = Math.min(5_000, state.backoff ? state.backoff * 2 : 1_000);
      log(`poll: ${error.message}`);
    }

    schedulePoll(state.backoff || POLL_MS);
  }

  async function apply(edit) {
    if (state.applying) return;
    // Guarda a sessão: o usuário pode conectar em outra enquanto esta edição
    // está sendo aplicada.
    const sessionId = state.sessionId;

    // Reentrega depois de timeout: se já aplicamos, confirma de novo com o
    // texto atual em vez de aplicar duas vezes.
    if (state.applied.has(edit.id)) {
      const paragraphs = await readParagraphs().catch(() => null);
      await ack(
        edit.id,
        true,
        null,
        { ok: true, code: 'DUPLICATE', applied: 0, paragraphs },
        sessionId
      ).catch(() => {});
      return;
    }

    state.applying = true;
    let result = null;

    try {
      Asc.scope.buffbuffEdit = edit;
      result = normalizeCommandResult(
        await runCommand(window.BuffbuffCore.officeApplyCommand)
      );
      if (!result) throw new Error('O editor devolveu uma resposta vazia.');
    } catch (error) {
      log(`Falhou ao aplicar: ${error.message}`);
      await ack(
        edit.id,
        false,
        error.message,
        { code: 'COMMAND_ERROR' },
        sessionId
      ).catch((ackError) => {
        log(`ack: ${ackError.message}`);
      });
      state.applying = false;
      return;
    }

    if (!result.ok) {
      if (Array.isArray(result.paragraphs)) {
        state.hasBaseline = true;
        renderSession({
          document: { paragraphs: result.paragraphs.length },
          pending: 0
        });
      }
      await ack(edit.id, false, result.error || result.code, result, sessionId).catch(
        (error) => {
          log(`ack: ${error.message}`);
        }
      );
      log(
        result.code === 'CONFLICT'
          ? 'O documento mudou; a ponte vai recalcular a edição.'
          : `Não aplicada: ${result.error || result.code}`
      );
      state.applying = false;
      return;
    }

    // Marca antes do ack: se a resposta se perder, a reentrega é ignorada.
    rememberApplied(edit.id);
    if (Array.isArray(result.paragraphs)) {
      state.hasBaseline = true;
      renderSession({
        document: { paragraphs: result.paragraphs.length },
        pending: 0
      });
    }

    try {
      const response = await ack(edit.id, true, null, result, sessionId);
      renderSession(response?.session);
      log(
        `Edição aplicada (${result.applied} operação(ões), ` +
          `${result.paragraphs?.length ?? '?'} parágrafo(s)).`
      );
    } catch (error) {
      log(`Aplicada, mas a ponte não confirmou: ${error.message}`);
    } finally {
      state.applying = false;
    }
  }

  // --------------------------------------------------------------- heartbeat

  function startHeartbeat() {
    clearInterval(state.heartbeatTimer);
    state.heartbeatTimer = setInterval(async () => {
      if (!state.connected || !state.sessionId) return;

      try {
        const body = {};
        if (!state.hasBaseline && !state.applying) {
          const paragraphs = await readParagraphs().catch(() => null);
          if (paragraphs) {
            body.paragraphs = paragraphs;
            log(`Documento lido: ${paragraphs.length} parágrafo(s).`);
          }
        }
        const data = await api(`/v1/sessions/${state.sessionId}/heartbeat`, {
          method: 'POST',
          body: JSON.stringify(body)
        });
        renderSession(data?.session);
      } catch {
        // o poll já cuida de reconectar/avisar
      }
    }, HEARTBEAT_MS);
  }

  // ------------------------------------------------------------------- boot

  connectEl?.addEventListener('click', () => connect().catch((error) => log(error.message)));
  refreshEl?.addEventListener('click', () =>
    loadSessions({ auto: true }).catch((error) => log(error.message))
  );

  loadAppliedIds();

  // Plugin de sistema: não tem janela. O init pode rodar antes de existir um
  // documento; o pareamento começa quando o conteúdo do documento está pronto.
  Asc.plugin.init = () => {
    log('Plugin iniciado (sistema).');
    // Rede de segurança: se o evento onDocumentContentReady não chegar (ou
    // chegar antes do info do documento), tenta parear assim que houver um
    // título de documento.
    setTimeout(() => {
      if (!state.connected && documentTitle()) {
        loadSessions({ auto: true }).catch((error) => log(error.message));
      }
    }, 1500);
  };

  Asc.plugin.event_onDocumentContentReady = () => {
    log(`Documento pronto${documentTitle() ? ` · ${documentTitle()}` : ''}.`);
    disconnect({ silent: true });
    state.sessionId = null;
    state.hasBaseline = false;
    loadSessions({ auto: true }).catch((error) => log(error.message));
  };

  Asc.plugin.button = () => {
    disconnect({ silent: true });
  };

  window.addEventListener('beforeunload', () => {
    disconnect({ silent: true });
  });
})();
