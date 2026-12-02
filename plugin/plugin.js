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
    applied: new Set()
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
    const target = session.sync?.target;
    const parts = [];
    parts.push(paragraphs == null ? 'texto do editor ainda não lido' : `${paragraphs} parágrafo(s)`);
    parts.push(`${pending} na fila`);
    if (target != null) parts.push(`alvo com ${target} parágrafo(s)`);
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

  async function loadSessions() {
    try {
      const data = await api('/v1/sessions');
      const sessions = Array.isArray(data?.sessions) ? data.sessions : [];
      const previous = sessionEl?.value;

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

      if (!sessions.length) {
        setStatus('Nenhuma sessão. Crie uma sessão no Matuta para este documento.', true);
      } else if (!state.connected) {
        setStatus(`${sessions.length} sessão(ões) encontrada(s). Escolha e conecte.`, true);
      }
    } catch (error) {
      setStatus('Ponte do buffbuff não encontrada em 127.0.0.1:47123. Abra o Matuta.', false);
      log(error.message);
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

  async function connect() {
    const sessionId = sessionEl?.value;
    if (!sessionId) {
      setStatus('Escolha uma sessão antes de conectar.', false);
      return;
    }
    if (!window.BuffbuffCore) {
      setStatus('core.js não carregou; reinstale o plugin.', false);
      return;
    }

    disconnect({ silent: true });
    connectEl.disabled = true;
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
          documentTitle: Asc?.plugin?.info?.editorType || 'documento',
          paragraphs
        })
      });

      state.connected = true;
      state.backoff = 0;
      setStatus(`Conectado à sessão ${sessionId.slice(0, 8)}…`, true);
      log(
        paragraphs
          ? `Conectado. Documento lido: ${paragraphs.length} parágrafo(s).`
          : 'Conectado. Aguardando conseguir ler o documento.'
      );
      renderSession(data?.session);
      startHeartbeat();
      schedulePoll(0);
    } catch (error) {
      state.connected = false;
      setStatus(`Não conectou: ${error.message}`, false);
      log(error.message);
    } finally {
      connectEl.disabled = false;
    }
  }

  function disconnect({ silent = false } = {}) {
    state.connected = false;
    clearTimeout(state.pollTimer);
    clearInterval(state.heartbeatTimer);
    state.pollTimer = null;
    state.heartbeatTimer = null;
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
      if (error.code === 'SESSION_NOT_FOUND' || error.code === 'EDITOR_UNSUPPORTED') {
        setStatus('Sessão encerrada. Reconecte pelo Matuta.', false);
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
  refreshEl?.addEventListener('click', () => loadSessions().catch((error) => log(error.message)));

  loadAppliedIds();

  Asc.plugin.init = () => {
    log('Plugin iniciado.');
    loadSessions().catch((error) => log(error.message));
  };

  Asc.plugin.button = () => {
    disconnect({ silent: true });
  };

  window.addEventListener('beforeunload', () => {
    disconnect({ silent: true });
  });
})();
