// Sessões, fila de edições e sincronização de texto.
//
// Uma sessão representa "o documento X está aberto no editor Y". O cliente
// (Matuta) pode:
//
//   - enfileirar operações prontas (`queueEdit`); ou
//   - mandar o estado desejado do documento (`sync`), que o daemon transforma
//     em operações comparando com o último texto que o plugin reportou.
//
// O daemon guarda `paragraphs` (o que o plugin viu por último) e `syncTarget`
// (o estado que o cliente quer). Se o plugin ainda não conectou, o alvo fica
// guardado e a primeira leitura do documento dispara o diff — assim o cliente
// pode editar antes de abrir o painel do plugin.
//
// Nem todo alvo pode ir para o editor na hora: o Matuta mantém as edições num
// rascunho até a pessoa aprovar. Por isso existe `propose` (guarda o alvo como
// proposta, sem entregar nada) e `commit`/`discard` (aceite/recusa). O `sync`
// continua sendo o caminho imediato, para quando a decisão já foi tomada.

import { randomUUID } from 'node:crypto';
import { BadRequestError, SessionNotFoundError } from './errors.js';
import { getEditor } from './adapters.js';
import { diffParagraphs } from './diff.js';
import { normalizeOperations, normalizeReplacements } from './operations.js';
import { normalizeParagraphs, sameParagraphs } from './text.js';

// Se o plugin pegou uma edição e não confirmou (travou, fechou), ela volta a
// ser entregue depois deste tempo.
const REDELIVERY_MS = 30_000;

const MAX_PARAGRAPHS = 50_000;
const MAX_PARAGRAPH_LENGTH = 200_000;

function isParagraphArray(value) {
  return Array.isArray(value) && value.every((paragraph) => typeof paragraph === 'string');
}

function assertParagraphs(paragraphs) {
  if (!isParagraphArray(paragraphs)) {
    throw new BadRequestError('"paragraphs" deve ser um array de textos.');
  }
  if (paragraphs.length > MAX_PARAGRAPHS) {
    throw new BadRequestError('Parágrafos demais em um único documento.');
  }
  if (paragraphs.some((paragraph) => paragraph.length > MAX_PARAGRAPH_LENGTH)) {
    throw new BadRequestError('Um dos parágrafos é grande demais.');
  }
}

export class SessionStore {
  constructor({ now = () => Date.now(), maxSyncRetries = 2 } = {}) {
    this.now = now;
    this.maxSyncRetries = maxSyncRetries;
    this.sessions = new Map();
  }

  getOrThrow(id) {
    const session = this.sessions.get(id);
    if (!session) throw new SessionNotFoundError(id);
    return session;
  }

  view(session) {
    return {
      id: session.id,
      filePath: session.filePath,
      editor: session.editor,
      title: session.title,
      status: session.status,
      pending: session.queue.length,
      createdAt: session.createdAt,
      updatedAt: session.updatedAt,
      plugin: session.plugin
        ? {
            connectedAt: session.plugin.connectedAt,
            lastSeenAt: session.plugin.lastSeenAt,
            documentTitle: session.plugin.documentTitle,
            documentUrl: session.plugin.documentUrl
          }
        : null,
      document: {
        paragraphs: session.paragraphs ? session.paragraphs.length : null,
        syncedAt: session.paragraphsAt
      },
      sync: session.syncTarget
        ? {
            target: session.syncTarget.length,
            requestedAt: session.syncAt,
            source: session.syncSource,
            attempts: session.syncAttempts,
            staged: session.syncApproved === false,
            replacements: session.syncReplacements.length,
            skipped: session.syncSkipped,
            mode: session.syncMode
          }
        : null,
      applied: session.applied.length,
      lastResult: session.lastResult
    };
  }

  list() {
    return [...this.sessions.values()].map((session) => this.view(session));
  }

  create({ filePath, editor = 'onlyoffice', title = '' } = {}) {
    if (!filePath || typeof filePath !== 'string') {
      throw new BadRequestError('Informe "filePath" com o caminho do documento.');
    }
    const info = getEditor(editor);
    const existing = [...this.sessions.values()].find(
      (session) => session.filePath === filePath && session.editor === info.id
    );
    if (existing) {
      existing.updatedAt = this.now();
      if (title) existing.title = String(title);
      return this.view(existing);
    }

    const session = {
      id: randomUUID(),
      filePath,
      editor: info.id,
      title: String(title || filePath),
      status: 'waiting',
      createdAt: this.now(),
      updatedAt: this.now(),
      plugin: null,
      queue: [],
      applied: [],
      lastResult: null,
      // Estado do documento segundo o plugin (texto por parágrafo).
      paragraphs: null,
      paragraphsAt: null,
      // Estado desejado pelo cliente, aguardando o diff/plugin.
      syncTarget: null,
      syncAt: null,
      syncSource: null,
      syncAttempts: 0,
      // `false` = alvo é só uma proposta e não pode ir ao editor ainda.
      syncApproved: true,
      // Substituições para o que não aparece como parágrafo no editor
      // (caixa de texto): aplicadas junto com o diff, via SearchAndReplace.
      syncReplacements: [],
      // Mudanças fora do escopo que nem a substituição conseguiu cobrir.
      syncSkipped: 0,
      // 'full' = plugin enumera corpo + tabela; 'body-only' = plugin antigo.
      syncMode: 'full',
      // Lista só do corpo, para reconhecer o plugin antigo no connect.
      syncBody: null
    };
    this.sessions.set(session.id, session);
    return this.view(session);
  }

  get(id) {
    return this.view(this.getOrThrow(id));
  }

  registerPlugin(id, { documentTitle = '', documentUrl = '', paragraphs } = {}) {
    const session = this.getOrThrow(id);
    const now = this.now();
    session.plugin = {
      connectedAt: session.plugin?.connectedAt || now,
      lastSeenAt: now,
      documentTitle: String(documentTitle || ''),
      documentUrl: String(documentUrl || '')
    };

    if (isParagraphArray(paragraphs)) {
      this.setBaseline(session, paragraphs, now);
      session.syncAttempts = 0;
      // O diff pendente foi calculado contra a base antiga; refaz com a nova.
      this.dropUndeliveredSync(session);
    }

    this.reconcileSync(session, now, { countAttempt: false });
    this.refreshStatus(session, now);
    return this.view(session);
  }

  heartbeat(id, { paragraphs } = {}) {
    const session = this.getOrThrow(id);
    const now = this.now();
    if (session.plugin) session.plugin.lastSeenAt = now;

    // O plugin manda o texto no heartbeat só quando ainda não conseguiu lê-lo
    // no connect. Isso destrava sessões criadas antes do documento carregar.
    if (isParagraphArray(paragraphs)) {
      this.setBaseline(session, paragraphs, now);
      session.syncAttempts = 0;
      this.dropUndeliveredSync(session);
      this.reconcileSync(session, now, { countAttempt: false });
    }

    this.refreshStatus(session, now);
    return this.view(session);
  }

  // O plugin reporta o texto atual (após aplicar ou quando o usuário pedir).
  reportState(id, paragraphs) {
    assertParagraphs(paragraphs);
    const session = this.getOrThrow(id);
    const now = this.now();
    this.setBaseline(session, paragraphs, now);
    session.syncAttempts = 0;
    this.dropUndeliveredSync(session);
    const retried = this.reconcileSync(session, now, { countAttempt: false });
    this.refreshStatus(session, now);
    return { session: this.view(session), retried };
  }

  queueEdit(id, operations) {
    const normalized = normalizeOperations(operations);
    const session = this.getOrThrow(id);
    const edit = this.pushEdit(session, normalized, { kind: 'operations' }, this.now());
    return {
      session: this.view(session),
      edit: this.publicEdit(edit)
    };
  }

  // Recebe o estado desejado (normalmente vindo de um .docx editado pelo
  // Matuta) e transforma em operações contra o último texto conhecido. Só use
  // quando a edição já foi aceita: o alvo vai para o editor na hora.
  // `replacements` cobre o texto que o editor não expõe como parágrafo.
  sync(id, { paragraphs, body = null, source = 'client', replacements = [], skipped = 0, mode = 'full' } = {}) {
    assertParagraphs(paragraphs);
    const session = this.getOrThrow(id);
    const now = this.now();

    this.setSyncTarget(session, paragraphs, now, { source, approved: true, replacements, skipped, mode, body });

    const edit = session.paragraphs ? this.queueSyncEdit(session, now, 0) : null;
    this.refreshStatus(session, now);

    return this.syncOutcome(session, edit);
  }

  // Guarda o estado desejado como proposta. Nada é enfileirado nem entregue ao
  // editor enquanto o cliente não chamar `commit` — é o caminho para edições
  // que ainda estão em rascunho e podem ser descartadas.
  propose(id, { paragraphs, body = null, source = 'client', replacements = [], skipped = 0, mode = 'full' } = {}) {
    assertParagraphs(paragraphs);
    const session = this.getOrThrow(id);
    const now = this.now();

    this.setSyncTarget(session, paragraphs, now, { source, approved: false, replacements, skipped, mode, body });
    this.refreshStatus(session, now);

    const changed = Boolean(session.syncTarget);
    return {
      session: this.view(session),
      queued: false,
      changed,
      reason: changed ? 'staged' : 'no-changes',
      fallback: this.fallbackInfo(session),
      edit: null
    };
  }

  // O que vai por fora dos parágrafos: substituições na fila e mudanças que
  // nem a substituição consegue representar.
  fallbackInfo(session) {
    return {
      replacements: session.syncReplacements.length,
      skipped: session.syncSkipped,
      mode: session.syncMode
    };
  }

  // Aceite da proposta: agora sim o alvo pode virar operações e ir ao editor.
  commit(id) {
    const session = this.getOrThrow(id);
    const now = this.now();

    if (!session.syncTarget) {
      this.refreshStatus(session, now);
      return {
        session: this.view(session),
        queued: false,
        changed: false,
        reason: 'no-proposal',
        edit: null
      };
    }

    session.syncApproved = true;
    session.syncAttempts = 0;
    const edit = this.reconcileSync(session, now, { countAttempt: false });
    this.refreshStatus(session, now);

    return this.syncOutcome(session, edit);
  }

  // Recusa da proposta: o alvo é esquecido sem tocar no documento aberto.
  discard(id) {
    const session = this.getOrThrow(id);
    const now = this.now();
    const had = Boolean(session.syncTarget);

    // Só dá para retirar o que ainda não foi entregue; uma edição que já está
    // no editor não tem como ser desfeita por aqui.
    this.dropUndeliveredSync(session);
    this.clearSync(session);
    this.refreshStatus(session, now);

    return {
      session: this.view(session),
      discarded: had,
      changed: false,
      reason: had ? null : 'no-proposal',
      edit: null
    };
  }

  // Esquece só o que ainda é proposta. Serve para quando o cliente abandona o
  // rascunho (troca de conversa): uma edição já aceita continua na fila, para
  // o documento aberto não ficar defasado.
  discardStaged(id) {
    const session = this.getOrThrow(id);
    if (session.syncApproved !== false) return null;
    return this.discard(id);
  }

  setSyncTarget(session, paragraphs, now, { source, approved, replacements = [], skipped = 0, mode = 'full', body = null }) {
    // Um documento vazio no ONLYOFFICE ainda tem um parágrafo vazio. Sem isso
    // o alvo `[]` nunca bateria com o texto real (`[""]`) e ficaria tentando.
    session.syncTarget = normalizeParagraphs(paragraphs.length ? paragraphs : ['']);
    // Alternativa só de corpo, caso o plugin que conectar seja antigo.
    const bodyList = Array.isArray(body) ? body : paragraphs;
    session.syncBody = normalizeParagraphs(bodyList.length ? bodyList : ['']);
    session.syncAt = now;
    session.syncSource = String(source || 'client');
    session.syncAttempts = 0;
    session.syncApproved = Boolean(approved);
    session.syncReplacements = normalizeReplacements(replacements);
    session.syncSkipped = Math.max(0, Number(skipped) || 0);
    session.syncMode = mode === 'body-only' ? 'body-only' : 'full';
    session.updatedAt = now;

    // Um alvo mais novo substitui sincronizações que ainda não foram
    // entregues. As já entregues terminam antes para não aplicar estado velho.
    this.dropUndeliveredSync(session);
  }

  syncOutcome(session, edit) {
    let reason = null;
    if (!edit) {
      if (!session.paragraphs) reason = 'waiting-for-plugin';
      else if (session.queue.some((candidate) => candidate.kind === 'sync')) {
        reason = 'delivery-in-progress';
      } else {
        reason = 'no-changes';
      }
    }

    return {
      session: this.view(session),
      queued: Boolean(edit),
      changed: Boolean(session.syncTarget),
      reason,
      // O que vai por fora dos parágrafos: quantas substituições seguem na
      // fila e quantas mudanças ficaram impossíveis de representar.
      fallback: this.fallbackInfo(session),
      edit: edit ? this.publicEdit(edit) : null
    };
  }

  // Entrega a edição mais antiga que ainda não foi confirmada. Reentrega depois
  // de REDELIVERY_MS para cobrir plugin que travou no meio do caminho.
  nextEdit(id) {
    const session = this.getOrThrow(id);
    const now = this.now();
    const edit = session.queue.find(
      (candidate) => !candidate.deliveredAt || now - candidate.deliveredAt > REDELIVERY_MS
    );
    if (!edit) return null;
    const redelivery = Boolean(edit.deliveredAt);
    edit.deliveredAt = now;
    session.status = 'delivering';
    session.updatedAt = now;
    return {
      id: edit.id,
      kind: edit.kind,
      operations: edit.operations,
      baseCount: edit.baseCount,
      queuedAt: edit.queuedAt,
      deliveredAt: edit.deliveredAt,
      redelivery
    };
  }

  ack(id, editId, { ok = true, error = null, result = null } = {}) {
    const session = this.getOrThrow(id);
    const index = session.queue.findIndex((edit) => edit.id === editId);

    // O ack pode chegar atrasado (o plugin aplicou, a resposta se perdeu e a
    // edição foi reentregue). Nesse caso não é erro: só confirma de novo.
    if (index < 0) {
      if (session.applied.some((edit) => edit.id === editId)) {
        return { session: this.view(session), alreadyApplied: true, retried: false };
      }
      throw new BadRequestError('Edição não encontrada na fila.', { editId });
    }

    const [edit] = session.queue.splice(index, 1);
    const now = this.now();
    const payload = result && typeof result === 'object' && !Array.isArray(result) ? result : null;

    if (payload && isParagraphArray(payload.paragraphs)) {
      this.setBaseline(session, payload.paragraphs, now);
    }

    session.applied.push({
      id: edit.id,
      ok: Boolean(ok),
      error: error ? String(error) : null,
      code: payload?.code || null,
      applied: Number.isInteger(payload?.applied) ? payload.applied : null,
      appliedAt: now
    });
    if (session.applied.length > 100) session.applied.shift();

    session.lastResult = {
      editId: edit.id,
      ok: Boolean(ok),
      code: payload?.code || null,
      error: error ? String(error) : null,
      applied: Number.isInteger(payload?.applied) ? payload.applied : null,
      at: now
    };

    let retried = false;
    if (edit.kind === 'sync' && (ok || payload?.code === 'CONFLICT')) {
      if (ok) {
        // As substituições foram entregues junto com esta edição; não repita no
        // próximo recálculo (o documento aberto não tem como confirmá-las).
        session.syncReplacements = [];
      }
      if (ok && !(payload && isParagraphArray(payload.paragraphs))) {
        // Aplicou, mas não reportou o texto final. Sem ele não há como
        // recalcular; se o alvo é o mesmo, considera a sincronização feita.
        if (sameParagraphs(session.syncTarget, edit.target)) this.clearSync(session);
      } else {
        retried = this.reconcileSync(session, now);
      }
    } else if (edit.kind !== 'sync' && session.syncTarget && session.paragraphs) {
      // Uma edição avulsa trouxe o texto atual (plugin que ainda não tinha
      // base, por exemplo): agora dá para destravar o alvo pendente.
      retried = this.reconcileSync(session, now, { countAttempt: false });
    }

    this.refreshStatus(session, now);
    return { session: this.view(session), alreadyApplied: false, retried };
  }

  // Recalcula o diff entre o estado real e o alvo pendente. Usado quando o
  // plugin conecta, reporta estado ou detecta conflito.
  reconcileSync(session, now, { countAttempt = true } = {}) {
    if (!session.syncTarget || !session.paragraphs) return false;
    // Proposta ainda não aceita: o editor não pode receber nada.
    if (session.syncApproved === false) return false;

    // O plugin conectou e a contagem casa com a lista só do corpo, não com a
    // que inclui tabelas: é um plugin antigo. Usa a lista que ele entende.
    if (
      Array.isArray(session.syncBody) &&
      session.syncMode === 'full' &&
      session.paragraphs.length === session.syncBody.length &&
      session.paragraphs.length !== session.syncTarget.length
    ) {
      session.syncTarget = session.syncBody.slice();
      session.syncMode = 'body-only';
    }

    // Só é "nada a fazer" quando o texto bate e não há substituição pendente:
    // as substituições vivem fora da lista de parágrafos.
    if (!session.syncReplacements.length && sameParagraphs(session.paragraphs, session.syncTarget)) {
      this.clearSync(session);
      return false;
    }

    if (session.queue.some((edit) => edit.kind === 'sync')) return false;

    if (countAttempt) {
      if (session.syncAttempts >= this.maxSyncRetries) return false;
      session.syncAttempts += 1;
    }

    const edit = this.queueSyncEdit(session, now, session.syncAttempts);
    return Boolean(edit);
  }

  // Remove sincronizações que ainda não foram entregues. As que já estão no
  // plugin terminam antes, para não aplicar um estado que já ficou velho.
  dropUndeliveredSync(session) {
    session.queue = session.queue.filter((edit) => edit.kind !== 'sync' || edit.deliveredAt);
  }

  queueSyncEdit(session, now, attempt) {
    if (!session.syncTarget || !session.paragraphs) return null;
    if (session.syncApproved === false) return null;
    if (session.queue.some((edit) => edit.kind === 'sync')) return null;

    const operations = diffParagraphs(session.paragraphs, session.syncTarget);
    // Depois do diff por índice, as substituições alcançam o que não está na
    // lista do editor (caixa de texto/forma).
    if (session.syncReplacements.length) operations.push(...session.syncReplacements);
    if (!operations.length) {
      this.clearSync(session);
      return null;
    }

    return this.pushEdit(
      session,
      operations,
      {
        kind: 'sync',
        target: session.syncTarget.slice(),
        baseCount: session.paragraphs.length,
        attempt
      },
      now
    );
  }

  pushEdit(session, operations, meta, now) {
    const edit = {
      id: randomUUID(),
      kind: meta.kind || 'operations',
      operations,
      target: meta.target || null,
      baseCount: meta.baseCount ?? null,
      attempt: meta.attempt || 0,
      queuedAt: now,
      deliveredAt: null
    };
    session.queue.push(edit);
    session.updatedAt = now;
    this.refreshStatus(session, now);
    return edit;
  }

  publicEdit(edit) {
    return {
      id: edit.id,
      kind: edit.kind,
      operations: edit.operations,
      baseCount: edit.baseCount,
      queuedAt: edit.queuedAt
    };
  }

  setBaseline(session, paragraphs, now) {
    session.paragraphs = normalizeParagraphs(paragraphs);
    session.paragraphsAt = now;
    session.updatedAt = now;
  }

  clearSync(session) {
    session.syncTarget = null;
    session.syncAt = null;
    session.syncSource = null;
    session.syncAttempts = 0;
    session.syncApproved = true;
    session.syncReplacements = [];
    session.syncSkipped = 0;
    session.syncMode = 'full';
    session.syncBody = null;
  }

  refreshStatus(session, now) {
    if (session.queue.some((edit) => edit.deliveredAt)) {
      session.status = 'delivering';
    } else if (session.queue.length) {
      session.status = session.plugin ? 'pending' : 'waiting';
    } else {
      session.status = session.plugin ? 'connected' : 'waiting';
    }
    session.updatedAt = now;
  }
}
