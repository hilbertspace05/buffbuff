// Sessões e fila de edições em memória.
//
// Uma sessão representa "o documento X está aberto no editor Y". O cliente
// (Matuta ou qualquer outro) enfileira operações; o plugin busca, aplica e
// confirma. Enquanto o plugin não aparece, as edições ficam na fila.

import { randomUUID } from 'node:crypto';
import { BadRequestError, SessionNotFoundError } from './errors.js';
import { getEditor } from './adapters.js';

// Se o plugin pegou uma edição e não confirmou (travou, fechou), ela volta a
// ser entregue depois deste tempo.
const REDELIVERY_MS = 30_000;

export class SessionStore {
  constructor({ now = () => Date.now() } = {}) {
    this.now = now;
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
      applied: session.applied.length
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
      applied: []
    };
    this.sessions.set(session.id, session);
    return this.view(session);
  }

  get(id) {
    return this.view(this.getOrThrow(id));
  }

  registerPlugin(id, { documentTitle = '', documentUrl = '' } = {}) {
    const session = this.getOrThrow(id);
    const now = this.now();
    session.plugin = {
      connectedAt: session.plugin?.connectedAt || now,
      lastSeenAt: now,
      documentTitle: String(documentTitle || ''),
      documentUrl: String(documentUrl || '')
    };
    session.status = session.queue.length ? 'pending' : 'connected';
    session.updatedAt = now;
    return this.view(session);
  }

  heartbeat(id) {
    const session = this.getOrThrow(id);
    if (session.plugin) session.plugin.lastSeenAt = this.now();
    return this.view(session);
  }

  queueEdit(id, operations) {
    if (!Array.isArray(operations) || !operations.length) {
      throw new BadRequestError('Envie "operations" com pelo menos uma operação.');
    }
    const session = this.getOrThrow(id);
    const edit = {
      id: randomUUID(),
      operations,
      queuedAt: this.now(),
      deliveredAt: null
    };
    session.queue.push(edit);
    session.status = session.plugin ? 'pending' : 'waiting';
    session.updatedAt = this.now();
    return {
      session: this.view(session),
      edit: { id: edit.id, operations: edit.operations, queuedAt: edit.queuedAt }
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
      operations: edit.operations,
      queuedAt: edit.queuedAt,
      deliveredAt: edit.deliveredAt,
      redelivery
    };
  }

  ack(id, editId, { ok = true, error = null } = {}) {
    const session = this.getOrThrow(id);
    const index = session.queue.findIndex((edit) => edit.id === editId);
    if (index < 0) throw new BadRequestError('Edição não encontrada na fila.', { editId });
    const [edit] = session.queue.splice(index, 1);
    session.applied.push({
      id: edit.id,
      ok: Boolean(ok),
      error: error ? String(error) : null,
      appliedAt: this.now()
    });
    if (session.applied.length > 100) session.applied.shift();
    session.status = session.queue.length ? 'pending' : session.plugin ? 'connected' : 'waiting';
    session.updatedAt = this.now();
    return this.view(session);
  }
}
