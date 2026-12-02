// Erros de domínio do buffbuff. Cada um carrega um `code` estável para o
// cliente decidir o fallback e um `status` HTTP.

export class BuffbuffError extends Error {
  constructor(message, { code = 'BUFFBUFF_ERROR', status = 500, details = {} } = {}) {
    super(message);
    this.name = this.constructor.name;
    this.code = code;
    this.status = status;
    this.details = details;
  }

  toJSON() {
    return {
      error: {
        code: this.code,
        message: this.message,
        ...this.details
      }
    };
  }
}

// O editor não expõe uma API de edição ao vivo. O cliente deve usar o
// fallback (normalmente salvar uma cópia em outro arquivo).
export class EditorUnsupportedError extends BuffbuffError {
  constructor(editor, { fallback = 'save-copy' } = {}) {
    super(`O editor "${editor}" não expõe uma API de edição ao vivo.`, {
      code: 'EDITOR_UNSUPPORTED',
      status: 501,
      details: { editor, fallback }
    });
  }
}

// O arquivo está aberto e bloqueado no sistema de arquivos. Mesmo que o
// editor fosse compatível, gravar no disco agora seria perdido no próximo
// salvamento dele.
export class EditorLockedError extends BuffbuffError {
  constructor(filePath, { fallback = 'save-copy' } = {}) {
    super('O arquivo está aberto no editor. Use o fallback para não perder a edição.', {
      code: 'EDITOR_LOCKED',
      status: 409,
      details: { filePath, fallback }
    });
  }
}

// A sessão existe, mas o plugin do ONLYOFFICE ainda não se registrou (ou caiu).
export class PluginNotConnectedError extends BuffbuffError {
  constructor(sessionId) {
    super('O plugin do ONLYOFFICE não está conectado a esta sessão.', {
      code: 'PLUGIN_NOT_CONNECTED',
      status: 409,
      details: { sessionId }
    });
  }
}

export class SessionNotFoundError extends BuffbuffError {
  constructor(sessionId) {
    super(`Sessão "${sessionId}" não encontrada.`, {
      code: 'SESSION_NOT_FOUND',
      status: 404,
      details: { sessionId }
    });
  }
}

export class BadRequestError extends BuffbuffError {
  constructor(message, details = {}) {
    super(message, { code: 'BAD_REQUEST', status: 400, details });
  }
}

// A ponte embutida não conseguiu abrir a porta (outro Matuta/buffbuff já está
// rodando, ou a porta 47123 está ocupada).
export class BridgePortInUseError extends BuffbuffError {
  constructor(host, port) {
    super(
      `A porta ${port} em ${host} já está em uso. Feche o outro Matuta/buffbuff ou use outra porta.`,
      {
        code: 'BRIDGE_PORT_IN_USE',
        status: 409,
        details: { host, port }
      }
    );
  }
}

// O cliente mandou um arquivo que não é um .docx legível (zip quebrado, sem
// word/document.xml, zip64, etc.). O fallback do cliente é mandar o texto.
export class InvalidDocxError extends BuffbuffError {
  constructor(message = 'O arquivo enviado não é um .docx válido.') {
    super(message, { code: 'DOCX_INVALID', status: 422 });
  }
}
