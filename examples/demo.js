// Exemplo de cliente: simula o Matuta criando uma sessão e enfileirando
// edições. Rode o daemon em outro terminal (`npm start`) antes.

const BASE = process.env.BUFFBUFF_URL || 'http://127.0.0.1:47123';

async function api(path, options = {}) {
  const response = await fetch(`${BASE}${path}`, {
    headers: { 'content-type': 'application/json', ...(options.headers || {}) },
    ...options
  });
  const data = await response.json().catch(() => null);
  return { status: response.status, data };
}

try {
  const health = await api('/health');
  console.log('health:', health.status, health.data);

  // 1) ONLYOFFICE: sessão ao vivo.
  const created = await api('/v1/sessions', {
    method: 'POST',
    body: JSON.stringify({
      filePath: '/tmp/contrato.docx',
      editor: 'onlyoffice',
      title: 'contrato.docx'
    })
  });
  console.log('sessão:', created.status, created.data);
  const sessionId = created.data?.session?.id;

  if (sessionId) {
    const queued = await api(`/v1/sessions/${sessionId}/edits`, {
      method: 'POST',
      body: JSON.stringify({
        operations: [
          { op: 'replace', find: '1.500', replace: '9.999' },
          { op: 'append', text: 'Parágrafo criado pelo buffbuff.' }
        ]
      })
    });
    console.log('edição enfileirada:', queued.status, queued.data);
  }

  // 2) Word: o caso de exceção. O cliente deve cair no fallback "salvar cópia".
  const unsupported = await api('/v1/sessions', {
    method: 'POST',
    body: JSON.stringify({ filePath: '/tmp/contrato.docx', editor: 'word' })
  });
  console.log('word (esperado 501):', unsupported.status, unsupported.data);
} catch (error) {
  console.error('Não consegui falar com o buffbuff. Rode `npm start` antes.');
  console.error(error.message);
  process.exitCode = 1;
}
