// Exemplo de cliente: simula o Matuta criando uma sessão, enfileirando
// operações e sincronizando o estado inteiro do documento. Rode a ponte em
// modo desenvolvimento (`npm start`) em outro terminal antes.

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

    // 1b) Caminho "Matuta": manda o estado desejado do documento e deixa a
    // ponte calcular o diff. No uso real seria o .docx editado em base64.
    // Primeiro como proposta (rascunho): nada vai ao editor aberto.
    const proposed = await api(`/v1/sessions/${sessionId}/propose`, {
      method: 'POST',
      body: JSON.stringify({
        paragraphs: [
          'CONTRATO DE PRESTAÇÃO DE SERVIÇOS',
          'Valor: 9.999',
          'Nova cláusula criada pelo Matuta.'
        ],
        source: 'demo'
      })
    });
    console.log('proposta:', proposed.status, proposed.data);

    // 1c) A pessoa aceitou: libera a proposta para o plugin.
    const committed = await api(`/v1/sessions/${sessionId}/commit`, { method: 'POST' });
    console.log('aceite:', committed.status, committed.data);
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
