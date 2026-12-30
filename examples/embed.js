// Demonstra a ponte embutida (o jeito que o Matuta vai usar).
//
// Em vez de `npm start`, o app inicia a ponte no próprio processo e fala com o
// `store` direto. O plugin continua acessando o HTTP local.

import { startBridge } from '../src/index.js';

const bridge = await startBridge({ port: 0 }); // 0 = porta livre, só para o exemplo

try {
  console.log(`ponte em ${bridge.url}`);
  console.log('sem processo separado: esta é a mesma instância que o app usaria');

  const session = bridge.store.create({
    filePath: '/tmp/contrato.docx',
    editor: 'onlyoffice',
    title: 'contrato.docx'
  });

  const proposed = bridge.store.propose(session.id, {
    paragraphs: [
      'CONTRATO DE PRESTAÇÃO DE SERVIÇOS',
      'Valor: 9.999',
      'Nova cláusula criada pelo Matuta.'
    ],
    source: 'example'
  });

  console.log('sessão:', session.id);
  console.log('proposta guardada (nada aplicado):', proposed.reason, proposed.session.sync);

  // Só no aceite a proposta vira edição de verdade.
  const committed = bridge.store.commit(session.id);
  console.log('aceite enfileirado:', committed.queued, committed.reason || '');
} finally {
  await bridge.close();
  console.log('ponte encerrada');
}
