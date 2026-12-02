#!/usr/bin/env node
// Sobe a ponte em um processo separado — útil para desenvolver/testar o
// plugin sem abrir o Matuta. Em produção, o Matuta inicia a mesma ponte
// dentro do próprio processo com `startBridge()`.

import { startBridge } from './bridge.js';

const host = process.env.BUFFBUFF_HOST || '127.0.0.1';
const port = Number(process.env.BUFFBUFF_PORT || 47123);

try {
  const bridge = await startBridge({ host, port });
  console.log(`buffbuff ouvindo em ${bridge.url}`);
  console.log(
    'Modo desenvolvimento. No Matuta, a ponte é iniciada com startBridge() — não precisa de npm start.'
  );
  console.log('Plugin do ONLYOFFICE: abra o plugin no editor e escolha a sessão.');

  let closing = false;
  const shutdown = async () => {
    if (closing) return;
    closing = true;
    console.log('\nbuffbuff encerrando.');
    await bridge.close().catch(() => {});
    process.exit(0);
  };

  for (const signal of ['SIGINT', 'SIGTERM']) {
    process.on(signal, shutdown);
  }
} catch (error) {
  if (error.code === 'BRIDGE_PORT_IN_USE') {
    console.error(error.message);
  } else {
    console.error(error);
  }
  process.exitCode = 1;
}
