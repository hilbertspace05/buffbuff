#!/usr/bin/env node
// Sobe o daemon local do buffbuff.

import { createServer } from './server.js';

const host = process.env.BUFFBUFF_HOST || '127.0.0.1';
const port = Number(process.env.BUFFBUFF_PORT || 47123);
const server = createServer();

server.on('error', (error) => {
  if (error.code === 'EADDRINUSE') {
    console.error(`A porta ${port} já está em uso. Feche o outro buffbuff ou use BUFFBUFF_PORT.`);
  } else {
    console.error(error);
  }
  process.exitCode = 1;
});

server.listen(port, host, () => {
  console.log(`buffbuff ouvindo em http://${host}:${port}`);
  console.log('Plugin do ONLYOFFICE: abra o plugin no editor e escolha a sessão.');
});

for (const signal of ['SIGINT', 'SIGTERM']) {
  process.on(signal, () => {
    console.log('\nbuffbuff encerrando.');
    server.close(() => process.exit(0));
  });
}
