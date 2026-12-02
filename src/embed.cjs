'use strict';

// Atalho para o main do Electron (CommonJS):
//
//   const { startBridge } = require('buffbuff/embed');
//
// O pacote é ESM; este arquivo faz a ponte com import() dinâmico para o main
// do Matuta não precisar virar módulo ESM só por causa do buffbuff.

exports.startBridge = async function startBridge(options) {
  const module = await import('./index.js');
  return module.startBridge(options);
};
