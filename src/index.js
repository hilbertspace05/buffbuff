// Entrada da biblioteca. O Matuta importa daqui (ou de `buffbuff/embed` se o
// main for CommonJS).

export { startBridge, DEFAULT_HOST, DEFAULT_PORT } from './bridge.js';
export { createServer } from './server.js';
export { SessionStore } from './sessions.js';
export { readDocxParagraphs } from './docx.js';
export { diffParagraphs } from './diff.js';
export { VERSION } from './version.js';
