# Contrato com o Matuta

O buffbuff é uma biblioteca: o Matuta inicia a ponte **no próprio processo**
(main do Electron) e o plugin do ONLYOFFICE aplica as mudanças no documento
aberto. Não há daemon separado nem `npm start` em produção.

## 0. Subir a ponte no main

Instale o buffbuff como dependência local (os dois repositórios são irmãos):

```sh
npm install ../buffbuff
```

Em `src/main/index.js` (CommonJS):

```js
const { startBridge } = require('buffbuff/embed');

let buffbuff = null;
let quitting = false;

app.whenReady().then(async () => {
  // 127.0.0.1:47123. Se a porta estiver ocupada, o erro tem code
  // BRIDGE_PORT_IN_USE; o app pode seguir sem a ponte.
  buffbuff = await startBridge().catch((error) => {
    console.error('[buffbuff]', error.message);
    return null;
  });

  createWindow();
});

app.on('will-quit', (event) => {
  if (!buffbuff || quitting) return;
  event.preventDefault();
  quitting = true;
  buffbuff.close().finally(() => {
    buffbuff = null;
    app.quit();
  });
});
```

O `startBridge()` devolve:

```js
{
  server,      // http.Server
  store,       // SessionStore: criação de sessão + sync direto
  url,         // http://127.0.0.1:47123
  port, host,
  syncDocx(sessionId, bytes, source), // atalho: .docx -> diff
  close()      // encerra o servidor
}
```

O plugin continua usando o HTTP nessa porta; o Matuta pode falar direto com o
`store` e não precisa fazer `fetch`.

## 1. Criar/reaproveitar a sessão

```js
const session = buffbuff.store.create({
  filePath,              // identifica a sessão (idempotente por arquivo+editor)
  editor: 'onlyoffice',
  title: path.basename(filePath) // é o que o plugin usa para casar sozinho
});
```

Chamar de novo para o mesmo `filePath` devolve a mesma sessão. O plugin lê o
`documentTitle` do ONLYOFFICE e casa com `title` ou com o nome do `filePath`;
se houver só uma sessão, conecta nela. Use o basename em `title` para o caso
de haver mais de um documento aberto.

## 2. Depois de editar, sincronizar

### Opção A: mandar o `.docx` (recomendado)

O próprio buffbuff extrai os parágrafos com a mesma regra do plugin. Use o
buffer que o Matuta já gera com JSZip + `draft.xml`:

```js
// dentro do fluxo de editDocument/saveDocument, sem gravar em disco:
const zip = await JSZip.loadAsync(draft.buffer);
zip.file('word/document.xml', draft.xml);
const out = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });

buffbuff.syncDocx(session.id, out, 'matuta');
```

Ou o arquivo salvo:

```js
const bytes = await fs.promises.readFile(filePath);
buffbuff.syncDocx(session.id, bytes, 'matuta');
```

### Opção B: mandar só os parágrafos

```js
buffbuff.store.sync(session.id, {
  paragraphs,           // array de strings, na ordem do documento
  source: 'matuta'
});
```

**Atenção:** o `readDocument` do Matuta percorre todos os `w:p`, incluindo
parágrafos dentro de tabelas e caixas de texto. O ONLYOFFICE enumera só os
parágrafos de corpo. Se mandar `paragraphs` com a lista do Matuta, os índices
podem desalinhar. Por isso a opção A (`.docx`) é a recomendada: o buffbuff
extrai com a mesma definição usada pelo plugin.

### Opção C: HTTP (se preferir não usar o `store` direto)

```js
await fetch(`http://127.0.0.1:${buffbuff.port}/v1/sessions/${session.id}/sync`, {
  method: 'POST',
  headers: { 'content-type': 'application/json' },
  body: JSON.stringify({ contentBase64: out.toString('base64'), source: 'matuta' })
});
```

Aceita `contentBase64`, `paragraphs` ou `filePath`. Se usar `filePath`, grave
num temporário e renomeie (`rename` é atômico), para a ponte nunca ler um
`.docx` pela metade.

## 3. O que acontece depois

1. A ponte guarda o alvo e, se o plugin já reportou o texto atual, gera as
   operações na hora.
2. O plugin busca a edição (polling de ~800 ms), confere o texto e aplica.
3. O plugin confirma com o texto final; a ponte atualiza a base.

Se o plugin ainda não estava conectado, o alvo fica guardado e vira diff
quando o painel conectar. Não precisa reenviar. Se já havia uma sincronização
na mão do plugin, a nova é aplicada logo depois do ack.

## Conflitos

O usuário pode editar o documento entre duas sincronizações. Se isso
acontecer, o plugin aborta com `CONFLICT` (sem tocar no documento) e manda o
texto real. A ponte recalcula o diff contra esse texto e reenfileira
automaticamente (até 2 tentativas). Para o Matuta, o comportamento é
transparente: o estado que ele mandou por último é o que vence.

Se o documento continuar mudando e as tentativas acabarem, a sessão fica com
`sync.attempts` no limite e `pending: 0`; a próxima chamada de sync começa de
novo.

## Quando sincronizar

- Depois de aplicar uma edição no rascunho (para o texto aparecer no editor
  aberto) e/ou depois do salvamento.
- Se o Matuta editar várias vezes em sequência, pode mandar todas: a ponte
  substitui as sincronizações que ainda não foram entregues, então o documento
  converge para o último estado.
- Para mostrar o estado na interface, consulte `GET /v1/sessions/:id` ou
  `buffbuff.store.get(session.id)`:

```json
{
  "session": {
    "status": "pending",
    "pending": 1,
    "document": { "paragraphs": 42, "syncedAt": 1764700000000 },
    "sync": { "target": 43, "attempts": 0 },
    "lastResult": { "ok": true, "code": "OK", "applied": 2 }
  }
}
```

## Erros que o Matuta deve tratar

| HTTP | Código | O que fazer |
|---|---|---|
| `501` | `EDITOR_UNSUPPORTED` | editor sem edição ao vivo: cair no “Salvar como” |
| `409` | `EDITOR_LOCKED` | arquivo bloqueado: “Salvar como” |
| `409` | `BRIDGE_PORT_IN_USE` | outra instância do Matuta/buffbuff está na porta 47123 |
| `422` | `DOCX_INVALID` | o `.docx` enviado não abriu; mostrar erro |
| `404` | `SESSION_NOT_FOUND` | recriar a sessão |
| `400` | `BAD_REQUEST` | payload inválido |

## Ainda não existe

- Autenticação (token por sessão) — qualquer processo local fala com a ponte.
- Casamento automático sessão ↔ documento; hoje o usuário escolhe a sessão no
  painel do plugin.
- Sync de tabelas/cabeçalhos/rodapés e formatação inline dentro do parágrafo.
