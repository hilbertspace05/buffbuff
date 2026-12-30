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
  syncDocx(sessionId, bytes, source),    // aceite: .docx -> diff -> editor
  proposeDocx(sessionId, bytes, source), // rascunho: guarda sem aplicar
  commit(sessionId),                     // aceite da proposta
  discard(sessionId),                    // recusa: esquece a proposta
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

## 2. Editar o rascunho: propor, aceitar ou descartar

O Matuta não grava nem aplica uma edição no documento aberto enquanto a pessoa
não aprova. Por isso a ponte separa **proposta** de **aceite**:

- `propose` guarda o estado desejado, mas **não entrega nada ao editor**;
- `commit` libera a proposta (o diff vai para o plugin);
- `discard` esquece a proposta sem tocar no documento.

`sync` continua existindo para o caso em que a decisão já foi tomada (o aceite):
é o caminho imediato.

### Opção A: mandar o `.docx` (recomendado)

O próprio buffbuff extrai os parágrafos com a mesma regra do plugin. Use o
buffer que o Matuta já gera com JSZip + `draft.xml`:

```js
// no editDocument, com o rascunho ainda não aprovado, sem gravar em disco:
const zip = await JSZip.loadAsync(draft.buffer);
zip.file('word/document.xml', draft.xml);
const out = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });

buffbuff.proposeDocx(session.id, out, 'matuta'); // guarda, não aplica

// no saveDocument (a pessoa clicou em Salvar):
buffbuff.syncDocx(session.id, out, 'matuta');   // aceite: aplica na hora
// ou, se o alvo já foi proposto e não há bytes novos:
buffbuff.commit(session.id);

// no discardDocument:
buffbuff.discard(session.id);
```

Ou o arquivo salvo:

```js
const bytes = await fs.promises.readFile(filePath);
buffbuff.syncDocx(session.id, bytes, 'matuta');
```

### Opção B: mandar só os parágrafos

```js
buffbuff.store.propose(session.id, {
  paragraphs,           // array de strings, na ordem do documento
  source: 'matuta'
});
```

**Atenção:** o `readDocument` do Matuta percorre todos os `w:p`, incluindo
caixas de texto. O ONLYOFFICE enumera corpo e células de tabela, na mesma ordem
do leitor da ponte, mas não o texto dentro de formas. Se mandar `paragraphs`
com a lista do Matuta, os índices podem desalinhar. Por isso a opção A
(`.docx`) é a recomendada: o buffbuff extrai com a mesma definição usada pelo
plugin e manda as caixas de texto como `replacements` (plano B).

### Opção C: HTTP (se preferir não usar o `store` direto)

```js
const base = `http://127.0.0.1:${buffbuff.port}/v1/sessions/${session.id}`;
const body = JSON.stringify({ contentBase64: out.toString('base64'), source: 'matuta' });

await fetch(`${base}/propose`, { method: 'POST', headers: { 'content-type': 'application/json' }, body });
await fetch(`${base}/commit`, { method: 'POST' });    // aceite
await fetch(`${base}/discard`, { method: 'POST' });   // recusa
```

`propose` e `sync` aceitam `contentBase64`, `paragraphs` ou `filePath`. Se usar
`filePath`, grave num temporário e renomeie (`rename` é atômico), para a ponte
nunca ler um `.docx` pela metade.

## 3. O que acontece depois

1. No rascunho, `propose` só guarda o alvo; o plugin não recebe nada.
2. No aceite (`sync`/`commit`), a ponte transforma o alvo em operações e
   enfileira.
3. O plugin busca a edição (polling de ~800 ms), confere o texto e aplica.
4. O plugin confirma com o texto final; a ponte atualiza a base.

Se o plugin ainda não estava conectado, o alvo fica guardado e vira diff
quando o painel conectar. Não precisa reenviar. Se já havia uma sincronização
na mão do plugin, a nova é aplicada logo depois do ack.

Uma proposta nova substitui a anterior. `discard` só consegue retirar o que
ainda não foi entregue: depois que o plugin aplicou, não há como desfazer pelo
buffbuff. Ao abandonar o rascunho sem decidir (troca de conversa), use
`discardStaged`: ele esquece só propostas não aceitas e deixa uma sincronização
já aceita terminar.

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

- `propose` a cada edição no rascunho (o documento aberto continua intocado).
- `sync`/`commit` quando a pessoa aceitar (Salvar). Só aí o texto aparece no
  editor aberto.
- `discard` quando a pessoa recusar: a proposta é esquecida e nada é aplicado.
- Se o Matuta editar várias vezes em sequência, pode propor todas: a ponte
  substitui as propostas e as sincronizações ainda não entregues, então o
  documento converge para o último estado aceito.
- Para mostrar o estado na interface, consulte `GET /v1/sessions/:id` ou
  `buffbuff.store.get(session.id)`:

```json
{
  "session": {
    "status": "pending",
    "pending": 1,
    "document": { "paragraphs": 42, "syncedAt": 1764700000000 },
    "sync": { "target": 43, "attempts": 0, "staged": true },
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
- Cabeçalhos, rodapés e notas no sync; formatação inline dentro do parágrafo.
  (Tabelas já entram pelo diff por parágrafo; caixa de texto/forma vai pelo
  plano B de substituição.)
