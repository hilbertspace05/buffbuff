# Arquitetura

## O problema central

Um `.docx` aberto no Word, ONLYOFFICE ou LibreOffice está bloqueado no sistema
de arquivos **e** carregado na memória do editor. Não existe um “buffer de
arquivo” genérico que permita a outro processo alterar o documento aberto:

- gravar no arquivo falha com `EBUSY`/`EPERM`;
- mesmo contornando o lock, o editor não recarrega o conteúdo;
- no próximo salvamento, o editor sobrescreve a alteração externa.

A edição só é segura se o **próprio editor** aplicá-la. É isso que o buffbuff
faz no ONLYOFFICE.

## Componentes

### 1. Ponte embutida (`src/bridge.js`)

Roda **dentro do processo do Matuta** (main do Electron), sem dependências, e
escuta em `127.0.0.1:47123` enquanto o app estiver aberto. Não é um daemon
separado, não é serviço do sistema e não precisa de `npm start`; o CLI em
`src/cli.js` é só uma conveniência de desenvolvimento.

- Mantém **sessões**: `documento X aberto no editor Y`.
- Mantém uma **fila de edições** por sessão.
- Mantém o **texto de referência** do documento (o último estado que o plugin
  reportou) e o **alvo** pedido pelo cliente (`syncTarget`), que pode estar
  *proposto* (não entregue) ou *aceito*.
- Sabe ler `.docx` (`docx.js`, zip + `word/document.xml`) e transformar
  diferenças em operações (`diff.js`).
- Expõe uma API HTTP para o plugin e uma API direta (`bridge.store`) para o
  Matuta.
- **Não escreve em `.docx`.**

### 2. Plugin do ONLYOFFICE (`plugin/`)

Roda dentro do editor. Faz três coisas:

1. Lê o texto atual dos parágrafos e registra a sessão na ponte.
2. Faz polling da fila e aplica cada edição com **um único**
   `Asc.plugin.callCommand`, usando a Office API:
   - `setParagraph` → `ApiParagraph.SetText`;
   - `insertParagraph` → cópia do parágrafo âncora + `ApiDocument.AddElement`;
   - `deleteParagraph` → `ApiParagraph.Delete`;
   - `append` → `ApiDocument.Push`;
   - `replace` → `ApiDocument.SearchAndReplace`.
3. Confirma o resultado (`ack`) com o texto final, que vira a nova base.

O núcleo que roda no contexto do editor fica em `plugin/core.js` e é
autossuficiente (o `callCommand` serializa a função; ela não enxerga o resto do
plugin). O mesmo arquivo é testado em Node com um `Api` falso.

O plugin **não tem acesso ao caminho do arquivo** e não lê o `.docx`. A API de
plugins do ONLYOFFICE não expõe o sistema de arquivos. Por isso o casamento
sessão ↔ documento é manual (o usuário escolhe a sessão). O próximo passo é um
código curto de sessão.

### 3. Adaptadores (`src/adapters.js`)

Matriz de editores. `onlyoffice` é `live: true`; todos os outros são
`live: false` e a ponte responde `EDITOR_UNSUPPORTED` com
`fallback: "save-copy"`. O cliente decide o que fazer (por exemplo, abrir o
diálogo de “Salvar como” do Matuta).

## Fluxo 1: sincronização por estado (recomendado)

```
Matuta edita o .docx (rascunho, ainda não aprovado)
  bridge.proposeDocx(sessionId, bytes)  // ou POST /v1/sessions/:id/propose
        │
        ▼
ponte (dentro do Matuta)
  - extrai os parágrafos (docx.js) ou recebe o array pronto
  - guarda como `syncTarget` com `staged: true`
  - NÃO enfileira nada: o documento aberto continua intocado
        │
        │  a pessoa aceita (Salvar)
        │  bridge.syncDocx(sessionId, bytes) / bridge.commit(sessionId)
        │  ou POST /v1/sessions/:id/{sync,commit}
        ▼
ponte
  - se ainda não tem base (plugin não conectou), espera
  - senão: diff(base, alvo) -> operações
        │
        ▼
plugin: GET /v1/sessions/:id/next (800 ms)
        │
        ▼
plugin: callCommand(officeApplyCommand)
  - lê os parágrafos atuais
  - simula as operações e confere os `expect`
  - se algo mudou: CONFLICT, não toca no documento
  - senão aplica tudo em uma chamada e devolve o texto final
        │
        ▼
plugin: POST /ack { ok, result: { paragraphs } }
        │
        ▼
ponte: atualiza a base; se o alvo ainda não bate, recalcula
```

Se a pessoa descartar (`bridge.discard(sessionId)` /
`POST /v1/sessions/:id/discard`), a proposta é esquecida e nada é aplicado. Um
alvo proposto nunca é entregue; só `sync`/`commit` liberam a entrega.

Se o plugin ainda não conectou, o alvo fica guardado. Quando ele conecta e
manda o texto atual, a ponte faz o diff na hora — dá para editar no Matuta
antes de abrir o painel do plugin.

## Fluxo 2: operações prontas

```
Matuta
  POST /v1/sessions { filePath, editor: "onlyoffice" }
  POST /v1/sessions/:id/edits { operations: [...] }   -> 202
        │
        ▼
ponte: fila da sessão
        │
plugin: GET /next
        │
        ▼
plugin: callCommand + Office API
        │
plugin: POST /ack { editId, ok, result }
        │
        ▼
ponte: remove da fila, registra em applied
```

## Base, alvo e conflito

- `paragraphs` — último texto que o plugin reportou (base do diff).
- `syncTarget` — estado desejado pelo cliente.
- `syncApproved` — `false` enquanto o alvo é só uma proposta; nesse estado
  nenhuma edição de sincronização é enfileirada (`propose` → `commit`).
- `syncAttempts` — quantas vezes a ponte já recalculou por conflito.

Quando o plugin aplica uma edição, ele confere cada `expect` **antes** de
alterar qualquer coisa. Se o usuário mudou o documento no meio do caminho, o
plugin devolve `CONFLICT` + o texto real. A ponte:
1. troca a base pelo texto real;
2. refaz o diff contra o mesmo alvo;
3. enfileira de novo (até `maxSyncRetries`, padrão 2).

Assim o sync não aplica índices velhos nem duplica parágrafos.

## Idempotência

- O plugin guarda os `edit.id` já aplicados (memória + `localStorage`) e, se
  receber a mesma edição de novo, só confirma com o texto atual.
- A ponte reentrega uma edição não confirmada após 30 s (`REDELIVERY_MS`).
- Um `ack` repetido para uma edição já confirmada responde `alreadyApplied:
  true` em vez de erro.

## Estados da sessão

- `waiting` — criada, plugin ainda não conectou.
- `connected` — plugin conectado, fila vazia.
- `pending` — há edições na fila.
- `delivering` — uma edição foi entregue ao plugin e aguarda ack.

## Limitações do estado atual

- Fila em memória: fechar o Matuta perde edições pendentes.
- Sem autenticação: qualquer processo local pode usar a API.
- Sem CORS restrito.
- Diff por parágrafo: um parágrafo alterado perde formatação inline (runs).
- Cabeçalho, rodapé e nota ficam fora do sync; caixa de texto/forma só muda
  pelo plano B por substituição (`SearchAndReplace`).
- O casamento sessão ↔ documento é manual.
