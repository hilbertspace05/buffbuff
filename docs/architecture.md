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

### 1. Daemon (`src/`)

Processo Node local, sem dependências, que escuta em `127.0.0.1:47123`.

- Mantém **sessões**: `documento X aberto no editor Y`.
- Mantém uma **fila de edições** por sessão.
- Expõe uma API HTTP para o cliente (Matuta) e para o plugin.
- Não escreve em `.docx`.

### 2. Plugin do ONLYOFFICE (`plugin/`)

Roda dentro do editor. Faz duas coisas:

1. Registra-se numa sessão do daemon.
2. Faz polling da fila e aplica cada operação com `Asc.plugin`:
   - `SearchAndReplace` para `replace`;
   - `callCommand` + `Api.GetDocument()` para `append`/`insert`.

O plugin não tem acesso ao caminho do arquivo (a API do ONLYOFFICE não expõe
isso de forma confiável). Por isso o draft mostra a lista de sessões e o usuário
escolhe a correta. O próximo passo é um código curto de sessão.

### 3. Adaptadores (`src/adapters.js`)

Matriz de editores. `onlyoffice` é `live: true`; todos os outros são
`live: false` e o daemon responde `EDITOR_UNSUPPORTED` com
`fallback: "save-copy"`. O cliente decide o que fazer (por exemplo, abrir o
diálogo de “Salvar como” do Matuta).

## Fluxo de uma edição

```
Matuta
  POST /v1/sessions { filePath, editor: "onlyoffice" }
  POST /v1/sessions/:id/edits { operations: [...] }   -> 202
        │
        ▼
daemon: fila da sessão
        │
plugin: GET /v1/sessions/:id/next (1s)
        │
        ▼
plugin: Asc.plugin.SearchAndReplace / callCommand
        │
plugin: POST /v1/sessions/:id/ack { editId, ok }
        │
        ▼
daemon: remove da fila, registra em applied
```

Se o plugin travar depois de pegar uma edição, ela é reentregue após 30s
(`REDELIVERY_MS`). Ainda falta idempotência do lado do plugin para evitar
aplicar duas vezes a mesma edição.

## Estados da sessão

- `waiting` — criada, plugin ainda não conectou.
- `connected` — plugin conectado, fila vazia.
- `pending` — há edições na fila.
- `delivering` — uma edição foi entregue ao plugin e aguarda ack.

## Limitações do draft

- Fila em memória: reiniciar o daemon perde edições pendentes.
- Sem autenticação: qualquer processo local pode usar a API.
- Sem CORS restrito.
- `SearchAndReplace` não devolve quantas ocorrências trocou.
- `insert` no draft é um `append` (não insere no cursor).
- O casamento sessão ↔ documento é manual.
