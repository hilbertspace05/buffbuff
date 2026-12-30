<p align="center">
  <img src="assets/logo.svg" alt="buffbuff — edição ao vivo em documentos abertos" width="360" />
</p>

# buffbuff

Ponte local para **editar um documento que já está aberto no editor**, sem
fechá-lo e sem brigar com o lock do arquivo.

O nome vem da ideia de um “buffer de edições”: o próprio Matuta inicia uma
ponte local no seu processo e o plugin do ONLYOFFICE aplica as operações no
documento aberto, usando a API do próprio editor. **Não há daemon separado.**
`npm start` existe só para desenvolver/testar o plugin sem abrir o Matuta.

## O problema

Word, ONLYOFFICE e LibreOffice mantêm o `.docx` na memória e bloqueiam a
escrita no disco. Mesmo que outro programa consiga escrever no arquivo, o
editor não recarrega o conteúdo e, no próximo salvamento, sobrescreve a
alteração. **Não existe um buffer de arquivo que resolva isso de forma
genérica.** A edição precisa ser feita pelo próprio editor.

## A estratégia

| Editor | Como o buffbuff lida |
|---|---|
| **ONLYOFFICE Desktop** (Windows/macOS/Linux) | Plugin + ponte embutida no Matuta. O plugin aplica as operações no documento aberto via `Asc.plugin`. |
| **ONLYOFFICE Docs** (servidor/web) | O mesmo plugin, instalado no servidor (`sdkjs-plugins`). |
| **Word** | Sem API genérica. A ponte devolve `EDITOR_UNSUPPORTED` e o cliente cai no fallback (salvar cópia / “Salvar como”). Um adaptador COM pode existir no futuro, apenas para Windows. |
| **LibreOffice** | Fallback. Um adaptador UNO é possível, mas não cobre o ONLYOFFICE. |
| **Outros** | Fallback. |
| **Celular (iOS/Android)** | Os apps nativos do ONLYOFFICE existem, mas **não instalam plugins**. No celular, use o fallback (compartilhar/salvar cópia) ou o ONLYOFFICE Docs pelo navegador, com o plugin no servidor. |

## Como a alteração vira “ao vivo”

O plugin **não lê o `.docx`**. A API de plugins do ONLYOFFICE não dá acesso ao
sistema de arquivos, e ler/gravar o arquivo aberto é justamente o que não
funciona. O desenho é:

```
Matuta edita o .docx (rascunho, ainda não aprovado)
        │  POST /v1/sessions/:id/propose   { contentBase64 | paragraphs | filePath }
        ▼
ponte: guarda o alvo como proposta — nada vai ao editor
        │
        │  a pessoa clica em Salvar
        │  POST /v1/sessions/:id/sync      (aceite, caminho imediato)
        │  ou POST /v1/sessions/:id/commit (aplica a proposta guardada)
        ▼
Matuta (main) — ponte embutida em src/bridge.js
        │  extrai os parágrafos do .docx (zip + XML, sem dependências)
        │  compara com o último texto que o plugin reportou
        │  gera operações mínimas (setParagraph/insertParagraph/deleteParagraph)
        ▼
plugin do ONLYOFFICE (polling ~800 ms)
        │  um único Asc.plugin.callCommand + Office API
        │  confere o texto antes, aplica tudo ou nada
        ▼
documento aberto, atualizado ao vivo, em uma única chamada
        │  POST /ack { ok, result.paragraphs }
        ▼
ponte atualiza a base e libera a próxima sincronização
```

Quatro detalhes importantes:

1. **Quem faz o diff é a ponte.** O Matuta só precisa entregar o estado novo
   (o `.docx` em base64, um array de parágrafos ou uma cópia em disco). O
   cliente não precisa montar operações.
2. **Nada é aplicado antes do aceite.** Enquanto a edição é rascunho, ela fica
   como *proposta* na ponte. O documento aberto só muda no `sync`/`commit`
   (Salvar); no `discard` (Descartar) a proposta é esquecida sem tocar em nada.
3. **O texto do editor é a base.** Quando o plugin conecta ele reporta o texto
   atual. Se o usuário mexeu no documento, o plugin detecta o conflito e a
   ponte recalcula o diff a partir do estado real em vez de aplicar índices
   velhos.
4. **Não grave no arquivo aberto.** Mande bytes (`contentBase64`) ou um
   `.docx` separado. O `filePath` do `/sync` deve ser uma cópia, nunca o
   arquivo que o ONLYOFFICE está editando; depois de aplicado, o editor é a
   fonte da verdade.

Também existe o caminho direto, sem diff: `POST /v1/sessions/:id/edits` com
operações prontas. É útil para coisas pontuais (`replace`, `append`).

## Início rápido

Requisitos: Node.js 22+ e ONLYOFFICE Desktop (ou Docs) para o caminho ao vivo.

No Matuta (main do Electron, CommonJS), a ponte sobe junto com o app:

```js
const { startBridge } = require('buffbuff/embed');

const bridge = await startBridge(); // 127.0.0.1:47123
const session = bridge.store.create({ filePath, editor: 'onlyoffice', title });

// enquanto a edição é rascunho: guarda sem aplicar no documento aberto
bridge.proposeDocx(session.id, docxBytes);

// a pessoa aceitou (Salvar): aí sim o editor recebe o diff
bridge.syncDocx(session.id, docxBytes); // ou bridge.commit(session.id)

// a pessoa recusou (Descartar): esquece a proposta
bridge.discard(session.id);
```

O plugin só precisa que a porta `47123` esteja aberta. Para desenvolver o
plugin sem abrir o Matuta, aí sim use o CLI:

```sh
npm start        # ponte em modo desenvolvimento
npm test         # testes
npm run demo     # exemplo contra a ponte rodando
npm run embed    # exemplo de uso embutido (o jeito do Matuta)
```

Com a ponte rodando, crie uma sessão:

```sh
curl -s -X POST http://127.0.0.1:47123/v1/sessions \
  -H 'content-type: application/json' \
  -d '{"filePath":"/tmp/contrato.docx","editor":"onlyoffice","title":"contrato.docx"}'
```

Mande o documento inteiro (o jeito “Matuta”):

```sh
curl -s -X POST http://127.0.0.1:47123/v1/sessions/SEU_ID/sync \
  -H 'content-type: application/json' \
  -d '{"paragraphs":["CONTRATO","Valor: 9.999","Nova cláusula"]}'
```

Ou o `.docx` em base64:

```sh
node -e "const fs=require('fs');fs.writeFileSync('/tmp/sync.json',JSON.stringify({contentBase64:fs.readFileSync('/tmp/novo.docx').toString('base64')}))"
curl -s -X POST http://127.0.0.1:47123/v1/sessions/SEU_ID/sync \
  -H 'content-type: application/json' --data @/tmp/sync.json
```

O plugin (instalado no ONLYOFFICE) busca a edição e aplica no documento aberto.
Nada é gravado no disco pelo buffbuff.

## Instalar o plugin

O guia completo está em [`docs/onlyoffice-plugin.md`](docs/onlyoffice-plugin.md).
Resumo para o Desktop:

- **Windows:** `%LOCALAPPDATA%\ONLYOFFICE\DesktopEditors\data\sdkjs-plugins\`
- **macOS:** `~/Library/Application Support/asc.onlyoffice.ONLYOFFICE/data/sdkjs-plugins/`
- **Linux:** `~/.local/share/onlyoffice/desktopeditors/data/sdkjs-plugins/` (em versões antigas, sem `data/`)
- **Flatpak:** `~/.var/app/org.onlyoffice.desktopeditors/data/onlyoffice/desktopeditors/data/sdkjs-plugins/`

Copie a pasta `plugin/` para lá (ou crie um symlink) usando o GUID do
`config.json` como nome da pasta. Depois abra o ONLYOFFICE, vá em **Plugins** e
inicie o **buffbuff**. `npm run plugin:pack` gera o `buffbuff.plugin` (zip).

## API

- `GET /health`
- `GET /v1/editors` — matriz de suporte
- `GET /v1/sessions`
- `POST /v1/sessions` — `{ filePath, editor, title? }`
- `GET /v1/sessions/:id`
- `POST /v1/sessions/:id/sync` — estado desejado já aceito (aplica na hora)
- `POST /v1/sessions/:id/propose` — estado desejado como proposta (não aplica)
- `POST /v1/sessions/:id/commit` — aceite da proposta
- `POST /v1/sessions/:id/discard` — recusa: esquece a proposta
- `POST /v1/sessions/:id/edits` — `{ operations: [...] }` (operações prontas)
- `POST /v1/sessions/:id/plugin` — registro do plugin (`paragraphs?`)
- `POST /v1/sessions/:id/heartbeat` — `paragraphs?`
- `POST /v1/sessions/:id/state` — plugin reporta o texto atual
- `GET /v1/sessions/:id/next` — plugin busca a próxima edição
- `POST /v1/sessions/:id/ack` — plugin confirma `{ editId, ok, error?, result? }`

### `POST /v1/sessions/:id/sync`, `/propose`, `/commit` e `/discard`

`sync` e `propose` aceitam uma das três formas:

```json
{ "paragraphs": ["parágrafo 1", "parágrafo 2"] }
{ "contentBase64": "UEsDBBQ..." }
{ "filePath": "/tmp/copia-editada.docx" }
```

`source` é opcional (texto livre para diagnóstico). A resposta de `sync`
(`202`):

```json
{
  "session": { "pending": 1, "document": { "paragraphs": 42 }, "sync": { "target": 43, "staged": false } },
  "queued": true,
  "changed": true,
  "reason": null,
  "edit": { "id": "...", "kind": "sync", "operations": [ ... ] }
}
```

`propose` devolve o mesmo formato com `queued: false` e `reason: "staged"`:
o alvo fica guardado, mas nada vai ao editor. `commit` (200) libera a proposta
e devolve o resultado como um `sync`. `discard` (200) apaga a proposta
(`discarded: true`) sem tocar no documento; uma edição já entregue ao plugin
não é recolhida.

- `queued: false` + `reason: "waiting-for-plugin"` — o plugin ainda não leu o
  documento; o alvo fica guardado e o diff é feito quando ele conectar.
- `queued: false` + `reason: "delivery-in-progress"` — já existe uma
  sincronização na mão do plugin; o alvo novo é aplicado logo depois do ack.
- `queued: false` + `reason: "no-changes"` — o documento já está no estado
  desejado.
- `queued: false` + `reason: "staged"` — é uma proposta; use `/commit` quando
  a pessoa aceitar.
- Se outra sincronização chegar antes da anterior ser entregue, a mais nova
  substitui a antiga (o documento sempre converge para o último estado).
- Se o plugin detectar que o documento mudou (`CONFLICT`), ele confirma com o
  texto real e a ponte recalcula o diff automaticamente (até 2 retentativas).

### Operações aceitas em `/edits`

```json
{ "op": "replace", "find": "1.500", "replace": "9.999", "matchCase": false }
{ "op": "append", "text": "Novo parágrafo" }
{ "op": "setParagraph", "index": 2, "expect": "texto antigo", "text": "texto novo" }
{ "op": "insertParagraph", "index": 3, "text": "no meio" }
{ "op": "deleteParagraph", "index": 4, "expect": "some" }
```

`index` é a posição entre os **parágrafos de corpo** do documento (a mesma
lista que o plugin enxerga). `expect` é opcional; quando presente, o plugin
confere antes de aplicar e aborta com `CONFLICT` se o texto não bater.

## Segurança (estado atual)

- A ponte escuta em `127.0.0.1:47123` e vive enquanto o Matuta estiver aberto.
- **Ainda não há autenticação.** Qualquer processo local pode criar sessões e
  enfileirar edições. Antes de usar fora de um ambiente controlado, adicione um
  token por sessão.
- O plugin é executado dentro do ONLYOFFICE e fala com a ponte por HTTP local.
  No ONLYOFFICE Docs servido por HTTPS, o navegador pode bloquear chamadas para
  `http://127.0.0.1` (mixed content); nesse caso, o plugin precisa de um
  endpoint HTTPS ou de um proxy local.

## Limitações conhecidas

- **Só formatação no parágrafo:** ao trocar o texto de um parágrafo, o plugin
  usa `ApiParagraph.SetText`. Um parágrafo alterado perde negrito/itálico que
  estivesse no meio dos runs; parágrafos não alterados ficam intactos. O
  próximo passo é um diff por run, não só por parágrafo.
- **Tabelas entram, caixas não:** parágrafos de corpo e de célula de tabela
  viajam pelo diff normal (o leitor do `.docx` e o plugin percorrem a mesma
  ordem: corpo e, em cada tabela, linhas → células → conteúdo). Cabeçalho,
  rodapé e nota ficam fora; caixa de texto/forma não entra na lista de
  parágrafos e só muda pelo plano B (`SearchAndReplace`), quando o texto antigo
  aparece uma única vez no documento.
- **O editor é a fonte da verdade** depois de aplicar. Se o usuário editar o
  documento e o Matuta sincronizar em seguida, o texto do Matuta vence os
  trechos que ele manda (o conflito é recalculado, mas a intenção é essa).
- O plugin do ONLYOFFICE **não existe para os apps móveis nativos**.
- A fila é em memória: fechar o Matuta perde as edições pendentes.
- O casamento entre a sessão do Matuta e o documento aberto é automático pelo
  nome do documento (ou pela única sessão). Se houver duas sessões com o mesmo
  nome, ainda é preciso escolher no painel; o próximo passo é um código curto.
- `callCommand` tem timeout de 8 s. Se o editor estiver muito lento, a edição
  pode ser confirmada como falha e aplicada depois; a dedupe por `edit.id`
  evita aplicar duas vezes quando ela for reentregue.
- O `replace` do ONLYOFFICE não informa quantas ocorrências trocou; o ack
  confirma a chamada, não o resultado visual.
- O núcleo do plugin é testado em Node com um `Api` falso (e o protocolo
  completo tem teste de ponta a ponta), mas ainda falta um smoke test manual no
  ONLYOFFICE Desktop real: o editor não roda na suíte.

## Estrutura

```
src/
  index.js        entrada da biblioteca
  bridge.js       startBridge(): sobe a ponte no processo do Matuta
  embed.cjs       atalho CommonJS para o main do Electron
  cli.js          só desenvolvimento (`npm start`)
  server.js       API HTTP
  sessions.js     sessões, fila, base de texto e rebase de conflitos
  docx.js         leitor de .docx (zip + word/document.xml)
  diff.js         diff de parágrafos -> operações
  operations.js   validação das operações
  text.js         normalização de texto (\r\n -> \n)
  adapters.js     matriz de editores + exceções
  errors.js       erros com código e status HTTP
  version.js      versão compartilhada
plugin/
  core.js         comandos que rodam dentro do ONLYOFFICE (Office API)
  plugin.js       painel, polling, heartbeat, dedupe e ack
  index.html, styles.css, config.json, icon.png
assets/           logo.svg, logo-mark.svg e versões PNG
docs/             arquitetura, plugin e contrato com o Matuta
examples/         demo da API e exemplo de uso embutido
test/             testes com node:test
```

## Próximos passos

1. Ligar `startBridge()` no main do Matuta e chamar `store.sync()` depois de
   cada edição (o lado do Matuta).
2. Diff por run para não perder negrito/itálico dentro de um parágrafo.
3. Tabelas e cabeçalhos/rodapés no sync.
4. Código de sessão curto para casar automaticamente com o documento aberto.
5. Token local e CORS restrito.
6. Persistência da fila (sobreviver a reinício do Matuta).
7. Empacotamento `.plugin` e instalação assistida.
