# buffbuff — instruções para agentes

## Objetivo

`buffbuff` é uma ponte local para **editar um documento que já está aberto no
editor**, sem brigar com o lock do arquivo.

A ponte é uma **biblioteca** que o Matuta inicia no próprio processo
(`startBridge()`, main do Electron). Não é um daemon do sistema e não precisa
de `npm start` em produção; o CLI é só para desenvolver/testar o plugin.

O problema que ele resolve: Word, ONLYOFFICE e LibreOffice mantêm o `.docx` na
memória e bloqueiam a escrita no disco. Escrever no arquivo não funciona (e,
mesmo que funcionasse, o editor sobrescreveria a mudança ao salvar). A única
forma segura de alterar o documento é pedir ao próprio editor que aplique a
edição.

A estratégia do projeto:

- **ONLYOFFICE Desktop/Docs:** plugin que conversa com a ponte local e aplica
  as operações no documento aberto via `Asc.plugin`.
- **Todos os outros editores:** não existe API genérica de edição ao vivo.
  A ponte responde com um erro explícito (`EDITOR_UNSUPPORTED`) e o cliente
  deve cair no fallback (salvar uma cópia / “Salvar como”).
- **Celular:** os apps nativos do ONLYOFFICE (iOS/Android) não instalam
  plugins. O caminho no celular é o fallback (compartilhar/salvar cópia) ou o
  ONLYOFFICE Docs no navegador, com o plugin instalado no servidor.

Este repositório é o **primeiro draft**. Ele já tem a ponte, a API, o plugin
e os testes; o que falta está em “Próximos passos”.

## Estrutura

```
src/
  index.js        entrada da biblioteca
  bridge.js       startBridge(): sobe a ponte no processo do Matuta
  embed.cjs       atalho CommonJS para o main do Electron
  cli.js          CLI de desenvolvimento (npm start)
  server.js       API HTTP (sem dependências externas)
  sessions.js     sessões, fila, base de texto e rebase de conflitos
  docx.js         leitor de .docx (zip + word/document.xml)
  diff.js         diff de parágrafos -> operações
  operations.js   validação das operações
  text.js         normalização de texto (\r\n -> \n)
  adapters.js     matriz de editores + exceções
  errors.js       erros com código e status HTTP
  version.js      versão compartilhada
plugin/           plugin do ONLYOFFICE (HTML/JS puro)
  core.js         comandos que rodam no contexto do editor (Office API)
  plugin.js       painel, polling, dedupe e ack
  config.json
  index.html
  styles.css
docs/
  architecture.md
  onlyoffice-plugin.md
  matuta-integration.md
  editor-support.md
examples/demo.js  exemplo de uso da API
test/             testes com node:test
```

## Comandos

```sh
npm start        # CLI de desenvolvimento em http://127.0.0.1:47123
npm test         # roda a suíte
npm run demo     # exemplo contra a ponte rodando
npm run embed    # exemplo de uso embutido (o jeito do Matuta)
```

No Matuta, a ponte sobe com `startBridge()` (ver
`docs/matuta-integration.md`); não há processo separado em produção.

Não há dependências de runtime: a ponte usa só `node:http`, `node:crypto` etc.

## API (v1)

- `GET /health`
- `GET /v1/editors` — matriz de suporte
- `GET /v1/sessions`
- `POST /v1/sessions` — `{ filePath, editor, title? }`
- `GET /v1/sessions/:id`
- `POST /v1/sessions/:id/sync` — estado desejado já aceito (aplica na hora)
- `POST /v1/sessions/:id/propose` — estado desejado como proposta (não aplica)

`sync` e `propose` aceitam `replacements: [{ find, replace, matchCase? }]`
além do texto: é o plano B para o que não aparece como parágrafo no editor
(caixa de texto/forma), aplicado com `SearchAndReplace`.
- `POST /v1/sessions/:id/commit` — aceite da proposta
- `POST /v1/sessions/:id/discard` — recusa: esquece a proposta
- `POST /v1/sessions/:id/edits` — `{ operations: [...] }`
- `POST /v1/sessions/:id/plugin` — registro do plugin (`paragraphs?`)
- `POST /v1/sessions/:id/heartbeat` — `paragraphs?`
- `POST /v1/sessions/:id/state` — plugin reporta o texto atual
- `GET /v1/sessions/:id/next` — plugin busca a próxima edição
- `POST /v1/sessions/:id/ack` — plugin confirma `{ editId, ok, error?, result? }`

Operações suportadas:

```json
{ "op": "replace", "find": "1.500", "replace": "9.999", "matchCase": false }
{ "op": "append", "text": "Novo parágrafo" }
{ "op": "setParagraph", "index": 2, "expect": "antigo", "text": "novo" }
{ "op": "insertParagraph", "index": 3, "text": "no meio" }
{ "op": "deleteParagraph", "index": 4, "expect": "some" }
```

`index` é a posição entre os parágrafos que o plugin enumera — corpo e
células de tabela, na ordem do documento. O fluxo recomendado é `/propose`
enquanto a edição é rascunho e `/sync` (ou `/commit`) só no aceite: a ponte lê
o `.docx`, compara com o texto que o plugin reportou e gera as operações
sozinha.

## Convenções

- JavaScript ESM (`type: module`), Node 22+.
- Sem dependências externas na ponte. O plugin é HTML/JS puro.
- Erros de domínio em `errors.js`, com `code` estável e `status` HTTP.
- Tudo é local: a ponte escuta em `127.0.0.1:47123` por padrão.
- Não grave no `.docx` enquanto outro editor estiver aberto. O desenho é
  sempre “pedir ao editor para aplicar”.

## Próximos passos (ordem sugerida)

1. **Ligar a ponte no Matuta:** chamar `startBridge()` no main do Electron,
   `bridge.proposeDocx()` a cada edição e `bridge.syncDocx()`/`commit()` só no
   aceite (`discard()` quando a pessoa recusar). É o que tira o `npm start` do
   fluxo de produção (ver `docs/matuta-integration.md`).
2. **Diff por run:** hoje a troca de texto de um parágrafo usa `SetText` e
   perde negrito/itálico inline. Evoluir `diff.js`/`core.js` para operar em
   runs ou em trechos do parágrafo.
3. **Cabeçalhos/rodapés e notas:** o diff cobre corpo e células de tabela;
   caixa de texto/forma vai pelo plano B de substituição, mas cabeçalho e
   rodapé ainda não entram.
4. **Casamento de sessão:** o plugin já casa pelo `documentTitle`/basename ou
   pela única sessão. Falta um código curto para desempatar duas sessões com o
   mesmo nome; ou ler o caminho do documento por uma API do ONLYOFFICE.
5. **Autenticação local:** token por sessão (`x-buffbuff-token`) e CORS restrito.
6. **Persistência da fila:** sobreviver a reinício do Matuta.
7. **Fallback no cliente:** mapear `EDITOR_UNSUPPORTED`, `EDITOR_LOCKED` e
   `DOCX_INVALID` para “Salvar como”/“mandar texto” no Matuta.
8. **Word (opcional):** adaptador COM no Windows (`Word.Application`) atrás de
   uma flag, apenas como experimento; não é compatível com ONLYOFFICE.
9. **Empacotamento do plugin:** `npm run plugin:pack` já gera o `.plugin`;
   falta instalação assistida.

## Testar o plugin manualmente

1. `npm start` (só para testar sem o Matuta; em produção o Matuta inicia a
   ponte com `startBridge()`).
2. Crie uma sessão:
   ```sh
   curl -s -X POST http://127.0.0.1:47123/v1/sessions \
     -H 'content-type: application/json' \
     -d '{"filePath":"/tmp/contrato.docx","editor":"onlyoffice","title":"contrato.docx"}'
   ```
3. Instale `plugin/` no ONLYOFFICE Desktop (ver `docs/onlyoffice-plugin.md`).
4. Abra o documento no ONLYOFFICE e o plugin. Escolha a sessão e clique
   “Conectar”.
5. Envie uma edição por operações:
   ```sh
   curl -s -X POST http://127.0.0.1:47123/v1/sessions/SEU_ID/edits \
     -H 'content-type: application/json' \
     -d '{"operations":[{"op":"append","text":"Veio do buffbuff"}]}'
   ```
   ou o estado inteiro (a ponte faz o diff):
   ```sh
   curl -s -X POST http://127.0.0.1:47123/v1/sessions/SEU_ID/sync \
     -H 'content-type: application/json' \
     -d '{"paragraphs":["Primeiro parágrafo","Veio do buffbuff"]}'
   ```
6. O texto deve aparecer no documento aberto, sem salvar em disco. O painel
   mostra quantos parágrafos o plugin leu e o estado da fila.

## Não objetivos (por enquanto)

- Substituir o Matuta ou o ONLYOFFICE.
- Editar arquivos sem um editor aberto (para isso, o Matuta já escreve no
  `.docx` normalmente).
- Funcionar em apps móveis nativos via plugin: eles não suportam o Plugin SDK.
