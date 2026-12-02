# buffbuff — instruções para agentes

## Objetivo

`buffbuff` é uma ponte local para **editar um documento que já está aberto no
editor**, sem brigar com o lock do arquivo.

O problema que ele resolve: Word, ONLYOFFICE e LibreOffice mantêm o `.docx` na
memória e bloqueiam a escrita no disco. Escrever no arquivo não funciona (e,
mesmo que funcionasse, o editor sobrescreveria a mudança ao salvar). A única
forma segura de alterar o documento é pedir ao próprio editor que aplique a
edição.

A estratégia do projeto:

- **ONLYOFFICE Desktop/Docs:** plugin que conversa com o daemon local e aplica
  as operações no documento aberto via `Asc.plugin`.
- **Todos os outros editores:** não existe API genérica de edição ao vivo.
  O daemon responde com um erro explícito (`EDITOR_UNSUPPORTED`) e o cliente
  deve cair no fallback (salvar uma cópia / “Salvar como”).
- **Celular:** os apps nativos do ONLYOFFICE (iOS/Android) não instalam
  plugins. O caminho no celular é o fallback (compartilhar/salvar cópia) ou o
  ONLYOFFICE Docs no navegador, com o plugin instalado no servidor.

Este repositório é o **primeiro draft**. Ele já tem o daemon, a API, o plugin
e os testes; o que falta está em “Próximos passos”.

## Estrutura

```
src/
  cli.js          inicia o daemon
  server.js       API HTTP (sem dependências externas)
  sessions.js     sessões, fila, base de texto e rebase de conflitos
  docx.js         leitor de .docx (zip + word/document.xml)
  diff.js         diff de parágrafos -> operações
  operations.js   validação das operações
  text.js         normalização de texto (\r\n -> \n)
  adapters.js     matriz de editores + exceções
  errors.js       erros com código e status HTTP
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
npm start        # sobe em http://127.0.0.1:47123
npm test         # roda a suíte
npm run demo     # exemplo contra um daemon já rodando
```

Não há dependências de runtime: o daemon usa só `node:http`, `node:crypto` etc.

## API (v1)

- `GET /health`
- `GET /v1/editors` — matriz de suporte
- `GET /v1/sessions`
- `POST /v1/sessions` — `{ filePath, editor, title? }`
- `GET /v1/sessions/:id`
- `POST /v1/sessions/:id/sync` — estado desejado (`paragraphs` | `contentBase64` | `filePath`)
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

`index` é a posição entre os parágrafos de corpo (a mesma lista que o plugin
enumera). O fluxo recomendado é `/sync`: o daemon lê o `.docx`, compara com o
texto que o plugin reportou e gera as operações sozinho.

## Convenções

- JavaScript ESM (`type: module`), Node 22+.
- Sem dependências externas no daemon. O plugin é HTML/JS puro.
- Erros de domínio em `errors.js`, com `code` estável e `status` HTTP.
- Tudo é local: o daemon deve escutar em `127.0.0.1` por padrão.
- Não grave no `.docx` enquanto outro editor estiver aberto. O desenho é
  sempre “pedir ao editor para aplicar”.

## Próximos passos (ordem sugerida)

1. **Diff por run:** hoje a troca de texto de um parágrafo usa `SetText` e
   perde negrito/itálico inline. Evoluir `diff.js`/`core.js` para operar em
   runs ou em trechos do parágrafo.
2. **Tabelas e cabeçalhos/rodapés:** o sync cobre só parágrafos de corpo.
3. **Casamento de sessão:** hoje o plugin lista as sessões e o usuário escolhe.
   Melhor: o Matuta cria a sessão com um `code` curto e o plugin pede esse
   código; ou o plugin lê o caminho do documento por uma API do ONLYOFFICE.
4. **Autenticação local:** token por sessão (`x-buffbuff-token`) e CORS restrito.
5. **Persistência da fila:** sobreviver a reinício do daemon.
6. **Fallback no cliente:** mapear `EDITOR_UNSUPPORTED`, `EDITOR_LOCKED` e
   `DOCX_INVALID` para “Salvar como”/“mandar texto” no Matuta.
7. **Word (opcional):** adaptador COM no Windows (`Word.Application`) atrás de
   uma flag, apenas como experimento; não é compatível com ONLYOFFICE.
8. **Empacotamento do plugin:** `npm run plugin:pack` já gera o `.plugin`;
   falta instalação assistida.

## Testar o plugin manualmente

1. `npm start`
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
   ou o estado inteiro (o daemon faz o diff):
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
