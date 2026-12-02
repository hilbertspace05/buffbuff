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
  sessions.js     sessões, fila de edições e ack do plugin
  adapters.js     matriz de editores + exceções
  errors.js       erros com código e status HTTP
plugin/           plugin do ONLYOFFICE (HTML/JS puro)
  config.json
  index.html
  plugin.js
  styles.css
docs/
  architecture.md
  onlyoffice-plugin.md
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
- `POST /v1/sessions/:id/edits` — `{ operations: [...] }`
- `POST /v1/sessions/:id/plugin` — registro do plugin
- `POST /v1/sessions/:id/heartbeat`
- `GET /v1/sessions/:id/next` — plugin busca a próxima edição
- `POST /v1/sessions/:id/ack` — plugin confirma `{ editId, ok, error? }`

Operações suportadas no draft:

```json
{ "op": "replace", "find": "1.500", "replace": "9.999", "matchCase": false }
{ "op": "append", "text": "Novo parágrafo" }
```

## Convenções

- JavaScript ESM (`type: module`), Node 22+.
- Sem dependências externas no daemon. O plugin é HTML/JS puro.
- Erros de domínio em `errors.js`, com `code` estável e `status` HTTP.
- Tudo é local: o daemon deve escutar em `127.0.0.1` por padrão.
- Não grave no `.docx` enquanto outro editor estiver aberto. O desenho é
  sempre “pedir ao editor para aplicar”.

## Próximos passos (ordem sugerida)

1. **Casamento de sessão:** hoje o plugin lista as sessões e o usuário escolhe.
   Melhor: o Matuta cria a sessão com um `code` curto e o plugin pede esse
   código; ou o plugin lê o caminho do documento por uma API do ONLYOFFICE
   (pesquisar `GetDocumentInfo` / metadados do Desktop Editors).
2. **Autenticação local:** token por sessão (`x-buffbuff-token`) e CORS restrito.
   Hoje a API não tem auth e aceita qualquer origem em localhost.
3. **Operações mais ricas:** inserir no cursor, substituir por parágrafo,
   aplicar diff do `.docx` (o Matuta já tem o diff pronto).
4. **Idempotência/retry:** o plugin pode receber a mesma edição de novo após
   timeout; usar `edit.id` para não aplicar duas vezes.
5. **Fallback no cliente:** mapear `EDITOR_UNSUPPORTED` e `EDITOR_LOCKED` para
   “Salvar como” no Matuta.
6. **Word (opcional):** adaptador COM no Windows (`Word.Application`) atrás de
   uma flag, apenas como experimento; não é compatível com ONLYOFFICE.
7. **Empacotamento do plugin:** gerar `.plugin` (zip) e documentar instalação
   no Windows/macOS/Linux.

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
5. Envie uma edição:
   ```sh
   curl -s -X POST http://127.0.0.1:47123/v1/sessions/SEU_ID/edits \
     -H 'content-type: application/json' \
     -d '{"operations":[{"op":"append","text":"Veio do buffbuff"}]}'
   ```
6. O texto deve aparecer no documento aberto, sem salvar em disco.

## Não objetivos (por enquanto)

- Substituir o Matuta ou o ONLYOFFICE.
- Editar arquivos sem um editor aberto (para isso, o Matuta já escreve no
  `.docx` normalmente).
- Funcionar em apps móveis nativos via plugin: eles não suportam o Plugin SDK.
