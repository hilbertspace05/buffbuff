# buffbuff

Ponte local para **editar um documento que já está aberto no editor**, sem
fechá-lo e sem brigar com o lock do arquivo.

O nome vem da ideia de um “buffer de edições”: um daemon local guarda as
operações e o plugin do ONLYOFFICE aplica no documento aberto, usando a API do
próprio editor.

## O problema

Word, ONLYOFFICE e LibreOffice mantêm o `.docx` na memória e bloqueiam a
escrita no disco. Mesmo que outro programa consiga escrever no arquivo, o
editor não recarrega o conteúdo e, no próximo salvamento, sobrescreve a
alteração. **Não existe um buffer de arquivo que resolva isso de forma
genérica.** A edição precisa ser feita pelo próprio editor.

## A estratégia

| Editor | Como o buffbuff lida |
|---|---|
| **ONLYOFFICE Desktop** (Windows/macOS/Linux) | Plugin + daemon local. O plugin aplica as operações no documento aberto via `Asc.plugin`. |
| **ONLYOFFICE Docs** (servidor/web) | O mesmo plugin, instalado no servidor (`sdkjs-plugins`). |
| **Word** | Sem API genérica. O daemon devolve `EDITOR_UNSUPPORTED` e o cliente cai no fallback (salvar cópia / “Salvar como”). Um adaptador COM pode existir no futuro, apenas para Windows. |
| **LibreOffice** | Fallback. Um adaptador UNO é possível, mas não cobre o ONLYOFFICE. |
| **Outros** | Fallback. |
| **Celular (iOS/Android)** | Os apps nativos do ONLYOFFICE existem, mas **não instalam plugins**. No celular, use o fallback (compartilhar/salvar cópia) ou o ONLYOFFICE Docs pelo navegador, com o plugin no servidor. |

## Arquitetura

```
Matuta / qualquer cliente
        │  POST /v1/sessions/:id/edits
        ▼
buffbuff daemon (Node, 127.0.0.1:47123)
        │  fila de edições
        │  GET /v1/sessions/:id/next   (polling do plugin)
        ▼
plugin do ONLYOFFICE (dentro do editor)
        │  Asc.plugin.executeMethod / callCommand
        ▼
documento aberto, atualizado ao vivo
```

Para os outros editores, o daemon nem tenta: a sessão é recusada com
`EDITOR_UNSUPPORTED` e o fallback fica explícito.

## Início rápido

Requisitos: Node.js 22+ e ONLYOFFICE Desktop (ou Docs) para o caminho ao vivo.

```sh
npm start        # daemon em http://127.0.0.1:47123
npm test         # testes
```

Crie uma sessão:

```sh
curl -s -X POST http://127.0.0.1:47123/v1/sessions \
  -H 'content-type: application/json' \
  -d '{"filePath":"/tmp/contrato.docx","editor":"onlyoffice","title":"contrato.docx"}'
```

Envie uma edição:

```sh
curl -s -X POST http://127.0.0.1:47123/v1/sessions/SEU_ID/edits \
  -H 'content-type: application/json' \
  -d '{"operations":[{"op":"replace","find":"1.500","replace":"9.999"}]}'
```

O plugin (instalado no ONLYOFFICE) busca a edição e aplica no documento aberto.
Nada é gravado no disco pelo buffbuff.

## Instalar o plugin

O guia completo está em [`docs/onlyoffice-plugin.md`](docs/onlyoffice-plugin.md).
Resumo para o Desktop:

- **Windows:** `%LOCALAPPDATA%\ONLYOFFICE\DesktopEditors\data\sdkjs-plugins\`
- **macOS:** `~/Library/Application Support/asc.onlyoffice.ONLYOFFICE/data/sdkjs-plugins/`
- **Linux:** `~/.local/share/onlyoffice/desktopeditors/sdkjs-plugins/`
- **Flatpak:** `~/.var/app/org.onlyoffice.desktopeditors/data/onlyoffice/desktopeditors/sdkjs-plugins/`

Copie a pasta `plugin/` para lá (ou crie um symlink) usando o GUID do
`config.json` como nome da pasta. Depois abra o ONLYOFFICE, vá em **Plugins** e
inicie o **buffbuff**.

## API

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

Operações do draft:

```json
{ "op": "replace", "find": "1.500", "replace": "9.999", "matchCase": false }
{ "op": "append", "text": "Novo parágrafo" }
```

## Segurança (estado atual)

- O daemon escuta em `127.0.0.1` por padrão.
- **Ainda não há autenticação.** Qualquer processo local pode criar sessões e
  enfileirar edições. Antes de usar fora de um ambiente controlado, adicione um
  token por sessão.
- O plugin é executado dentro do ONLYOFFICE e fala com o daemon por HTTP local.
  No ONLYOFFICE Docs servido por HTTPS, o navegador pode bloquear chamadas para
  `http://127.0.0.1` (mixed content); nesse caso, o plugin precisa de um
  endpoint HTTPS ou de um proxy local.

## Limitações conhecidas

- O plugin do ONLYOFFICE **não existe para os apps móveis nativos**.
- O casamento entre a sessão criada pelo Matuta e o documento aberto no
  ONLYOFFICE é manual (o usuário escolhe a sessão na janela do plugin). O
  próximo passo é usar um código curto de sessão.
- Word/LibreOffice não têm edição ao vivo; o fallback é salvar uma cópia.
- A fila é em memória: reiniciar o daemon perde as edições pendentes.
- O `SearchAndReplace` do ONLYOFFICE não informa quantas ocorrências trocou;
  o ack confirma a chamada, não o resultado visual.

## Estrutura

```
src/            daemon e API
plugin/         plugin do ONLYOFFICE
docs/           arquitetura e guias
examples/       exemplo de cliente
test/           testes
```

## Próximos passos

1. Código de sessão curto para casar automaticamente com o documento aberto.
2. Token local e CORS restrito.
3. Operações de diff (o Matuta já produz antes/depois por parágrafo).
4. Idempotência e retry no plugin.
5. Adaptador de fallback no cliente para `EDITOR_UNSUPPORTED`/`EDITOR_LOCKED`.
6. Empacotamento `.plugin` e instalação assistida.
