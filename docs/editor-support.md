# Suporte por editor

| Editor | Edição ao vivo | Como | Fallback |
|---|---|---|---|
| **ONLYOFFICE Desktop** | Sim | Plugin + ponte embutida no Matuta | — |
| **ONLYOFFICE Docs** (servidor) | Sim | Plugin no `sdkjs-plugins` | — |
| **Microsoft Word** | Não | — | `save-copy` |
| **LibreOffice** | Não (por enquanto) | — | `save-copy` |
| **WPS Office** | Não | — | `save-copy` |
| **ONLYOFFICE Documents (iOS/Android)** | Não | Apps nativos não instalam plugins | `save-copy` / ONLYOFFICE Docs no navegador |
| **Outro** | Não | — | `save-copy` |

## O que significa `save-copy`

O cliente deve gravar uma cópia (`nome (editado).docx`) e abrir ou oferecer
abrir a cópia, deixando o original intacto. É o mesmo fallback que o Matuta já
tem no botão “Salvar como”.

## Erros da API

- `EDITOR_UNSUPPORTED` (`501`) — o editor não tem edição ao vivo. Traz
  `editor` e `fallback`.
- `EDITOR_LOCKED` (`409`) — o arquivo está aberto e bloqueado; use o fallback.
- `PLUGIN_NOT_CONNECTED` (`409`) — a sessão existe, mas o plugin ainda não
  registrou. No draft a edição é enfileirada mesmo assim.
- `SESSION_NOT_FOUND` (`404`).
- `DOCX_INVALID` (`422`) — o `.docx` mandado para `/sync` não é legível.
- `BAD_REQUEST` (`400`).

O plugin também pode devolver `CONFLICT` no `result` do ack quando o documento
aberto mudou entre o diff e a aplicação. Isso não é um erro para o cliente: o
ponte recalcula sozinha a partir do texto real reportado pelo plugin.

## Por que não dá para ser genérico

Cada suíte tem uma API diferente (ou nenhuma):

- **Word**: COM/OLE no Windows (fora do escopo do ONLYOFFICE).
- **LibreOffice**: UNO.
- **ONLYOFFICE**: Plugin SDK (`Asc.plugin`).
- **WPS**: API limitada/inconsistente.

Um “buffer de arquivo” comum não resolve porque o documento aberto está na
memória do editor. O buffbuff padroniza a **interface** (sessões + fila +
operações), mas a aplicação depende de um adaptador por editor.

## Próximos adaptadores possíveis

1. **Word (Windows, experimental):** PowerShell + COM (`Word.Application`).
   Só funciona com Word instalado e não cobre ONLYOFFICE.
2. **LibreOffice (experimental):** UNO bridge com `--accept`.
3. **Fallback universal:** detectar `EBUSY`/`EPERM` e acionar “Salvar como”
   automaticamente no cliente.
