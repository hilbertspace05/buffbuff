# Plugin do ONLYOFFICE

O plugin é HTML/JS puro e usa o SDK oficial (`window.Asc.plugin`). Ele não
grava no arquivo e **não lê o `.docx`**: aplica no documento aberto as
operações que a ponte calculou.

Arquivos:

- `core.js` — os comandos que rodam dentro do contexto do editor (Office API);
- `plugin.js` — painel, polling, heartbeat, dedupe e ack;
- `index.html`, `styles.css`, `config.json`.

## Instalação no Desktop

O ONLYOFFICE carrega plugins da pasta `sdkjs-plugins`. O nome da pasta é o GUID
do `config.json` **sem** o prefixo `asc.`.

GUID deste draft:

```
{02237390-6EB3-41F7-835F-2A89DC8928C2}
```

### Windows

```bat
%LOCALAPPDATA%\ONLYOFFICE\DesktopEditors\data\sdkjs-plugins\{02237390-6EB3-41F7-835F-2A89DC8928C2}
```

Copie o conteúdo de `plugin/` para essa pasta. Para desenvolver, crie um
junction:

```bat
mklink /D "%LOCALAPPDATA%\ONLYOFFICE\DesktopEditors\data\sdkjs-plugins\{02237390-6EB3-41F7-835F-2A89DC8928C2}" "C:\caminho\para\buffbuff\plugin"
```

### macOS

```sh
~/Library/Application\ Support/asc.onlyoffice.ONLYOFFICE/data/sdkjs-plugins/
```

```sh
ln -s /caminho/para/buffbuff/plugin \
  ~/Library/Application\ Support/asc.onlyoffice.ONLYOFFICE/data/sdkjs-plugins/{02237390-6EB3-41F7-835F-2A89DC8928C2}
```

### Linux

```sh
~/.local/share/onlyoffice/desktopeditors/data/sdkjs-plugins/
```

Em instalações mais antigas o `data/` pode não existir; nesse caso use
`~/.local/share/onlyoffice/desktopeditors/sdkjs-plugins/`.

```sh
ln -s /caminho/para/buffbuff/plugin \
  ~/.local/share/onlyoffice/desktopeditors/data/sdkjs-plugins/{02237390-6EB3-41F7-835F-2A89DC8928C2}
```

### Flatpak

```sh
~/.var/app/org.onlyoffice.desktopeditors/data/onlyoffice/desktopeditors/sdkjs-plugins/
```

Depois de copiar/criar o link, reinicie o ONLYOFFICE. O plugin aparece em
**Plugins**. Abra-o: ele conecta sozinho à sessão do documento (pelo nome do
arquivo; se só existe uma sessão, usa ela). Se houver mais de uma sessão com o
mesmo nome, escolha e clique em **Conectar**. Na primeira conexão ele lê o
texto do documento e manda para a ponte; a partir daí as sincronizações
aparecem no painel e são aplicadas em ~1 s.

## Instalação no ONLYOFFICE Docs (servidor)

Copie a pasta para `sdkjs-plugins` do servidor:

```sh
/var/www/onlyoffice/documentserver/sdkjs-plugins/
```

ou, no Windows:

```bat
%ProgramFiles%\ONLYOFFICE\DocumentServer\sdkjs-plugins\
```

Em Docker, monte a pasta como volume. O plugin também pode ser carregado por
`editorConfig.plugins.pluginsData` com a URL do `config.json`.

## Desenvolvimento

O plugin usa o SDK oficial via CDN:

```html
<script src="https://onlyoffice.github.io/sdkjs-plugins/v1/plugins.js"></script>
```

Se o ambiente for offline, baixe o `plugins.js` e sirva localmente.

Para testar sem instalar, use um symlink (acima) ou o Plugin Manager do
ONLYOFFICE apontando para a pasta.

## Como o plugin fala com a ponte

`http://127.0.0.1:47123`, servido pela ponte que o Matuta inicia dentro do
próprio processo (`startBridge()`). Requisitos:

- o Matuta precisa estar aberto (ou `npm start` em desenvolvimento);
- CORS é liberado pela ponte;
- no ONLYOFFICE Docs servido por HTTPS, o navegador pode bloquear chamadas
  para `http://127.0.0.1` (mixed content). Nesse caso use HTTPS ou um proxy.

## Como a edição é aplicada

O plugin não usa `executeMethod` para o texto: tudo passa por um único
`Asc.plugin.callCommand`, que executa a função no contexto do editor com a
Office API disponível.

```js
Asc.plugin.callCommand(core.officeApplyCommand, false, true, callback);
```

- `false` no segundo argumento é importante: `true` fecharia a janela do plugin
  depois de cada edição.
- `Asc.scope.buffbuffEdit` leva a edição para dentro do comando.
- O comando lê os parágrafos, confere os `expect` de todas as operações e só
  então aplica. Se algo mudou, devolve `CONFLICT` **sem tocar no documento**.
- A edição inteira roda em uma chamada, o que na prática vira um passo de
  undo.
- O retorno é o texto final dos parágrafos; o plugin manda isso no `ack` para o
  ponte atualizar a base.

Os parágrafos são enumerados com `ApiDocument.GetElementsCount()` +
`ApiDocument.GetElement(i)` e, para cada tabela, `GetRowsCount()/GetRow()` +
`GetCellsCount()/GetCell()` + `ApiTableCell.GetContent()` (recursivo, para
tabela aninhada). O leitor de `.docx` da ponte percorre a mesma ordem —
parágrafos filhos de `<w:body>` e de `<w:tc>` —, então os índices batem. Caixa
de texto/forma e conteúdo controlado ficam de fora dos dois lados.

O texto é lido com `GetText({ NewLineSeparator: '\n', Numbering: false })`.
O `Numbering` vem **ligado** por padrão e faria o editor devolver `"1.\t"` ou
`"•\t"` nos parágrafos de lista. O `.docx` guarda a numeração fora do texto
(`w:numPr`), então o leitor da ponte não vê esse prefixo; sem desligar o
`Numbering`, todo parágrafo numerado entra no diff como “alterado” (e a
sincronização nunca converge, porque o prefixo continua lá depois do
`SetText`).

### Idempotência

O plugin guarda os ids de edições já aplicadas em memória e em `localStorage`.
Se a ponte reentregar a mesma edição (timeout de ack, por exemplo), o plugin
não aplica de novo: só relê o documento e confirma.

### Limitações

- `SetText` troca o conteúdo do parágrafo; formatação inline (negrito no meio
  do parágrafo) se perde no parágrafo alterado.
- Tabelas e cabeçalhos/rodapés não entram no sync.
- O plugin precisa da ponte em `127.0.0.1:47123` (ou `window.BUFFBUFF_URL`).
  No ONLYOFFICE Docs em HTTPS, mixed content pode bloquear; use HTTPS/proxy.

## Celular

Os apps nativos **ONLYOFFICE Documents** (iOS/Android) existem, mas a API de
plugins do ONLYOFFICE é documentada para **desktop e web (Docs)**. Os apps
nativos não oferecem instalação de plugins. No celular:

- use o fallback (salvar/compartilhar uma cópia), ou
- acesse o ONLYOFFICE Docs pelo navegador, com o plugin instalado no servidor.

Não é possível, no estado atual, criar um plugin nativo para iOS/Android.
