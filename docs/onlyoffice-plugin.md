# Plugin do ONLYOFFICE

O plugin é HTML/JS puro e usa o SDK oficial (`window.Asc.plugin`). Ele não
grava no arquivo: aplica as operações no documento aberto.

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
~/.local/share/onlyoffice/desktopeditors/sdkjs-plugins/
```

```sh
ln -s /caminho/para/buffbuff/plugin \
  ~/.local/share/onlyoffice/desktopeditors/sdkjs-plugins/{02237390-6EB3-41F7-835F-2A89DC8928C2}
```

### Flatpak

```sh
~/.var/app/org.onlyoffice.desktopeditors/data/onlyoffice/desktopeditors/sdkjs-plugins/
```

Depois de copiar/criar o link, reinicie o ONLYOFFICE. O plugin aparece em
**Plugins**. Abra-o, escolha a sessão e clique em **Conectar**.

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

## Como o plugin fala com o daemon

`http://127.0.0.1:47123`. Requisitos:

- o daemon precisa estar rodando (`npm start`);
- CORS é liberado pelo daemon;
- no ONLYOFFICE Docs servido por HTTPS, o navegador pode bloquear chamadas
  para `http://127.0.0.1` (mixed content). Nesse caso use HTTPS ou um proxy.

## Celular

Os apps nativos **ONLYOFFICE Documents** (iOS/Android) existem, mas a API de
plugins do ONLYOFFICE é documentada para **desktop e web (Docs)**. Os apps
nativos não oferecem instalação de plugins. No celular:

- use o fallback (salvar/compartilhar uma cópia), ou
- acesse o ONLYOFFICE Docs pelo navegador, com o plugin instalado no servidor.

Não é possível, no estado atual, criar um plugin nativo para iOS/Android.
