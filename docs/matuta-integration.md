# Contrato com o Matuta

O lado do Matuta é simples: depois de editar o `.docx` com a biblioteca de
docx, entregue o **estado novo** ao buffbuff. O daemon calcula o diff e o
plugin aplica no documento aberto.

## Regra de ouro

**Não grave no arquivo que está aberto no ONLYOFFICE.** O editor tem o
documento na memória e vai sobrescrever o arquivo no próximo salvamento.
Mande o conteúdo por um destes caminhos:

1. `contentBase64` — o `.docx` inteiro no corpo (recomendado: sem arquivo
   temporário);
2. `paragraphs` — só o texto dos parágrafos, se você já tem isso da biblioteca;
3. `filePath` — uma **cópia** do `.docx` em disco (nunca o arquivo aberto).

## 1. Criar/reaproveitar a sessão

```js
const BASE = 'http://127.0.0.1:47123';

const created = await fetch(`${BASE}/v1/sessions`, {
  method: 'POST',
  headers: { 'content-type': 'application/json' },
  body: JSON.stringify({
    filePath: '/caminho/contrato.docx', // identifica a sessão
    editor: 'onlyoffice',
    title: 'contrato.docx'
  })
}).then((response) => response.json());

const sessionId = created.session.id;
```

`POST /v1/sessions` é idempotente para o mesmo `filePath` + `editor`: chamar de
novo devolve a mesma sessão.

## 2. Depois de editar, sincronizar

### Opção A: `.docx` em memória (recomendado)

```js
import { readFile } from 'node:fs/promises';

// Depois de a biblioteca de docx gerar o arquivo novo (uma cópia):
const bytes = await readFile('/tmp/contrato-editado.docx');

const response = await fetch(`${BASE}/v1/sessions/${sessionId}/sync`, {
  method: 'POST',
  headers: { 'content-type': 'application/json' },
  body: JSON.stringify({
    contentBase64: bytes.toString('base64'),
    source: 'matuta'
  })
});

const result = await response.json();
// result.queued === true  -> há uma edição na fila do plugin
// result.queued === false -> já estava igual, ou o plugin ainda não conectou
```

### Opção B: parágrafos já extraídos

```js
const paragraphs = contrato.paragraphs.map((paragraph) => paragraph.text);

await fetch(`${BASE}/v1/sessions/${sessionId}/sync`, {
  method: 'POST',
  headers: { 'content-type': 'application/json' },
  body: JSON.stringify({ paragraphs, source: 'matuta' })
});
```

A lista precisa ser a mesma que o ONLYOFFICE enxerga: **parágrafos de corpo**,
na ordem do documento. Tabelas, cabeçalhos, rodapés e notas ficam de fora por
enquanto. A opção A evita divergência porque a extração é feita pelo daemon
com a mesma regra do plugin.

### Opção C: cópia em disco

```js
await fetch(`${BASE}/v1/sessions/${sessionId}/sync`, {
  method: 'POST',
  headers: { 'content-type': 'application/json' },
  body: JSON.stringify({ filePath: '/tmp/contrato-editado.docx' })
});
```

Se usar essa opção, grave primeiro num arquivo temporário e renomeie
(`rename` é atômico no mesmo sistema de arquivos). Assim o daemon nunca lê um
`.docx` pela metade.

## 3. O que acontece depois

1. O daemon guarda o alvo e, se o plugin já reportou o texto atual, gera as
   operações na hora.
2. O plugin busca a edição (polling de ~800 ms), confere o texto e aplica.
3. O plugin confirma com o texto final; o daemon atualiza a base.

Se o plugin ainda não estava conectado, `queued` vem `false` com
`reason: "waiting-for-plugin"`. O alvo fica guardado e vira diff quando o
painel conectar. Não precisa reenviar. Se já havia uma sincronização na mão do
plugin, `reason` vem `"delivery-in-progress"` e o alvo novo é aplicado logo
depois do ack.

## Conflitos

O usuário pode editar o documento entre duas sincronizações. Se isso
acontecer, o plugin aborta com `CONFLICT` (sem tocar no documento) e manda o
texto real. O daemon recalcula o diff contra esse texto e reenfileira
automaticamente (até 2 tentativas). Para o Matuta, o comportamento é
transparente: o estado que ele mandou por último é o que vence.

Se o documento continuar mudando e as tentativas acabarem, a sessão fica com
`sync.attempts` no limite e `pending: 0`; a próxima chamada de `/sync` começa
de novo.

## Quando sincronizar

- Depois de salvar/gerar o `.docx` editado, e não a cada tecla.
- Se o Matuta salvar várias vezes em sequência, pode mandar todas: o daemon
  substitui as sincronizações que ainda não foram entregues, então o documento
  converge para o último estado.
- Se quiser mostrar o estado na interface do Matuta, consulte
  `GET /v1/sessions/:id`:

```json
{
  "session": {
    "status": "pending",
    "pending": 1,
    "document": { "paragraphs": 42, "syncedAt": 1764700000000 },
    "sync": { "target": 43, "attempts": 0 },
    "lastResult": { "ok": true, "code": "OK", "applied": 2 }
  }
}
```

## Erros que o Matuta deve tratar

| HTTP | Código | O que fazer |
|---|---|---|
| `501` | `EDITOR_UNSUPPORTED` | editor sem edição ao vivo: cair no “Salvar como” |
| `409` | `EDITOR_LOCKED` | arquivo bloqueado: “Salvar como” |
| `422` | `DOCX_INVALID` | o `.docx` enviado não abriu; mandar `paragraphs` ou mostrar erro |
| `404` | `SESSION_NOT_FOUND` | recriar a sessão |
| `400` | `BAD_REQUEST` | payload inválido (texto, base64, operações) |

## Ainda não existe

- Autenticação (token por sessão) — qualquer processo local fala com o daemon.
- Casamento automático sessão ↔ documento; hoje o usuário escolhe a sessão no
  painel do plugin.
- Sync de tabelas/cabeçalhos/rodapés e formatação inline dentro do parágrafo.
