# Dragão Guerreiro

Casca (PWA) do aplicativo pessoal de treinos **Dragão Guerreiro**, publicada no GitHub Pages:
https://w4llolv.github.io/dragao-guerreiro/

O aplicativo em si roda no **Google Apps Script** (planilha + Web App). Este repositório guarda a página
de abertura instalável, as imagens que o app carrega e o **código completo e mais atual** do app: a cada
versão enviada para colar no Apps Script, a pasta `apps-script/` é atualizada junto.

## Instalar no celular

Abra a página acima no celular:

- **Android (Chrome):** ⋮ > **Instalar app**.
- **iPhone (Safari):** Compartilhar > **Adicionar à Tela de Início**.

## Arquivos

| Caminho | Para que serve |
|---|---|
| `apps-script/` | Código do app, igual ao do projeto no Apps Script (`.gs`, `Index`, `Estilo`, `Scripts`, `GooglePicker`). |
| `IDENTIDADE.md` | Guia de identidade dos apps (cores, textos, ícones, botões, menu, Sobre). Vale para todos; o Dragão é a referência. |
| `CHANGELOG.md` | Novidades: o que mudou em cada versão (é o que abre no menu ⋮ do app). |
| `versao.json` | Versão mostrada na página de abertura. |
| `index.html` | Página de abertura com o botão "Abrir aplicativo" (link do Web App do Apps Script). |
| `manifest.json` | Configuração de instalação do PWA (nome, cores, ícones). |
| `service-worker.js` | Guarda a página de abertura em cache. O app continua precisando de internet. |
| `icons/` | Ícones do PWA (192 e 512 px; as versões *maskable* têm margem para ícones adaptáveis do Android). |
| `img/` | Imagens do destaque "Treino de hoje" no Palácio de Jade, uma por categoria (1200×675, WebP). |
| `.nojekyll` | Faz o GitHub Pages publicar os arquivos como estão. |

## Imagens do Palácio (`img/`)

`artes-marciais`, `futebol`, `corrida`, `cardio`, `funcional`, `musculacao`, `quadra-e-areia`,
`natacao` e `livre` (dia sem treino). Para trocar uma imagem, envie outra com o **mesmo nome**
(1200×675, `.webp`, até ~150 KB).

## Se a página de abertura mostrar uma versão antiga

O número vem de `versao.json`, publicado pelo GitHub Pages, e é separado da versão instalada no Apps Script
(essa aparece no Sobre do app). Veja em **Actions** se a última publicação terminou; se ficou presa na fila,
cancele e envie qualquer mudança para a `main`.

## Se a implantação do Apps Script mudar de endereço

Atualize o `href` do botão em `index.html`. Ao mudar arquivos da casca, suba o número em
`CACHE_NAME` no `service-worker.js` para os celulares baixarem a versão nova.
