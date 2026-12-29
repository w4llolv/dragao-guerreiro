# Guia de identidade dos apps

Padrão visual e de interface dos aplicativos pessoais (Dragão Guerreiro, Pit Stop, Beri Finanças e os próximos).
O **Dragão Guerreiro é a referência**: os valores abaixo são os que ele usa hoje (v8.9.1).

**Como usar:** antes de criar ou mudar uma tela em qualquer app, leia este arquivo.
Link direto: https://raw.githubusercontent.com/w4llolv/dragao-guerreiro/main/IDENTIDADE.md

Quando um app precisar de algo diferente, a exceção fica anotada no README dele. Quando o padrão mudar, muda aqui primeiro.

## 1. Princípios

1. **Celular primeiro.** Referência: 412 px de largura (Poco X7 Pro). No computador, a mesma visão do celular.
2. **Texto curto e ícone.** Botão tem ícone e no máximo 2 palavras; em listas, só o ícone.
3. **Uma ação principal por tela**, em dourado.
4. **Tela ou seção nova começa recolhida**, com botão para expandir.
5. **O título nunca divide a linha com botões** a ponto de quebrar.
6. **Nada muda de lugar sem pedido.** Ajuste visual não altera função nem os títulos principais.

## 2. Cores

Tema escuro único.

| Token | Valor | Uso |
|---|---|---|
| `--bg` | `#11151c` | Fundo da página |
| `--card-bg` | `#1b222d` | Cartões e janelas |
| `--surface-raised` | `#252e3b` | Botões comuns e áreas elevadas |
| `--borda-sutil` | `#39414d` | Bordas |
| `--text` | `#e7eaf0` | Texto |
| `--text-muted` | `#a9b4c3` | Texto secundário |
| `--primary` | `#d8b45a` | Dourado da marca: ação principal, item ativo |
| `--accent` | `#78663a` | Dourado escuro: detalhes e bordas de destaque |
| `--success` | `#63c69a` | Concluído, na meta |
| `--warning` | `#e5ae55` | Atenção |
| `--danger` | `#e16b68` | Erro, excluir |
| `--info` | `#6e9fd6` | Informação |

- Sobre o dourado, o texto é `#141414`.
- **Dourado não é alerta.** Prazo e urgência usam `--u-atencao` (`#d9a24a`) e `--u-perigo` (`#e8745f`).
- **Vermelho só para destruir**, e preenchido só dentro da janela de confirmação.
- Cor sempre por token. Código novo não leva cor escrita à mão.
- Cor própria de um assunto (ex.: `--medical` `#9b8ad6`, lesões no Dragão) fica só no app que precisa dela.

## 3. Texto

- Fonte: `Inter, 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif`.
- Tamanhos: **22** (tela), **20** (janela), **16** (título de cartão), **14** (texto), **13** (apoio), **12** (mínimo).
- Altura de linha entre 1,3 e 1,5.
- CAIXA ALTA só em rótulo de até 2 palavras.
- Português do Brasil, frase direta, sem ponto final em botão ou título.

## 4. Medidas

| Item | Valor |
|---|---|
| Espaçamentos | 4, 8, 12, 16, 24 px |
| Canto de cartão e janela | 16 px (`--r-card`) |
| Canto de botão e campo | 12 px (`--r-botao`) |
| Filtro e etiqueta | arredondado total (999 px) |
| Área de toque | 48 px; mínimo 44 px |
| Distância entre botões | 8 px ou mais |
| Sombra de cartão | `0 8px 24px rgba(0,0,0,.18)` |

## 5. Ícones

- Desenho em SVG de traço único: grade 24×24, traço 2 px, pontas arredondadas, cor do texto (`currentColor`).
- A coleção está no início de `apps-script/Index.html` (`<symbol id="i-…">`). Copie de lá antes de desenhar outro.
- Tamanhos: 1,2em no texto, 22 px em botão só de ícone, 1,5em na barra de baixo.
- Emoji não entra em botão ou menu novo. Pode ficar em conteúdo e em ilustração do tema.
- Botão só de ícone sempre tem `aria-label`.

## 6. Botões

| Tipo | Aparência | Quando |
|---|---|---|
| Principal | Dourado preenchido | Um por tela ou janela |
| Comum | Fundo elevado com borda | Alternativas |
| Só ícone | Transparente, 48×48 | Ações repetidas em listas |
| Destrutivo | Ícone ou texto vermelho; preenchido só na confirmação | Excluir, descartar |

## 7. Navegação

- **Barra de baixo:** o que se usa todo dia, até 4 itens, com ícone e nome.
- **Topo:** um botão só, o **⋮**. Tudo que não é do dia a dia fica dentro dele.

Ordem do menu ⋮:

1. Cartão do **perfil**.
2. Grupo do **assunto do app** (no Dragão, "Treino").
3. **Ajustes:** Preferências, Backup e manutenção.
4. **Aplicativo:** Instalar no celular, Novidades e **Sobre, sempre por último**.

## 8. Janelas

- ✕ no canto superior direito, sempre.
- Confirmação usa "Cancelar" e o nome da ação ("Excluir"), nunca "Sim" e "Não".
- Ação que apaga dados pede confirmação. Ação pequena mostra um aviso rápido.
- Em janela longa, o botão principal fica fixo embaixo.

## 9. Sobre e Novidades

**Sobre**, nesta ordem: logo, nome do app, `versão X.Y`, uma frase do que ele faz, crédito e onde ficam os dados.

Crédito, igual em todos:

> Criado por **Wallace Oliveira**
> <br>Desenvolvido pelo Claude (Anthropic)

Em duas linhas, no tamanho normal do texto. Onde couber em uma linha só (ex.: no computador):
"Criado por Wallace Oliveira - Desenvolvido pelo Claude (Anthropic)".

**Novidades** é o nome do histórico de versões (não "Releases"). Fica no `CHANGELOG.md`: versão mais nova em cima,
no formato `## 8.6 (24/12/2026)`, com o efeito para quem usa em negrito e sem termo técnico.

## 10. Página de abertura (PWA)

- Logo, nome, uma frase, botão "Abrir aplicativo" e a versão, lida de `versao.json`.
- Mesmas cores do app: fundo `#11151c`, botão `#d8b45a` com texto `#141414`.
- `theme_color` e `background_color` do `manifest.json` iguais ao fundo.
- Ícones de 192 e 512 px, nas versões normal e *maskable*.

## 11. Bloco para copiar

```css
:root {
  --bg: #11151c;
  --card-bg: #1b222d;
  --surface-raised: #252e3b;
  --borda-sutil: #39414d;
  --text: #e7eaf0;
  --text-muted: #a9b4c3;
  --primary: #d8b45a;
  --accent: #78663a;
  --success: #63c69a;
  --warning: #e5ae55;
  --danger: #e16b68;
  --info: #6e9fd6;
  --u-atencao: #d9a24a;
  --u-perigo: #e8745f;
  --r-card: 16px;
  --r-botao: 12px;
  --shadow-card: 0 8px 24px rgba(0, 0, 0, .18);
}
```

## 12. Onde o Dragão ainda não segue o guia

Fica para a fase visual da versão 9:

- a página de abertura usa ciano (`#66fcf1`) e fundo `#0b0c10`, da identidade antiga;
- há tamanhos de letra e cantos fora da escala;
- parte das cores está escrita à mão, sem token;
- ainda há emojis em botões e menus.
