/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Base: menu, normalização de texto e esquema das abas
 * ============================================================================
 * Peças usadas por praticamente todos os módulos:
 *   - onOpen(): menu 🐉 da planilha (ferramentas de manutenção);
 *   - normTexto_ / normChaveExata_: comparação de nomes sem acento, pontuação,
 *     maiúsculas e palavras de ligação (é assim que o app reconhece fichas e exercícios);
 *   - normParseSeries_ / normParseSegmento_: leitura do texto de séries
 *     "[S1: 20kg×10 | S2: Nv.3×12 | ...]" que o app envia ao salvar um treino;
 *   - EST_ABAS / EST_CAB: nomes e colunas das abas do modelo de dados;
 *   - estId_: geração de IDs com prefixo (FI-007, EX-131, SR-00215...).
 *
 * O Apps Script junta todos os .gs num escopo global único: um "const" com o mesmo
 * nome em dois arquivos impede o projeto inteiro de carregar.
 */

// ---------------------------------------------------------------------------
// Menu da planilha
// ---------------------------------------------------------------------------
/**
 * Gatilho simples do Google Sheets: monta o menu 🐉 Dragão Guerreiro ao abrir a planilha.
 * Os itens são ferramentas de manutenção (backup, integridade, diagnóstico, fusões e abas).
 * Sem interface (execução por gatilho ou pelo editor) a chamada é ignorada em silêncio.
 */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu("🐉 Dragão Guerreiro")
      .addItem("Criar backup agora", "criarBackupPlanilha")
      .addSeparator()
      .addItem("Verificar integridade dos dados", "verificarIntegridade")
      .addItem("Reparar referências…", "repararReferencias")
      .addItem("Diagnóstico do app (código chegou inteiro?)", "diagnosticarApp")
      .addSeparator()
      .addItem("Desfazer uma fusão…", "desfazerFusao")
      .addSeparator()
      .addItem("Auditar abas da planilha", "auditarPlanilha")
      .addItem("Faxina: apagar abas descartáveis…", "faxinaAbasDescartaveis")
      .addItem("Esconder abas que só o app usa", "ocultarAbasTecnicas")
      .addItem("Mostrar todas as abas", "mostrarTodasAsAbas")
      .addToUi();
  } catch (e) { /* sem interface (ex.: execução por gatilho) */ }
}

// ---------------------------------------------------------------------------
// Texto: comparação de nomes sem acento, pontuação nem palavrinhas
// ---------------------------------------------------------------------------
const NORM_STOPWORDS_ = { de: 1, da: 1, do: 1, das: 1, dos: 1, e: 1, ou: 1, com: 1, na: 1, no: 1, a: 1, o: 1, em: 1, para: 1, por: 1 };

/**
 * Normaliza um texto para comparação: sem acento, minúsculo e só letras/números
 * separados por um espaço.
 * @param {*} valor Qualquer valor (null/undefined viram texto vazio).
 * @returns {string} Texto normalizado (ex.: "Força A (Superior)" → "forca a superior").
 */
function normTexto_(valor) {
  return String(valor === null || valor === undefined ? "" : valor)
    .normalize("NFD").replace(/[̀-ͯ]/g, "")
    .toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
}

/**
 * Chave de comparação de nomes: normTexto_ sem as palavras de ligação
 * (de, da, do, e, ou, com, na, no...). Dois nomes com a mesma chave são o mesmo item.
 * @param {*} valor Nome da ficha, exercício etc.
 * @returns {string} Chave exata (ex.: "Rosca Direta com Halteres" → "rosca direta halteres").
 */
function normChaveExata_(valor) {
  return normTexto_(valor).split(" ").filter(t => t && !NORM_STOPWORDS_[t]).join(" ");
}

/**
 * Reconhece se a observação de um exercício está no formato de séries gravado pelo app
 * ("[S1: 20kg × 10 | S2: Nv.3 × 12 | S3: 15 reps | S4: 45 seg]").
 * @param {string} obs Texto da observação.
 * @returns {{formato: ("vazio"|"livre"|"series"|"series_parcial"), series: number, total?: number}}
 *   formato "series" quando todos os segmentos foram entendidos; "series_parcial" quando só parte.
 */
function normParseSeries_(obs) {
  const texto = String(obs || "").trim();
  if (!texto) return { formato: "vazio", series: 0 };
  const m = texto.match(/^\[\s*(S\d+\s*:[^\]]*)\]$/i);
  if (!m) return { formato: "livre", series: 0 };
  const segmentos = m[1].split("|").map(s => s.trim()).filter(Boolean);
  let ok = 0;
  segmentos.forEach(seg => {
    const corpo = seg.replace(/^S\d+\s*:\s*/i, "");
    if (/[\d.,]+\s*kg\s*[×x]\s*[\d.,]+/i.test(corpo) ||
        /nv\.?\s*[\d.,]+\s*[×x]\s*[\d.,]+/i.test(corpo) ||
        /[\d.,]+\s*reps?\b/i.test(corpo) ||
        /[\d.,]+\s*seg\b/i.test(corpo)) ok++;
  });
  if (ok === segmentos.length && ok > 0) return { formato: "series", series: ok };
  return { formato: "series_parcial", series: ok, total: segmentos.length };
}

/**
 * Converte um número escrito com vírgula ou ponto.
 * @param {*} txt Texto numérico ("12,5").
 * @returns {(number|string)} O número, ou "" se não for numérico.
 */
function normNumSerie_(txt) {
  const n = parseFloat(String(txt).replace(",", "."));
  return isNaN(n) ? "" : n;
}

/**
 * Lê um segmento de série ("S2: 20kg×10", "S1: Nv.3×12", "S3: 15 reps", "S4: 45s").
 * @param {string} seg Segmento individual, com ou sem o prefixo "Sn:".
 * @returns {{carga: (number|string), reps: (number|string), tempo: (number|string), nivel: (number|string), ok: boolean}}
 *   Campos não informados ficam "". ok = segmento reconhecido.
 */
function normParseSegmento_(seg) {
  const corpo = String(seg).replace(/^S\d+\s*:\s*/i, "").trim();
  const r = { carga: "", reps: "", tempo: "", nivel: "", ok: false };
  let m = corpo.match(/([\d.,]+)\s*kg\s*[×x]\s*([\d.,]+)/i);
  if (m) { r.carga = normNumSerie_(m[1]); r.reps = normNumSerie_(m[2]); r.ok = true; return r; }
  m = corpo.match(/nv\.?\s*([\d.,]+)\s*[×x]\s*([\d.,]+)/i);
  if (m) { r.nivel = normNumSerie_(m[1]); r.reps = normNumSerie_(m[2]); r.ok = true; return r; }
  m = corpo.match(/([\d.,]+)\s*reps?\b/i);
  if (m) { r.reps = normNumSerie_(m[1]); r.ok = true; return r; }
  m = corpo.match(/([\d.,]+)\s*(seg|s)\b/i);
  if (m) { r.tempo = normNumSerie_(m[1]); r.ok = true; return r; }
  return r;
}

// ---------------------------------------------------------------------------
// Esquema das abas do modelo de dados (nome da aba e cabeçalho, coluna a coluna)
// ---------------------------------------------------------------------------
const EST_ABAS = {
  modalidades: "Modalidades", fichas: "Fichas", exercicios: "Exercícios", fichaEx: "Ficha_Exercícios",
  apelidos: "Apelidos", sessoes: "Sessões", series: "Séries", rotina: "Rotina"
};

const EST_CAB = {
  modalidades: ["Modalidade_ID", "Nome", "Conta_Dia_Ativo", "Conta_Musculacao", "Meta_Hall", "Meta_Mensal", "Unidade_Principal", "Ativa", "Nome_Exibicao"],
  fichas: ["Ficha_ID", "Nome", "Modalidade_ID", "Grupo_Impacto", "Descricao", "Icone", "Conta_Dia_Ativo", "Conta_Musculacao", "Meta_Hall", "Status"],
  exercicios: ["Exercicio_ID", "Nome", "Foco_Muscular", "Como_Fazer", "Midia_Link", "Midia_Visual", "Status", "Origem"],
  fichaEx: ["Ficha_ID", "Ordem", "Exercicio_ID", "Prescricao"],
  apelidos: ["Apelido_ID", "Tipo", "Nome_Antigo", "Contexto_Treino", "Destino_ID", "Destino_Nome", "Acao", "Confianca", "Decisao_Usuario", "Origem"],
  sessoes: ["Sessao_ID", "Data", "Hora_Inicio", "Hora_Fim", "Ficha_ID", "Modalidade_ID", "Origem", "Agenda_Linha", "Observacao", "Revisar"],
  series: ["Serie_ID", "Sessao_ID", "Exercicio_ID", "Ordem", "Serie_N", "Origem_Exercicio", "Carga_kg", "Reps", "Tempo_seg", "Distancia_km", "Nivel", "Observacao"],
  rotina: ["Rotina_ID", "Dia_Semana", "Turno", "Modalidade_ID", "Ficha_ID", "Tipo", "Presencial", "Status", "Ativa"]
};

/**
 * Monta um ID com prefixo e zeros à esquerda.
 * @param {string} prefixo Prefixo do ID (FI, EX, SR, SE, AP...).
 * @param {number} n Número sequencial.
 * @param {number} largura Quantidade mínima de dígitos.
 * @returns {string} ID formatado (estId_("FI", 7, 3) → "FI-007").
 */
function estId_(prefixo, n, largura) {
  let s = String(n);
  while (s.length < largura) s = "0" + s;
  return prefixo + "-" + s;
}
