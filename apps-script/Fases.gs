/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Plano do exame: fases, prescrição por fase e semana-modelo
 * ============================================================================
 * Três abas de configuração (editáveis direto na planilha):
 *
 *   Fases               → Fase_ID | Nome | Tipo | Inicio | Fim | Semanas_Leves | Volume_Leve | Observacao
 *                         Tipo: adaptacao, base, forca, especifica, polimento, transicao — ou "recesso"
 *                         (pausa do Kung Fu, pode cruzar uma fase). Semanas_Leves: segundas-feiras
 *                         separadas por ";" ou "todas". Volume_Leve: % das séries numa semana leve (60).
 *   Prescrições por Fase → Ficha_ID | Exercicio_ID | Fase (tipo) | Prescricao | Observacao
 *                         Troca a prescrição da ficha durante aquela fase. Sem linha = vale a da ficha.
 *   Semana Modelo       → Familia | Dia | Turno | Ficha_ID | Ficha_Nome | Observacao
 *                         Familia: "kungfu" (semana com Kung Fu) ou "div6" (recesso: semana sem esporte).
 *
 * O app mostra a prescrição já ajustada (Biblioteca e ficha de execução). O editor de
 * fichas continua editando a prescrição de base. Semana leve: só fichas de musculação
 * (Conta_Musculacao = SIM) têm as séries reduzidas.
 *
 * Sem as abas, tudo funciona como antes (sem fase).
 */

const FASE_ABA = "Fases";
const FASE_CAB = ["Fase_ID", "Nome", "Tipo", "Inicio", "Fim", "Semanas_Leves", "Volume_Leve", "Observacao"];
const FASE_PRESC_ABA = "Prescrições por Fase";
const FASE_PRESC_CAB = ["Ficha_ID", "Exercicio_ID", "Fase", "Prescricao", "Observacao"];
const FASE_MODELO_ABA = "Semana Modelo";
const FASE_MODELO_CAB = ["Familia", "Dia", "Turno", "Ficha_ID", "Ficha_Nome", "Observacao"];
const FASE_TIPOS = {
  adaptacao: { nome: "Adaptação", icone: "🌱" }, base: { nome: "Base", icone: "🧱" }, forca: { nome: "Força", icone: "🏋️" },
  especifica: { nome: "Específica do exame", icone: "🥋" }, polimento: { nome: "Polimento", icone: "✨" }, transicao: { nome: "Transição", icone: "🍃" }
};
const FASE_DIAS = ["Domingo", "Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado"];

/**
 * Data de célula (Date, "AAAA-MM-DD" ou "DD/MM/AAAA") em texto ISO.
 * @param {*} v Valor da célula.
 * @returns {string} "AAAA-MM-DD".
 */
function faseIso_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd");
  const s = String(v || "").trim();
  const br = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(s);
  return br ? br[3] + "-" + br[2] + "-" + br[1] : s.substring(0, 10);
}
/**
 * Soma dias a uma data ISO (em UTC, sem efeito de horário de verão).
 * @param {string} iso Data (AAAA-MM-DD).
 * @param {number} n Dias (negativo subtrai).
 * @returns {string} Nova data (AAAA-MM-DD).
 */
function faseSomarDias_(iso, n) {
  const d = new Date(iso + "T12:00:00Z"); d.setUTCDate(d.getUTCDate() + n);
  return d.toISOString().slice(0, 10);
}
/**
 * Segunda-feira da semana de uma data.
 * @param {string} iso Data (AAAA-MM-DD).
 * @returns {string} Segunda-feira (AAAA-MM-DD).
 */
function faseSegunda_(iso) {
  const d = new Date(iso + "T12:00:00Z"), dow = d.getUTCDay();
  return faseSomarDias_(iso, dow === 0 ? -6 : 1 - dow);
}
/**
 * Dias corridos entre duas datas ISO.
 * @param {string} a Data inicial.
 * @param {string} b Data final.
 * @returns {number} b − a em dias.
 */
function faseDiasEntre_(a, b) { return Math.round((new Date(b + "T12:00:00Z") - new Date(a + "T12:00:00Z")) / 86400000); }

/**
 * Fases e pausas do Kung Fu (recessos) da aba Fases, ordenadas pela data de início.
 * @param {Spreadsheet} ss Planilha.
 * @returns {{fases: Array<{linha: number, id: string, nome: string, tipo: string, ini: string, fim: string, obs: string,
 *   todasLeves: boolean, leves: string[], volume: number}>, recessos: Array<{linha: number, id: string, nome: string, ini: string, fim: string}>}}
 *   leves = segundas-feiras das semanas leves; volume = % das séries numa semana leve.
 */
function fasesLer_(ss) {
  const aba = obterAba_(ss, FASE_ABA);
  const out = { fases: [], recessos: [] };
  if (!aba || aba.getLastRow() < 2) return out;
  aba.getRange(2, 1, aba.getLastRow() - 1, FASE_CAB.length).getValues().forEach((r, i) => {
    const tipo = normTexto_(r[2]).replace(/\s+/g, "");
    const ini = faseIso_(r[3]), fim = faseIso_(r[4]);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(ini) || !/^\d{4}-\d{2}-\d{2}$/.test(fim) || fim < ini) return;
    const item = { linha: i + 2, id: String(r[0] || "").trim(), nome: String(r[1] || "").trim(), tipo: tipo, ini: ini, fim: fim, obs: String(r[7] || "").trim() };
    if (tipo === "recesso") { out.recessos.push(item); return; }
    if (!FASE_TIPOS[tipo]) return;
    const lev = r[5] instanceof Date ? faseIso_(r[5]) : String(r[5] || "").trim();   // v7.3: uma data só pode virar Date
    item.todasLeves = normTexto_(lev) === "todas";
    item.leves = item.todasLeves ? [] : lev.split(/[;,\s]+/).map(faseIso_).filter(x => /^\d{4}-\d{2}-\d{2}$/.test(x)).map(faseSegunda_);
    const vol = Number(String(r[6] === "" ? 60 : r[6]).replace(",", "."));
    item.volume = isNaN(vol) || vol <= 0 || vol > 100 ? 60 : vol;
    out.fases.push(item);
  });
  out.fases.sort((a, b) => a.ini.localeCompare(b.ini));
  return out;
}

/**
 * Fase do plano num dia, com semana atual, se é semana leve e se é recesso do Kung Fu.
 * @param {Spreadsheet} ss Planilha.
 * @param {string} iso Data (AAAA-MM-DD).
 * @param {Object=} dados Resultado de fasesLer_ (evita reler).
 * @returns {?{id: string, nome: string, tipo: string, icone: string, semana: number, totalSemanas: number, leve: boolean,
 *   volume: number, recesso: boolean, ini: string, fim: string}} null fora de qualquer fase e recesso.
 */
function faseDoDia_(ss, iso, dados) {
  dados = dados || fasesLer_(ss);
  const recesso = dados.recessos.some(r => iso >= r.ini && iso <= r.fim);
  const f = dados.fases.filter(x => iso >= x.ini && iso <= x.fim)[0];
  if (!f) return recesso ? { id: "", nome: "Recesso", tipo: "", icone: "🏖️", semana: 0, totalSemanas: 0, leve: false, volume: 100, recesso: true } : null;
  const seg = faseSegunda_(iso), segIni = faseSegunda_(f.ini);
  const semana = Math.floor(faseDiasEntre_(segIni, seg) / 7) + 1;
  const totalSemanas = Math.floor(faseDiasEntre_(segIni, faseSegunda_(f.fim)) / 7) + 1;
  const leve = f.todasLeves || f.leves.indexOf(seg) >= 0;
  return { id: f.id, nome: f.nome || FASE_TIPOS[f.tipo].nome, tipo: f.tipo, icone: FASE_TIPOS[f.tipo].icone, semana: semana, totalSemanas: totalSemanas,
    leve: leve, volume: leve ? f.volume : 100, recesso: recesso, ini: f.ini, fim: f.fim };
}

/**
 * Prescrições específicas por fase (aba Prescrições por Fase).
 * @param {Spreadsheet} ss Planilha.
 * @returns {Object<string,string>} "Ficha_ID|Exercicio_ID|tipo da fase" → prescrição.
 */
function prescricoesFase_(ss) {
  const aba = obterAba_(ss, FASE_PRESC_ABA);
  const mapa = {};
  if (!aba || aba.getLastRow() < 2) return mapa;
  aba.getRange(2, 1, aba.getLastRow() - 1, 4).getValues().forEach(r => {
    const fi = String(r[0] || "").trim(), ex = String(r[1] || "").trim().toUpperCase(), tipo = normTexto_(r[2]).replace(/\s+/g, "");
    const p = String(r[3] === undefined ? "" : r[3]).trim();
    if (fi && ex && tipo && p) mapa[fi + "|" + ex + "|" + tipo] = p;
  });
  return mapa;
}

/**
 * v8.5: quando um exercício é trocado na ficha, as prescrições por fase dele passam para o novo (sem isto, o
 * exercício novo perdia a prescrição das fases Força, Específica e Polimento). Uma linha que já exista para o
 * novo naquela fase é mantida.
 * @param {Spreadsheet} ss Planilha.
 * @param {string} fichaId Ficha.
 * @param {{id: string, nome: string}} antigo Exercício que saiu.
 * @param {{id: string, nome: string}} novo Exercício que entrou.
 * @returns {number} Quantas linhas mudaram.
 */
function faseTrocarExercicio_(ss, fichaId, antigo, novo) {
  const aba = obterAba_(ss, FASE_PRESC_ABA);
  if (!aba || aba.getLastRow() < 2) return 0;
  const vals = aba.getRange(2, 1, aba.getLastRow() - 1, FASE_PRESC_CAB.length).getValues();
  const de = String(antigo.id).trim().toUpperCase(), para = String(novo.id).trim().toUpperCase();
  const daFicha = r => String(r[0] || "").trim() === fichaId, ex = r => String(r[1] || "").trim().toUpperCase(), tipo = r => normTexto_(r[2]).replace(/\s+/g, "");
  const jaTem = {};
  vals.forEach(r => { if (daFicha(r) && ex(r) === para) jaTem[tipo(r)] = true; });
  let n = 0;
  vals.forEach((r, i) => {
    if (!daFicha(r) || ex(r) !== de || jaTem[tipo(r)]) return;
    aba.getRange(i + 2, 2).setValue(para);
    const obs = String(r[4] || "");
    if (obs.indexOf(antigo.nome) >= 0) aba.getRange(i + 2, 5).setValue(obs.replace(antigo.nome, novo.nome));
    n++;
  });
  return n;
}

/**
 * Reduz o número de séries para a semana leve ("A1 · 3x 8 a 12" com 60% → "A1 · 2x 8 a 12").
 * @param {string} presc Prescrição.
 * @param {number} volume Percentual (1 a 100).
 * @returns {string} Prescrição ajustada (mínimo 1 série).
 */
function faseReduzirSeries_(presc, volume) {
  return String(presc || "").replace(/(\d+)(\s*[xX])/, (m, n, x) => Math.max(1, Math.round(Number(n) * volume / 100)) + x);
}

/**
 * Prescrição que vale hoje para um exercício: a da fase (se houver) e, na semana leve,
 * séries reduzidas nas fichas de musculação.
 * @param {string} presc Prescrição de base da ficha.
 * @param {string} fichaId ID da ficha.
 * @param {string} exId ID do exercício.
 * @param {?Object} fase Resultado de faseDoDia_.
 * @param {boolean} ehMusculacao Ficha conta como musculação.
 * @param {Object<string,string>} mapa Resultado de prescricoesFase_.
 * @returns {{presc: string, mudou: boolean}}
 */
function faseAjustarPrescricao_(presc, fichaId, exId, fase, ehMusculacao, mapa) {
  if (!fase || !fase.tipo) return { presc: presc, mudou: false };
  let p = (mapa || {})[fichaId + "|" + String(exId).toUpperCase() + "|" + fase.tipo];
  let mudou = p !== undefined && p !== presc;
  if (p === undefined) p = presc;
  if (fase.leve && ehMusculacao && /\d+\s*[xX]/.test(p)) {
    const r = faseReduzirSeries_(p, fase.volume);
    if (r !== p) { p = r; mudou = true; }
  }
  return { presc: p, mudou: mudou };
}

/**
 * Rótulo curto da fase: "🧱 Base · sem 2/7 · leve".
 * @param {?Object} f Resultado de faseDoDia_.
 * @returns {string} "" sem fase.
 */
function faseRotulo_(f) {
  if (!f) return "";
  if (!f.tipo) return f.icone + " " + f.nome;
  return f.icone + " " + f.nome + " · sem " + f.semana + "/" + f.totalSemanas + (f.leve ? " · leve" : "") + (f.recesso ? " · recesso" : "");
}

// ---------------------------------------------------------------------------
// v7.2: fichas por papel — acha pelo nome atual OU por um apelido (renomear pelo editor não quebra)
// ---------------------------------------------------------------------------
const FASE_PAPEIS = {
  simulado: ["KF - Simulado", "Simulado do Exame"],
  parteFisica: ["KF - Parte Física", "Sem Kung Fu (Físico do Exame)", "Sem Kung Fu (Circuito)"],
  vespera: ["Véspera de Jogo ou Prova"],
  regenerativo: ["Bike Regenerativa"],
  manutencao: ["Manutenção sem Impacto"],
  kit: ["Kit Tornozelo", "Prevenção de Tornozelo"],
  kungFu: ["Kung Fu"],
  divida: ["Dívida Muscular"],                         // v7.3
  forcaA: ["Força A (Superior Completo)"],
  forcaC: ["Força C (Superior e Core)"],
  corridaLongao: ["Corrida Longão", "Esteira Longão"],        // v7.4: Modo Prova
  corridaRegen: ["Corrida Regenerativa", "Esteira Regenerativa"],
  corridaInt: ["Corrida Intervalada", "Esteira Intervalada"],
  corridaProva: ["Corrida Prova"],
  cardapio: ["Fisioterapia"]                              // v8.1: ficha "cardápio" (marca só o que fez)
};

/**
 * Fichas que cumprem cada papel no planejamento (simulado, parte física, véspera, regenerativo,
 * manutenção, kit tornozelo, Kung Fu, dívida, forças A/C, corridas...), achadas pelo nome ou por apelido.
 * Só fichas ativas entram. v8.1: o papel fica com o ID da ficha — renomear pelo editor cria o apelido do
 * nome antigo, então a ficha continua achada pelo nome original da lista.
 * @param {Spreadsheet} ss Planilha.
 * @returns {Object<string, {id: string, nome: string}>} Papel → ficha.
 */
function fasePapeis_(ss) {
  const fichas = {}, porNome = {}, apelido = {};
  datLer_(ss, EST_ABAS.fichas).forEach(r => {
    const id = String(r[0]).trim(), st = String(r[9] || "ativa").trim().toLowerCase();
    fichas[id] = { id: id, nome: String(r[1] || "").trim(), ativa: st === "ativa" };
    porNome[normChaveExata_(limparPrefixoTreino(r[1]))] = id;
  });
  datLer_(ss, EST_ABAS.apelidos).forEach(r => {
    if (normTexto_(r[1]) === "treino" && String(r[4] || "").trim()) apelido[normChaveExata_(limparPrefixoTreino(r[2]))] = String(r[4]).trim();
  });
  const out = {};
  Object.keys(FASE_PAPEIS).forEach(papel => {
    for (const n of FASE_PAPEIS[papel]) {
      const k = normChaveExata_(n), id = porNome[k] || apelido[k];
      if (id && fichas[id] && fichas[id].ativa) { out[papel] = { id: id, nome: fichas[id].nome }; break; }
    }
  });
  return out;
}

/**
 * Termômetro de pernas: duas aulas de Kung Fu de quinta seguidas (nas últimas 3 semanas) com
 * "pernas pesadas" → a ficha de perna perde 1 série nos exercícios de perna até a próxima quinta "ok".
 * @param {Spreadsheet} ss Planilha.
 * @param {string} hojeIso Data de referência.
 * @param {Object=} m Modelo de dados já carregado (datCarregar_).
 * @returns {{ativo: boolean, texto: string}}
 */
function faseTermometro_(ss, hojeIso, m) {
  m = m || datCarregar_(ss);
  const papeis = fasePapeis_(ss);
  const kfId = papeis.kungFu ? papeis.kungFu.id : "";
  const limite = faseSomarDias_(hojeIso, -21);
  const quintas = m.sessoes.filter(se => se.ficha === kfId && se.iso >= limite && se.iso <= hojeIso && new Date(se.iso + "T12:00:00Z").getUTCDay() === 4 && se.pernas)
    .sort((a, b) => b.iso.localeCompare(a.iso));
  const ativo = quintas.length >= 2 && quintas[0].pernas === "pesadas" && quintas[1].pernas === "pesadas";
  return { ativo: ativo, texto: ativo ? "Pernas pesadas nas duas últimas quintas de Kung Fu: a ficha de perna perde 1 série nos exercícios de perna até a próxima quinta \"ok\"." : "" };
}

const FASE_MUSC_PERNA = ["quadriceps", "posteriores", "gluteos", "adutores"];

// ---------------------------------------------------------------------------
// Semana-modelo
// ---------------------------------------------------------------------------
/**
 * Linhas da aba Semana Modelo com a ficha resolvida (nome, grupo, se é academia ou só o Kit).
 * @param {Spreadsheet} ss Planilha.
 * @returns {Object[]} Itens {familia, diaNum, turno, fichaId, nome, musc, grupo, academia, semDia} (fichas inativas ficam de fora).
 */
function faseLerModelo_(ss) {
  const aba = obterAba_(ss, FASE_MODELO_ABA);
  if (!aba || aba.getLastRow() < 2) return [];
  const fichas = {};
  datLer_(ss, EST_ABAS.fichas).forEach(r => {
    fichas[String(r[0]).trim()] = { nome: String(r[1] || "").trim(), status: String(r[9] || "ativa").trim().toLowerCase(), musc: String(r[7] || "").toUpperCase() === "SIM",
      grupo: String(r[3] || "").trim().toUpperCase(), modId: String(r[2] || "").trim(), semDia: String(r[6] || "").toUpperCase() === "NÃO" };
  });
  const porNome = {};
  Object.keys(fichas).forEach(id => { porNome[normChaveExata_(fichas[id].nome)] = id; });
  // v7.9: Parte Física e Simulado contam como academia pelo papel (estão em Artes Marciais, junto do Kung Fu)
  // v8.1: pelo ID da ficha (vale mesmo se ela for renomeada)
  const papeis = fasePapeis_(ss);
  const ehTreinoExame = {};
  ["parteFisica", "simulado"].forEach(p => { if (papeis[p]) ehTreinoExame[papeis[p].id] = true; });
  return aba.getRange(2, 1, aba.getLastRow() - 1, FASE_MODELO_CAB.length).getValues().map(r => {
    const familia = normTexto_(r[0]).replace(/\s+/g, ""), dia = FASE_DIAS.map(normTexto_).indexOf(normTexto_(r[1]));
    const turno = ["Manhã", "Tarde", "Noite"].filter(t => normTexto_(t) === normTexto_(r[2]))[0];
    let id = String(r[3] || "").trim();
    if (!fichas[id]) id = porNome[normChaveExata_(r[4])] || "";
    if (!familia || dia < 0 || !turno || !id || fichas[id].status !== "ativa") return null;
    const f = fichas[id];
    // "academia" = musculação ou funcional que conta como dia ativo (o Kit Tornozelo fica de fora)
    return { familia: familia, diaNum: dia, turno: turno, fichaId: id, nome: f.nome, musc: f.musc, grupo: f.grupo, academia: (f.musc || f.modId === "MD-05" || !!ehTreinoExame[id]) && !f.semDia, semDia: f.semDia };
  }).filter(Boolean);
}

/**
 * Sugestões da semana-modelo para uma semana, com o motivo de cada escolha. Regras:
 * recesso → família "div6" nos dias de recesso; fase Específica → simulado no lugar da ficha de perna nas
 * semanas pares; dia de jogo/prova → só o Kit Tornozelo; véspera → ficha de véspera; dia seguinte → regenerativo;
 * aviso de perna a menos de 72 h de um jogo; dívida muscular encaixada junto da Força A ou C;
 * avisos do foco do Planejador.
 * @param {string} idSemana Segunda-feira (AAAA-MM-DD).
 * @returns {{sucesso: boolean, itens?: Array<{dataIso: string, turno: string, nomes: string[], motivos: string[], familia: string}>,
 *   avisos?: string[], fase?: Object, rotuloFase?: string, papeis?: Object, termometro?: Object, modoProva?: Object, foco?: ?Object, mensagem?: string}}
 */
function getSemanaModelo(idSemana) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const seg = faseSegunda_(faseIso_(idSemana) || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd"));
    const modelo = faseLerModelo_(ss);
    if (!modelo.length) return { sucesso: false, mensagem: "A aba Semana Modelo está vazia ou não existe. Restaure-a de um backup da planilha." };
    const dadosFase = fasesLer_(ss);
    const papeis = fasePapeis_(ss);                      // v7.2: por papel, não por nome
    const nomeP = p => (papeis[p] || {}).nome || "";
    const vespera = nomeP("vespera"), regen = nomeP("regenerativo"), simulado = nomeP("simulado");
    const desafios = listarDesafiosNormalizados_().filter(d => d && d.status !== "Concluído" && /futebol|corrida/i.test(d.tipo || ""));
    const avisos = [], itens = [];
    for (let i = 0; i < 7; i++) {
      const iso = faseSomarDias_(seg, i);
      const dow = new Date(iso + "T12:00:00Z").getUTCDay();
      const fase = faseDoDia_(ss, iso, dadosFase);
      const familia = fase && fase.recesso ? "div6" : "kungfu";
      let doDia = modelo.filter(m => m.familia === familia && m.diaNum === dow).map(m => Object.assign({}, m));
      // fase específica: Simulado do Exame no lugar da ficha de perna (grupo A de musculação) nas semanas pares
      if (fase && fase.tipo === "especifica" && fase.semana % 2 === 0 && simulado) {
        doDia.forEach(m => { if (m.musc && m.grupo === "A") { m.nome = simulado; m.motivo = "fase específica: simulado a cada 2 semanas"; } });
      }
      const jogo = desafios.filter(d => d.dataIso === iso)[0];
      const amanha = desafios.filter(d => d.dataIso === faseSomarDias_(iso, 1))[0];
      const ontem = desafios.filter(d => d.dataIso === faseSomarDias_(iso, -1))[0];
      const ehAcademia = m => !!m.academia;
      if (jogo) {
        doDia = doDia.filter(m => m.semDia);          // dia do jogo/prova: só o Kit Tornozelo (sem academia nem aula)
        avisos.push(FASE_DIAS[dow] + ": " + jogo.nome + " — dia livre do modelo (sem academia nem aula).");
      } else if (amanha && vespera) {
        doDia.forEach(m => { if (ehAcademia(m)) { m.nome = vespera; m.motivo = "véspera de " + amanha.nome; } });
      } else if (ontem && regen) {
        doDia.forEach(m => { if (ehAcademia(m)) { m.nome = regen; m.motivo = "dia seguinte a " + ontem.nome; } });
      }
      // perna (grupo A) a menos de 72 h de jogo/prova: só avisa
      doDia.forEach(m => {
        if (!(m.musc && m.grupo === "A")) return;
        const prox = desafios.filter(d => d.dataIso > iso && faseDiasEntre_(iso, d.dataIso) <= 3)[0];
        if (prox) avisos.push(FASE_DIAS[dow] + ": " + m.nome + " a menos de 72 h de " + prox.nome + ". Faça em dose leve (2 séries) ou troque.");
      });
      const porTurno = {};
      doDia.forEach(m => { (porTurno[m.turno] = porTurno[m.turno] || []).push(m); });
      Object.keys(porTurno).forEach(t => itens.push({ dataIso: iso, turno: t, nomes: porTurno[t].slice(0, 2).map(m => m.nome), motivos: porTurno[t].map(m => m.motivo).filter(Boolean),
        familia: familia }));
    }
    // v7.3: dívida da semana anterior entra junto de uma Força (perna → Força A, que tem 48 h até a quarta; superior → Força C)
    const alvoDivida = PropertiesService.getScriptProperties().getProperty("DG_DIVIDA_SEMANA") || "";
    if (papeis.divida && alvoDivida === seg) {
      const divPerna = (datLer_(ss, EST_ABAS.fichas).filter(r => String(r[0]).trim() === papeis.divida.id)[0] || [])[3] === "A";
      const ordemForca = divPerna ? ["forcaA", "forcaC"] : ["forcaC", "forcaA"];
      let encaixou = false;
      ordemForca.forEach(pp => {
        if (encaixou || !papeis[pp]) return;
        const it = itens.filter(x => x.nomes.indexOf(papeis[pp].nome) >= 0 && x.nomes.length < 2)[0];
        if (it) { it.nomes.push(papeis.divida.nome); it.motivos.push("dívida da semana passada"); encaixou = true; }
      });
      if (!encaixou) avisos.push("📊 " + papeis.divida.nome + ": não coube junto de uma Força. Encaixe onde preferir (20 a 30 min).");
    }
    const faseSemana = faseDoDia_(ss, seg, dadosFase);
    // v7.2: o que o Oogway ainda não planeja sozinho vira aviso
    const hojeIso = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
    // v7.4: Modo Prova — o app encaixa as corridas do plano da prova (o cliente monta o plano e mescla)
    const modoProva = exaModoProva_();
    if (modoProva.prova && !modoProva.ativo && modoProva.sugerir) avisos.push("🏃 " + modoProva.prova.nome + " em " + modoProva.prova.dias + " dias. Para o Oogway encaixar as corridas, escolha a prova como foco.");
    // v7.5: avisos do foco do plano ativo (exame, futebol)
    const planoAtivo = oogPlanoAtivo_(ss);
    oogAvisosFoco_(ss, planoAtivo).forEach(a => avisos.push(a));
    const termo = faseTermometro_(ss, hojeIso);
    if (termo.ativo) avisos.push("🦵 " + termo.texto);
    return { sucesso: true, idSemana: seg, itens: itens, avisos: avisos, fase: faseSemana, rotuloFase: faseRotulo_(faseSemana),
      papeis: papeis, termometro: termo, modoProva: modoProva, foco: planoAtivo ? planoAtivo.foco : "" };
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
}

// ---------------------------------------------------------------------------
// ⚙ Fases do ano e pausas do Kung Fu
// ---------------------------------------------------------------------------
/**
 * Dados da tela Plano do exame: fases (período, semanas, semanas leves, foco), pausas do Kung Fu,
 * fase atual, próxima semana leve e o exame cadastrado nos desafios.
 * @returns {{sucesso: boolean, existe: boolean, atual: ?Object, rotuloAtual: string, fases: Object[], exame: ?Object,
 *   proximaLeve: string, recessos: Object[], mensagem?: string}}
 */
function getFasesAjustes() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const d = fasesLer_(ss);
    const hoje = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
    const atual = faseDoDia_(ss, hoje, d);
    const fmt = iso => iso.split("-").reverse().slice(0, 2).join("/") + "/" + iso.slice(2, 4);
    return {
      sucesso: true, existe: !!obterAba_(ss, FASE_ABA), atual: atual, rotuloAtual: faseRotulo_(atual),
      fases: d.fases.map(f => ({ id: f.id, nome: f.nome || FASE_TIPOS[f.tipo].nome, tipo: f.tipo, icone: FASE_TIPOS[f.tipo].icone, ini: f.ini, fim: f.fim,
        periodo: fmt(f.ini) + " a " + fmt(f.fim), semanas: Math.floor(faseDiasEntre_(faseSegunda_(f.ini), faseSegunda_(f.fim)) / 7) + 1,
        leves: f.todasLeves ? "todas" : f.leves.length, atual: hoje >= f.ini && hoje <= f.fim, passou: hoje > f.fim,
        obs: f.obs, levesDatas: f.todasLeves ? [] : f.leves.map(s => fmt(s).slice(0, 5)) })),        // v7.6: Plano do exame
      exame: typeof prefProximoExame_ === "function" ? prefProximoExame_() : null,
      proximaLeve: (function () {             // v7.6: próxima semana leve a partir desta
        const seg = faseSegunda_(hoje);
        for (const f of d.fases) {
          if (f.fim < seg) continue;
          if (f.todasLeves) return fmt(f.ini < seg ? seg : faseSegunda_(f.ini)).slice(0, 5);
          const l = f.leves.filter(x => x >= seg).sort()[0];
          if (l) return fmt(l).slice(0, 5);
        }
        return "";
      })(),
      recessos: d.recessos.map(r => ({ linha: r.linha, ini: r.ini, fim: r.fim, periodo: fmt(r.ini) + " a " + fmt(r.fim), nome: r.nome || "Recesso do Kung Fu" }))
    };
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
}

/**
 * Adiciona ou remove uma pausa do Kung Fu (linha tipo "recesso" na aba Fases).
 * @param {("adicionar"|"remover")} acao Operação.
 * @param {{ini: string, fim: string, nome?: string, linha?: number}} d Período (AAAA-MM-DD); para remover, a linha e o período
 *   conferem que a planilha não mudou.
 * @returns {{sucesso: boolean, dados?: Object, mensagem?: string}} dados = getFasesAjustes() atualizado.
 */
function salvarRecessoApp(acao, d) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { sucesso: false, mensagem: "O sistema está ocupado. Tente de novo em instantes." };
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const aba = obterAba_(ss, FASE_ABA);
    if (!aba) throw new Error("A aba Fases não existe. Restaure-a de um backup da planilha.");
    d = d || {};
    if (acao === "adicionar") {
      const ini = faseIso_(d.ini), fim = faseIso_(d.fim);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(ini) || !/^\d{4}-\d{2}-\d{2}$/.test(fim)) throw new Error("Escolha o início e o fim.");
      if (fim < ini) throw new Error("O fim vem antes do início.");
      if (faseDiasEntre_(ini, fim) > 120) throw new Error("Período longo demais (máximo 4 meses).");
      const nome = String(d.nome || "").trim().slice(0, 40) || "Recesso do Kung Fu";
      const id = datProximoId_(aba, "FA", 2)();
      aba.getRange(aba.getLastRow() + 1, 1, 1, FASE_CAB.length).setValues([[id, nome, "recesso", ini, fim, "", "", "Pausa do Kung Fu: semana-modelo vira a Divisão de 6 dias"]]);
    } else if (acao === "remover") {
      const linha = Number(d.linha);
      if (!linha || linha < 2 || linha > aba.getLastRow()) throw new Error("Pausa não encontrada.");
      const r = aba.getRange(linha, 1, 1, FASE_CAB.length).getValues()[0];
      if (normTexto_(r[2]) !== "recesso" || faseIso_(r[3]) !== faseIso_(d.ini) || faseIso_(r[4]) !== faseIso_(d.fim)) throw new Error("A planilha mudou. Abra os ajustes de novo.");
      aba.deleteRows(linha, 1);
    } else throw new Error("Ação desconhecida.");
    SpreadsheetApp.flush();
    return { sucesso: true, dados: getFasesAjustes() };
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
  finally { lock.releaseLock(); }
}
