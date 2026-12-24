/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Prontidão para o exame de faixa e Modo Prova
 * ============================================================================
 * getProntidaoExame()      → melhor marca das últimas 6 semanas × meta do exame, item a item
 *                            (flexões de punho, ponta de dedo e pantera, abdominais, cavalo, barra,
 *                            chutes e duração do simulado), com a tendência contra as 6 semanas anteriores.
 * definirModoProvaApp(...) → liga/desliga o Modo Prova: o Planejador passa a encaixar as corridas do
 *                            plano da prova (longão no lugar da Força B, regenerativo depois da Força C).
 *
 * Metas: as do exame (aba Desafios › exame de Kung Fu). Nas fases Específica e Polimento a meta de
 * treino ganha 30% de margem; o cavalo tem meta de treino de 3 min desde já.
 */

const EXA_JANELA = 42;     // dias
const EXA_ITENS = [
  { chave: "punho", rotulo: "Flexões de punho", nomes: ["Flexão (Punho)"], modo: "sessao", un: "reps", exame: 30, margem: true },
  { chave: "ponta", rotulo: "Flexões de ponta de dedo", nomes: ["Flexão (Ponta de Dedo)"], modo: "sessao", un: "reps", exame: 10, margem: true },
  { chave: "pantera", rotulo: "Flexões pantera", nomes: ["Flexão (Pantera)"], modo: "sessao", un: "reps", exame: 10, margem: true },
  { chave: "curto", rotulo: "Abdominal curto", nomes: ["Abdominal Curto"], modo: "sessao", un: "reps", exame: 50, margem: true },
  { chave: "longo", rotulo: "Abdominal longo", nomes: ["Abdominal Longo"], modo: "sessao", un: "reps", exame: 50, margem: true },
  { chave: "cavalo", rotulo: "Cavalo", nomes: ["Cavalo Isométrico"], modo: "serie", un: "seg", exame: 135, treino: 180 },
  { chave: "barra", rotulo: "Barra fixa", nomes: ["Barra Fixa Pegada Supinada", "Barra Fixa Pegada Pronada"], modo: "serie", un: "reps", exame: null },
  { chave: "chutes", rotulo: "Chutes", nomes: ["Chutes no Ar (Sombra)"], modo: "sessao", un: "reps", exame: 80, margem: true },
  { chave: "simulado", rotulo: "Simulado (duração)", modo: "simulado", un: "min", exame: 90 }
];

/**
 * Converte um horário (Date ou "HH:MM") em minutos desde a meia-noite.
 * @param {(Date|string)} v Horário.
 * @returns {?number} Minutos, ou null.
 */
function exaHoraMin_(v) {
  if (v instanceof Date) return v.getHours() * 60 + v.getMinutes();
  const m = /^(\d{1,2}):(\d{2})/.exec(String(v || "").trim());
  return m ? Number(m[1]) * 60 + Number(m[2]) : null;
}

/**
 * Melhor marca de um item do exame num período (total na sessão para flexões, abdominais e chutes;
 * melhor série para cavalo e barra; duração da sessão para o simulado).
 * @param {Object} it Item de EXA_ITENS.
 * @param {Object} ctx Dados pré-carregados (séries por sessão, sessões, exercícios).
 * @param {string} ini Início do período (AAAA-MM-DD).
 * @param {string} fim Fim do período (AAAA-MM-DD).
 * @returns {{valor: number, data: string}}
 */
function exaMelhor_(it, ctx, ini, fim) {
  const { m, exIds, sessoesSimulado } = ctx;
  let melhor = 0, data = "";
  if (it.modo === "simulado") {
    sessoesSimulado.forEach(s => { if (s.iso >= ini && s.iso <= fim && s.min > melhor) { melhor = s.min; data = s.iso; } });
    return { valor: melhor, data: data };
  }
  const ids = {};
  it.nomes.forEach(n => { const id = exIds[normChaveExata_(n)]; if (id) ids[id] = true; });
  const isoDe = {};
  m.sessoes.forEach(se => { if (se.iso >= ini && se.iso <= fim) isoDe[se.id] = se.iso; });
  const porSessao = {};
  m.series.forEach(s => {
    if (!ids[s.ex] || !isoDe[s.sessao]) return;
    const v = it.un === "seg" ? Number(s.tempo) || 0 : Number(s.reps) || 0;
    if (!v) return;
    if (it.modo === "serie") { if (v > melhor) { melhor = v; data = isoDe[s.sessao]; } return; }
    porSessao[s.sessao] = (porSessao[s.sessao] || 0) + v;
  });
  Object.keys(porSessao).forEach(sid => { if (porSessao[sid] > melhor) { melhor = porSessao[sid]; data = isoDe[sid]; } });
  return { valor: melhor, data: data };
}

/**
 * Prontidão para o exame de faixa: melhor marca das últimas 6 semanas de cada item contra o que o
 * exame pede (+30% de margem nas fases Específica e Polimento) e a tendência em relação às 6 semanas anteriores.
 * Usada na revisão do plano de foco Kung Fu do Planejador.
 * @returns {{sucesso: boolean, exame?: Object, prontos?: number, total?: number, comMargem?: boolean,
 *   itens?: Array<{rotulo: string, unidade: string, exame: number, meta: number, melhor: number, data: string, pct: number, pronto: boolean, tendencia: string}>,
 *   parteFisica?: string, simulado?: string, mensagem?: string}}
 */
function getProntidaoExame() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const m = datCarregar_(ss);
    const hoje = fechIsoHoje_();
    const fase = faseDoDia_(ss, hoje);
    const comMargem = !!(fase && (fase.tipo === "especifica" || fase.tipo === "polimento"));
    const exIds = Object.assign({}, m.exPorChave);
    // duração das sessões de simulado (Hora_Inicio e Hora_Fim da aba Sessões)
    const papeis = fasePapeis_(ss);
    const simId = papeis.simulado ? papeis.simulado.id : "";
    const sessoesSimulado = [];
    datLer_(ss, EST_ABAS.sessoes).forEach(r => {
      if (!simId || String(r[4] || "").trim() !== simId) return;
      const a = exaHoraMin_(r[2]), b = exaHoraMin_(r[3]);
      if (a === null || b === null || b <= a) return;
      sessoesSimulado.push({ iso: datIso_(r[1], Session.getScriptTimeZone()), min: b - a });
    });
    const ctx = { m: m, exIds: exIds, sessoesSimulado: sessoesSimulado };
    const ini = faseSomarDias_(hoje, -(EXA_JANELA - 1)), iniAnt = faseSomarDias_(hoje, -(2 * EXA_JANELA - 1)), fimAnt = faseSomarDias_(hoje, -EXA_JANELA);
    const itens = EXA_ITENS.map(it => {
      const atual = exaMelhor_(it, ctx, ini, hoje), ant = exaMelhor_(it, ctx, iniAnt, fimAnt);
      const meta = it.exame === null ? null : (it.treino ? it.treino : (comMargem && it.margem ? Math.ceil(it.exame * 1.3) : it.exame));
      const pct = meta ? Math.min(1, atual.valor / meta) : null;
      return {
        chave: it.chave, rotulo: it.rotulo, unidade: it.un, melhor: atual.valor, data: atual.data, meta: meta, exame: it.exame,
        pct: pct, pronto: meta ? atual.valor >= (it.exame || meta) : null,
        tendencia: !atual.valor && !ant.valor ? null : atual.valor > ant.valor ? "subiu" : atual.valor < ant.valor ? "caiu" : "igual",
        anterior: ant.valor
      };
    });
    const exame = listarDesafiosNormalizados_().filter(d => d && d.status !== "Concluído" && /kung/i.test(d.tipo || "") && d.dataIso >= hoje)
      .sort((a, b) => a.dataIso.localeCompare(b.dataIso))[0];
    const comMeta = itens.filter(i => i.exame);
    return {
      sucesso: true, janelaDias: EXA_JANELA, comMargem: comMargem, rotuloFase: faseRotulo_(fase),
      exame: exame ? { nome: exame.nome, dataIso: exame.dataIso, dias: faseDiasEntre_(hoje, exame.dataIso) } : null,
      itens: itens, prontos: comMeta.filter(i => i.pronto).length, total: comMeta.length,
      parteFisica: papeis.parteFisica ? papeis.parteFisica.nome : "", simulado: papeis.simulado ? papeis.simulado.nome : ""
    };
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
}

// ---------------------------------------------------------------------------
// Modo Prova (corrida dentro do Oogway)
// ---------------------------------------------------------------------------
const EXA_PROP_PROVA = "DG_MODO_PROVA";

/**
 * Prova de corrida pendente mais próxima (até 16 semanas) e se o Modo Prova está ligado para ela
 * (propriedade do script DG_MODO_PROVA = "nome|data").
 * @returns {{ativo: boolean, chave?: string, prova: ?{nome: string, dataIso: string, dias: number, km: number}}}
 */
function exaModoProva_() {
  const hoje = fechIsoHoje_();
  const provas = listarDesafiosNormalizados_().filter(d => d && d.status !== "Concluído" && /corrida/i.test(d.tipo || "") && d.dataIso && d.dataIso >= hoje)
    .sort((a, b) => a.dataIso.localeCompare(b.dataIso));
  const p = provas[0];
  const salvo = PropertiesService.getScriptProperties().getProperty(EXA_PROP_PROVA) || "";
  if (!p) return { ativo: false, prova: null };
  const chave = p.nome + "|" + p.dataIso;
  const dias = faseDiasEntre_(hoje, p.dataIso);
  return { ativo: salvo === chave, chave: chave, prova: { nome: p.nome, dataIso: p.dataIso, dias: dias, km: Number(p.distanciaKm) || 0, metaTempo: p.metaTempo || "" },
    sugerir: dias <= 112 };
}

/**
 * Liga (para a prova pendente mais próxima) ou desliga o Modo Prova.
 * No Modo Prova, o Planejador encaixa as corridas do Plano da prova na semana.
 * @param {boolean} ativar true liga; false desliga.
 * @returns {{sucesso: boolean, mensagem: string, modoProva?: Object}}
 */
function definirModoProvaApp(ativar) {
  try {
    const mp = exaModoProva_();
    const props = PropertiesService.getScriptProperties();
    if (ativar) {
      if (!mp.prova) return { sucesso: false, mensagem: "Não há prova de corrida pendente na aba Desafios." };
      props.setProperty(EXA_PROP_PROVA, mp.chave);
      return { sucesso: true, mensagem: "Modo Prova ligado: " + mp.prova.nome + " em " + mp.prova.dias + " dias. Toque no Planejador para encaixar as corridas.", modoProva: exaModoProva_() };
    }
    props.deleteProperty(EXA_PROP_PROVA);
    return { sucesso: true, mensagem: "Modo Prova desligado.", modoProva: exaModoProva_() };
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
}
