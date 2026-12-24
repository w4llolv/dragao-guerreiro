/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Relatório "Corpo em equilíbrio"
 * ============================================================================
 * Responde: estou treinando o corpo todo, forte e equilibrado para o Kung Fu,
 * sem negligenciar nenhum músculo?
 *
 *   getRelatorioCorpo(dias)  → período de 30, 45 ou 60 dias, comparado com o
 *                              período anterior de mesmo tamanho.
 *
 * As metas ficam na aba "Metas do Corpo" (criada sozinha na primeira vez). Dá
 * para mudar números, ligar/desligar (coluna Ativa) e ajustar a carga implícita
 * das aulas. Tipos de linha:
 *   músculo    → séries efetivas por semana (tornozelo: dias por semana)
 *   equilíbrio → razão entre grupos (Mínimo/Máximo)
 *   rotina     → dias por semana (força, cardio, descanso)
 *   exame      → vezes por semana em que o exercício apareceu (nome contém o Item)
 *   aula       → carga implícita por aula, em "Detalhe" (ex.: quadriceps:4, gluteos:2)
 *
 * A tela mostra o TOTAL do período contra a meta do período. As metas
 * continuam escritas "por semana" na aba; o app multiplica por dias/7
 * (ex.: 8 séries/semana em 30 dias → meta de 34 séries).
 *
 * Série efetiva: cada série conta 1 para o músculo principal e ½ para os secundários.
 * Futebol, corrida e cardio entram só na rotina, não no equilíbrio muscular.
 */

const REL_ABA_METAS = "Metas do Corpo";
const REL_CAB = ["Tipo", "Item", "Minimo", "Maximo", "Unidade", "Detalhe", "Ativa", "Observacao"];
const REL_METAS_PADRAO = [
  ["músculo", "quadriceps", 8, "", "séries/semana", "", "SIM", "Inclui a carga implícita do Kung Fu"],
  ["músculo", "dorsais", 8, "", "séries/semana", "", "SIM", ""],
  ["músculo", "posteriores", 6, "", "séries/semana", "", "SIM", "O Kung Fu carrega o quadríceps: a parte de trás precisa de atenção"],
  ["músculo", "gluteos", 6, "", "séries/semana", "", "SIM", ""],
  ["músculo", "peito", 6, "", "séries/semana", "", "SIM", ""],
  ["músculo", "ombros", 6, "", "séries/semana", "", "SIM", ""],
  ["músculo", "abdomen", 6, "", "séries/semana", "", "SIM", "Core forte para as bases e chutes"],
  ["músculo", "biceps", 4, "", "séries/semana", "", "SIM", ""],
  ["músculo", "triceps", 4, "", "séries/semana", "", "SIM", ""],
  ["músculo", "panturrilha", 4, "", "séries/semana", "", "SIM", ""],
  ["músculo", "obliquos", 3, "", "séries/semana", "", "SIM", ""],
  ["músculo", "lombar", 3, "", "séries/semana", "", "SIM", ""],
  ["músculo", "trapezio", 2, "", "séries/semana", "", "SIM", ""],
  ["músculo", "adutores", 2, "", "séries/semana", "", "SIM", ""],
  ["músculo", "antebraco", 2, "", "séries/semana", "", "SIM", ""],
  ["músculo", "tornozelo", 2, "", "dias/semana", "", "SIM", "Ponto fraco: prioridade"],
  ["equilíbrio", "empurrar ÷ puxar", 0.67, 1.5, "razão", "peito, ombros, triceps ÷ dorsais, biceps, trapezio", "SIM", ""],
  ["equilíbrio", "frente ÷ trás da perna", "", 1.5, "razão", "quadriceps ÷ posteriores, gluteos", "SIM", ""],
  ["equilíbrio", "superiores ÷ inferiores", 0.67, 1.5, "razão", "peito, ombros, biceps, triceps, antebraco, dorsais, trapezio ÷ quadriceps, posteriores, gluteos, adutores, panturrilha", "SIM", ""],
  ["rotina", "dias de força", 3, "", "dias/semana", "Musculação, funcional e fisioterapia", "SIM", ""],
  ["rotina", "cardio", 1, "", "dias/semana", "Corrida, caminhada, esteira, bike", "SIM", "Nem que seja um cardio leve depois do treino"],
  ["rotina", "descanso", 1, "", "dias/semana", "Dias sem nenhum treino", "SIM", ""],
  ["exame", "flexão", 1, "", "vezes/semana", "Exame de faixa", "SIM", ""],
  ["exame", "abdominal", 1, "", "vezes/semana", "Exame de faixa", "SIM", ""],
  ["exame", "cavalo", 1, "", "vezes/semana", "Exame de faixa", "SIM", ""],
  ["exame", "barra fixa", 1, "", "vezes/semana", "Exame de faixa (teste de limite)", "SIM", ""],
  ["aula", "Kung Fu", "", "", "séries efetivas por aula", "quadriceps:4, gluteos:2, panturrilha:1, abdomen:1", "SIM", "Bases baixas: pernas sempre exigidas"]
];

/**
 * Lê a aba Metas do Corpo (só linhas ativas), criando-a com as metas padrão se não existir.
 * @param {Spreadsheet} ss Planilha.
 * @returns {{musculo: Object<string,Object>, equilibrio: Object[], rotina: Object<string,Object>, exame: Object[], aula: Object[]}}
 *   Cada meta: {item, min, max, unidade, detalhe, obs}.
 */
function relGarantirMetas_(ss) {
  let aba = obterAba_(ss, REL_ABA_METAS);
  if (!aba) {
    aba = ss.insertSheet(REL_ABA_METAS);
    aba.getRange(1, 1, 1, REL_CAB.length).setValues([REL_CAB]).setFontWeight("bold");
    aba.getRange(2, 1, REL_METAS_PADRAO.length, REL_CAB.length).setValues(REL_METAS_PADRAO);
    aba.setFrozenRows(1);
    try {
      aba.getRange(2, 7, 200, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["SIM", "NÃO"], true).build());
      aba.autoResizeColumns(1, REL_CAB.length);
    } catch (_) {}
  }
  const metas = { musculo: {}, equilibrio: [], rotina: {}, exame: [], aula: [] };
  aba.getRange(2, 1, Math.max(1, aba.getLastRow() - 1), REL_CAB.length).getValues().forEach(r => {
    if (String(r[6]).trim().toUpperCase() === "NÃO" || String(r[6]).trim().toUpperCase() === "NAO") return;
    const tipo = normTexto_(r[0]), item = String(r[1] || "").trim();
    if (!tipo || !item) return;
    const num = v => (v === "" || v === null || isNaN(Number(String(v).replace(",", ".")))) ? null : Number(String(v).replace(",", "."));
    const linha = { item: item, min: num(r[2]), max: num(r[3]), unidade: String(r[4] || ""), detalhe: String(r[5] || ""), obs: String(r[7] || "") };
    if (tipo === "musculo") metas.musculo[normTexto_(item).replace(/\s+/g, "")] = linha;
    else if (tipo === "equilibrio") metas.equilibrio.push(linha);
    else if (tipo === "rotina") metas.rotina[normTexto_(item)] = linha;
    else if (tipo === "exame") metas.exame.push(linha);
    else if (tipo === "aula") metas.aula.push(linha);
  });
  return metas;
}

/**
 * Lê a carga muscular implícita de uma aula ("quadriceps:4, gluteos:2").
 * @param {string} texto Texto da coluna Detalhe.
 * @returns {Object<string,number>} Código do músculo → séries equivalentes.
 */
function relCargaImplicita_(texto) {
  const out = {};
  String(texto || "").split(/[,;]+/).forEach(p => {
    const m = /([a-zA-ZÀ-ú]+)\s*[:=]\s*([\d.,]+)/.exec(p.trim());
    if (m) out[normTexto_(m[1])] = Number(m[2].replace(",", "."));
  });
  return out;
}

/**
 * Date em "AAAA-MM-DD" no fuso do script.
 * @param {Date} d Data.
 * @returns {string}
 */
function relDataIso_(d) { return Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd"); }

/**
 * Calcula o relatório de um período: séries efetivas por músculo, equilíbrios entre grupos,
 * rotina (dias ativos, força, descanso) e metas do exame, comparando com as metas do período.
 * @param {Object} ctx Contexto (relContexto_).
 * @param {string} ini Início (AAAA-MM-DD, inclusivo).
 * @param {string} fim Fim (AAAA-MM-DD, inclusivo).
 * @returns {Object} {ini, fim, dias, musculos[], equilibrios[], rotina[], exames[], diasAtivos, porDiaSemana, contagens, naMeta, totalComMeta}.
 */
function relCalcularPeriodo_(ctx, ini, fim) {
  const { m, mapaEx, metas, fichaInfo } = ctx;
  const dias = Math.round((new Date(fim + "T12:00:00") - new Date(ini + "T12:00:00")) / 86400000) + 1;
  const semanas = dias / 7;
  const score = {}, fontes = {}, diasTornozelo = {};
  const diasForca = {}, diasCardio = {}, diasAtivos = {}, porDiaSemana = [0, 0, 0, 0, 0, 0, 0];
  const exame = {};
  metas.exame.forEach(e => { exame[e.item] = { dias: {}, melhor: 0, unidade: "" }; });
  const cont = { aulasKungFu: 0, futebol: 0, corridaKm: 0, sessoes: 0 };
  const sessoes = m.sessoes.filter(se => se.iso >= ini && se.iso <= fim);
  const ids = {};
  sessoes.forEach(se => { ids[se.id] = se; });
  const seriesPorSessaoEx = {}, seriesCirc = {}, cacheVoltas = {};
  const voltasDaSessao = id => cacheVoltas[id] || (cacheVoltas[id] = circVoltas_(seriesCirc[id] || []));
  m.series.forEach(s => {
    if (!ids[s.sessao] || !s.ex) return;
    if (circDaObs_(s.obs)) (seriesCirc[s.sessao] = seriesCirc[s.sessao] || []).push(s);
    const k = s.sessao + "|" + String(s.ex).toUpperCase();
    (seriesPorSessaoEx[k] = seriesPorSessaoEx[k] || []).push(s);
  });
  const somar = (cod, n, origem) => {
    if (!cod || !n) return;
    score[cod] = (score[cod] || 0) + n;
    fontes[cod] = fontes[cod] || {};
    fontes[cod][origem] = (fontes[cod][origem] || 0) + n;
  };
  sessoes.forEach(se => {
    cont.sessoes++;
    const fi = fichaInfo(se.ficha);
    if (!fi.semDia) diasAtivos[se.iso] = true;      // v7.0: Kit Tornozelo não tira o dia de descanso
    porDiaSemana[new Date(se.iso + "T12:00:00").getDay()]++;
    if (fi.categoria === "forca") diasForca[se.iso] = true;
    if (fi.categoria === "cardio") diasCardio[se.iso] = true;
    if (fi.categoria === "futebol") cont.futebol++;
    // carga implícita das aulas (ex.: Kung Fu)
    metas.aula.forEach(a => {
      // v8.1: a aula de Kung Fu também é achada pelo ID (vale com a ficha renomeada)
      if (normTexto_(fi.nome).indexOf(normTexto_(a.item)) < 0 && !(fi.ehAulaKF && normTexto_(a.item).indexOf("kung") >= 0)) return;
      if (normTexto_(a.item).indexOf("kung") >= 0) cont.aulasKungFu++;
      const carga = relCargaImplicita_(a.detalhe);
      Object.keys(carga).forEach(c => somar(c, carga[c], a.item + " (aula)"));
    });
  });
  Object.keys(seriesPorSessaoEx).forEach(k => {
    const [sid, ex] = k.split("|");
    const se = ids[sid], lista = seriesPorSessaoEx[k];
    const fi = fichaInfo(se.ficha);
    const info = mapaEx[ex] || { nome: m.exercicios[ex] || ex, p: [], s: [] };
    lista.forEach(s => { if (Number(s.dist) > 0) cont.corridaKm += Number(s.dist); });
    // exame de faixa: o exercício apareceu?
    metas.exame.forEach(e => {
      if (normTexto_(info.nome).indexOf(normTexto_(e.item)) < 0) return;
      const x = exame[e.item];
      x.dias[se.iso] = true;
      lista.forEach(s => {
        const c = circDaObs_(s.obs);      // v8.6: circuito só de itens como este (ex.: 3 flexões) conta a volta inteira
        const volta = c ? voltasDaSessao(sid)[c.id].filter(v => v.n === c.volta)[0] : null;
        const tudo = volta && volta.partes.every(p => normTexto_((mapaEx[p.ex] || {}).nome).indexOf(normTexto_(e.item)) >= 0);
        const v = tudo ? volta.total : Number(s.reps) || Number(s.tempo) || 0;
        if (v > x.melhor) { x.melhor = v; x.unidade = Number(s.reps) ? "reps" : "seg"; }
      });
    });
    if (fi.categoria === "esporte" || fi.categoria === "futebol" || fi.categoria === "cardio") return;   // sem equilíbrio muscular
    const n = lista.filter(s => !circDaObs_(s.obs)).length;     // v8.6: as voltas de circuito são contadas abaixo
    (info.p || []).forEach(c => somar(c, n, info.nome));
    (info.s || []).forEach(c => somar(c, n * 0.5, info.nome));
    if ((info.p || []).concat(info.s || []).indexOf("tornozelo") >= 0) diasTornozelo[se.iso] = true;
  });

  // v8.6: circuito — cada volta conta 1 série por músculo (½ se só for secundário), e não uma por exercício
  sessoes.forEach(se => {
    const cat = fichaInfo(se.ficha).categoria;
    if (cat === "esporte" || cat === "futebol" || cat === "cardio") return;
    const circ = voltasDaSessao(se.id);
    Object.keys(circ).forEach(id => circ[id].forEach(v => {
      const mus = circMusculos_(v.partes.map(p => p.ex), mapaEx), nome = (mapaEx[id] || {}).nome || "Circuito";
      mus.p.forEach(c => somar(c, 1, nome));
      mus.s.forEach(c => somar(c, 0.5, nome));
    }));
  });

  const porSemana = v => Math.round((v / semanas) * 10) / 10;
  // v6.2: o relatório mostra o TOTAL do período contra a meta do período (meta semanal × dias/7).
  const metaPeriodo = v => (v === null || v === undefined || v === "") ? null : Math.max(1, Math.round(Number(v) * semanas));
  const um = v => Math.round(v * 10) / 10;
  const musculos = {};
  TX_MUSCULOS.forEach(([cod, nome]) => {
    const meta = metas.musculo[cod];
    const bruto = cod === "tornozelo" ? Object.keys(diasTornozelo).length : (score[cod] || 0);
    const valor = um(bruto);
    const mp = meta && meta.min ? metaPeriodo(meta.min) : null;
    const pct = mp ? valor / mp : null;
    musculos[cod] = {
      cod: cod, nome: nome, valor: valor, total: valor, porSemana: porSemana(bruto), meta: mp, metaSemana: meta ? meta.min : null,
      unidade: cod === "tornozelo" ? "dias" : "séries",
      pct: pct, status: pct === null ? "sem meta" : pct >= 1 ? "ok" : pct >= 0.5 ? "abaixo" : "negligenciado",
      fontes: Object.keys(fontes[cod] || {}).sort((a, b) => fontes[cod][b] - fontes[cod][a]).slice(0, 4)
    };
  });
  const equilibrios = metas.equilibrio.map(e => {
    const [a, b] = String(e.detalhe || "").split("÷").map(x => txListaCodigos_(x));
    const sa = (a || []).reduce((t, c) => t + (score[c] || 0), 0), sb = (b || []).reduce((t, c) => t + (score[c] || 0), 0);
    const razao = sb > 0 ? Math.round((sa / sb) * 100) / 100 : (sa > 0 ? null : 0);
    let status = "ok";
    if (razao === null) status = "sem base";
    else if ((e.min !== null && razao < e.min) || (e.max !== null && razao > e.max)) status = "fora";
    return { item: e.item, razao: razao, min: e.min, max: e.max, a: Math.round(sa * 10) / 10, b: Math.round(sb * 10) / 10, status: status, detalhe: e.detalhe };
  });
  const totDias = Object.keys(diasAtivos).length;
  const rot = (chave, valor) => {
    const meta = metas.rotina[chave];
    const mp = meta && meta.min !== null ? metaPeriodo(meta.min) : null;
    return { item: chave, valor: valor, total: valor, porSemana: porSemana(valor), meta: mp, metaSemana: meta ? meta.min : null,
      status: mp !== null ? (valor >= mp ? "ok" : valor >= mp / 2 ? "abaixo" : "negligenciado") : "sem meta" };
  };
  const rotina = [rot("dias de forca", Object.keys(diasForca).length), rot("cardio", Object.keys(diasCardio).length), rot("descanso", dias - totDias)];
  const exames = metas.exame.map(e => {
    const x = exame[e.item], vezes = Object.keys(x.dias).length;
    const mp = e.min ? metaPeriodo(e.min) : null;
    return { item: e.item, vezes: vezes, porSemana: porSemana(vezes), meta: mp, metaSemana: e.min, melhor: x.melhor, unidade: x.unidade,
      status: mp ? (vezes >= mp ? "ok" : vezes >= mp / 2 ? "abaixo" : "negligenciado") : "sem meta" };
  });
  const comMeta = Object.keys(musculos).filter(c => musculos[c].meta);
  return {
    ini: ini, fim: fim, dias: dias, musculos: musculos, equilibrios: equilibrios, rotina: rotina, exames: exames,
    diasAtivos: totDias, porDiaSemana: porDiaSemana, contagens: { aulasKungFu: cont.aulasKungFu, futebol: cont.futebol, corridaKm: Math.round(cont.corridaKm * 10) / 10, sessoes: cont.sessoes },
    naMeta: comMeta.filter(c => musculos[c].status === "ok").length, totalComMeta: comMeta.length
  };
}

/**
 * Alertas do relatório (músculo esquecido, desequilíbrio, queda em relação ao período anterior), do mais grave ao menos.
 * @param {Object} atual Período atual.
 * @param {Object} anterior Período anterior de mesmo tamanho.
 * @returns {Array<{nivel: number, peso: number, texto: string}>}
 */
function relAlertas_(atual, anterior) {
  const A = [];
  const nome = c => atual.musculos[c].nome;
  Object.keys(atual.musculos).forEach(c => {
    const x = atual.musculos[c];
    if (!x.meta) return;
    const un = c === "tornozelo" ? "dias com treino" : "séries";
    const ant = anterior ? anterior.musculos[c].valor : null;
    const tend = ant === null ? "" : x.valor > ant ? " (subiu)" : x.valor < ant ? " (caiu)" : "";
    const peso = (x.metaSemana || 0) * (1 - Math.min(1, x.pct || 0));   // grupo grande e longe da meta vem primeiro
    if (x.status === "negligenciado") A.push({ nivel: 3, peso: peso, texto: nome(c) + ": " + String(x.valor).replace(".", ",") + " de " + x.meta + " " + un + " no período" + tend + ". Você está negligenciando " + nome(c).toLowerCase() + "." });
    else if (x.status === "abaixo") A.push({ nivel: 2, peso: peso, texto: nome(c) + ": " + String(x.valor).replace(".", ",") + " de " + x.meta + " " + un + " no período" + tend + ". Falta pouco." });
  });
  atual.equilibrios.forEach(e => {
    if (e.status !== "fora") return;
    const [ga, gb] = e.item.split("÷").map(t => t.trim());
    const alto = e.max !== null && e.razao > e.max;
    A.push({ nivel: 2, peso: 4, texto: "Equilíbrio " + e.item + ": " + String(e.razao).replace(".", ",") + "×. " +
      (alto ? "Mais " + ga + " do que " + gb + ": reforce " + gb + "." : "Mais " + gb + " do que " + ga + ": reforce " + ga + ".") });
  });
  atual.rotina.forEach(r => {
    if (r.status === "ok" || r.status === "sem meta") return;
    const rotulo = { "dias de forca": "Dias de força", "cardio": "Cardio", "descanso": "Descanso" }[r.item] || r.item;
    A.push({ nivel: r.status === "negligenciado" ? 3 : 2, peso: 3, texto: rotulo + ": " + String(r.valor).replace(".", ",") + " de " + r.meta + " dias no período." });
  });
  atual.exames.forEach(e => {
    if (e.status === "ok" || e.status === "sem meta") return;
    A.push({ nivel: e.status === "negligenciado" ? 3 : 2, peso: 2, texto: "Exame de faixa — " + e.item + ": " + e.vezes + " de " + e.meta + " vezes no período." });
  });
  return A.sort((a, b) => b.nivel - a.nivel || b.peso - a.peso);
}

/**
 * Dados e regras do relatório (modelo, mapa de exercícios, metas e categoria de cada ficha),
 * compartilhados com o fechamento da semana.
 * @param {Spreadsheet} ss Planilha.
 * @param {Object=} m Modelo já carregado (datCarregar_).
 * @returns {{m: Object, mapaEx: Object, metas: Object, fichaInfo: function(string): {nome: string, categoria: string, semDia: boolean, ehAulaKF: boolean}}}
 *   categoria: "futebol" | "cardio" | "forca" | "arte" | "prevencao" | "outro".
 */
function relContexto_(ss, m) {
  m = m || datCarregar_(ss);
  const mapaEx = txMapaExercicios_(ss);
  const metas = relGarantirMetas_(ss);
  const mods = {};
  datLer_(ss, EST_ABAS.modalidades).forEach(r => { mods[String(r[0])] = { nome: String(r[1]), musc: String(r[3]).toUpperCase() === "SIM" }; });
  // v8.1: Parte Física e Simulado reconhecidos pelo ID (continuam dia de força mesmo renomeados)
  const papeis = fasePapeis_(ss);
  const treinoExame = {};
  ["parteFisica", "simulado"].forEach(p => { if (papeis[p]) treinoExame[papeis[p].id] = true; });
  const fichaInfo = fid => {
    const f = m.fichas[fid] || {};
    const mod = mods[f.modId] || {};
    const t = normTexto_((mod.nome || "") + " " + (f.nome || ""));
    let categoria = "outro";
    if (treinoExame[fid]) categoria = "forca";
    else if (/futebol/.test(t)) categoria = "futebol";
    else if (/corrida|caminhada|esteira|bike|cardio|regenerativ/.test(t)) categoria = "cardio";
    // v7.9: Parte Física e Simulado (agora em Artes Marciais) seguem dia de força, não aula — testados antes de "arte"
    else if (mod.musc || /muscula|funcional|fisio|academia|superiores|inferiores|full body|preparacao do exame|parte fisica|simulado/.test(t)) categoria = "forca";
    else if (/kung|tai chi|chi kung|artes marciais/.test(t)) categoria = "arte";
    // v7.0: ficha que não conta como dia ativo (Kit Tornozelo, Pre-hab) não é dia de força nem tira o descanso;
    // os exercícios dela continuam contando para o tornozelo e os músculos.
    const semDia = String(f.ativo || "").toUpperCase() === "NÃO";
    if (semDia && categoria === "forca") categoria = "prevencao";
    return { nome: f.nome || "", categoria: categoria, semDia: semDia, ehAulaKF: !!(papeis.kungFu && papeis.kungFu.id === fid) };
  };
  return { m: m, mapaEx: mapaEx, metas: metas, fichaInfo: fichaInfo };
}

/**
 * Relatório Corpo em equilíbrio para o app: período atual × anterior e alertas.
 * @param {number} dias 30, 45 ou 60.
 * @returns {{sucesso: boolean, dias?: number, atual?: Object, anterior?: Object, alertas?: Object[], mensagem?: string}}
 */
function getRelatorioCorpo(dias) {
  try {
    dias = [30, 45, 60].indexOf(Number(dias)) >= 0 ? Number(dias) : 30;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const ctx = relContexto_(ss);
    const hoje = new Date();
    const fim = relDataIso_(hoje);
    const ini = relDataIso_(new Date(hoje.getTime() - (dias - 1) * 86400000));
    const fimAnt = relDataIso_(new Date(hoje.getTime() - dias * 86400000));
    const iniAnt = relDataIso_(new Date(hoje.getTime() - (2 * dias - 1) * 86400000));
    const atual = relCalcularPeriodo_(ctx, ini, fim);
    const anterior = relCalcularPeriodo_(ctx, iniAnt, fimAnt);
    return { sucesso: true, dias: dias, atual: atual, anterior: anterior, alertas: relAlertas_(atual, anterior) };
  } catch (e) {
    console.error(e.stack || e);
    return { sucesso: false, mensagem: e.message };
  }
}
