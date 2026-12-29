/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Histórico de treinos e evolução por exercício
 * ============================================================================
 *   getResumoSessao(dataIso, nomeTreino)  → o "Pergaminho da Vitória" de um
 *     treino já feito, montado a partir das abas Sessões e Séries, com horário,
 *     comentário da sessão, pernas no fim e a lesão registrada naquele treino.
 *   getEvolucaoExercicio(nomeOuId)        → todas as sessões de um exercício,
 *     com as séries exatas e as métricas por sessão (carga, 1RM, volume, reps).
 *
 * Regra de volume (decidida em 19/11): com halteres registra-se o peso de UM
 * halter, e o volume conta os dois lados. Exercício unilateral também conta
 * os dois lados. Barra e Smith: só anilhas, lado único.
 */

/**
 * Multiplicador de volume quando o tipo de carga não está definido: 2 para halteres (menos goblet,
 * que é um halter só) e para exercícios unilaterais; 1 nos demais.
 * @param {string} nomeExercicio Nome.
 * @param {string} equipamento Equipamento.
 * @returns {number} 1 ou 2.
 */
function histFatorVolume_(nomeExercicio, equipamento) {
  const t = normTexto_(String(nomeExercicio || "") + " " + String(equipamento || ""));
  if (/goblet/.test(t)) return 1;
  if (/halter/.test(t) || verificarUnilateral(nomeExercicio, "")) return 2;
  return 1;
}

/**
 * Atalho para txMapaExercicios_ (exercícios por ID com nome, equipamento, fator e músculos).
 * @param {Spreadsheet} ss Planilha.
 * @returns {Object<string,Object>}
 */
function histMapaExercicios_(ss) {
  return txMapaExercicios_(ss);
}

/**
 * Diz se a célula tem valor.
 * @param {*} v Valor.
 * @returns {boolean}
 */
function histTem_(v) { return v !== "" && v !== null && v !== undefined; }

/**
 * v8.9: tornozeleira usada na última sessão com o exercício.
 * @param {Spreadsheet} ss Planilha.
 * @param {string} exId Exercicio_ID.
 * @returns {number} Quilos por perna (0 = sem tornozeleira ou sem registro).
 */
function histUltimaTornozeleira_(ss, exId) {
  const m = datCarregar_(ss), alvo = String(exId || "").toUpperCase();
  if (!alvo) return 0;
  const kgPorSessao = {};
  m.series.forEach(s => {
    if (String(s.ex).toUpperCase() === alvo) kgPorSessao[s.sessao] = Math.max(kgPorSessao[s.sessao] || 0, datTornozeleira_(s.obs));
  });
  const ultima = m.sessoes.filter(se => kgPorSessao[se.id] !== undefined)
    .sort((a, b) => a.iso.localeCompare(b.iso) || a.id.localeCompare(b.id)).pop();
  return ultima ? kgPorSessao[ultima.id] : 0;
}

/**
 * Itens de uma ou mais sessões no formato do Pergaminho (resumo do treino feito), com volume total e carga máxima.
 * @param {Object} m Modelo (datCarregar_).
 * @param {Object<string,boolean>} idsSessao IDs das sessões.
 * @param {Object} mapaEx Exercícios (txMapaExercicios_).
 * @returns {{itens: Object[], volume: number, cargaMax: number}}
 */
function histItensSessoes_(m, idsSessao, mapaEx) {
  const alvo = {};
  idsSessao.forEach(id => { alvo[id] = true; });
  const series = m.series.filter(s => alvo[s.sessao])
    .sort((a, b) => idsSessao.indexOf(a.sessao) - idsSessao.indexOf(b.sessao) || a.ordem - b.ordem || a.n - b.n);
  const grupos = [], porEx = {};
  series.forEach(s => {
    const c = circDaObs_(s.obs);                       // v8.6: as partes de um circuito viram um item só
    const k = s.sessao + "|" + (c ? "circ|" + c.id : (s.ex || ("?" + s.ordem)));
    if (!porEx[k]) { porEx[k] = { ex: c ? c.id : s.ex, circ: !!c, series: [] }; grupos.push(porEx[k]); }
    porEx[k].series.push(s);
  });
  let volume = 0, cargaMax = 0;
  const itens = grupos.map(g => {
    const info = mapaEx[String(g.ex).toUpperCase()] || { nome: m.exercicios[g.ex] || "(exercício removido)", fator: 1, p: [], s: [] };
    if (g.circ) {
      const voltas = circVoltas_(g.series)[g.ex] || [];
      const extra = g.series.map(s => circSemMarca_(s.obs)).filter(Boolean).join(" · ");
      const mus = circMusculos_(g.series.map(s => String(s.ex).toUpperCase()), mapaEx);
      return { exercicioId: g.ex, exercicio: info.nome, valor: voltas.reduce((mx, v) => Math.max(mx, v.total), 0), unidade: "reps", series: voltas.length,
        musculos: mus, circuito: true, voltas: voltas.map(circTextoVolta_),
        observacao: "[" + voltas.map((v, i) => "S" + (i + 1) + ": " + v.total + " reps").join(" | ") + "]" + (extra ? " " + extra : "") };
    }
    const maxDe = campo => g.series.reduce((acc, s) => histTem_(s[campo]) && Number(s[campo]) > acc ? Number(s[campo]) : acc, 0);
    let valor = 0, unidade = "";
    if (g.series.some(s => histTem_(s.carga))) { valor = maxDe("carga"); unidade = "kg"; }
    else if (g.series.some(s => histTem_(s.nivel))) { valor = maxDe("nivel"); unidade = "nível"; }
    else if (g.series.some(s => histTem_(s.dist))) { valor = maxDe("dist"); unidade = "km"; }
    else if (g.series.some(s => histTem_(s.tempo))) { valor = maxDe("tempo"); unidade = "seg"; }
    else if (g.series.some(s => histTem_(s.reps))) { valor = maxDe("reps"); unidade = "reps"; }
    g.series.forEach(s => {
      if (histTem_(s.carga) && Number(s.carga) > 0 && Number(s.reps) > 0) volume += Number(s.carga) * Number(s.reps) * info.fator;
      if (histTem_(s.carga) && Number(s.carga) > cargaMax) cargaMax = Number(s.carga);
    });
    const textos = g.series.map(datTextoSerie_).filter(Boolean).map(t => t.replace(/×0$/, ""));
    const livre = g.series.map(s => s.obs).filter(o => o && !/origem:|reps não registradas|^exercício:/.test(o)).join(" · ");
    return {
      exercicioId: g.ex, exercicio: info.nome, valor: valor, unidade: unidade,
      series: g.series.length, musculos: { p: info.p || [], s: info.s || [] },
      observacao: textos.length ? "[" + textos.join(" | ") + "]" + (livre ? " " + livre : "") : livre
    };
  }).filter(i => i.valor > 0 || i.observacao);
  return { itens: itens, volume: Math.round(volume), cargaMax: cargaMax };
}

/**
 * ID da ficha a partir do nome da Agenda (aceita nomes antigos via Apelidos).
 * @param {Object} m Modelo (datCarregar_).
 * @param {string} nomeTreino Nome.
 * @returns {string} Ficha_ID ou "".
 */
function histFichaIdPorNome_(m, nomeTreino) {
  const k1 = normChaveExata_(nomeTreino), k2 = normChaveExata_(limparPrefixoTreino(nomeTreino));
  return (m.fichaPorChave[k1] || m.fichaPorChave[k2] || {}).id || m.apTreino[k1] || m.apTreino[k2] || "";
}

/**
 * Pergaminho de um treino já feito: junta as sessões da ficha naquela data, com volume, recordes
 * (PR = valor maior que o de todas as sessões anteriores, na mesma unidade), horário, comentário, lesão e pernas.
 * @param {string} dataIso Data (AAAA-MM-DD).
 * @param {string} nomeTreino Nome da ficha.
 * @returns {Object} {sucesso, nome, dataIso, itens[], volumeKg, cargaMaxKg, prs[], sessoes, horaInicio, horaFim, comentario, lesao, pernas, mostrarMapa}
 *   ou {sucesso: false, mensagem}.
 */
function getResumoSessao(dataIso, nomeTreino) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const m = datCarregar_(ss);
    const fichaId = histFichaIdPorNome_(m, nomeTreino);
    const sessoes = m.sessoes.filter(se => se.iso === dataIso && fichaId && se.ficha === fichaId);
    if (!sessoes.length) return { sucesso: false, mensagem: "Este treino está marcado como feito, mas não achei o registro dele no histórico." };
    const ids = sessoes.sort((a, b) => a.id.localeCompare(b.id)).map(se => se.id);
    const mapaEx = histMapaExercicios_(ss);
    const r = histItensSessoes_(m, ids, mapaEx);

    // recordes anteriores, por exercício e unidade
    const anteriores = {};
    const idsAntes = {};
    m.sessoes.forEach(se => { if (se.iso < dataIso || (se.iso === dataIso && se.id < ids[0])) idsAntes[se.id] = true; });
    const porSessaoEx = {};
    const guardar = (ex, un, v) => { const ch = ex + "|" + un; if (!(ch in anteriores) || v > anteriores[ch]) anteriores[ch] = v; };
    m.series.forEach(s => {
      if (!idsAntes[s.sessao] || !s.ex) return;
      const c = circDaObs_(s.obs);
      if (c) guardar(s.ex, "reps", Number(s.reps) || 0);       // v8.6: a parte do circuito também é marca do exercício real
      const k = s.sessao + "|" + (c ? c.id : s.ex);
      (porSessaoEx[k] = porSessaoEx[k] || []).push(s);
    });
    Object.keys(porSessaoEx).forEach(k => {
      const ex = k.split("|")[1];
      const tmp = histItensSessoes_({ series: porSessaoEx[k].map(s => Object.assign({}, s, { sessao: "X" })), exercicios: m.exercicios }, ["X"], mapaEx).itens[0];
      if (!tmp) return;
      guardar(ex, tmp.unidade, tmp.valor);
    });
    const prs = r.itens.filter(i => i.valor > 0 && i.valor > (anteriores[i.exercicioId + "|" + i.unidade] || 0))
      .map(i => i.exercicio + ": " + datFmtNum_(i.valor) + " " + i.unidade);

    const ficha = m.fichas[fichaId] || { nome: limparPrefixoTreino(nomeTreino) };
    const extras = histExtrasSessao_(ss, m, sessoes, ficha, nomeTreino, dataIso);
    return { sucesso: true, nome: ficha.nome, dataIso: dataIso, itens: r.itens, volumeKg: r.volume, cargaMaxKg: r.cargaMax, prs: prs, sessoes: ids,
      horaInicio: extras.horaInicio, horaFim: extras.horaFim, comentario: extras.comentario, lesao: extras.lesao,
      pernas: (sessoes.filter(se => se.pernas)[0] || {}).pernas || "",          // v7.0: termômetro de pernas
      mostrarMapa: txMostrarMapaFicha_(ss, ficha.nome) };
  } catch (e) {
    console.error(e.stack || e);
    return { sucesso: false, mensagem: e.message };
  }
}

/**
 * Hora "HH:mm" de uma célula (Date de horário ou texto).
 * @param {*} v Valor.
 * @returns {string} "" se não houver.
 */
function histHora_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), "HH:mm");
  const t = String(v || "").trim();
  return /^\d{1,2}:\d{2}/.test(t) ? t.slice(0, 5) : "";
}

/**
 * Horário, comentário (coluna Observacao de Sessões) e lesão registrada no mesmo dia e treino.
 * @param {Spreadsheet} ss Planilha.
 * @param {Object} m Modelo (datCarregar_).
 * @param {Object[]} sessoes Sessões do treino naquela data.
 * @param {Object} ficha Ficha.
 * @param {string} nomeTreino Nome do treino.
 * @param {string} dataIso Data.
 * @returns {{horaInicio: string, horaFim: string, comentario: string, lesao: ?Object}}
 */
function histExtrasSessao_(ss, m, sessoes, ficha, nomeTreino, dataIso) {
  const out = { horaInicio: "", horaFim: "", comentario: "", lesao: null };
  const linhas = {};
  sessoes.forEach(se => { linhas[se.linhaPlanilha] = true; });
  const abaSes = obterAba_(ss, EST_ABAS.sessoes);
  const comentarios = [];
  if (abaSes) {
    sessoes.forEach(se => {
      const r = abaSes.getRange(se.linhaPlanilha, 3, 1, 7).getValues()[0];   // C..I
      if (!out.horaInicio) out.horaInicio = histHora_(r[0]);
      const fim = histHora_(r[1]); if (fim) out.horaFim = fim;
      const obs = String(r[6] || "").trim();
      if (obs) comentarios.push(obs);
    });
  }
  const chaves = {};
  [ficha.nome, nomeTreino, limparPrefixoTreino(nomeTreino)].forEach(n => { if (n) chaves[normChaveExata_(limparPrefixoTreino(n))] = true; });
  const mesmoTreino = n => !!chaves[normChaveExata_(limparPrefixoTreino(n))];
  const tz = Session.getScriptTimeZone();
  out.comentario = comentarios.join(" · ");
  const abaLes = obterAba_(ss, "Lesões");
  if (abaLes && abaLes.getLastRow() > 1) {
    abaLes.getRange(2, 1, abaLes.getLastRow() - 1, 6).getValues().forEach(r => {
      if (datIso_(r[0], tz) !== dataIso || !mesmoTreino(r[1])) return;
      out.lesao = { dor: Number(r[2]) || 0, inchaco: String(r[3] || ""), observacoes: String(r[4] || ""), localAfetado: String(r[5] || "") };
    });
  }
  return out;
}

/**
 * Evolução de um exercício, sessão a sessão (Sessões + Séries): melhor série, 1RM estimado (e1rm), volume,
 * sessões de teste de limite e variações do mesmo movimento.
 * @param {string} nomeOuId Nome ou Exercicio_ID.
 * @returns {{sucesso: boolean, id: string, nome: string, equipamento: string, fator: number, movimento?: string, tipoCarga?: string,
 *   variacoes?: Object[], sessoes: Object[], mensagem?: string}}
 */
function getEvolucaoExercicio(nomeOuId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const m = datCarregar_(ss);
    const bruto = String(nomeOuId || "").trim();
    let id = /^EX-\d+$/i.test(bruto) ? bruto.toUpperCase() : "";
    if (!id) { const k = normChaveExata_(bruto); id = m.exPorChave[k] || m.apEx[k] || ""; }
    const mapaEx = histMapaExercicios_(ss);
    const info = mapaEx[id] || { nome: bruto, equipamento: "", fator: 1 };
    if (!id) return { sucesso: true, id: "", nome: bruto, equipamento: "", fator: 1, sessoes: [] };

    if (info.circuito) {            // v8.6: evolução do circuito = maior volta sem pausa
      const sessoesC = circHistorico_(m, id).map(h => ({
        sessaoId: h.sessao.id, iso: h.sessao.iso, ficha: (m.fichas[h.sessao.ficha] || {}).nome || "",
        series: h.voltas.map(v => v.total + " reps (" + circTextoVolta_(v) + ")"),
        carga: 0, e1rm: 0, volume: 0, reps: h.voltas.reduce((t, v) => t + v.total, 0), tempo: 0, nivel: 0,
        melhorSerie: h.voltas.reduce((mx, v) => Math.max(mx, v.total), 0), teste: false
      }));
      return { sucesso: true, id: id, nome: info.nome, equipamento: info.equipamento, fator: 1, movimento: "", tipoCarga: info.tipoCarga || "", variacoes: [], sessoes: sessoesC };
    }

    const sessaoPorId = {};
    m.sessoes.forEach(se => { sessaoPorId[se.id] = se; });
    const porSessao = {};
    m.series.forEach(s => {
      if (String(s.ex).toUpperCase() !== id || !sessaoPorId[s.sessao]) return;
      (porSessao[s.sessao] = porSessao[s.sessao] || []).push(s);
    });
    const sessoes = Object.keys(porSessao).map(sid => {
      const se = sessaoPorId[sid];
      const ss_ = porSessao[sid].sort((a, b) => a.n - b.n);
      let top = 0, e1rm = 0, volume = 0, reps = 0, tempo = 0, nivel = 0, melhorSerie = 0, teste = false, tornozeleira = 0;
      ss_.forEach(s => {
        if (!histTem_(s.carga) && Number(s.reps) > melhorSerie) melhorSerie = Number(s.reps);   // v6.2: maior série sem carga (flexão, barra, abdominal)
        if (/teste/i.test(String(s.obs || ""))) teste = true;
        tornozeleira = Math.max(tornozeleira, datTornozeleira_(s.obs));   // v8.9: kg por perna
        const c = Number(s.carga) || 0, r = Number(s.reps) || 0;
        if (histTem_(s.carga) && c > top) top = c;
        if (c > 0 && r > 0 && r <= 12) e1rm = Math.max(e1rm, c * (1 + r / 30));
        if (c > 0 && r > 0) volume += c * r * info.fator;
        if (r > 0) reps += r;
        if (Number(s.tempo) > tempo) tempo = Number(s.tempo);
        if (Number(s.nivel) > nivel) nivel = Number(s.nivel);
      });
      return {
        sessaoId: sid, iso: se.iso, ficha: (m.fichas[se.ficha] || {}).nome || "",
        series: ss_.map(datTextoSerie_).filter(Boolean).map(t => t.replace(/^S\d+:\s*/, "").replace(/×0$/, "")),
        carga: top, e1rm: Math.round(e1rm * 10) / 10, volume: Math.round(volume), reps: reps, tempo: tempo, nivel: nivel,
        melhorSerie: melhorSerie, teste: teste, tornozeleira: tornozeleira
      };
    }).sort((a, b) => a.iso.localeCompare(b.iso) || a.sessaoId.localeCompare(b.sessaoId));
    // v6.0: outras variações do mesmo movimento (outro equipamento)
    const variacoes = !info.movId ? [] : Object.keys(mapaEx)
      .filter(k => k !== id && mapaEx[k].movId === info.movId && mapaEx[k].status !== "mesclado")
      .map(k => ({ id: k, nome: mapaEx[k].nome, equipamento: mapaEx[k].equipamento }));
    return { sucesso: true, id: id, nome: info.nome, equipamento: info.equipamento, fator: info.fator, movimento: info.movimento || "", tipoCarga: info.tipoCarga || "", variacoes: variacoes, sessoes: sessoes };
  } catch (e) {
    console.error(e.stack || e);
    return { sucesso: false, mensagem: e.message };
  }
}
