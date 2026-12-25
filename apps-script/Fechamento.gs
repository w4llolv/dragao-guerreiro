/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Fechamento da semana
 * ============================================================================
 * Responde "a semana fechou?":
 *   - planejado × feito (Agenda × Sessões), mais o que foi feito sem estar na grade;
 *   - músculos abaixo da meta SEMANAL (aba Metas do Corpo, com a carga implícita das aulas);
 *   - exame de faixa, tornozelo, pernas pesadas e dor registrada;
 *   - sugestão de semana leve quando há sinais de cansaço ou dor.
 *
 * Ações:
 *   montarFichaDividaApp(idSemana) → monta a ficha "Dívida Muscular" (20–30 min) para os músculos
 *       que ficaram para trás; o Planejador a encaixa junto de uma Força na semana seguinte.
 *   marcarSemanaLeveApp(segIso)    → acrescenta a segunda-feira às Semanas_Leves da fase.
 */

const FECH_PROP_DIVIDA = "DG_DIVIDA_SEMANA";        // segunda-feira (ISO) da semana para a qual a dívida foi montada
const FECH_FICHA_DIVIDA = "Dívida Muscular";
const FECH_GRUPOS_FORA = /cardio|corrida|futebol|artes marciais|quadra|natac|funcional|kung fu/;

/**
 * Data de hoje no fuso do script.
 * @returns {string} "AAAA-MM-DD".
 */
function fechIsoHoje_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd"); }
/**
 * Data ISO como "DD/MM".
 * @param {string} iso Data (AAAA-MM-DD).
 * @returns {string}
 */
function fechFmt_(iso) { return iso.split("-").reverse().slice(0, 2).join("/"); }

/**
 * Semana que o fechamento mostra por padrão: no domingo, a semana atual; nos outros dias, a anterior.
 * @returns {string} Segunda-feira (AAAA-MM-DD).
 */
function fechSemanaPadrao_() {
  const hoje = fechIsoHoje_();
  const seg = faseSegunda_(hoje);
  return new Date(hoje + "T12:00:00Z").getUTCDay() === 0 ? seg : faseSomarDias_(seg, -7);
}

/**
 * Cálculo do fechamento de uma semana: treinos planejados × feitos (Agenda × Sessões), extras,
 * séries efetivas por músculo contra a meta semanal (Metas do Corpo), dívidas, tornozelo, exame, sinais do corpo
 * (pernas pesadas, dor, dias de descanso) e se a próxima semana deve ser leve.
 * @param {Spreadsheet} ss Planilha.
 * @param {string} seg Segunda-feira da semana (AAAA-MM-DD).
 * @returns {{seg: string, fim: string, periodo: string, proximaSeg: string, planejados: Object[], feitos: number, extras: Object[],
 *   musculos: Object[], dividas: Array<{cod: string, nome: string, valor: number, meta: number, falta: number, peso: number}>,
 *   sinais: {pesadas: number, lesoes: Object[], descanso: number, diasAtivos: number}, leve: Object, ...}}
 */
function fechCalcular_(ss, seg) {
  const fim = faseSomarDias_(seg, 6);
  const ctx = relContexto_(ss);
  const m = ctx.m;
  const rel = relCalcularPeriodo_(ctx, seg, fim);

  // ---- planejado × feito ----
  const fichaIdDe = nome => {
    const k1 = normChaveExata_(nome), k2 = normChaveExata_(limparPrefixoTreino(nome));
    return (m.fichaPorChave[k1] || m.fichaPorChave[k2] || {}).id || m.apTreino[k1] || m.apTreino[k2] || "";
  };
  const sessoes = m.sessoes.filter(se => se.iso >= seg && se.iso <= fim);
  const feitoEm = {};
  sessoes.forEach(se => { feitoEm[se.iso + "|" + se.ficha] = true; });
  const planejados = [], usadas = {};
  const abaAg = obterAba_(ss, "Agenda");
  if (abaAg && abaAg.getLastRow() > 1) {
    abaAg.getRange(2, 1, abaAg.getLastRow() - 1, 7).getValues().forEach(r => {
      const iso = faseIso_(r[1]);
      if (iso < seg || iso > fim) return;
      if (String(r[6]) === "Afastamento_Lesao" || String(r[3]) === "Afastamento") return;
      [r[4], r[5]].forEach(n => {
        n = String(n || "").trim();
        if (!n) return;
        const fid = fichaIdDe(n);
        const feito = !!(fid && feitoEm[iso + "|" + fid]);
        if (feito) usadas[iso + "|" + fid] = true;
        planejados.push({ dataIso: iso, dia: FASE_DIAS[new Date(iso + "T12:00:00Z").getUTCDay()], turno: String(r[3] || ""), nome: limparPrefixoTreino(n), feito: feito });
      });
    });
  }
  planejados.sort((a, b) => a.dataIso.localeCompare(b.dataIso));
  const extras = sessoes.filter(se => !usadas[se.iso + "|" + se.ficha]).map(se => ({ dataIso: se.iso, nome: (m.fichas[se.ficha] || {}).nome || se.ficha }));

  // ---- dívidas (músculos abaixo da meta da semana) ----
  const dividas = Object.keys(rel.musculos).map(c => rel.musculos[c])
    .filter(x => x.meta && x.status !== "ok" && x.cod !== "tornozelo")
    // o Kung Fu carrega o quadríceps (bases baixas): com aula na semana, quadríceps baixo não vira dívida
    .filter(x => !(x.cod === "quadriceps" && rel.contagens.aulasKungFu > 0))
    .map(x => ({ cod: x.cod, nome: x.nome, valor: x.valor, meta: x.meta, falta: Math.round((x.meta - x.valor) * 10) / 10, peso: (x.metaSemana || 0) * (1 - Math.min(1, x.pct || 0)) }))
    .sort((a, b) => b.peso - a.peso).slice(0, 3);
  const tornozelo = rel.musculos.tornozelo || {};
  const exames = rel.exames.filter(e => e.meta && e.status !== "ok").map(e => ({ item: e.item, vezes: e.vezes, meta: e.meta }));

  // ---- sinais: pernas pesadas, dor, descanso ----
  const pesadas = sessoes.filter(se => se.pernas === "pesadas").length;
  const lesoes = [];
  const abaLes = obterAba_(ss, "Lesões");
  if (abaLes && abaLes.getLastRow() > 1) {
    abaLes.getRange(2, 1, abaLes.getLastRow() - 1, 6).getValues().forEach(r => {
      const iso = faseIso_(r[0]);
      if (iso >= seg && iso <= fim && Number(r[2]) >= 2) lesoes.push({ dataIso: iso, dor: Number(r[2]), local: String(r[5] || "") });
    });
  }
  const descanso = (rel.rotina.filter(x => x.item === "descanso")[0] || {}).valor || 0;
  const motivosLeve = [];
  if (lesoes.length) motivosLeve.push("dor " + lesoes.map(l => l.dor + "/3" + (l.local ? " (" + l.local + ")" : "")).join(", ") + " na semana");
  if (pesadas >= 2) motivosLeve.push(pesadas + " sessões com pernas pesadas");
  if (descanso === 0) motivosLeve.push("nenhum dia de descanso");
  const proxSeg = faseSomarDias_(seg, 7);
  const faseProx = faseDoDia_(ss, proxSeg);
  const papeis = fasePapeis_(ss);

  return {
    seg: seg, fim: fim, periodo: fechFmt_(seg) + " a " + fechFmt_(fim), proximaSeg: proxSeg,
    rotuloFase: faseRotulo_(faseDoDia_(ss, seg)),
    planejados: planejados, feitos: planejados.filter(p => p.feito).length, extras: extras,
    dividas: dividas, exames: exames,
    tornozelo: { dias: tornozelo.valor || 0, meta: tornozelo.meta || 0 },
    sinais: { pesadas: pesadas, lesoes: lesoes, descanso: descanso, diasAtivos: rel.diasAtivos },
    leve: { sugerida: motivosLeve.length > 0, motivos: motivosLeve, proximaJaLeve: !!(faseProx && faseProx.leve), faseProxima: faseRotulo_(faseProx), podeMarcar: !!(faseProx && faseProx.tipo) },
    divida: { montadaPara: PropertiesService.getScriptProperties().getProperty(FECH_PROP_DIVIDA) || "", ficha: papeis.divida ? papeis.divida.nome : "" },
    parteFisica: papeis.parteFisica ? papeis.parteFisica.nome : "", kit: papeis.kit ? papeis.kit.nome : ""
  };
}

/**
 * Fechamento de uma semana para a tela do app.
 * @param {string} idSemana Qualquer dia da semana (AAAA-MM-DD); vazio = semana padrão.
 * @returns {Object} fechCalcular_ + {sucesso: true}, ou {sucesso: false, mensagem}.
 */
function getFechamentoSemana(idSemana) {
  return datComMemoria_(() => memFechamentoSemana_(idSemana));
}

/** Corpo de getFechamentoSemana: roda dentro de datComMemoria_ (v8.7). */
function memFechamentoSemana_(idSemana) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const seg = idSemana ? faseSegunda_(faseIso_(idSemana)) : fechSemanaPadrao_();
    const r = fechCalcular_(ss, seg);
    r.sucesso = true;
    r.ehAtualOuFutura = seg >= faseSegunda_(fechIsoHoje_());
    return r;
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
}

/**
 * Escolhe até 6 exercícios para os músculos em dívida, alternando perna e outro grupo; os que já estão
 * nas fichas ativas vêm primeiro. Perna recebe 2 séries (RIR 3); os demais, 3.
 * @param {Spreadsheet} ss Planilha.
 * @param {Object[]} dividas Dívidas de fechCalcular_.
 * @returns {Array<{nome: string, presc: string, cod: string}>}
 */
function fechExerciciosDivida_(ss, dividas) {
  const mapa = txMapaExercicios_(ss);
  const abaEx = obterAba_(ss, EST_ABAS.exercicios);
  const info = {};
  abaEx.getRange(2, 1, Math.max(1, abaEx.getLastRow() - 1), EXC_NCOLS).getValues().forEach(r => {
    const id = String(r[0] || "").trim().toUpperCase();
    if (id) info[id] = { nome: String(r[1] || "").trim(), status: String(r[6] || "").trim().toLowerCase(), presc: String(r[9] || "").trim(), grupo: normTexto_(r[10]) };
  });
  const papeis = fasePapeis_(ss);
  const deCasa = id => ["cardapio", "kit"].some(p => papeis[p] && papeis[p].id === id);   // Fisioterapia e Kit Tornozelo
  const ativas = {};
  datLer_(ss, EST_ABAS.fichas).forEach(r => { if (String(r[9] || "ativa").toLowerCase() === "ativa" && normChaveExata_(r[1]) !== normChaveExata_(FECH_FICHA_DIVIDA)) ativas[String(r[0]).trim()] = deCasa(String(r[0]).trim()) ? "casa" : "academia"; });
  const uso = {}, usoAcademia = {};
  datLer_(ss, EST_ABAS.fichaEx).forEach(r => {
    const tipo = ativas[String(r[0]).trim()];
    if (!tipo) return;
    const id = String(r[2]).trim().toUpperCase();
    uso[id] = (uso[id] || 0) + 1;
    if (tipo === "academia") usoAcademia[id] = true;
  });
  // v8.5: exercício que hoje só está na Fisioterapia ou no Kit Tornozelo (ex.: Slider Posterior, que não funciona
  // no piso da academia) não entra na Dívida. Voltou para uma ficha de academia, volta a ser sugerido.
  const soForaDaAcademia = id => !!uso[id] && !usoAcademia[id];
  const usados = {}, porMusculo = [];
  dividas.forEach(d => {
    const cands = Object.keys(mapa).filter(id => {
      const x = mapa[id], i = info[id] || {};
      return i.status === "ativo" && !x.circuito && !soForaDaAcademia(id) && (x.p || []).indexOf(d.cod) >= 0 && !FECH_GRUPOS_FORA.test(i.grupo || "") && !/kung fu|tai chi|chi kung|fisioterapia|corrida|esteira|bike/i.test(i.nome || "");
    }).sort((a, b) => ((mapa[b].p[0] === d.cod) - (mapa[a].p[0] === d.cod)) || ((uso[b] || 0) - (uso[a] || 0)) || info[a].nome.localeCompare(info[b].nome));
    const escolhidos = cands.filter(id => !usados[id]).slice(0, 2);
    escolhidos.forEach(id => { usados[id] = true; });
    porMusculo.push({ divida: d, ids: escolhidos });
  });
  // pares que não competem: perna ↔ superior/core sempre que der (A1 perna ↔ A2 core …)
  const todos = [];
  for (let k = 0; k < 2; k++) porMusculo.forEach(pm => { if (pm.ids[k]) todos.push({ id: pm.ids[k], cod: pm.divida.cod }); });
  const pernas = todos.filter(o => FASE_MUSC_PERNA.indexOf(o.cod) >= 0), outros = todos.filter(o => FASE_MUSC_PERNA.indexOf(o.cod) < 0);
  const ordem = [];
  while (pernas.length || outros.length) { if (pernas.length) ordem.push(pernas.shift()); if (outros.length) ordem.push(outros.shift()); }
  const letras = "ABC";
  return ordem.slice(0, 6).map((o, n) => {
    const perna = FASE_MUSC_PERNA.indexOf(o.cod) >= 0;
    const series = perna ? 2 : 3;
    const base = info[o.id].presc;
    let presc = /\d+\s*[xX]/.test(base) ? base.replace(/(\d+)(\s*[xX])/, series + "$2") : series + "x 10 a 12";
    if (perna && !/RIR/i.test(presc)) presc += " (RIR 3)";
    const rotulo = ordem.length > 1 ? letras[Math.floor(n / 2)] + (n % 2 + 1) + " · " : "";
    return { nome: info[o.id].nome, presc: (rotulo + presc).slice(0, 60), cod: o.cod };
  });
}

/**
 * Índices das abas de fichas para gravar uma ficha montada pelo app.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss Planilha ativa.
 * @returns {{abaFi: Sheet, abaFE: Sheet, exPorChave: Object<string,string>, fiPorId: Object, fiPorChave: Object, apTreino: Object<string,string>}}
 *   exPorChave: nome normalizado → Exercicio_ID (ativo vence arquivado; mesclados ficam de fora);
 *   fiPorId / fiPorChave: { linha, id, r } da ficha; apTreino: nome antigo de ficha → Ficha_ID (aba Apelidos).
 */
function fechCtxFichas_(ss) {
  const c = { abaFi: obterAba_(ss, EST_ABAS.fichas), abaFE: obterAba_(ss, EST_ABAS.fichaEx), exPorChave: {}, fiPorId: {}, fiPorChave: {}, apTreino: {} };
  const status = {};
  datLer_(ss, EST_ABAS.exercicios).forEach(r => {
    const id = String(r[0] || "").trim().toUpperCase(), st = String(r[6] || "").trim().toLowerCase();
    if (!id || st === "mesclado") return;
    const k = normChaveExata_(r[1]);
    if (!c.exPorChave[k] || (status[k] === "arquivado" && st !== "arquivado")) { c.exPorChave[k] = id; status[k] = st; }
  });
  if (c.abaFi.getLastRow() > 1) {
    c.abaFi.getRange(2, 1, c.abaFi.getLastRow() - 1, EST_CAB.fichas.length).getValues().forEach((r, i) => {
      const id = String(r[0] || "").trim();
      if (!id) return;
      const it = { linha: i + 2, id: id, r: r };
      c.fiPorId[id] = it;
      c.fiPorChave[normChaveExata_(limparPrefixoTreino(r[1]))] = it;
    });
  }
  datLer_(ss, EST_ABAS.apelidos).forEach(r => {
    if (normTexto_(r[1]) === "treino" && String(r[4] || "").trim()) c.apTreino[normChaveExata_(limparPrefixoTreino(r[2]))] = String(r[4]).trim();
  });
  return c;
}

/**
 * Grava uma ficha completa (cabeçalho em Fichas + exercícios em Ficha_Exercícios), criando-a se não existir.
 * A ficha é achada pelo nome atual, por um dos nomes antigos (def.antigos) ou por apelido de treino.
 * Se o nome mudar, a Agenda passa a usar o nome novo e o antigo vira apelido (o histórico fica no mesmo ID).
 * @param {Spreadsheet} ss Planilha ativa.
 * @param {{nome:string, antigos?:string[], mod:string, grupo:string, desc:string, icone:string, ativo:string, musc:string, meta:string, itens:Array<[string,string]>}} def
 *   Definição da ficha; itens = [nome do exercício, prescrição] na ordem.
 * @throws {Error} Se algum exercício não existir no catálogo.
 */
function fechAplicarFicha_(ss, def) {
  const c = fechCtxFichas_(ss);
  const faltam = def.itens.filter(([nome]) => !c.exPorChave[normChaveExata_(nome)]).map(([nome]) => nome);
  if (faltam.length) throw new Error("exercício(s) fora do catálogo: " + faltam.join(", "));
  let alvo = null;
  for (const n of [def.nome].concat(def.antigos || [])) {
    const k = normChaveExata_(n);
    alvo = c.fiPorChave[k] || (c.apTreino[k] && c.fiPorId[c.apTreino[k]]) || null;
    if (alvo) break;
  }
  const valores = [def.nome, def.mod, def.grupo, def.desc, def.icone, def.ativo, def.musc, def.meta, "ativa"];
  let id, nomeAntigo = "";
  if (alvo) {
    id = alvo.id;
    nomeAntigo = String(alvo.r[1]).trim();
    c.abaFi.getRange(alvo.linha, 2, 1, valores.length).setValues([valores]);
  } else {
    id = datProximoId_(c.abaFi, "FI", 3)();
    c.abaFi.getRange(c.abaFi.getLastRow() + 1, 1, 1, EST_CAB.fichas.length).setValues([[id].concat(valores)]);
  }
  // Ficha_Exercícios: a ficha passa a ter exatamente estes exercícios, nesta ordem
  const dadosFE = c.abaFE.getLastRow() > 1 ? c.abaFE.getRange(2, 1, c.abaFE.getLastRow() - 1, 4).getValues() : [];
  const novas = dadosFE.filter(r => String(r[0]).trim() && String(r[0]).trim() !== id)
    .concat(def.itens.map(([nome, presc], n) => [id, n + 1, c.exPorChave[normChaveExata_(nome)], presc]));
  if (dadosFE.length) c.abaFE.getRange(2, 1, dadosFE.length, 4).clearContent();
  c.abaFE.getRange(2, 1, novas.length, 4).setValues(novas);
  // Renomeou: Agenda segue o nome novo e o antigo vira apelido
  if (nomeAntigo && normChaveExata_(limparPrefixoTreino(nomeAntigo)) !== normChaveExata_(def.nome)) {
    const abaAg = obterAba_(ss, "Agenda");
    if (abaAg && abaAg.getLastRow() > 1) {
      const rng = abaAg.getRange(2, 5, abaAg.getLastRow() - 1, 2), vals = rng.getValues();
      const kAnt = normChaveExata_(limparPrefixoTreino(nomeAntigo));
      let mudou = false;
      vals.forEach(r => [0, 1].forEach(k => { if (r[k] && normChaveExata_(limparPrefixoTreino(r[k])) === kAnt) { r[k] = def.nome; mudou = true; } }));
      if (mudou) rng.setValues(vals);
    }
    const abaAp = obterAba_(ss, EST_ABAS.apelidos);
    if (abaAp) abaAp.getRange(abaAp.getLastRow() + 1, 1, 1, 10).setValues([[datProximoId_(abaAp, "AP", 3)(), "Treino", nomeAntigo, "", id, def.nome, "renomear", "alta", "aprovado", "Fechamento da semana"]]);
  }
}

/**
 * Monta (ou refaz) a ficha "Dívida Muscular" a partir do fechamento da semana e marca a semana seguinte
 * para o Planejador encaixá-la junto de uma Força.
 * @param {string} idSemana Qualquer dia da semana fechada; vazio = semana padrão.
 * @returns {{sucesso: boolean, mensagem: string, nome?: string, itens?: Object[], biblioteca?: Object[]}}
 */
function montarFichaDividaApp(idSemana) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { sucesso: false, mensagem: "O sistema está ocupado. Tente de novo em instantes." };
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const seg = idSemana ? faseSegunda_(faseIso_(idSemana)) : fechSemanaPadrao_();
    const f = fechCalcular_(ss, seg);
    if (!f.dividas.length) return { sucesso: false, mensagem: "Nenhum músculo ficou abaixo da meta nesta semana." };
    const itens = fechExerciciosDivida_(ss, f.dividas);
    if (!itens.length) return { sucesso: false, mensagem: "Não achei exercícios no catálogo para esses músculos." };
    const temPerna = itens.some(i => FASE_MUSC_PERNA.indexOf(i.cod) >= 0);
    const atual = fasePapeis_(ss).divida;
    const def = {
      nome: atual ? atual.nome : FECH_FICHA_DIVIDA, antigos: [FECH_FICHA_DIVIDA], mod: "MD-06", grupo: temPerna ? "A" : "B", icone: "📊",
      ativo: "SIM", musc: "SIM", meta: "musculacao",
      desc: "Montada no fechamento da semana " + f.periodo + ": " + f.dividas.map(d => d.nome.toLowerCase() + " (faltaram " + String(d.falta).replace(".", ",") + ")").join(", ") +
        ". 20 a 30 min: faça junto de uma Força ou sozinha. O Oogway encaixa na semana de " + fechFmt_(f.proximaSeg) + ".",
      itens: itens.map(i => [i.nome, i.presc])
    };
    fechAplicarFicha_(ss, def);
    PropertiesService.getScriptProperties().setProperty(FECH_PROP_DIVIDA, f.proximaSeg);
    SpreadsheetApp.flush();
    return { sucesso: true, nome: def.nome, itens: itens, mensagem: "Ficha \"" + def.nome + "\" montada: " + f.dividas.map(d => d.nome.toLowerCase()).join(", ") + ".", biblioteca: getBibliotecaTreinos() };
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
  finally { lock.releaseLock(); }
}

/**
 * Marca uma semana como leve na fase que a contém (aba Fases › Semanas_Leves).
 * @param {string} segIso Segunda-feira da semana (AAAA-MM-DD).
 * @returns {{sucesso: boolean, mensagem: string}}
 */
function marcarSemanaLeveApp(segIso) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { sucesso: false, mensagem: "O sistema está ocupado. Tente de novo em instantes." };
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const seg = faseSegunda_(faseIso_(segIso));
    const f = fasesLer_(ss).fases.filter(x => seg >= faseSegunda_(x.ini) && seg <= x.fim)[0];
    if (!f) throw new Error("Essa semana não está em nenhuma fase.");
    if (f.todasLeves || f.leves.indexOf(seg) >= 0) return { sucesso: true, mensagem: "Essa semana já é leve." };
    const aba = obterAba_(ss, FASE_ABA);
    const cel = aba.getRange(f.linha, 6), bruto = cel.getValue();
    const atual = bruto instanceof Date ? faseIso_(bruto) : String(bruto || "").trim();
    cel.setNumberFormat("@");                         // texto: uma data sozinha não vira Date
    cel.setValue(atual ? atual + "; " + seg : seg);
    SpreadsheetApp.flush();
    return { sucesso: true, mensagem: "Semana de " + fechFmt_(seg) + " marcada como leve (fase " + (f.nome || f.tipo) + ")." };
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
  finally { lock.releaseLock(); }
}
