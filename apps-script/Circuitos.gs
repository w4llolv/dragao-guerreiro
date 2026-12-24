/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Circuitos (v8.6)
 * ============================================================================
 * Um circuito é uma FORMA DE REGISTRAR, não um exercício com histórico próprio:
 * "Circuito de Flexões" = punho → ponta de dedo → pantera, sem pausa.
 *
 *   - Na ficha ele ocupa uma linha só (tem linha na aba Exercícios, com um EX-xxx).
 *   - A aba Circuitos diz quais exercícios entram, em que ordem e com quantas repetições.
 *   - A prescrição da ficha pode mudar as repetições: "2x 18+6+6" = 2 voltas de 18, 6 e 6.
 *     Com menos números que exercícios ("1x 50+50"), só os primeiros entram.
 *   - Ao salvar, cada parte vira uma série do exercício REAL, com a marca
 *     "circuito EX-144 · volta 1 · 30 seguidas" na observação. Evolução, recordes, exame e
 *     Prontidão contam sem duplicar; o total da volta é a maior sequência sem pausa.
 *   - Nas Metas do Corpo, cada volta conta 1 série por músculo (e não uma por exercício).
 */

const CIRC_ABA = "Circuitos";
const CIRC_CAB = ["Circuito_ID", "Ordem", "Exercicio_ID", "Exercicio_Nome", "Reps"];
const CIRC_MAX_PARTES = 5;

/** Circuitos criados na primeira abertura da v8.6. */
const CIRC_PADRAO = [
  { nome: "Circuito de Flexões", partes: [["Flexão (Punho)", 18], ["Flexão (Ponta de Dedo)", 6], ["Flexão (Pantera)", 6]], voltas: 2, grupo: "Empurrar",
    foco: "Peitoral, tríceps e ombros", como: "Punho, ponta de dedo e pantera em sequência, sem pausa, na ordem do exame. Descanse só entre as voltas. Pare antes da falha na ponta de dedo e na pantera." },
  { nome: "Circuito de Abdominais", partes: [["Abdominal Curto", 20], ["Abdominal Longo", 20], ["Abdominal Bicicleta", 20]], voltas: 3, grupo: "Core",
    foco: "Abdômen e oblíquos", como: "Curto, longo e bicicleta em sequência, sem pausa. Descanse só entre as voltas." }
];

/**
 * Circuitos da aba Circuitos.
 * @param {Spreadsheet} ss Planilha.
 * @returns {Object<string, Array<{id: string, reps: number}>>} Circuito_ID → exercícios na ordem.
 */
function circLer_(ss) {
  const out = {};
  datLer_(ss, CIRC_ABA).forEach(r => {
    const c = String(r[0]).trim().toUpperCase(), ex = String(r[2] || "").trim().toUpperCase();
    if (!c || !EXC_ID_RE.test(ex)) return;
    (out[c] = out[c] || []).push({ ordem: Number(r[1]) || 0, id: ex, reps: Math.max(0, Math.round(Number(r[4]) || 0)) });
  });
  Object.keys(out).forEach(c => { out[c] = out[c].sort((a, b) => a.ordem - b.ordem).map(p => ({ id: p.id, reps: p.reps })); });
  return out;
}

/**
 * Aplica as repetições da prescrição ("Faixa · 2x 18+6+6 (3 min)") às partes do circuito.
 * @param {string} presc Prescrição.
 * @param {Array<{id: string, reps: number}>} partes Partes do cadastro.
 * @returns {Array<{id: string, reps: number}>} Com um número só (ou nenhum), valem as do cadastro.
 */
function circPartesDaPrescricao_(presc, partes) {
  const m = /[xX]\s*(\d+(?:\s*\+\s*\d+)+)/.exec(String(presc || ""));
  if (!m) return partes.map(p => ({ id: p.id, reps: p.reps }));
  const nums = m[1].split("+").map(n => parseInt(n, 10));
  const usadas = partes.slice(0, nums.length).map((p, i) => ({ id: p.id, reps: nums[i] })).filter(p => p.reps > 0);
  return usadas.length ? usadas : partes.map(p => ({ id: p.id, reps: p.reps }));
}

/**
 * Nomes curtos das partes: "Flexão (Ponta de Dedo)" → "Ponta de Dedo"; "Abdominal Curto" → "Curto".
 * @param {string[]} nomes Nomes completos.
 * @returns {string[]}
 */
function circNomesCurtos_(nomes) {
  const primeira = n => String(n).split(" ")[0];
  const iguais = nomes.length > 1 && nomes.every(n => primeira(n) === primeira(nomes[0]) && String(n).indexOf(" ") > 0);
  return nomes.map(n => {
    const curto = iguais ? String(n).slice(primeira(n).length).trim() : String(n);
    return curto.replace(/^\((.*)\)$/, "$1");
  });
}

/**
 * Marca gravada na observação de cada série de circuito.
 * @param {string} circId Circuito_ID.
 * @param {number} volta Número da volta.
 * @param {number} total Repetições da volta inteira.
 * @returns {string}
 */
function circMarca_(circId, volta, total) { return "circuito " + circId + " · volta " + volta + " · " + total + " seguidas"; }

const CIRC_RE = /circuito (EX-\d+) · volta (\d+) · (\d+) seguidas/i;

/**
 * Lê a marca de circuito de uma observação de série.
 * @param {string} obs Observação.
 * @returns {?{id: string, volta: number, total: number}}
 */
function circDaObs_(obs) {
  const m = CIRC_RE.exec(String(obs || ""));
  return m ? { id: m[1].toUpperCase(), volta: Number(m[2]), total: Number(m[3]) } : null;
}

/**
 * Observação sem a marca de circuito.
 * @param {string} obs Observação.
 * @returns {string}
 */
function circSemMarca_(obs) { return String(obs || "").replace(CIRC_RE, "").replace(/^[\s·]+|[\s·]+$/g, "").replace(/ ·\s+· /g, " · "); }

/**
 * Junta as séries de circuito em voltas. As séries devem ser de UMA sessão.
 * @param {Object[]} series Séries (datCarregar_).
 * @returns {Object<string, Array<{n: number, total: number, partes: Array<{ex: string, reps: number}>}>>} Circuito_ID → voltas.
 */
function circVoltas_(series) {
  const out = {};
  series.forEach(s => {
    const c = circDaObs_(s.obs);
    if (!c) return;
    const lista = out[c.id] = out[c.id] || [];
    let v = lista.filter(x => x.n === c.volta)[0];
    if (!v) { v = { n: c.volta, total: 0, partes: [] }; lista.push(v); }
    const reps = Number(s.reps) || 0;
    v.partes.push({ ex: String(s.ex).toUpperCase(), reps: reps });
    v.total += reps;            // soma do que está gravado (vale mesmo se uma série for corrigida na planilha)
  });
  Object.keys(out).forEach(id => out[id].sort((a, b) => a.n - b.n));
  return out;
}

/**
 * Músculos de um circuito: principal se for principal em alguma parte; secundário nos demais casos.
 * @param {string[]} ids Exercícios.
 * @param {Object} mapaEx Resultado de txMapaExercicios_.
 * @returns {{p: string[], s: string[]}}
 */
function circMusculos_(ids, mapaEx) {
  const p = {}, s = {};
  ids.forEach(id => { const x = mapaEx[id] || { p: [], s: [] }; (x.p || []).forEach(c => { p[c] = true; }); (x.s || []).forEach(c => { s[c] = true; }); });
  return { p: Object.keys(p), s: Object.keys(s).filter(c => !p[c]) };
}

/**
 * Histórico de um circuito, sessão a sessão.
 * @param {Object} m Modelo (datCarregar_).
 * @param {string} circId Circuito_ID.
 * @returns {Array<{sessao: Object, voltas: Object[]}>} Em ordem cronológica.
 */
function circHistorico_(m, circId) {
  const porSessao = {}, ses = {};
  m.sessoes.forEach(se => { ses[se.id] = se; });
  m.series.forEach(s => {
    const c = circDaObs_(s.obs);
    if (c && c.id === circId && ses[s.sessao]) (porSessao[s.sessao] = porSessao[s.sessao] || []).push(s);
  });
  return Object.keys(porSessao).map(id => ({ sessao: ses[id], voltas: circVoltas_(porSessao[id])[circId] || [] }))
    .sort((a, b) => a.sessao.iso.localeCompare(b.sessao.iso) || a.sessao.id.localeCompare(b.sessao.id));
}

/**
 * Texto de uma volta: "18+6+6".
 * @param {{partes: Array<{reps: number}>}} v Volta.
 * @returns {string}
 */
function circTextoVolta_(v) { return v.partes.map(p => p.reps).join("+"); }

/**
 * Na primeira abertura da v8.6: cria os dois circuitos no catálogo e a aba Circuitos e, na ficha que tem o
 * bloco "Faixa" com os 5 exercícios separados (Superiores 3), troca as 5 linhas pelos 2 circuitos, com as
 * repetições que estavam lá. A aba Circuitos é criada por último: se algo falhar no meio, a próxima
 * abertura continua de onde parou. Depois disso não faz mais nada.
 * @param {Spreadsheet} ss Planilha.
 */
function circGarantir_(ss) {
  if (obterAba_(ss, CIRC_ABA)) return;
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(8000)) return;
  try {
    if (obterAba_(ss, CIRC_ABA)) return;
    let cat = excLerCatalogo_(ss);
    const achar = nome => { const it = cat.porChave[normChaveExata_(nome)]; return it && !excForaDeCirculacao_(it.status) ? it : null; };
    const linhas = [], idDe = {};
    CIRC_PADRAO.forEach(def => {
      const partes = def.partes.map(([nome, reps]) => ({ it: achar(nome), reps: reps })).filter(p => p.it);
      if (partes.length < 2) return;
      let item = achar(def.nome);
      if (!item) {
        const id = datProximoId_(cat.aba, "EX", 3)();
        cat.aba.getRange(cat.aba.getLastRow() + 1, 1, 1, TX_COL_TIPO).setValues([[id, def.nome, def.foco, def.como, "", "", "ativo", "App (circuito)", "Solo",
          def.voltas + "x " + partes.map(p => p.reps).join("+"), def.grupo, "", "", "peso corporal"]]);
        cat = excLerCatalogo_(ss);
        item = achar(def.nome);
      }
      idDe[def.nome] = item.id;
      partes.forEach((p, i) => linhas.push([item.id, i + 1, p.it.id, p.it.nome, p.reps]));
    });
    if (!linhas.length) return;
    circTrocarBlocoFaixa_(ss, cat, idDe);
    const aba = ss.insertSheet(CIRC_ABA);
    aba.getRange(1, 1, linhas.length + 1, CIRC_CAB.length).setValues([CIRC_CAB].concat(linhas));
    try { aba.getRange(1, 1, 1, CIRC_CAB.length).setFontWeight("bold"); aba.setFrozenRows(1); } catch (_) {}
    SpreadsheetApp.flush();
  } catch (e) {
    console.error("Circuitos: " + (e.stack || e));
  } finally { lock.releaseLock(); }
}

/**
 * Troca o bloco "Faixa" de 5 exercícios separados pelos 2 circuitos. Só age numa ficha em que as 5 linhas
 * existam, em sequência, com prescrição começando por "Faixa" (o bloco da Superiores 3).
 * @param {Spreadsheet} ss Planilha.
 * @param {Object} cat Catálogo (excLerCatalogo_).
 * @param {Object<string,string>} idDe Nome do circuito → Circuito_ID.
 * @returns {number} Quantas fichas mudaram.
 */
function circTrocarBlocoFaixa_(ss, cat, idDe) {
  const flex = idDe["Circuito de Flexões"], abd = idDe["Circuito de Abdominais"];
  const aba = obterAba_(ss, EST_ABAS.fichaEx);
  if (!flex || !abd || !aba || aba.getLastRow() < 2) return 0;
  const id = nome => String((cat.porChave[normChaveExata_(nome)] || {}).id || "").toUpperCase();
  const bloco = ["Flexão (Punho)", "Flexão (Ponta de Dedo)", "Flexão (Pantera)", "Abdominal Curto", "Abdominal Longo"].map(id);
  const vals = aba.getRange(2, 1, aba.getLastRow() - 1, 4).getValues().map((r, i) => ({ linha: i + 2, f: String(r[0]).trim(), ordem: Number(r[1]) || 0, ex: String(r[2]).trim().toUpperCase(), p: String(r[3] || "") }));
  const fichas = Array.from(new Set(vals.map(v => v.f))).filter(Boolean);
  const nums = p => { const m = /(\d+)\s*[xX]\s*(\d+)/.exec(p); return m ? { voltas: Number(m[1]), reps: Number(m[2]) } : null; };
  const apagar = [];
  let n = 0;
  fichas.forEach(f => {
    const itens = vals.filter(v => v.f === f).sort((a, b) => a.ordem - b.ordem);
    const i = itens.findIndex((v, k) => bloco.every((ex, j) => itens[k + j] && itens[k + j].ex === ex && /^faixa/i.test(itens[k + j].p) && nums(itens[k + j].p)));
    if (i < 0) return;
    const b = itens.slice(i, i + 5), x = b.map(v => nums(v.p));
    aba.getRange(b[0].linha, 3, 1, 2).setValues([[flex, "Faixa · " + x[0].voltas + "x " + x.slice(0, 3).map(v => v.reps).join("+") + " (3 min entre voltas)"]]);
    aba.getRange(b[1].linha, 3, 1, 2).setValues([[abd, "Faixa · " + x[3].voltas + "x " + x.slice(3).map(v => v.reps).join("+")]]);
    itens.slice(i + 5).forEach(v => aba.getRange(v.linha, 2).setValue(v.ordem - 3));
    b.slice(2).forEach(v => apagar.push(v.linha));
    n++;
  });
  apagar.sort((a, b) => b - a).forEach(l => aba.deleteRows(l, 1));
  return n;
}

/**
 * Cria ou atualiza um circuito pelo editor (Pergaminhos › Exercícios). Não mexe no histórico.
 * @param {{id?: string, nome: string, grupo: string, como: string, midia: string, foco: string, status: string, voltas: number,
 *   partes: Array<{id: string, reps: number}>}} d
 * @returns {{sucesso: boolean, id?: string, mensagem: string}}
 */
function salvarCircuitoApp(d) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { sucesso: false, mensagem: "O sistema está ocupado. Tente de novo em instantes." };
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    d = d || {};
    const nome = String(d.nome || "").replace(/\s+/g, " ").trim();
    if (nome.length < 2) throw new Error("Dê um nome para o circuito.");
    if (nome.length > 80) throw new Error("Nome longo demais (máximo 80 letras).");
    const cat = excLerCatalogo_(ss), circ = circLer_(ss);
    const partes = (Array.isArray(d.partes) ? d.partes : []).map(p => {
      const it = excPorId_(cat, String(p.id || ""));
      if (!it || excForaDeCirculacao_(it.status)) throw new Error("Escolha exercícios ativos do catálogo.");
      if (circ[it.id.toUpperCase()]) throw new Error("Um circuito não pode entrar em outro circuito.");
      if (classificarModoInput(it.nome, "3x 10", "").modoInput !== "peso_corporal") throw new Error("\"" + it.nome + "\" não é por repetições sem carga: não entra em circuito.");
      const reps = Math.round(Number(p.reps));
      if (!(reps >= 1 && reps <= 500)) throw new Error("Informe as repetições de \"" + it.nome + "\".");
      return { id: it.id, nome: it.nome, reps: reps };
    });
    if (partes.length < 2) throw new Error("Um circuito precisa de pelo menos 2 exercícios.");
    if (partes.length > CIRC_MAX_PARTES) throw new Error("Um circuito pode ter até " + CIRC_MAX_PARTES + " exercícios.");
    const vistos = {};
    partes.forEach(p => { if (vistos[p.id]) throw new Error("\"" + p.nome + "\" aparece duas vezes."); vistos[p.id] = true; });
    let id = String(d.id || "").trim().toUpperCase();
    if (id && !circ[id]) throw new Error("Circuito " + id + " não encontrado.");
    const outro = cat.porChave[normChaveExata_(nome)];
    if (outro && outro.id.toUpperCase() !== id) throw new Error("Já existe \"" + outro.nome + "\".");
    const voltas = Math.max(1, Math.min(8, Math.round(Number(d.voltas) || 3)));
    const campos = {};
    campos[EXC_COL.foco] = String(d.foco || "").trim().slice(0, 200);
    campos[EXC_COL.como] = String(d.como || "").trim().slice(0, 1000);
    campos[EXC_COL.midia] = String(d.midia || "").trim().slice(0, 500);
    campos[EXC_COL.status] = String(d.status || "").toLowerCase() === "arquivado" ? "arquivado" : "ativo";
    campos[EXC_COL.presc] = voltas + "x " + partes.map(p => p.reps).join("+");
    campos[EXC_COL.grupo] = String(d.grupo || "").trim().slice(0, 40);
    const novo = !id;
    if (!novo) {
      const item = excPorId_(cat, id);
      if (item.nome !== nome) exRenomear_(ss, id, nome, "App (editor de circuito)");
      Object.keys(campos).forEach(col => cat.aba.getRange(item.linha, Number(col)).setValue(campos[col]));
    } else {
      id = datProximoId_(cat.aba, "EX", 3)();
      const row = [id, nome, "", "", "", "", "ativo", "App (circuito)", "Solo", "", "", "", "", "peso corporal"];
      Object.keys(campos).forEach(col => { row[Number(col) - 1] = campos[col]; });
      cat.aba.getRange(cat.aba.getLastRow() + 1, 1, 1, row.length).setValues([row]);
    }
    // aba Circuitos: este circuito passa a ter exatamente estas partes
    let aba = obterAba_(ss, CIRC_ABA);
    if (!aba) { aba = ss.insertSheet(CIRC_ABA); aba.getRange(1, 1, 1, CIRC_CAB.length).setValues([CIRC_CAB]); }
    const antes = aba.getLastRow() > 1 ? aba.getRange(2, 1, aba.getLastRow() - 1, CIRC_CAB.length).getValues() : [];
    const tudo = antes.filter(r => String(r[0]).trim() && String(r[0]).trim().toUpperCase() !== id).concat(partes.map((p, i) => [id, i + 1, p.id, p.nome, p.reps]));
    if (antes.length) aba.getRange(2, 1, antes.length, CIRC_CAB.length).clearContent();
    aba.getRange(2, 1, tudo.length, CIRC_CAB.length).setValues(tudo);
    SpreadsheetApp.flush();
    return { sucesso: true, id: id, mensagem: novo ? "Circuito criado." : "Circuito salvo." };
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
  finally { lock.releaseLock(); }
}
