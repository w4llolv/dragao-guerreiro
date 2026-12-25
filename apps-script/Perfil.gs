/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Perfil e ajustes, editores de fichas e de exercícios
 * ============================================================================
 * Tela ⚙ do app:
 *   getPerfilAjustes()             → tudo o que a tela mostra
 *   salvarPerfilAjustes(secao, d)  → perfil | rotina | prefs | metasHall | metasCorpo
 *   manutencaoApp(acao, arg)       → backup | integridade | diagnostico | fusoes | desfazerFusao
 *
 * As preferências ficam na aba "Preferências" (Chave | Valor | Descrição),
 * criada sozinha. Dá para ver e mudar lá também, mas o caminho é pelo app.
 *
 * Editor de fichas (Biblioteca):
 *   getFichaParaEditar(nome)       → ficha com os exercícios por ID
 *   salvarFichaApp(ficha)          → cria ou atualiza (Fichas + Ficha_Exercícios)
 * O histórico nunca muda: sessões apontam para o ID da ficha.
 *
 * Editor de exercícios (Biblioteca › Exercícios):
 *   getExercicioParaEditar(id) / salvarExercicioApp(dados)
 */

const PREF_ABA = "Preferências";
const PREF_DIAS = ["Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado", "Domingo"];
const PREF_ROTINAS = ["🏠 Home-Office", "🏢 Presencial", "☀️ Livre"];
const PREF_PADRAO = [
  ["perfil_nome", "", "Seu nome no app"],
  ["perfil_faixa", "", "Faixa atual no Kung Fu"],
  ["rotina_Segunda", "🏢 Presencial", "Rotina de trabalho padrão"],
  ["rotina_Terça", "🏠 Home-Office", "Rotina de trabalho padrão"],
  ["rotina_Quarta", "🏠 Home-Office", "Rotina de trabalho padrão"],
  ["rotina_Quinta", "🏢 Presencial", "Rotina de trabalho padrão"],
  ["rotina_Sexta", "🏠 Home-Office", "Rotina de trabalho padrão"],
  ["rotina_Sábado", "☀️ Livre", "Rotina de trabalho padrão"],
  ["rotina_Domingo", "☀️ Livre", "Rotina de trabalho padrão"],
  ["pref_panda", "SIM", "Panda animado no carregamento (SIM/NÃO)"],
  ["pref_preparo", 5, "Segundos de preparo antes do cronômetro de isometria"],
  ["pref_vibrar", "SIM", "Vibrar no cronômetro (SIM/NÃO)"],
  ["pref_som", "SIM", "v8.0: som no cronômetro (SIM/NÃO)"],
  ["hall_metas", "kungFu,futebol,corrida,musculacao,funcional", "v7.6: ordem das conquistas no Hall; \"-\" na frente esconde (ex.: -futebol)"]
];
const HALL_METAS_CHAVES = ["kungFu", "futebol", "corrida", "musculacao", "funcional"];

/**
 * Ordem e visibilidade das conquistas do Hall (Preferências › hall_metas, ex.: "corrida,kungFu,-futebol").
 * "-" na frente esconde; chaves que faltarem entram visíveis no fim.
 * @param {Spreadsheet=} ss Planilha.
 * @returns {Array<{chave: string, visivel: boolean}>} Na ordem escolhida.
 */
function hallMetasVisao_(ss) {
  let txt = "";
  try { txt = String(prefLer_(ss || SpreadsheetApp.getActiveSpreadsheet()).valores.hall_metas || ""); } catch (e) { txt = ""; }
  const out = [], vistas = {};
  txt.split(",").map(s => s.trim()).filter(Boolean).forEach(s => {
    const oculta = s.charAt(0) === "-", chave = oculta ? s.slice(1).trim() : s;
    if (HALL_METAS_CHAVES.indexOf(chave) < 0 || vistas[chave]) return;
    vistas[chave] = true; out.push({ chave: chave, visivel: !oculta });
  });
  HALL_METAS_CHAVES.forEach(k => { if (!vistas[k]) out.push({ chave: k, visivel: true }); });   // meta nova entra visível no fim
  return out;
}

/**
 * Lê a aba Preferências (Chave | Valor | Descrição), criando a aba e as chaves padrão que faltarem.
 * @param {Spreadsheet} ss Planilha.
 * @returns {{aba: Sheet, valores: Object<string,*>, linhas: Object<string,number>}}
 */
function prefLer_(ss) {
  let aba = obterAba_(ss, PREF_ABA);
  if (!aba) {
    aba = ss.insertSheet(PREF_ABA);
    aba.getRange(1, 1, 1, 3).setValues([["Chave", "Valor", "Descrição"]]).setFontWeight("bold");
    aba.setFrozenRows(1);
  }
  const valores = {}, linhas = {};
  const n = aba.getLastRow();
  if (n > 1) aba.getRange(2, 1, n - 1, 2).getValues().forEach((r, i) => {
    const k = String(r[0] || "").trim();
    if (k) { valores[k] = r[1]; linhas[k] = i + 2; }
  });
  const faltam = PREF_PADRAO.filter(p => linhas[p[0]] === undefined);
  if (faltam.length) {
    const ini = aba.getLastRow() + 1;
    aba.getRange(ini, 1, faltam.length, 3).setValues(faltam);
    faltam.forEach((p, i) => { valores[p[0]] = p[1]; linhas[p[0]] = ini + i; });
  }
  return { aba: aba, valores: valores, linhas: linhas };
}

/**
 * Grava valores na aba Preferências (atualiza a linha da chave ou acrescenta uma nova).
 * @param {Spreadsheet} ss Planilha.
 * @param {Object<string,*>} mudancas Chave → valor.
 */
function prefGravar_(ss, mudancas) {
  const p = prefLer_(ss);
  Object.keys(mudancas).forEach(k => {
    if (p.linhas[k]) p.aba.getRange(p.linhas[k], 2).setValue(mudancas[k]);
    else p.aba.appendRow([k, mudancas[k], ""]);
  });
}

const prefSim_ = v => String(v === undefined ? "SIM" : v).trim().toUpperCase() !== "NÃO" && String(v).trim().toUpperCase() !== "NAO";

/**
 * Preferências aplicadas na abertura do app.
 * @param {Spreadsheet=} ss Planilha.
 * @returns {{panda: boolean, preparo: number, vibrar: boolean, som: boolean, nome: string}} preparo = segundos antes da isometria (0–15).
 */
function getPreferenciasApp_(ss) {
  try {
    const v = prefLer_(ss || SpreadsheetApp.getActiveSpreadsheet()).valores;
    return { panda: prefSim_(v.pref_panda), preparo: Math.max(0, Math.min(15, Number(v.pref_preparo) || 0)), vibrar: prefSim_(v.pref_vibrar), som: prefSim_(v.pref_som), nome: String(v.perfil_nome || "").trim() };
  } catch (e) { return { panda: true, preparo: 5, vibrar: true, som: true, nome: "" }; }
}

/**
 * Rotina de trabalho padrão por dia da semana (usada pela grade).
 * @param {Spreadsheet} ss Planilha.
 * @returns {Object<string,string>} "Segunda" … "Domingo" → "🏠 Home-Office" | "🏢 Presencial" | "☀️ Livre".
 */
function prefRotinasPadrao_(ss) {
  const out = {};
  try {
    const v = prefLer_(ss).valores;
    PREF_DIAS.forEach((d, i) => { out[d] = String(v["rotina_" + d] || PREF_PADRAO[2 + i][1]).trim(); });
  } catch (e) { PREF_DIAS.forEach((d, i) => { out[d] = PREF_PADRAO[2 + i][1]; }); }
  return out;
}

/**
 * Próximo exame de faixa (desafio pendente com "exame" ou "faixa" no nome ou no tipo).
 * @returns {?{nome: string, dataFmt: string, dias: number}}
 */
function prefProximoExame_() {
  try {
    const lista = (getDesafiosFuturos() || []).filter(d => /exame|faixa/i.test(String(d.nome || "") + " " + String(d.tipo || "")) && Number(d.diasRestantes) >= 0);
    lista.sort((a, b) => a.diasRestantes - b.diasRestantes);
    return lista[0] ? { nome: lista[0].nome, dataFmt: lista[0].dataFmt, dias: lista[0].diasRestantes } : null;
  } catch (e) { return null; }
}

/**
 * Data do backup mais recente na pasta de backups.
 * @returns {string} "DD/MM/AAAA HH:mm" ou "".
 */
function prefUltimoBackup_() {
  try {
    const it = DriveApp.getFolderById(PASTA_BACKUP_ID).getFiles();
    let ultimo = null;
    while (it.hasNext()) { const f = it.next(); if (/^Backup DG/.test(f.getName()) && (!ultimo || f.getDateCreated() > ultimo)) ultimo = f.getDateCreated(); }
    return ultimo ? Utilities.formatDate(ultimo, Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm") : "";
  } catch (e) { return ""; }
}

/**
 * Tudo o que a tela ⚙ Perfil e ajustes mostra.
 * @returns {{sucesso: boolean, perfil?: Object, rotina?: Object, opcoesRotina?: string[], prefs?: Object, metasHall?: Object,
 *   hallVisao?: Object[], metasCorpo?: Object[], fases?: Object, ultimoBackup?: string, versao?: string, mensagem?: string}}
 */
function getPerfilAjustes() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const v = prefLer_(ss).valores;
    let conta = "";
    try { conta = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || ""; } catch (_) {}
    const metasCorpo = [];
    const abaMetas = obterAba_(ss, REL_ABA_METAS);
    if (abaMetas && abaMetas.getLastRow() > 1) {
      abaMetas.getRange(2, 1, abaMetas.getLastRow() - 1, 7).getValues().forEach((r, i) => {
        const tipo = normTexto_(r[0]);
        if (["musculo", "rotina", "exame"].indexOf(tipo) < 0) return;
        const nomeMusc = (TX_MUSCULOS.filter(m => m[0] === normTexto_(r[1]).replace(/\s+/g, ""))[0] || [])[1];
        metasCorpo.push({ linha: i + 2, tipo: tipo, item: String(r[1]), rotulo: nomeMusc || String(r[1]), minimo: r[2] === "" ? "" : Number(r[2]), unidade: String(r[4] || ""), ativa: String(r[6]).toUpperCase() !== "NÃO" });
      });
    }
    return {
      sucesso: true,
      perfil: { nome: String(v.perfil_nome || ""), faixa: String(v.perfil_faixa || ""), conta: conta, exame: prefProximoExame_() },
      rotina: prefRotinasPadrao_(ss), opcoesRotina: PREF_ROTINAS,
      prefs: getPreferenciasApp_(ss),
      metasHall: getConfigApp().metasHall,
      hallVisao: hallMetasVisao_(ss),                // v7.6
      metasCorpo: metasCorpo,
      fases: getFasesAjustes(),                      // v7.1
      ultimoBackup: prefUltimoBackup_(),
      versao: typeof DIAG_VERSAO !== "undefined" ? DIAG_VERSAO : ""
    };
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
}

/**
 * Grava uma seção da tela ⚙.
 * @param {("perfil"|"rotina"|"prefs"|"metasHall"|"metasCorpo")} secao Seção.
 * @param {Object} d Dados da seção. metasHall aceita também visao: [{chave, visivel}] (ordem e visibilidade das conquistas).
 * @returns {{sucesso: boolean, dados?: Object, mensagem?: string}} dados = getPerfilAjustes() atualizado.
 */
function salvarPerfilAjustes(secao, d) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    d = d || {};
    if (secao === "perfil") prefGravar_(ss, { perfil_nome: String(d.nome || "").trim().slice(0, 40), perfil_faixa: String(d.faixa || "").trim().slice(0, 30) });
    else if (secao === "rotina") {
      const m = {};
      PREF_DIAS.forEach(dia => { const r = String((d || {})[dia] || "").trim(); if (PREF_ROTINAS.indexOf(r) >= 0) m["rotina_" + dia] = r; });
      prefGravar_(ss, m);
    } else if (secao === "prefs") {
      const m = {};
      if (d.panda !== undefined) m.pref_panda = d.panda ? "SIM" : "NÃO";
      if (d.vibrar !== undefined) m.pref_vibrar = d.vibrar ? "SIM" : "NÃO";
      if (d.som !== undefined) m.pref_som = d.som ? "SIM" : "NÃO";   // v8.0
      if (d.preparo !== undefined) m.pref_preparo = Math.max(0, Math.min(15, Math.round(Number(d.preparo) || 0)));
      prefGravar_(ss, m);
    } else if (secao === "metasHall") {
      const r = salvarMetasHallConfig(d);
      if (!r.sucesso) throw new Error(r.erro || "Não consegui salvar as metas.");
      if (Array.isArray(d.visao)) {                   // v7.6: ordem e visibilidade das conquistas
        const lista = d.visao.filter(v => v && HALL_METAS_CHAVES.indexOf(v.chave) >= 0);
        if (lista.length) prefGravar_(ss, { hall_metas: lista.map(v => (v.visivel === false ? "-" : "") + v.chave).join(",") });
      }
    } else if (secao === "metasCorpo") {
      const aba = obterAba_(ss, REL_ABA_METAS);
      if (!aba) throw new Error("A aba Metas do Corpo não existe.");
      (d.itens || []).forEach(it => {
        const linha = Number(it.linha);
        if (!linha || linha < 2 || linha > aba.getLastRow()) return;
        const atual = aba.getRange(linha, 1, 1, 2).getValues()[0];
        if (normTexto_(atual[0]) !== normTexto_(it.tipo) || String(atual[1]) !== String(it.item)) return;   // a linha mudou na planilha: não mexe
        const n = Number(String(it.minimo).replace(",", "."));
        aba.getRange(linha, 3).setValue(isNaN(n) || n <= 0 ? "" : n);
        aba.getRange(linha, 7).setValue(it.ativa === false ? "NÃO" : "SIM");
      });
    } else throw new Error("Seção desconhecida.");
    SpreadsheetApp.flush();
    return { sucesso: true, dados: getPerfilAjustes() };
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
}

/**
 * Ações de manutenção chamadas pela tela ⚙ › Backup e manutenção.
 * @param {("backup"|"integridade"|"diagnostico"|"fusoes"|"desfazerFusao")} acao Ação.
 * @param {string=} arg ID do exercício (desfazerFusao).
 * @returns {{sucesso: boolean, mensagem?: string, texto?: string, url?: string, ok?: boolean, fusoes?: Object[]}}
 */
function manutencaoApp(acao, arg) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (acao === "backup") { const url = criarBackupPlanilha(); return { sucesso: true, mensagem: "Backup criado.", url: url, ultimoBackup: prefUltimoBackup_() }; }
    if (acao === "integridade") {
      const A = intAnalisar_(ss);
      return { sucesso: true, ok: !A.ops.length && !A.pendentes.length, texto: intResumo_(A, "Integridade dos dados") + (A.ops.length ? "\nPara corrigir, use o menu 🐉 › Reparar referências… na planilha." : "") };
    }
    if (acao === "diagnostico") return { sucesso: true, texto: diagnosticarApp() };
    if (acao === "fusoes") {
      const cat = excLerCatalogo_(ss);
      return { sucesso: true, fusoes: cat.linhas.filter(it => it.status === "mesclado").map(it => ({ id: it.id, nome: it.nome, destino: String(it.valores[EXC_COL.origem - 1] || "").replace(/^Fundido em /, "") })) };
    }
    if (acao === "desfazerFusao") {
      const lock = LockService.getDocumentLock();
      if (!lock.tryLock(20000)) return { sucesso: false, mensagem: "Outra operação está em andamento. Tente de novo em instantes." };
      try {
        const id = String(arg || "").trim().toUpperCase();
        const p = exDesfazerFusao_(ss, id, false);
        criarBackupPlanilha();
        exDesfazerFusao_(ss, id, true);
        SpreadsheetApp.flush();
        return { sucesso: true, mensagem: "\"" + p.sai + "\" voltou a ser separado de \"" + p.fica + "\" (" + p.series + " série(s))." };
      } finally { lock.releaseLock(); }
    }
    throw new Error("Ação desconhecida.");
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
}

// ---------------------------------------------------------------------------
// Editor de fichas
// ---------------------------------------------------------------------------
/**
 * Modalidades ativas para o editor de fichas (v8.1: com o nome dado no app, se houver).
 * @param {Spreadsheet} ss Planilha.
 * @returns {Array<{id: string, nome: string}>}
 */
function fichaModalidades_(ss) {
  return datLer_(ss, EST_ABAS.modalidades).filter(r => String(r[7] || "SIM").toUpperCase() !== "NÃO").map(r => ({ id: String(r[0]).trim(), nome: String(r[8] || "").trim() || String(r[1]).trim() }));
}

// ---------------------------------------------------------------------------
// v8.1 — Categorias (Modalidades): renomear no app
// ---------------------------------------------------------------------------
// O nome novo vai para a coluna Nome_Exibicao (I). A coluna Nome (B) fica como está, porque as regras do app
// (contexto do histórico, relatório, impacto, Kung Fu...) leem por ela. Assim renomear não muda nenhuma conta.

/**
 * Categorias para a tela ⚙ › Categorias dos treinos.
 * @returns {{sucesso: boolean, categorias?: Array<{id: string, nome: string, original: string, fichas: number}>, mensagem?: string}}
 */
function getCategoriasApp() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const uso = {};
    datLer_(ss, EST_ABAS.fichas).forEach(r => {
      const st = String(r[9] || "ativa").trim().toLowerCase();
      if (st === "ativa" || st === "arquivada") uso[String(r[2] || "").trim()] = (uso[String(r[2] || "").trim()] || 0) + 1;
    });
    const categorias = datLer_(ss, EST_ABAS.modalidades).filter(r => String(r[7] || "SIM").toUpperCase() !== "NÃO").map(r => {
      const id = String(r[0]).trim(), original = String(r[1] || "").trim();
      return { id: id, original: original, nome: String(r[8] || "").trim() || original, fichas: uso[id] || 0 };
    });
    return { sucesso: true, categorias: categorias };
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
}

/**
 * Grava os nomes das categorias (coluna Nome_Exibicao). Nome igual ao original limpa a coluna.
 * @param {Array<{id: string, nome: string}>} lista Categorias.
 * @returns {{sucesso: boolean, mensagem: string, biblioteca?: Object[]}}
 */
function salvarCategoriasApp(lista) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { sucesso: false, mensagem: "O sistema está ocupado. Tente de novo em instantes." };
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const aba = obterAba_(ss, EST_ABAS.modalidades);
    if (!aba || aba.getLastRow() < 2) throw new Error("Aba Modalidades não encontrada.");
    const col = EST_CAB.modalidades.indexOf("Nome_Exibicao") + 1;
    const dados = aba.getRange(2, 1, aba.getLastRow() - 1, Math.max(aba.getLastColumn(), col)).getValues();
    const novos = {};
    (lista || []).forEach(c => { novos[String(c.id || "").trim()] = String(c.nome || "").replace(/\s+/g, " ").trim(); });
    const vistos = {};
    let mudou = 0;
    const saida = dados.map(r => {
      const id = String(r[0]).trim(), original = String(r[1] || "").trim();
      let nome = Object.prototype.hasOwnProperty.call(novos, id) ? novos[id] : (String(r[col - 1] || "").trim() || original);
      if (!id) return [r[col - 1]];
      if (!nome) nome = original;
      if (nome.length > 40) throw new Error("Nome longo demais (máximo 40 letras): " + nome);
      const k = normChaveExata_(nome);
      if (vistos[k]) throw new Error("Duas categorias com o nome \"" + nome + "\".");
      vistos[k] = true;
      const valor = normChaveExata_(nome) === normChaveExata_(original) ? "" : nome;
      if (String(r[col - 1] || "").trim() !== valor) mudou++;
      return [valor];
    });
    aba.getRange(1, col).setValue("Nome_Exibicao");
    aba.getRange(2, col, saida.length, 1).setValues(saida);
    SpreadsheetApp.flush();
    return { sucesso: true, mensagem: mudou ? "Categorias salvas." : "Nada mudou.", biblioteca: getBibliotecaTreinos() };
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
  finally { lock.releaseLock(); }
}

/**
 * v8.1: troca um exercício da ficha por outro (o "Trocar também na ficha" da tela de treino). Mesma posição;
 * a prescrição só muda se vier uma nova (ex.: o novo é por tempo e o antigo por repetição). O histórico não muda.
 * @param {string} nomeFicha Ficha.
 * @param {string} exAntigo Exercício que sai (nome ou ID).
 * @param {string} exNovo Exercício que entra (nome ou ID).
 * @param {string=} presc Prescrição para o novo.
 * @returns {{sucesso: boolean, mensagem: string, biblioteca?: Object[]}}
 */
function trocarExercicioNaFichaApp(nomeFicha, exAntigo, exNovo, presc) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { sucesso: false, mensagem: "O sistema está ocupado. Tente de novo em instantes." };
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const k = normChaveExata_(limparPrefixoTreino(nomeFicha));
    const ficha = datLer_(ss, EST_ABAS.fichas).filter(r => normChaveExata_(limparPrefixoTreino(r[1])) === k)[0];
    if (!ficha) throw new Error("Ficha \"" + nomeFicha + "\" não encontrada.");
    const fid = String(ficha[0]).trim();
    const cat = excLerCatalogo_(ss), ap = excLerApelidos_(ss);
    const a = excResolver_(cat, ap, exAntigo), n = excResolver_(cat, ap, exNovo);
    if (!a) throw new Error("\"" + exAntigo + "\" não está no catálogo.");
    if (!n) throw new Error("\"" + exNovo + "\" ainda não está no catálogo: a troca vale só para hoje. Cadastre-o na Biblioteca › Exercícios para pôr na ficha.");
    const aba = obterAba_(ss, EST_ABAS.fichaEx);
    const rng = aba.getRange(2, 1, aba.getLastRow() - 1, 4), vals = rng.getValues();
    const idA = String(a.id).toUpperCase(), idN = String(n.id).toUpperCase();
    if (vals.some(r => String(r[0]).trim() === fid && String(r[2]).trim().toUpperCase() === idN)) throw new Error("\"" + n.nome + "\" já está na ficha.");
    const i = vals.findIndex(r => String(r[0]).trim() === fid && String(r[2]).trim().toUpperCase() === idA);
    if (i < 0) throw new Error("\"" + a.nome + "\" não está mais na ficha.");
    aba.getRange(i + 2, 3).setValue(idN);
    const mudouTipo = !!String(presc || "").trim();
    if (mudouTipo) aba.getRange(i + 2, 4).setValue(String(presc).trim().slice(0, 60));
    // v8.5: leva junto as prescrições por fase (menos quando muda de repetição para tempo ou o contrário)
    const fases = mudouTipo ? 0 : faseTrocarExercicio_(ss, fid, a, n);
    SpreadsheetApp.flush();
    return { sucesso: true, fases: fases, mensagem: "Ficha atualizada: " + a.nome + " → " + n.nome + (fases ? " (com as prescrições das fases)." : "."), biblioteca: getBibliotecaTreinos() };
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
  finally { lock.releaseLock(); }
}

/**
 * Ficha com os exercícios (por ID) para o editor. Nome vazio = ficha nova.
 * @param {string} nome Nome da ficha.
 * @returns {{sucesso: boolean, ficha?: {id: string, nome: string, modId: string, grupo: string, icone: string, descricao: string,
 *   itens: Array<{id: string, nome: string, presc: string}>}, modalidades?: Object[], mensagem?: string}}
 */
function getFichaParaEditar(nome) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const mods = fichaModalidades_(ss);
    if (!String(nome || "").trim()) return { sucesso: true, ficha: { id: "", nome: "", modId: (mods.filter(m => /muscula/i.test(m.nome))[0] || mods[0] || {}).id || "", grupo: "B", icone: "💪", descricao: "", itens: [] }, modalidades: mods };
    const k = normChaveExata_(limparPrefixoTreino(nome));
    const linha = datLer_(ss, EST_ABAS.fichas).filter(r => normChaveExata_(limparPrefixoTreino(r[1])) === k)[0];
    if (!linha) throw new Error("Ficha \"" + nome + "\" não encontrada.");
    const id = String(linha[0]).trim();
    const nomeEx = {}, foraEx = {};
    datLer_(ss, EST_ABAS.exercicios).forEach(r => {
      const exId = String(r[0]).trim().toUpperCase();
      nomeEx[exId] = String(r[1] || "").trim();
      if (excForaDeCirculacao_(r[6])) foraEx[exId] = true;
    });
    const circ = circLer_(ss);                 // v8.6: a ordem das repetições aparece embaixo do nome
    const partesDe = id => circ[id] ? circNomesCurtos_(circ[id].map(p => nomeEx[p.id] || p.id)) : null;
    const itens = datLer_(ss, EST_ABAS.fichaEx).filter(r => String(r[0]).trim() === id).sort((a, b) => Number(a[1]) - Number(b[1]))
      .map(r => ({ id: String(r[2]).trim().toUpperCase(), nome: nomeEx[String(r[2]).trim().toUpperCase()] || String(r[2]), presc: String(r[3] === undefined ? "" : r[3]), arquivado: !!foraEx[String(r[2]).trim().toUpperCase()], circuito: partesDe(String(r[2]).trim().toUpperCase()) }));
    return { sucesso: true, ficha: { id: id, nome: String(linha[1]).trim(), modId: String(linha[2] || "").trim(), grupo: String(linha[3] || "C").trim().toUpperCase(), icone: String(linha[5] || "").trim(), descricao: String(linha[4] || "").trim(), status: String(linha[9] || "ativa").trim(), itens: itens }, modalidades: mods };
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
}

/**
 * Cria (sem id) ou atualiza uma ficha pelo editor. Renomear: a Agenda passa a usar o nome novo e o antigo
 * vira apelido (o histórico continua no mesmo ID).
 * @param {{id?: string, nome: string, modId: string, grupo: string, icone: string, descricao: string, itens: Array<{id?: string, nome?: string, presc: string, de?: string}>}} ficha
 *   de (v8.5): ID do exercício que estava nesta linha antes de uma troca (leva as prescrições por fase).
 * @returns {{sucesso: boolean, mensagem: string, biblioteca?: Object[]}}
 */
function salvarFichaApp(ficha) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { sucesso: false, mensagem: "O sistema está ocupado. Tente de novo em instantes." };
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const f = ficha || {};
    const nome = String(f.nome || "").replace(/\s+/g, " ").trim();
    if (nome.length < 2) throw new Error("Dê um nome para a ficha.");
    if (nome.length > 60) throw new Error("Nome longo demais (máximo 60 letras).");
    const grupo = ["A", "B", "A/B", "C"].indexOf(String(f.grupo || "").toUpperCase()) >= 0 ? String(f.grupo).toUpperCase() : "C";
    const mods = fichaModalidades_(ss);
    if (!mods.some(m => m.id === f.modId)) throw new Error("Escolha a modalidade.");
    const cat = excLerCatalogo_(ss), ap = excLerApelidos_(ss);
    const itens = (f.itens || []).map(it => {
      const alvo = excResolver_(cat, ap, it.id || it.nome);
      if (!alvo) throw new Error("Exercício \"" + (it.nome || it.id) + "\" não está no catálogo.");
      return { id: alvo.id, nome: alvo.nome, de: String(it.de || "").trim(), presc: String(it.presc === undefined ? "" : it.presc).trim().slice(0, 60) };
    });
    if (!itens.length) throw new Error("A ficha precisa de pelo menos um exercício.");
    const vistos = {};
    itens.forEach(it => { if (vistos[it.id]) throw new Error("Um exercício aparece duas vezes na ficha."); vistos[it.id] = true; });

    const abaFi = obterAba_(ss, EST_ABAS.fichas);
    const dadosFi = abaFi.getRange(2, 1, Math.max(1, abaFi.getLastRow() - 1), EST_CAB.fichas.length).getValues();
    const kNome = normChaveExata_(nome);
    const conflito = dadosFi.filter(r => String(r[0]).trim() && String(r[0]).trim() !== String(f.id || "") && normChaveExata_(limparPrefixoTreino(r[1])) === kNome)[0];
    if (conflito) throw new Error("Já existe uma ficha chamada \"" + conflito[1] + "\".");

    let id = String(f.id || "").trim(), nomeAntigo = "";
    const valores = [nome, f.modId, grupo, String(f.descricao || "").trim().slice(0, 300), String(f.icone || "").trim().slice(0, 4) || "⚡"];
    if (id) {
      const i = dadosFi.findIndex(r => String(r[0]).trim() === id);
      if (i < 0) throw new Error("Ficha " + id + " não encontrada.");
      nomeAntigo = String(dadosFi[i][1]).trim();
      abaFi.getRange(i + 2, 2, 1, 5).setValues([valores]);
    } else {
      id = datProximoId_(abaFi, "FI", 3)();
      abaFi.getRange(abaFi.getLastRow() + 1, 1, 1, EST_CAB.fichas.length).setValues([[id].concat(valores).concat(["SIM", "", "", "ativa"])]);
    }

    // Ficha_Exercícios: a ficha passa a ter exatamente estes exercícios, nesta ordem
    const abaFE = obterAba_(ss, EST_ABAS.fichaEx);
    const dadosFE = abaFE.getLastRow() > 1 ? abaFE.getRange(2, 1, abaFE.getLastRow() - 1, 4).getValues() : [];
    const ficam = dadosFE.filter(r => String(r[0]).trim() && String(r[0]).trim() !== id);
    const novas = ficam.concat(itens.map((it, n) => [id, n + 1, it.id, it.presc]));
    if (dadosFE.length) abaFE.getRange(2, 1, dadosFE.length, 4).clearContent();
    abaFE.getRange(2, 1, novas.length, 4).setValues(novas);

    // v8.5: exercícios trocados levam as prescrições por fase (se o antigo não ficou em outra linha da ficha)
    itens.forEach(it => {
      const antigo = it.de && it.de.toUpperCase() !== String(it.id).toUpperCase() ? excPorId_(cat, it.de) : null;
      if (antigo && !itens.some(x => String(x.id).toUpperCase() === antigo.id.toUpperCase())) faseTrocarExercicio_(ss, id, antigo, it);
    });

    // Renomeou: agenda segue com o nome novo e o antigo vira apelido
    let agenda = 0;
    if (nomeAntigo && normChaveExata_(nomeAntigo) !== kNome) {
      const abaAg = obterAba_(ss, "Agenda");
      if (abaAg && abaAg.getLastRow() > 1) {
        const rng = abaAg.getRange(2, 5, abaAg.getLastRow() - 1, 2), vals = rng.getValues();
        const kAnt = normChaveExata_(limparPrefixoTreino(nomeAntigo));
        vals.forEach(r => [0, 1].forEach(c => { if (r[c] && normChaveExata_(limparPrefixoTreino(r[c])) === kAnt) { r[c] = nome; agenda++; } }));
        if (agenda) rng.setValues(vals);
      }
      const abaAp = obterAba_(ss, EST_ABAS.apelidos);
      if (abaAp) abaAp.getRange(abaAp.getLastRow() + 1, 1, 1, 10).setValues([[datProximoId_(abaAp, "AP", 3)(), "Treino", nomeAntigo, "", id, nome, "renomear", "alta", "aprovado", "App (editar ficha)"]]);
    }
    SpreadsheetApp.flush();
    return { sucesso: true, id: id, nome: nome, mensagem: (f.id ? "Ficha salva." : "Ficha criada.") + (agenda ? " Agenda atualizada (" + agenda + ")." : ""), biblioteca: getBibliotecaTreinos() };
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
  finally { lock.releaseLock(); }
}

// ---------------------------------------------------------------------------
// v6.6 — Editor de exercícios do catálogo (Biblioteca › Exercícios)
// ---------------------------------------------------------------------------
/**
 * Exercício para o editor, com as listas de apoio (movimentos, músculos, tipos de carga, alternativas).
 * id vazio = exercício novo.
 * @param {string} id Exercicio_ID.
 * @returns {{sucesso: boolean, ex?: Object, apoio?: Object, mensagem?: string}}
 */
function getExercicioParaEditar(id) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const abaEx = obterAba_(ss, EST_ABAS.exercicios);
    const dados = abaEx.getRange(2, 1, Math.max(1, abaEx.getLastRow() - 1), TX_COL_TIPO).getValues().filter(r => String(r[0]).trim());
    const abaMov = obterAba_(ss, TX_ABA_MOVIMENTOS);
    const movs = abaMov && abaMov.getLastRow() > 1 ? abaMov.getRange(2, 1, abaMov.getLastRow() - 1, 5).getValues().filter(r => String(r[0]).trim()) : [];
    const usoMov = {};
    dados.forEach(r => { const st = String(r[6] || "").toLowerCase(); if (st !== "mesclado") { const m = String(r[TX_COL_MOV - 1] || "").trim().toUpperCase(); if (m) usoMov[m] = (usoMov[m] || 0) + 1; } });
    const ativos = dados.filter(r => ["mesclado", "arquivado"].indexOf(String(r[6] || "").toLowerCase()) < 0);
    const grupos = Array.from(new Set(ativos.map(r => String(r[10] || "").trim()).filter(Boolean))).sort((a, b) => a.localeCompare(b, "pt-BR"));
    const apoio = {
      movimentos: movs.map(r => ({ id: String(r[0]).trim().toUpperCase(), nome: String(r[1]).trim(), padrao: String(r[2] || "").trim(), p: txListaCodigos_(r[3]), s: txListaCodigos_(r[4]), uso: usoMov[String(r[0]).trim().toUpperCase()] || 0 }))
        .sort((a, b) => a.nome.localeCompare(b.nome, "pt-BR")),
      grupos: grupos, tiposCarga: TX_TIPOS_CARGA, musculos: TX_MUSCULOS.map(m => [m[0], m[1]]),
      exercicios: ativos.map(r => ({ id: String(r[0]).trim().toUpperCase(), nome: String(r[1]).trim() })).sort((a, b) => a.nome.localeCompare(b.nome, "pt-BR"))
    };
    // v8.6: circuitos e os exercícios que podem entrar neles (por repetição e sem carga)
    const circ = circLer_(ss);
    apoio.partes = ativos.filter(r => !circ[String(r[0]).trim().toUpperCase()] && classificarModoInput(String(r[1]).trim(), "3x 10", "").modoInput === "peso_corporal")
      .map(r => ({ id: String(r[0]).trim().toUpperCase(), nome: String(r[1]).trim() })).sort((a, b) => a.nome.localeCompare(b.nome, "pt-BR"));
    apoio.maxPartes = CIRC_MAX_PARTES;
    if (!String(id || "").trim()) return { sucesso: true, ex: { id: "", nome: "", foco: "", como: "", midia: "", status: "ativo", equip: "", presc: "3x 10", grupo: "", altId: "", movId: "", tipo: "total" }, apoio: apoio };
    const r = dados.filter(x => String(x[0]).trim().toUpperCase() === String(id).trim().toUpperCase())[0];
    if (!r) throw new Error("Exercício " + id + " não encontrado.");
    const alt = String(r[11] || "").trim();
    return { sucesso: true, apoio: apoio, ex: {
      circuito: circ[String(r[0]).trim().toUpperCase()] || null,
      id: String(r[0]).trim().toUpperCase(), nome: String(r[1]).trim(), foco: String(r[2] || ""), como: String(r[3] || ""), midia: String(r[4] || ""),
      status: String(r[6] || "ativo").trim().toLowerCase() || "ativo", equip: String(r[8] || ""), presc: String(r[9] || ""), grupo: String(r[10] || ""),
      altId: /^EX-\d+$/i.test(alt) ? alt.toUpperCase() : ((apoio.exercicios.filter(e => normChaveExata_(e.nome) === normChaveExata_(alt))[0] || {}).id || ""),
      movId: String(r[TX_COL_MOV - 1] || "").trim().toUpperCase(), tipo: txNormTipo_(r[TX_COL_TIPO - 1]) || ""
    } };
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
}

/**
 * Cria ou atualiza um exercício pelo editor (renomear tem o mesmo efeito do botão Renomear).
 * Pode criar um movimento novo (movNovo) ou mudar os músculos do movimento escolhido (movMusculos).
 * @param {{id?: string, nome: string, foco: string, como: string, midia: string, status: string, equip: string, presc: string,
 *   grupo: string, altId: string, movId: string, tipo: string, movNovo?: {nome: string, p: string[], s: string[]},
 *   movMusculos?: {p: string[], s: string[]}}} d
 * @returns {{sucesso: boolean, mensagem: string, id?: string}}
 */
function salvarExercicioApp(d) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { sucesso: false, mensagem: "O sistema está ocupado. Tente de novo em instantes." };
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    d = d || {};
    const nome = String(d.nome || "").replace(/\s+/g, " ").trim();
    if (nome.length < 2) throw new Error("Dê um nome para o exercício.");
    if (nome.length > 80) throw new Error("Nome longo demais (máximo 80 letras).");
    const tipo = txNormTipo_(d.tipo);
    if (!tipo) throw new Error("Escolha o tipo de carga.");
    const lista = v => (Array.isArray(v) ? v : []).filter(c => TX_MUSCULOS.some(m => m[0] === c));

    // movimento
    const abaMov = obterAba_(ss, TX_ABA_MOVIMENTOS);
    let movId = String(d.movId || "").trim().toUpperCase();
    if (d.movNovo && String(d.movNovo.nome || "").trim()) {
      const nomeMov = String(d.movNovo.nome).replace(/\s+/g, " ").trim().slice(0, 60);
      const existentes = abaMov.getLastRow() > 1 ? abaMov.getRange(2, 1, abaMov.getLastRow() - 1, 2).getValues() : [];
      const igual = existentes.filter(r => normChaveExata_(r[1]) === normChaveExata_(nomeMov))[0];
      if (igual) movId = String(igual[0]).trim().toUpperCase();
      else {
        movId = datProximoId_(abaMov, "MV", 3)();
        abaMov.getRange(abaMov.getLastRow() + 1, 1, 1, 6).setValues([[movId, nomeMov, String(d.grupo || "").trim(), lista(d.movNovo.p).join(", "), lista(d.movNovo.s).join(", "), "App (editor de exercício)"]]);
      }
    } else if (movId && d.movMusculos) {
      const linhas = abaMov.getRange(2, 1, abaMov.getLastRow() - 1, 1).getValues();
      const i = linhas.findIndex(r => String(r[0]).trim().toUpperCase() === movId);
      if (i >= 0) abaMov.getRange(i + 2, 4, 1, 2).setValues([[lista(d.movMusculos.p).join(", "), lista(d.movMusculos.s).join(", ")]]);
    }
    if (!movId) throw new Error("Escolha o movimento (ou crie um).");

    const cat = excLerCatalogo_(ss);
    let id = String(d.id || "").trim().toUpperCase();
    const outro = cat.porChave[normChaveExata_(nome)];
    if (outro && outro.id.toUpperCase() !== id) throw new Error("Já existe \"" + outro.nome + "\". Se são o mesmo exercício, use Fundir.");
    const status = ["ativo", "arquivado"].indexOf(String(d.status || "").toLowerCase()) >= 0 ? String(d.status).toLowerCase() : "ativo";
    const altId = /^EX-\d+$/i.test(String(d.altId || "")) && String(d.altId).toUpperCase() !== id ? String(d.altId).toUpperCase() : "";
    const campos = {};
    campos[EXC_COL.foco] = String(d.foco || "").trim().slice(0, 200);
    campos[EXC_COL.como] = String(d.como || "").trim().slice(0, 1000);
    campos[EXC_COL.midia] = String(d.midia || "").trim().slice(0, 500);
    campos[EXC_COL.status] = status;
    campos[EXC_COL.equip] = String(d.equip || "").trim().slice(0, 80);
    campos[EXC_COL.presc] = String(d.presc || "").trim().slice(0, 60);
    campos[EXC_COL.grupo] = String(d.grupo || "").trim().slice(0, 40);
    campos[EXC_COL.alt] = altId;
    campos[TX_COL_MOV] = movId;
    campos[TX_COL_TIPO] = tipo;

    let msg;
    if (id) {
      const item = excPorId_(cat, id);
      if (!item) throw new Error("Exercício " + id + " não encontrado.");
      if (item.status === "mesclado") throw new Error("Este exercício foi fundido em outro.");
      if (circLer_(ss)[id]) throw new Error("Este é um circuito: edite pelo editor de circuito.");
      if (item.nome !== nome) exRenomear_(ss, id, nome, "App (editor de exercício)");
      Object.keys(campos).forEach(col => cat.aba.getRange(item.linha, Number(col)).setValue(campos[col]));
      msg = "Exercício salvo.";
    } else {
      id = datProximoId_(cat.aba, "EX", 3)();
      const row = [id, nome, "", "", "", "", "ativo", "App (editor de exercício)", "", "", "", "", "", ""];
      Object.keys(campos).forEach(col => { row[Number(col) - 1] = campos[col]; });
      cat.aba.getRange(cat.aba.getLastRow() + 1, 1, 1, row.length).setValues([row]);
      msg = "Exercício criado.";
    }
    SpreadsheetApp.flush();
    return { sucesso: true, id: id, mensagem: msg };
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
  finally { lock.releaseLock(); }
}

/**
 * v8.7: grava só o link do vídeo de um exercício, a partir do Guia durante o treino.
 * Aceita o texto que o YouTube compartilha (acha o link no meio) e link sem "https://". Vazio = tira o vídeo.
 * @param {string} nome Nome do exercício.
 * @param {string} link Link do vídeo ou GIF.
 * @returns {{sucesso: boolean, link?: string, mensagem: string}}
 */
function salvarVideoExercicioApp(nome, link) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { sucesso: false, mensagem: "O sistema está ocupado. Tente de novo em instantes." };
  try {
    const texto = String(link || "").trim();
    let url = "";
    if (texto) {
      const achado = texto.match(/https?:\/\/[^\s"'<>`]+/i) || texto.match(/^(?:[a-z0-9-]+\.)+[a-z]{2,}\/[^\s"'<>`]*$/i);
      if (!achado) throw new Error("Esse link não parece válido. Copie de novo no YouTube, em Compartilhar.");
      url = /^https?:/i.test(achado[0]) ? achado[0] : "https://" + achado[0];
      if (url.length > 500) throw new Error("Link longo demais.");
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cat = excLerCatalogo_(ss);
    const item = excResolver_(cat, excLerApelidos_(ss), nome);
    if (!item) throw new Error("Este exercício ainda não está no catálogo. Conclua o treino e adicione o vídeo depois.");
    cat.aba.getRange(item.linha, EXC_COL.midia).setValue(url);
    SpreadsheetApp.flush();
    return { sucesso: true, link: url, mensagem: url ? "Vídeo salvo em " + item.nome + "." : "Vídeo removido de " + item.nome + "." };
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
  finally { lock.releaseLock(); }
}
