/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Catálogo de exercícios: renomear, fundir e desfazer fusão
 * ============================================================================
 * Operações seguras no catálogo (aba Exercícios), chamadas pelo app e pelo menu 🐉:
 *
 *   renomearExercicioApp(id, novoNome)
 *     Troca o nome na aba Exercícios. Fichas e histórico guardam o ID, então nada
 *     mais precisa mudar; o nome antigo vai para os Apelidos.
 *
 *   fundirExerciciosApp(idSai, idFica)
 *     O que sai deixa de existir e tudo o que era dele passa para o que fica:
 *     histórico (Séries), fichas (Ficha_Exercícios), alternativas (Alternativa_A) e
 *     apelidos. A linha do que sai é marcada "mesclado" (não é apagada) e a mudança
 *     fica registrada na aba Log de fusões.
 *
 *   desfazerFusao()  (menu 🐉)
 *     Separa de novo dois exercícios fundidos, usando o Log de fusões.
 *
 * Apagar ou renomear linhas direto na planilha deixa referências órfãs; por aqui
 * nada fica para trás. Alternativa_A guarda o ID (ex.: EX-045), não o nome.
 */

const EXC_COL = { id: 1, nome: 2, foco: 3, como: 4, midia: 5, visual: 6, status: 7, origem: 8, equip: 9, presc: 10, grupo: 11, alt: 12 };
const EXC_NCOLS = 12;
const EXC_ID_RE = /^EX-\d+$/i;

/**
 * Diz se o status tira o exercício de circulação (fundido ou arquivado).
 * @param {string} status Status da aba Exercícios.
 * @returns {boolean}
 */
function excForaDeCirculacao_(status) {
  const s = String(status || "").trim().toLowerCase();
  return s === "mesclado" || s === "arquivado";
}

/**
 * Lê a aba Exercícios inteira com índices por ID e por nome.
 * porChave só aponta para linhas não fundidas (e prefere as ativas às arquivadas).
 * @param {Spreadsheet} ss Planilha.
 * @returns {{aba: Sheet, linhas: Array<{linha: number, id: string, nome: string, status: string, chave: string, valores: Array}>,
 *   porId: Object<string,Object>, porChave: Object<string,Object>}}
 */
function excLerCatalogo_(ss) {
  const aba = obterAba_(ss, EST_ABAS.exercicios);
  const cat = { aba: aba, linhas: [], porId: {}, porChave: {} };
  if (!aba || aba.getLastRow() < 2) return cat;
  const dados = aba.getRange(2, 1, aba.getLastRow() - 1, EXC_NCOLS).getValues();
  dados.forEach((r, i) => {
    const id = String(r[0] || "").trim();
    const nome = String(r[1] || "").trim();
    if (!id && !nome) return;
    const item = { linha: i + 2, id: id, nome: nome, status: String(r[6] || "").trim().toLowerCase() || "ativo", chave: normChaveExata_(nome), valores: r };
    cat.linhas.push(item);
    if (id && !cat.porId[id.toUpperCase()]) cat.porId[id.toUpperCase()] = item;
  });
  // nome → linha: ativo vence arquivado; mesclado nunca entra
  cat.linhas.forEach(it => {
    if (!it.chave || it.status === "mesclado") return;
    const atual = cat.porChave[it.chave];
    if (!atual || (atual.status === "arquivado" && it.status !== "arquivado")) cat.porChave[it.chave] = it;
  });
  return cat;
}

/**
 * Linha do catálogo pelo ID (sem diferenciar maiúsculas).
 * @param {Object} cat Resultado de excLerCatalogo_.
 * @param {string} id Exercicio_ID.
 * @returns {?Object} Linha do catálogo, ou null.
 */
function excPorId_(cat, id) {
  return cat.porId[String(id || "").trim().toUpperCase()] || null;
}

/**
 * Apelidos do tipo exercício (nome antigo → exercício atual).
 * @param {Spreadsheet} ss Planilha.
 * @returns {{aba: ?Sheet, linhas: Array<{linha: number, tipo: string, nomeAntigo: string, contexto: string, destinoId: string, destinoNome: string, chave: string}>}}
 */
function excLerApelidos_(ss) {
  const aba = obterAba_(ss, EST_ABAS.apelidos);
  const ap = { aba: aba, linhas: [] };
  if (!aba || aba.getLastRow() < 2) return ap;
  aba.getRange(2, 1, aba.getLastRow() - 1, 10).getValues().forEach((r, i) => {
    if (normTexto_(r[1]) !== "exercicio") return;
    ap.linhas.push({ linha: i + 2, tipo: String(r[1] || ""), nomeAntigo: String(r[2] || "").trim(), contexto: String(r[3] || "").trim(),
      destinoId: String(r[4] || "").trim(), destinoNome: String(r[5] || "").trim(), chave: normChaveExata_(r[2]) });
  });
  return ap;
}

/**
 * Descobre o exercício a partir de um nome ou ID. Ordem: ID válido → nome atual → apelido → mapa extra.
 * Se cair num exercício fundido, segue o rastro até o que ficou.
 * @param {Object} cat Catálogo (excLerCatalogo_).
 * @param {?Object} ap Apelidos (excLerApelidos_).
 * @param {string} valor Nome ou ID.
 * @param {Object<string,string>=} mapaExtra Nome normalizado → ID (mapeamentos adicionais).
 * @returns {?Object} Linha do catálogo, ou null.
 */
function excResolver_(cat, ap, valor, mapaExtra) {
  const v = String(valor || "").trim();
  if (!v) return null;
  let item = null;
  if (EXC_ID_RE.test(v)) item = excPorId_(cat, v);
  else {
    const k = normChaveExata_(v);
    item = cat.porChave[k] || null;
    if (!item && ap) {
      const a = ap.linhas.filter(x => x.chave === k && !x.contexto && excPorId_(cat, x.destinoId))[0];
      if (a) item = excPorId_(cat, a.destinoId);
    }
    if (!item && mapaExtra && mapaExtra[k]) item = excPorId_(cat, mapaExtra[k]);
  }
  // segue fusões antigas: mesclado → apelido do nome dele → destino
  for (let passos = 0; item && item.status === "mesclado" && passos < 5; passos++) {
    const a = ap ? ap.linhas.filter(x => x.chave === item.chave && !x.contexto && x.destinoId.toUpperCase() !== item.id.toUpperCase())[0] : null;
    item = a ? excPorId_(cat, a.destinoId) : null;
  }
  return item && item.status !== "mesclado" ? item : null;
}

/**
 * Guarda (ou atualiza) um nome antigo de exercício nos Apelidos, apontando para o exercício atual.
 * @param {Spreadsheet} ss Planilha.
 * @param {string} nomeAntigo Nome que deixa de existir.
 * @param {string} destinoId ID do exercício atual.
 * @param {string} destinoNome Nome atual.
 * @param {string} acao "renomear" ou "mesclar".
 * @param {string} origem Quem fez (ex.: "App (renomear)").
 * @returns {boolean} true se gravou.
 */
function excRegistrarApelido_(ss, nomeAntigo, destinoId, destinoNome, acao, origem) {
  const aba = obterAba_(ss, EST_ABAS.apelidos);
  if (!aba || !String(nomeAntigo || "").trim()) return false;
  const alvo = normChaveExata_(nomeAntigo);
  if (alvo === normChaveExata_(destinoNome)) return false;          // nome igual ao atual: não precisa de apelido
  const ap = excLerApelidos_(ss);
  const existente = ap.linhas.filter(x => x.chave === alvo && !x.contexto)[0];
  if (existente) {
    aba.getRange(existente.linha, 5, 1, 2).setValues([[destinoId, destinoNome]]);
    return true;
  }
  const prox = datProximoId_(aba, "AP", 3);
  aba.getRange(aba.getLastRow() + 1, 1, 1, 10).setValues([[
    prox(), "Exercício", String(nomeAntigo).trim(), "", destinoId, destinoNome, acao || "mesclar", "alta", "aprovado", origem || "App"
  ]]);
  return true;
}

// ---------------------------------------------------------------------------
// Renomear
// ---------------------------------------------------------------------------
/**
 * Renomeia um exercício. Fichas e histórico guardam o ID, então nada mais muda; o nome antigo vira
 * apelido e os apelidos que apontavam para ele passam a mostrar o nome novo.
 * @param {Spreadsheet} ss Planilha.
 * @param {string} id Exercicio_ID.
 * @param {string} novoNome Novo nome (2 a 80 caracteres, sem colidir com outro exercício).
 * @param {string} origem Quem fez.
 * @returns {{mudou: boolean, antigo: string, novo: string}}
 * @throws {Error} Exercício inexistente/fundido, nome inválido ou já usado.
 */
function exRenomear_(ss, id, novoNome, origem) {
  const cat = excLerCatalogo_(ss);
  const item = excPorId_(cat, id);
  if (!item) throw new Error("Exercício " + id + " não encontrado.");
  if (item.status === "mesclado") throw new Error("\"" + item.nome + "\" já foi fundido em outro exercício.");
  const nome = String(novoNome || "").replace(/\s+/g, " ").trim();
  if (nome.length < 2) throw new Error("Digite o novo nome.");
  if (nome.length > 80) throw new Error("Nome longo demais (máximo 80 letras).");
  const chaveNova = normChaveExata_(nome);
  const outro = cat.porChave[chaveNova];
  if (outro && outro.id.toUpperCase() !== item.id.toUpperCase()) {
    throw new Error("Já existe \"" + outro.nome + "\". Se são o mesmo exercício, use Fundir.");
  }
  const antigo = item.nome;
  if (antigo === nome) return { mudou: false, antigo: antigo, novo: nome };

  cat.aba.getRange(item.linha, EXC_COL.nome).setValue(nome);
  const chaveAntiga = item.chave;
  const r = { mudou: true, antigo: antigo, novo: nome };
  // Fichas e histórico guardam o ID: só o nome antigo vira apelido (se mudou além de maiúscula/acento)
  if (chaveAntiga !== chaveNova) excRegistrarApelido_(ss, antigo, item.id, nome, "renomear", origem);
  // apelidos que já apontavam para este exercício passam a mostrar o nome novo
  const ap = excLerApelidos_(ss);
  ap.linhas.forEach(a => { if (a.destinoId.toUpperCase() === item.id.toUpperCase() && a.destinoNome !== nome) ap.aba.getRange(a.linha, 6).setValue(nome); });
  return r;
}

// ---------------------------------------------------------------------------
// Fundir
// ---------------------------------------------------------------------------
/**
 * Funde dois exercícios que são o mesmo: o histórico, as fichas, as alternativas e os apelidos passam
 * para o que fica; o que sai é marcado "mesclado" e o nome dele vira apelido. Tudo fica registrado no
 * Log de fusões para poder ser desfeito.
 * @param {Spreadsheet} ss Planilha.
 * @param {string} idSai Exercício que deixa de existir.
 * @param {string} idFica Exercício que permanece.
 * @param {string} origem Quem fez.
 * @returns {{sai: string, fica: string, series: number, fichas: number, fichasRepetidas: number, alternativas: number, apelidos: number}}
 */
function exFundir_(ss, idSai, idFica, origem) {
  const cat = excLerCatalogo_(ss);
  const sai = excPorId_(cat, idSai), fica = excPorId_(cat, idFica);
  if (!sai || !fica) throw new Error("Exercício não encontrado.");
  if (sai.id.toUpperCase() === fica.id.toUpperCase()) throw new Error("Escolha dois exercícios diferentes.");
  if (sai.status === "mesclado") throw new Error("\"" + sai.nome + "\" já foi fundido antes.");
  if (fica.status === "mesclado") throw new Error("\"" + fica.nome + "\" já foi fundido em outro. Escolha o que ficou.");
  const circ = circLer_(ss);                                    // v8.6
  if (circ[sai.id.toUpperCase()] || circ[fica.id.toUpperCase()]) throw new Error("Um circuito não pode ser fundido. Edite ou arquive o circuito.");
  const ID_SAI = sai.id, ID_FICA = fica.id, aba = cat.aba;
  const r = { sai: sai.nome, fica: fica.nome, series: 0, fichas: 0, fichasRepetidas: 0, alternativas: 0, apelidos: 0 };

  // 1) o que fica herda o que estiver em branco nele
  const linhaFica = aba.getRange(fica.linha, 1, 1, EXC_NCOLS).getValues()[0];
  [EXC_COL.foco, EXC_COL.como, EXC_COL.midia, EXC_COL.visual, EXC_COL.equip, EXC_COL.presc, EXC_COL.grupo, EXC_COL.alt].forEach(col => {
    const herdado = sai.valores[col - 1];
    if (String(linhaFica[col - 1] || "").trim() || !String(herdado || "").trim()) return;
    if (col === EXC_COL.alt && excResolver_(cat, null, herdado) && excResolver_(cat, null, herdado).id.toUpperCase() === ID_FICA.toUpperCase()) return;
    aba.getRange(fica.linha, col).setValue(herdado);
  });

  // Tudo o que muda fica registrado na aba "Log de fusões", para a fusão poder ser desfeita
  const log = { series: [], fe: [], feApagadas: [] };

  // 2) histórico
  const abaSer = obterAba_(ss, EST_ABAS.series);
  if (abaSer && abaSer.getLastRow() > 1) {
    const ids = abaSer.getRange(2, 1, abaSer.getLastRow() - 1, 1).getValues();
    const rng = abaSer.getRange(2, 3, abaSer.getLastRow() - 1, 1), vals = rng.getValues();
    vals.forEach((v, i) => { if (String(v[0] || "").trim().toUpperCase() === ID_SAI.toUpperCase()) { v[0] = ID_FICA; r.series++; log.series.push(String(ids[i][0])); } });
    if (r.series) rng.setValues(vals);
  }

  // 3) fichas (se a ficha já tem o que fica, a linha repetida sai)
  const abaFE = obterAba_(ss, EST_ABAS.fichaEx);
  if (abaFE && abaFE.getLastRow() > 1) {
    const dados = abaFE.getRange(2, 1, abaFE.getLastRow() - 1, 4).getValues();
    const jaTem = {};
    dados.forEach(d => { jaTem[String(d[0]) + "|" + String(d[2]).trim().toUpperCase()] = true; });
    const apagar = [];
    dados.forEach((d, i) => {
      if (String(d[2] || "").trim().toUpperCase() !== ID_SAI.toUpperCase()) return;
      if (jaTem[String(d[0]) + "|" + ID_FICA.toUpperCase()]) { apagar.push(i + 2); r.fichasRepetidas++; log.feApagadas.push(d.slice(0, 4)); }
      else { abaFE.getRange(i + 2, 3).setValue(ID_FICA); jaTem[String(d[0]) + "|" + ID_FICA.toUpperCase()] = true; r.fichas++; log.fe.push(String(d[0]) + "|" + d[1]); }
    });
    apagar.sort((a, b) => b - a).forEach(l => abaFE.deleteRows(l, 1));
  }

  // 3b) v8.6: circuitos que usavam o que sai
  const abaCirc = obterAba_(ss, CIRC_ABA);
  if (abaCirc && abaCirc.getLastRow() > 1) {
    const linhasC = abaCirc.getRange(2, 1, abaCirc.getLastRow() - 1, 4).getValues();
    log.circ = [];
    linhasC.forEach((d, i) => {
      if (String(d[2] || "").trim().toUpperCase() !== ID_SAI.toUpperCase()) return;
      abaCirc.getRange(i + 2, 3, 1, 2).setValues([[ID_FICA, fica.nome]]);
      log.circ.push(String(d[0]) + "|" + d[1]);
    });
  }

  // 4) alternativas que apontavam para o que sai passam a apontar para o que fica
  const ap = excLerApelidos_(ss);
  const alts = aba.getRange(2, EXC_COL.alt, aba.getLastRow() - 1, 1).getValues();
  alts.forEach((v, i) => {
    const bruto = String(v[0] || "").trim();
    if (!bruto) return;
    const ehSai = EXC_ID_RE.test(bruto) ? bruto.toUpperCase() === ID_SAI.toUpperCase() : normChaveExata_(bruto) === sai.chave;
    if (!ehSai) return;
    const linha = i + 2;
    aba.getRange(linha, EXC_COL.alt).setValue(linha === fica.linha ? "" : ID_FICA);    // o que fica não é alternativa de si mesmo
    r.alternativas++;
  });

  // 5) apelidos que apontavam para o que sai
  ap.linhas.forEach(a => {
    if (a.destinoId.toUpperCase() !== ID_SAI.toUpperCase()) return;
    ap.aba.getRange(a.linha, 5, 1, 2).setValues([[ID_FICA, fica.nome]]);
    r.apelidos++;
  });

  // 6) o que sai fica marcado e o nome dele vira apelido do que fica
  const hoje = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy");
  aba.getRange(sai.linha, EXC_COL.status).setValue("mesclado");
  aba.getRange(sai.linha, EXC_COL.origem).setValue("Fundido em " + fica.nome + " (" + ID_FICA + ") em " + hoje);
  excRegistrarApelido_(ss, sai.nome, ID_FICA, fica.nome, "mesclar", origem);
  excRegistrarFusao_(ss, sai, fica, log);
  return r;
}

const EXC_ABA_LOG_FUSOES = "Log de fusões";

/**
 * Registra na aba Log de fusões o que a fusão mudou (séries e linhas de ficha), criando a aba se faltar.
 * @param {Spreadsheet} ss Planilha.
 * @param {Object} sai Linha do catálogo que saiu.
 * @param {Object} fica Linha do catálogo que ficou.
 * @param {{series: string[], fe: string[], feApagadas: Array[]}} log Mudanças feitas.
 */
function excRegistrarFusao_(ss, sai, fica, log) {
  let aba = obterAba_(ss, EXC_ABA_LOG_FUSOES);
  if (!aba) {
    aba = ss.insertSheet(EXC_ABA_LOG_FUSOES);
    aba.getRange(1, 1, 1, 7).setValues([["Data", "Sai_ID", "Sai_Nome", "Fica_ID", "Fica_Nome", "Detalhes", "Desfeita"]]).setFontWeight("bold");
    aba.setFrozenRows(1);
  }
  const quando = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");
  aba.getRange(aba.getLastRow() + 1, 1, 1, 7).setValues([[quando, sai.id, sai.nome, fica.id, fica.nome, JSON.stringify(log), ""]]);
}

// ---------------------------------------------------------------------------
// Chamadas do app
// ---------------------------------------------------------------------------
/**
 * Executa uma operação do catálogo sob lock e converte exceções em {sucesso: false, mensagem}.
 * @param {function(): Object} fn Operação.
 * @returns {Object} Resultado da operação ou erro.
 */
function excComLock_(fn) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { sucesso: false, mensagem: "O sistema está ocupado. Tente de novo em instantes." };
  try { return fn(); }
  catch (e) { console.warn(e.message); return { sucesso: false, mensagem: e.message }; }
  finally { try { lock.releaseLock(); } catch (_) {} }
}

/**
 * Renomeia um exercício pela tela do app.
 * @param {string} id Exercicio_ID.
 * @param {string} novoNome Novo nome.
 * @returns {{sucesso: boolean, mensagem: string}}
 */
function renomearExercicioApp(id, novoNome) {
  return excComLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const r = exRenomear_(ss, id, novoNome, "App (renomear)");
    SpreadsheetApp.flush();
    if (!r.mudou) return { sucesso: true, mensagem: "O nome já era esse." };
    return { sucesso: true, mensagem: "Renomeado para \"" + r.novo + "\"." };
  });
}

/**
 * Funde dois exercícios pela tela do app.
 * @param {string} idSai Exercício que sai.
 * @param {string} idFica Exercício que fica.
 * @returns {{sucesso: boolean, mensagem: string, detalhe?: Object}}
 */
function fundirExerciciosApp(idSai, idFica) {
  return excComLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const r = exFundir_(ss, idSai, idFica, "App (fundir)");
    SpreadsheetApp.flush();
    const partes = [];
    if (r.series) partes.push(r.series + " série(s)");
    if (r.fichas + r.fichasRepetidas) partes.push("fichas atualizadas");
    if (r.alternativas) partes.push(r.alternativas + " alternativa(s)");
    return { sucesso: true, mensagem: "\"" + r.sai + "\" agora faz parte de \"" + r.fica + "\"" + (partes.length ? " — " + partes.join(", ") + "." : "."), detalhe: r };
  });
}

// ---------------------------------------------------------------------------
// v6.1: desfazer uma fusão
// ---------------------------------------------------------------------------
/**
 * Fusões feitas antes da v6.1 não têm registro no log. Estas foram reconstruídas
 * comparando a planilha de 18/11 com a de 19/11. As demais fusões de 19/11 não
 * mexeram em histórico nem em fichas: desfazer só devolve o exercício ao catálogo.
 */
const EXC_FUSOES_ANTERIORES = {
  "EX-045": { series: ["SR-00059", "SR-00060", "SR-00061", "SR-00200", "SR-00201", "SR-00202"],
    fe: ["FI-022|4"], feApagadas: [] },
  "EX-057": { series: [], fe: [], feApagadas: [["FI-013", 10, "EX-057", "4x 12"]] }
};

/**
 * Planeja (aplicar = false) ou executa (aplicar = true) a separação de dois exercícios fundidos,
 * usando o Log de fusões (ou EXC_FUSOES_ANTERIORES, para fusões antigas sem log).
 * @param {Spreadsheet} ss Planilha.
 * @param {string} idSai Exercício fundido que deve voltar.
 * @param {boolean} aplicar true grava; false só calcula.
 * @returns {{sai: string, fica: string, series: number, fe: number, voltam: number}} Resumo do que muda.
 */
function exDesfazerFusao_(ss, idSai, aplicar) {
  const cat = excLerCatalogo_(ss);
  const sai = excPorId_(cat, idSai);
  if (!sai) throw new Error("Exercício " + idSai + " não encontrado.");
  if (sai.status !== "mesclado") throw new Error("\"" + sai.nome + "\" não está fundido.");
  const abaLog = obterAba_(ss, EXC_ABA_LOG_FUSOES);
  let entrada = null, linhaLog = 0, idFica = "";
  if (abaLog && abaLog.getLastRow() > 1) {
    abaLog.getRange(2, 1, abaLog.getLastRow() - 1, 7).getValues().forEach((r, i) => {
      if (String(r[1]).trim().toUpperCase() === sai.id.toUpperCase() && !String(r[6]).trim()) {
        try { entrada = JSON.parse(r[5]); linhaLog = i + 2; idFica = String(r[3]).trim(); } catch (_) {}
      }
    });
  }
  if (!entrada) entrada = EXC_FUSOES_ANTERIORES[sai.id.toUpperCase()] || { series: [], fe: [], feApagadas: [] };
  if (!idFica) { const m = /\((EX-\d+)\)/i.exec(String(sai.valores[EXC_COL.origem - 1] || "")); idFica = m ? m[1].toUpperCase() : ""; }
  const fica = excPorId_(cat, idFica);
  const plano = { sai: sai.nome, fica: fica ? fica.nome : idFica || "?", series: 0, fe: 0, voltam: 0 };

  // séries
  const abaSer = obterAba_(ss, EST_ABAS.series);
  const alvoSeries = {};
  (entrada.series || []).forEach(x => { alvoSeries[String(x)] = true; });
  let serRng = null, serVals = null;
  if (abaSer && abaSer.getLastRow() > 1 && Object.keys(alvoSeries).length) {
    const ids = abaSer.getRange(2, 1, abaSer.getLastRow() - 1, 1).getValues();
    serRng = abaSer.getRange(2, 3, abaSer.getLastRow() - 1, 1); serVals = serRng.getValues();
    serVals.forEach((v, i) => {
      if (alvoSeries[String(ids[i][0])] && fica && String(v[0]).trim().toUpperCase() === fica.id.toUpperCase()) { v[0] = sai.id; plano.series++; }
    });
  }
  // fichas
  const abaFE = obterAba_(ss, EST_ABAS.fichaEx);
  const feTrocas = [];
  if (abaFE && abaFE.getLastRow() > 1 && fica) {
    const dados = abaFE.getRange(2, 1, abaFE.getLastRow() - 1, 4).getValues();
    (entrada.fe || []).forEach(ch => {
      const [fid, ordem] = String(ch).split("|");
      dados.forEach((d, i) => { if (String(d[0]) === fid && String(d[1]) === String(ordem) && String(d[2]).trim().toUpperCase() === fica.id.toUpperCase()) feTrocas.push(i + 2); });
    });
    plano.fe = feTrocas.length;
  }
  const feNovas = (entrada.feApagadas || []).filter(r => !(abaFE && abaFE.getLastRow() > 1 &&
    abaFE.getRange(2, 1, abaFE.getLastRow() - 1, 3).getValues().some(d => String(d[0]) === String(r[0]) && String(d[2]).trim().toUpperCase() === sai.id.toUpperCase())));
  plano.voltam += feNovas.length;
  if (!aplicar) return plano;

  if (serRng && plano.series) serRng.setValues(serVals);
  feTrocas.forEach(l => abaFE.getRange(l, 3).setValue(sai.id));
  const abaCirc = obterAba_(ss, CIRC_ABA);                      // v8.6
  if (fica && (entrada.circ || []).length && abaCirc && abaCirc.getLastRow() > 1) {
    abaCirc.getRange(2, 1, abaCirc.getLastRow() - 1, 3).getValues().forEach((d, i) => {
      if (entrada.circ.indexOf(String(d[0]) + "|" + d[1]) >= 0 && String(d[2]).trim().toUpperCase() === fica.id.toUpperCase()) abaCirc.getRange(i + 2, 3, 1, 2).setValues([[sai.id, sai.nome]]);
    });
  }
  feNovas.forEach(r => abaFE.getRange(abaFE.getLastRow() + 1, 1, 1, 4).setValues([r.slice(0, 4)]));
  const hoje = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy");
  cat.aba.getRange(sai.linha, EXC_COL.status).setValue("ativo");
  cat.aba.getRange(sai.linha, EXC_COL.origem).setValue("Fusão desfeita em " + hoje + (fica ? " (estava em " + fica.nome + ")" : ""));
  // o apelido "nome que saiu → o que ficou" não faz mais sentido
  const ap = excLerApelidos_(ss);
  ap.linhas.filter(a => a.chave === sai.chave && fica && a.destinoId.toUpperCase() === fica.id.toUpperCase())
    .sort((a, b) => b.linha - a.linha).forEach(a => ap.aba.deleteRows(a.linha, 1));
  if (linhaLog) abaLog.getRange(linhaLog, 7).setValue("desfeita em " + hoje);
  return plano;
}

/**
 * Menu 🐉 › Desfazer uma fusão…: lista os exercícios fundidos, pede o ID, mostra o que vai voltar,
 * faz um backup e desfaz. Precisa da interface da planilha.
 * @returns {(string|undefined)} Mensagem quando rodado sem interface ou cancelado.
 */
function desfazerFusao() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cat = excLerCatalogo_(ss);
  const fundidos = cat.linhas.filter(it => it.status === "mesclado");
  const lista = fundidos.map(it => it.id + "  " + it.nome + "  →  " + String(it.valores[EXC_COL.origem - 1] || "").replace(/^Fundido em /, ""));
  console.log("Exercícios fundidos:\n" + lista.join("\n"));
  let ui;
  try { ui = SpreadsheetApp.getUi(); } catch (_) { return "Rode pelo menu 🐉 › Desfazer uma fusão… na planilha."; }
  if (!fundidos.length) { ui.alert("Desfazer fusão", "Nenhum exercício fundido.", ui.ButtonSet.OK); return; }
  const resp = ui.prompt("Desfazer uma fusão", "Exercícios fundidos:\n\n" + lista.join("\n") + "\n\nDigite o ID do exercício que deve voltar a existir (ex.: EX-045):", ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const id = String(resp.getResponseText() || "").trim().toUpperCase();
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) throw new Error("Outra operação está em andamento. Tente de novo em instantes.");
  try {
    const p = exDesfazerFusao_(ss, id, false);
    const texto = "\"" + p.sai + "\" volta a ser um exercício separado de \"" + p.fica + "\".\n\n" +
      "• Séries que voltam para ele: " + p.series + "\n• Fichas que voltam a usá-lo: " + p.fe + "\n• Linhas de ficha recriadas: " + p.voltam +
      "\n\nUm backup da planilha será criado antes. Continuar?";
    if (ui.alert("Desfazer fusão?", texto, ui.ButtonSet.YES_NO) !== ui.Button.YES) return "Cancelado.";
    const backup = criarBackupPlanilha();
    exDesfazerFusao_(ss, id, true);
    SpreadsheetApp.flush();
    ui.alert("Fusão desfeita", "\"" + p.sai + "\" voltou ao catálogo. Backup anterior: " + backup, ui.ButtonSet.OK);
  } catch (e) {
    ui.alert("Desfazer fusão", e.message, ui.ButtonSet.OK);
  } finally { lock.releaseLock(); }
}
