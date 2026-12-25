/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Planejador do Oogway: planos de 2 semanas por foco
 * ============================================================================
 * Fluxo:
 *   1. Você escolhe o FOCO: um desafio pendente (🥋 exame de Kung Fu, 🏃 prova de corrida,
 *      ⚽ jogo/torneio de futebol) ou 🧘 Manutenção (sem desafio).
 *   2. O Oogway "liga" o modo daquele foco e planeja 2 semanas cheias (a atual e a seguinte;
 *      se a atual já passou da metade, o resto dela + as 2 seguintes),
 *      gravando direto na Agenda — só em horários vazios, de hoje em diante.
 *   3. No fim das 2 semanas ele pede a REVISÃO: aderência, músculos em dívida, sinais do
 *      corpo e o progresso do foco (prontidão do exame ou perfil de corrida). Daí replaneja.
 *
 * Aba "Planos Oogway": Plano_ID | Criado_Em | Foco | Desafio | Inicio | Fim | Revisao | Status | Resumo
 *   Status: ativo → revisado (quando um novo plano começa) ou encerrado (v8.0: pelo botão "Encerrar plano",
 *   ou sozinho quando o desafio do plano deixa de estar pendente — concluído, removido ou com data alterada).
 * Os outros desafios continuam protegidos em qualquer foco (véspera, dia do jogo/prova, 72 h).
 */

const OOG_ABA = "Planos Oogway";
const OOG_CAB = ["Plano_ID", "Criado_Em", "Foco", "Desafio", "Inicio", "Fim", "Revisao", "Status", "Resumo"];
const OOG_FOCOS = {
  kungfu: { nome: "Kung Fu", icone: "🥋", re: /kung/i },
  corrida: { nome: "Corrida", icone: "🏃", re: /corrida/i },
  futebol: { nome: "Futebol", icone: "⚽", re: /futebol/i },
  manutencao: { nome: "Manutenção", icone: "🧘", re: null }
};

/**
 * Aba Planos Oogway (cria com cabeçalho, se pedido).
 * @param {Spreadsheet} ss Planilha.
 * @param {boolean} criar Cria se não existir.
 * @returns {?Sheet}
 */
function oogAba_(ss, criar) {
  let aba = obterAba_(ss, OOG_ABA);
  if (!aba && criar) {
    aba = ss.insertSheet(OOG_ABA);
    aba.getRange(1, 1, 1, OOG_CAB.length).setValues([OOG_CAB]).setFontWeight("bold");
    aba.setFrozenRows(1);
  }
  return aba;
}

/**
 * Plano de 2 semanas ativo mais recente.
 * @param {Spreadsheet} ss Planilha.
 * @returns {?{linha: number, id: string, foco: string, desafio: string, ini: string, fim: string, revisao: string, status: string, resumo: string}}
 */
function oogPlanoAtivo_(ss) {
  const aba = oogAba_(ss, false);
  if (!aba || aba.getLastRow() < 2) return null;
  const linhas = aba.getRange(2, 1, aba.getLastRow() - 1, OOG_CAB.length).getValues().map((r, i) => ({
    linha: i + 2, id: String(r[0] || ""), foco: normTexto_(r[2]).replace(/\s+/g, ""), desafio: String(r[3] || ""),
    ini: faseIso_(r[4]), fim: faseIso_(r[5]), revisao: faseIso_(r[6]), status: normTexto_(r[7]), resumo: String(r[8] || "")
  })).filter(p => p.status === "ativo" && OOG_FOCOS[p.foco]);
  return linhas.length ? linhas[linhas.length - 1] : null;
}

/**
 * v8.0: encerra um plano (status "encerrado"). Se era de corrida, desliga o Modo Prova daquela prova.
 * @param {Spreadsheet} ss Planilha.
 * @param {Object} plano Plano (oogPlanoAtivo_).
 */
function oogEncerrar_(ss, plano) {
  oogAba_(ss, false).getRange(plano.linha, 8).setValue("encerrado");
  if (plano.foco === "corrida") {
    const props = PropertiesService.getScriptProperties();
    if ((props.getProperty(EXA_PROP_PROVA) || "") === plano.desafio) props.deleteProperty(EXA_PROP_PROVA);
  }
  SpreadsheetApp.flush();
}

/**
 * v8.0: plano ativo cujo desafio não está mais pendente (concluído, removido ou com data alterada) é encerrado
 * sozinho, para a tela não mostrar um plano "ativo" de um desafio que não existe mais.
 * @param {Spreadsheet} ss Planilha.
 * @returns {?{icone: string, focoNome: string, desafioNome: string}} O plano encerrado, ou null.
 */
function oogEncerrarOrfao_(ss) {
  const p = oogPlanoAtivo_(ss);
  if (!p || p.foco === "manutencao") return null;
  if (oogOpcoes_().some(o => o.foco === p.foco && o.chave === p.desafio)) return null;
  oogEncerrar_(ss, p);
  const f = OOG_FOCOS[p.foco];
  return { icone: f.icone, focoNome: f.nome, desafioNome: p.desafio.split("|")[0] };
}

/**
 * Focos possíveis: desafios pendentes de Kung Fu, corrida e futebol, mais Manutenção.
 * @returns {Array<{foco: string, chave: string, nome: string, dataIso: string, dias: ?number, km?: number, icone: string}>}
 *   chave = "nome|data" do desafio ("" para Manutenção).
 */
function oogOpcoes_() {
  const hoje = fechIsoHoje_();
  const pend = listarDesafiosNormalizados_().filter(d => d && d.status !== "Concluído" && d.dataIso && d.dataIso >= hoje)
    .sort((a, b) => a.dataIso.localeCompare(b.dataIso));
  const out = [];
  ["kungfu", "corrida", "futebol"].forEach(f => {
    pend.filter(d => OOG_FOCOS[f].re.test(d.tipo || "")).forEach(d => out.push({
      foco: f, chave: d.nome + "|" + d.dataIso, nome: d.nome, dataIso: d.dataIso, dias: faseDiasEntre_(hoje, d.dataIso),
      km: Number(d.distanciaKm) || 0, icone: OOG_FOCOS[f].icone
    }));
  });
  out.push({ foco: "manutencao", chave: "", nome: "Manutenção (sem desafio)", dataIso: "", dias: null, icone: OOG_FOCOS.manutencao.icone });
  return out;
}

/**
 * Revisão de um plano: semanas já fechadas (feitos × planejados, dívidas, sinais) e o progresso do foco
 * (prontidão do exame no Kung Fu; volume e maior corrida no foco Corrida).
 * @param {Spreadsheet} ss Planilha.
 * @param {Object} plano Plano (oogPlanoAtivo_).
 * @returns {{semanas: Object[], feitos: number, total: number, dividas: Object[], leve: ?Object, ultimaSeg: string,
 *   pesadas: number, lesoes: number, prontidao?: Object, corrida?: Object}}
 */
function oogRevisao_(ss, plano) {
  const semanas = [];
  for (let s = plano.ini; s <= plano.fim; s = faseSomarDias_(s, 7)) {
    if (faseSomarDias_(s, 6) > fechIsoHoje_()) break;           // só semanas já fechadas (até o domingo)
    const f = fechCalcular_(ss, s);
    semanas.push({ seg: s, periodo: f.periodo, feitos: f.feitos, total: f.planejados.length, faltaram: f.planejados.filter(p => !p.feito).map(p => p.dia.slice(0, 3) + " " + p.nome),
      dividas: f.dividas, sinais: f.sinais, leve: f.leve, proximaSeg: f.proximaSeg });
  }
  const ultima = semanas[semanas.length - 1] || null;
  const rev = {
    semanas: semanas,
    feitos: semanas.reduce((t, s) => t + s.feitos, 0), total: semanas.reduce((t, s) => t + s.total, 0),
    dividas: ultima ? ultima.dividas : [], leve: ultima ? ultima.leve : null, ultimaSeg: ultima ? ultima.seg : "",
    pesadas: semanas.reduce((t, s) => t + s.sinais.pesadas, 0), lesoes: semanas.reduce((t, s) => t + s.sinais.lesoes.length, 0)
  };
  if (plano.foco === "kungfu") {
    const p = getProntidaoExame();
    if (p.sucesso) rev.prontidao = { prontos: p.prontos, total: p.total, semRegistro: p.itens.filter(i => i.exame && !i.melhor).map(i => i.rotulo),
      subiu: p.itens.filter(i => i.tendencia === "subiu").map(i => i.rotulo), caiu: p.itens.filter(i => i.tendencia === "caiu").map(i => i.rotulo) };
  }
  if (plano.foco === "corrida") {
    const pf = getPerfilCorrida();
    rev.corrida = { km4: pf.kmUltimas4Semanas, maiorKm: pf.maiorKm, maiorIso: pf.maiorIso, ritmo: pf.ritmoMedioSeg };
  }
  return rev;
}

/**
 * v7.9: o que está na grade (Agenda) durante o plano, dia a dia, para o "Ver o plano" do Planejador.
 * @param {Spreadsheet} ss Planilha.
 * @param {Object} plano Plano (oogPlanoAtivo_).
 * @returns {Array<{dataIso: string, dia: string, turno: string, nomes: string[], feito: boolean, afastamento: boolean}>}
 */
function oogDiasPlano_(ss, plano) {
  const aba = obterAba_(ss, "Agenda");
  if (!aba || aba.getLastRow() < 2 || !plano.ini || !plano.fim) return [];
  const ordem = ["Manhã", "Tarde", "Noite"];
  const out = [];
  aba.getRange(2, 1, aba.getLastRow() - 1, 7).getValues().forEach(r => {
    const iso = faseIso_(r[1]);
    if (!iso || iso < plano.ini || iso > plano.fim) return;
    const afast = String(r[6]) === "Afastamento_Lesao" || String(r[3]) === "Afastamento";
    const nomes = [r[4], r[5]].map(n => limparPrefixoTreino(String(n || "").trim())).filter(Boolean);
    if (!nomes.length && !afast) return;
    out.push({ dataIso: iso, dia: FASE_DIAS[new Date(iso + "T12:00:00Z").getUTCDay()], turno: String(r[3] || ""),
      nomes: nomes, feito: String(r[6]) === "Concluído", afastamento: afast });
  });
  return out.sort((a, b) => a.dataIso.localeCompare(b.dataIso) || ordem.indexOf(a.turno) - ordem.indexOf(b.turno));
}

/**
 * Tudo o que a tela do Planejador mostra: plano ativo (com status de revisão), revisão, opções de foco e fase.
 * @returns {{sucesso: boolean, hoje?: string, segHoje?: string, rotuloFase?: string, opcoes?: Object[], plano?: ?Object, revisao?: Object, mensagem?: string}}
 */
function getOogwayPainel() {
  return datComMemoria_(() => memOogwayPainel_());
}

/** Corpo de getOogwayPainel: roda dentro de datComMemoria_ (v8.7). */
function memOogwayPainel_() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hoje = fechIsoHoje_();
    const encerradoAuto = oogEncerrarOrfao_(ss);   // v8.0
    const plano = oogPlanoAtivo_(ss);
    const segHoje = faseSegunda_(hoje);
    const out = { sucesso: true, hoje: hoje, segHoje: segHoje, rotuloFase: faseRotulo_(faseDoDia_(ss, hoje)), opcoes: oogOpcoes_(), plano: null, encerradoAuto: encerradoAuto };
    if (plano) {
      const f = OOG_FOCOS[plano.foco];
      out.plano = Object.assign({}, plano, { focoNome: f.nome, icone: f.icone, revisar: hoje >= plano.revisao, diasParaRevisao: faseDiasEntre_(hoje, plano.revisao),
        desafioNome: plano.desafio.split("|")[0], desafioData: plano.desafio.split("|")[1] || "" });
      out.revisao = oogRevisao_(ss, plano);
      out.plano.dias = oogDiasPlano_(ss, plano);   // v7.9: "Ver o plano"
    }
    return out;
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
}

/**
 * Começa um plano: liga o modo do foco (Corrida → Modo Prova; outros focos desligam), marca os planos
 * anteriores como "revisado" e registra o novo. O plano cobre 2 semanas cheias (3 se a atual já passou da metade).
 * O cliente monta e grava as semanas logo depois.
 * @param {string} foco "kungfu" | "corrida" | "futebol" | "manutencao".
 * @param {string} chave "nome|data" do desafio ("" para Manutenção).
 * @returns {{sucesso: boolean, plano?: Object, semanas?: string[], foco?: string, desafio?: Object, mensagem?: string}}
 *   semanas = segundas-feiras a planejar.
 */
function iniciarPlanoOogwayApp(foco, chave) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { sucesso: false, mensagem: "O sistema está ocupado. Tente de novo em instantes." };
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    foco = normTexto_(foco).replace(/\s+/g, "");
    if (!OOG_FOCOS[foco]) throw new Error("Escolha um foco.");
    const opc = oogOpcoes_().filter(o => o.foco === foco && o.chave === String(chave || ""))[0];
    if (!opc) throw new Error("Esse desafio não está mais pendente.");
    // modo de corrida
    const props = PropertiesService.getScriptProperties();
    if (foco === "corrida") props.setProperty(EXA_PROP_PROVA, opc.chave); else props.deleteProperty(EXA_PROP_PROVA);
    // planos anteriores → revisado
    const aba = oogAba_(ss, true);
    if (aba.getLastRow() > 1) {
      const st = aba.getRange(2, 8, aba.getLastRow() - 1, 1).getValues();
      st.forEach((r, i) => { if (normTexto_(r[0]) === "ativo") aba.getRange(i + 2, 8).setValue("revisado"); });
    }
    // Sempre 2 semanas cheias pela frente: se a semana atual já passou da metade (quinta a domingo),
    // o plano cobre o resto dela + as 2 seguintes.
    const hoje = fechIsoHoje_(), ini = faseSegunda_(hoje);
    const nSem = faseDiasEntre_(ini, hoje) >= 3 ? 3 : 2;
    const fim = faseSomarDias_(ini, 7 * nSem - 1);
    const id = datProximoId_(aba, "OG", 3)();
    const linha = aba.getLastRow() + 1;
    aba.getRange(linha, 1, 1, OOG_CAB.length).setNumberFormat("@");
    aba.getRange(linha, 1, 1, OOG_CAB.length).setValues([[id, Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm"), foco, opc.chave, ini, fim, fim, "ativo", ""]]);
    SpreadsheetApp.flush();
    const semanas = []; for (let k = 0; k < nSem; k++) semanas.push(faseSomarDias_(ini, 7 * k));
    return { sucesso: true, plano: oogPlanoAtivo_(ss), semanas: semanas, foco: foco, desafio: opc };
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
  finally { lock.releaseLock(); }
}

/**
 * v8.0: botão "Encerrar plano" do Planejador — encerra o plano ativo sem começar outro.
 * O que já está na grade continua lá.
 * @returns {{sucesso: boolean, mensagem?: string}}
 */
function encerrarPlanoOogwayApp() {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { sucesso: false, mensagem: "O sistema está ocupado. Tente de novo em instantes." };
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const p = oogPlanoAtivo_(ss);
    if (!p) return { sucesso: false, mensagem: "Nenhum plano ativo." };
    oogEncerrar_(ss, p);
    return { sucesso: true };
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
  finally { lock.releaseLock(); }
}

/**
 * Grava um resumo curto do que foi planejado no plano ativo.
 * @param {string} resumo Texto (até 500 caracteres).
 * @returns {{sucesso: boolean, mensagem?: string}}
 */
function registrarResumoPlanoApp(resumo) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const p = oogPlanoAtivo_(ss);
    if (!p) return { sucesso: false, mensagem: "Nenhum plano ativo." };
    oogAba_(ss, false).getRange(p.linha, 9).setValue(String(resumo || "").slice(0, 500));
    return { sucesso: true };
  } catch (e) { console.error(e.stack || e); return { sucesso: false, mensagem: e.message }; }
}

/**
 * Resumo do plano ativo para o lembrete de revisão no Palácio.
 * @param {Spreadsheet} ss Planilha.
 * @returns {?{foco: string, icone: string, focoNome: string, desafioNome: string, ini: string, fim: string, revisao: string, revisar: boolean}}
 */
function oogResumoLembrete_(ss) {
  try {
    oogEncerrarOrfao_(ss);   // v8.0: plano de desafio que saiu da lista não fica pedindo revisão
    const p = oogPlanoAtivo_(ss);
    if (!p) return null;
    const f = OOG_FOCOS[p.foco], hoje = fechIsoHoje_();
    return { foco: p.foco, icone: f.icone, focoNome: f.nome, desafioNome: p.desafio.split("|")[0], ini: p.ini, fim: p.fim, revisao: p.revisao, revisar: hoje >= p.revisao };
  } catch (e) { return null; }
}

/**
 * Avisos do foco ativo para a semana-modelo (itens do exame sem registro; prevenção no futebol).
 * @param {Spreadsheet} ss Planilha.
 * @param {?Object} plano Plano ativo.
 * @returns {string[]}
 */
function oogAvisosFoco_(ss, plano) {
  const av = [];
  if (!plano) return av;
  if (plano.foco === "kungfu") {
    const p = getProntidaoExame();
    if (p.sucesso) {
      const sem = p.itens.filter(i => i.exame && !i.melhor).map(i => i.rotulo.toLowerCase());
      if (sem.length) av.push("🥋 Foco no exame: " + sem.join(", ") + " sem registro em 6 semanas. Encaixe no pós-aula ou na " + (p.parteFisica || "KF - Parte Física") + ".");
      else av.push("🥋 Foco no exame: " + p.prontos + " de " + p.total + " itens no nível do exame.");
    }
  } else if (plano.foco === "futebol") {
    av.push("⚽ Foco no futebol: Nórdico (Força B) e Copenhagen (Força C) não saem da semana — são a prevenção de posterior e adutor.");
  }
  return av;
}
