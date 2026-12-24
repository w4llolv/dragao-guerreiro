/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Auditoria das abas da planilha
 * ============================================================================
 * Ferramentas do menu 🐉 para manter a planilha limpa:
 *   auditarPlanilha()        — SÓ LÊ: lista cada aba, para que serve e o que dá para apagar;
 *   faxinaAbasDescartaveis() — apaga as abas descartáveis (com confirmação e backup antes);
 *   ocultarAbasTecnicas()    — esconde as abas que só o app usa (nada é apagado);
 *   mostrarTodasAsAbas()     — mostra de novo as abas escondidas.
 * Os catálogos AUD_ESSENCIAIS, AUD_SEGURANCA e AUD_DESCARTAVEIS descrevem cada aba conhecida.
 */

/** Abas que o app lê e grava, com a explicação de cada uma. */
const AUD_ESSENCIAIS = {
  "Agenda": "Planejamento da semana (grade do Palácio de Jade).",
  "Lesões": "Tenda de Cura: episódios clínicos e relatório para consulta.",
  "Desafios": "Jogos, provas e exames. Alimentam o Planejador e o Hall.",
  "Config": "Metas mensais do Hall (A1:B7: chave e valor por mês).",
  "Rotina": "Compromissos fixos da semana (futebol, Kung Fu).",
  "Modalidades": "Modalidades e regras de contagem (dia ativo, musculação, meta do Hall).",
  "Fichas": "Fichas de treino, com as regras que vencem as da modalidade.",
  "Exercícios": "CATÁLOGO OFICIAL: nome, foco, como fazer, vídeo, equipamento, prescrição, grupo, alternativa, movimento e tipo de carga.",
  "Ficha_Exercícios": "Quais exercícios entram em cada ficha, em que ordem e com que prescrição.",
  "Apelidos": "Nomes antigos ligados aos nomes atuais (exercícios e fichas renomeados ou fundidos).",
  "Sessões": "Uma linha por treino realizado.",
  "Séries": "Uma linha por série. É aqui que mora o histórico.",
  "Movimentos": "Movimentos (ex.: Desenvolvimento) e os músculos que trabalham. Alimenta o mapa muscular e o relatório.",
  "Preferências": "Perfil, rotina de trabalho padrão, preferências e ordem das conquistas. Editada pelo menu ⋮.",
  "Circuitos": "Exercícios de cada circuito, na ordem, com as repetições. Editada em Pergaminhos › Exercícios.",
  "Metas do Corpo": "Metas do relatório Corpo em equilíbrio (séries por músculo, equilíbrios, rotina, exame).",
  "Fases": "Fases do Plano do exame (datas, semanas leves) e pausas do Kung Fu.",
  "Prescrições por Fase": "Prescrições que mudam conforme a fase (sobrepõem a prescrição de base da ficha).",
  "Semana Modelo": "Semana-modelo que o Planejador usa (com Kung Fu e Divisão de 6 dias no recesso).",
  "Planos Oogway": "Histórico dos planos de 2 semanas do Planejador (foco, período, revisão)."
};

/** Abas que o app não lê no dia a dia, mas têm função. */
const AUD_SEGURANCA = {
  "Log de fusões": "Registro do que cada fusão de exercícios mudou. Permite desfazer uma fusão pelo menu 🐉."
};

/** Abas de etapas já concluídas ou substituídas. Nada no app lê estas. */
const AUD_DESCARTAVEIS = {
  "Músculos": "Lista dos 16 grupos musculares. Os códigos agora ficam no código (Taxonomia.gs); o app não lê esta aba.",
  "Progresso": "Cópia antiga do histórico. O histórico está inteiro em Sessões/Séries.",
  "Arsenal de treinos": "Fonte antiga das fichas (por nome). As fichas são lidas por ID desde a v6.4.",
  "Histórico (leitura)": "Versão legível do histórico, que não é mais atualizada.",
  "Lixeira": "Registros de teste removidos numa limpeza antiga.",
  "Catálogo - Edição": "Rascunho da antiga edição em lote do catálogo. O catálogo agora é editado pelo app.",
  "Simulação - Nomes": "Relatório da normalização de nomes (Fase 1). Já foi aplicada.",
  "Simulação - Resumo": "Resumo da mesma simulação. Já foi aplicada.",
  "Migração - Conferência": "Relatório da migração para o formato novo. Já foi conferida.",
  "Compromissos": "Criada na Fase 1 e nunca usada: quem faz esse papel é a aba Rotina.",
  "Liberações": "Criada para o controle de liberação do fisioterapeuta, que não foi usado.",
  "Taxonomia - Proposta": "Rascunho da v6.0, substituído e depois removido.",
  "Guia de Exercícios": "Cópia antiga do catálogo: o catálogo oficial é a aba Exercícios."
};

/**
 * Procura um nome de aba numa tabela da auditoria, com a mesma tolerância de obterAba_.
 * @param {Object<string,string>} tabela Nome da aba → explicação.
 * @param {string} nome Nome real da aba.
 * @returns {?string} Explicação, ou null.
 */
function audBuscar_(tabela, nome) {
  if (tabela[nome]) return tabela[nome];
  const alvo = normalizarNomeAba_(nome);
  const chave = Object.keys(tabela).filter(k => normalizarNomeAba_(k) === alvo)[0];
  return chave ? tabela[chave] : null;
}

/**
 * Classifica uma aba: ESSENCIAL (o app usa), MANTER (tem função), DESCARTÁVEL ou DESCONHECIDA.
 * @param {string} nome Nome da aba.
 * @returns {{nivel: string, motivo: string}}
 */
function audClassificar_(nome) {
  const essencial = audBuscar_(AUD_ESSENCIAIS, nome);
  if (essencial) return { nivel: "ESSENCIAL", motivo: essencial };
  const seguranca = audBuscar_(AUD_SEGURANCA, nome);
  if (seguranca) return { nivel: "MANTER", motivo: seguranca };
  const descartavel = audBuscar_(AUD_DESCARTAVEIS, nome);
  if (descartavel) return { nivel: "DESCARTÁVEL", motivo: descartavel };
  if (/^(Simula|Migra|Backup|Cópia de|Copy of)/i.test(nome)) return { nivel: "DESCARTÁVEL", motivo: "Relatório ou cópia de uma etapa antiga." };
  return { nivel: "DESCONHECIDA", motivo: "Não faz parte do projeto. Confira antes de apagar." };
}

/**
 * Menu 🐉 › Auditar abas da planilha. Só leitura: lista as abas, para que servem e o que dá para apagar.
 * @returns {string} Relatório.
 */
function auditarPlanilha() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const linhas = [];
  const porNivel = { "ESSENCIAL": [], "MANTER": [], "DESCARTÁVEL": [], "DESCONHECIDA": [] };

  ss.getSheets().forEach(aba => {
    const nome = aba.getName();
    const c = audClassificar_(nome);
    const nLinhas = Math.max(0, aba.getLastRow() - 1);
    const vazia = aba.getLastRow() <= 1;
    let escondida = false;
    try { escondida = aba.isSheetHidden(); } catch (_) {}
    porNivel[c.nivel].push({ nome: nome, linhas: nLinhas, vazia: vazia, escondida: escondida, motivo: c.motivo });
  });

  linhas.push("AUDITORIA DA PLANILHA — " + ss.getName());
  linhas.push("Total de abas: " + ss.getSheets().length);
  linhas.push("");
  ["ESSENCIAL", "MANTER", "DESCARTÁVEL", "DESCONHECIDA"].forEach(nivel => {
    const lista = porNivel[nivel];
    if (!lista.length) return;
    linhas.push("== " + nivel + " (" + lista.length + ") ==");
    lista.forEach(a => linhas.push("  • " + a.nome + " — " + a.linhas + " linha(s)" + (a.vazia ? " (vazia)" : "") + (a.escondida ? " (escondida)" : "") + " — " + a.motivo));
    linhas.push("");
  });

  const descartaveis = porNivel["DESCARTÁVEL"];
  const comDados = descartaveis.filter(a => !a.vazia);
  linhas.push("PARA APAGAR: " + descartaveis.length + " aba(s).");
  if (comDados.length) {
    linhas.push("Atenção: " + comDados.length + " dela(s) têm linhas preenchidas: " + comDados.map(a => a.nome + " (" + a.linhas + ")").join(", "));
    linhas.push("São relatórios de etapas já concluídas, mas confira antes.");
  }
  linhas.push("");
  linhas.push("Para apagar: menu 🐉 › Faxina: apagar abas descartáveis… (ele faz backup antes).");
  linhas.push("Para tirar da frente as abas que só o app usa (sem apagar): rode ocultarAbasTecnicas.");

  const texto = linhas.join("\n");
  console.log(texto);
  try { ss.toast("Auditoria pronta. Veja o registro de execução.", "Dragão Guerreiro", 8); } catch (_) {}
  return texto;
}

/**
 * Menu 🐉 › Faxina: mostra as abas descartáveis, pede confirmação, faz um backup e só então apaga.
 * @returns {string} Resultado.
 */
function faxinaAbasDescartaveis() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) throw new Error("Outra operação está em andamento. Tente de novo em instantes.");
  try {
    const alvos = ss.getSheets().filter(a => audClassificar_(a.getName()).nivel === "DESCARTÁVEL");
    if (!alvos.length) {
      const m = "Nenhuma aba descartável encontrada. A planilha já está limpa.";
      console.log(m); intAvisar_("Faxina", m); return m;
    }
    if (ss.getSheets().length - alvos.length < 1) throw new Error("A planilha ficaria sem nenhuma aba. Nada foi apagado.");
    const resumo = alvos.map(a => a.getName() + " (" + Math.max(0, a.getLastRow() - 1) + " linha(s))");
    const texto = "Serão apagadas " + alvos.length + " aba(s):\n  • " + resumo.join("\n  • ") +
      "\n\nNenhuma delas é lida pelo app. Um backup da planilha será criado antes. Apagar?";
    console.log(texto);
    const ok = intConfirmar_("Faxina da planilha", texto);
    if (ok === null) {
      const m = "NADA FOI APAGADO. Para apagar, rode pelo menu 🐉 › Faxina: apagar abas descartáveis… na planilha (ele pede confirmação).";
      console.log(m); return m;
    }
    if (!ok) return "Cancelado. Nada foi apagado.";
    const backup = criarBackupPlanilha();
    alvos.forEach(a => ss.deleteSheet(a));
    const m = "Apagadas " + alvos.length + " aba(s): " + resumo.join(", ") + ". Backup anterior: " + backup;
    console.log(m);
    intAvisar_("Faxina concluída", m);
    return m;
  } finally { lock.releaseLock(); }
}

/**
 * ============================================================================
 * v3.4 — Esconder as abas que são só do app
 * ============================================================================
 * Nada é apagado: as abas continuam lá, recebendo dados, só não aparecem na
 * barra de baixo da planilha. Para ver de novo: mostrarTodasAsAbas.
 */
const AUD_OCULTAR = ["Apelidos", "Ficha_Exercícios", "Exercícios", "Modalidades", "Movimentos", "Circuitos", "Prescrições por Fase", "Semana Modelo", "Planos Oogway", "Log de fusões"];

/**
 * Menu 🐉 › Esconder abas que só o app usa (AUD_OCULTAR). Nada é apagado.
 * @returns {string} Resultado.
 */
function ocultarAbasTecnicas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const feitas = [];
  AUD_OCULTAR.forEach(nome => {
    const aba = obterAba_(ss, nome);
    if (aba && !aba.isSheetHidden()) { aba.hideSheet(); feitas.push(aba.getName()); }
  });
  const m = feitas.length
    ? "Escondi " + feitas.length + " aba(s): " + feitas.join(", ") + ". Elas continuam recebendo dados normalmente. Para ver de novo: mostrarTodasAsAbas."
    : "Nenhuma aba para esconder (já estão escondidas).";
  console.log(m);
  try { ss.toast(m, "Dragão Guerreiro", 8); } catch (_) {}
  return m;
}

/**
 * Menu 🐉 › Mostrar todas as abas escondidas.
 * @returns {string} Resultado.
 */
function mostrarTodasAsAbas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let n = 0;
  ss.getSheets().forEach(aba => { if (aba.isSheetHidden()) { aba.showSheet(); n++; } });
  const m = "Mostrei " + n + " aba(s) que estavam escondidas.";
  console.log(m);
  try { ss.toast(m, "Dragão Guerreiro", 6); } catch (_) {}
  return m;
}
