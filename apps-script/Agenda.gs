/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Agenda da semana (Palácio de Jade)
 * ============================================================================
 * Lê e grava a grade semanal (aba Agenda), a rotina de trabalho de cada dia
 * (Preferências + exceções gravadas na Agenda) e os compromissos fixos (aba Rotina).
 * getDadosSemana entrega tudo o que a tela da semana precisa, inclusive fase,
 * papéis das fichas, termômetro e o lembrete do Planejador.
 */

/**
 * Exceções de rotina de trabalho por data (Home-Office, Presencial, Livre, Afastamento),
 * guardadas nas Propriedades do Script (ROTINAS_CUSTOM_MAP).
 * @returns {Object<string,string>} "AAAA-MM-DD" → rotina do dia.
 */
function obterMapaRotinasCustom() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty("ROTINAS_CUSTOM_MAP");
    return raw ? JSON.parse(raw) : {};
  } catch (e) {
    return {};
  }
}

/**
 * Grava (ou remove, se vazio) a exceção de rotina de trabalho de um dia.
 * @param {string} dataIso Dia (AAAA-MM-DD).
 * @param {string} novaRotina Rotina ("🏠 Home-Office", "🏢 Presencial", "☀️ Livre"...) ou "" para voltar ao padrão.
 * @returns {boolean} true se gravou.
 */
function salvarRotinaDia(dataIso, novaRotina) {
  try {
    if (!dataIso) return false;
    const props = PropertiesService.getScriptProperties();
    const mapa = obterMapaRotinasCustom();
    mapa[dataIso] = String(novaRotina || "").trim();

    const chaves = Object.keys(mapa).sort();
    while (chaves.length > 120) {
      const antiga = chaves.shift();
      delete mapa[antiga];
    }

    props.setProperty("ROTINAS_CUSTOM_MAP", JSON.stringify(mapa));
    return true;
  } catch (e) {
    return false;
  }
}

/**
 * Tudo o que a grade da semana precisa: dias (com rotina de trabalho e afastamento), agenda salva,
 * treinos concluídos (pelo histórico), compromissos fixos, desafios, fase do plano, papéis das fichas,
 * termômetro de pernas e o lembrete do Planejador.
 * @param {number} offsetSemana Semanas a partir da atual (0 = esta, -1 = anterior, 1 = próxima).
 * @returns {{offsetAtual: number, idSemana: string, intervaloTexto: string, dias: Object[], agendaSalva: Object<string,Object>,
 *   concluidos: Object, rotinaFixa: ?Object[], desafios: Object[], fase: ?Object, rotuloFase: string, papeis: Object,
 *   termometro: Object, planoOogway: ?Object}}
 *   idSemana = segunda-feira (AAAA-MM-DD); agendaSalva usa a chave "AAAA-MM-DD_Turno" → {t1, t2, status}.
 */
function getDadosSemana(offsetSemana) {
  return datComMemoria_(() => memDadosSemana_(offsetSemana));
}

/** Corpo de getDadosSemana: roda dentro de datComMemoria_ (v8.7). */
function memDadosSemana_(offsetSemana) {
  const offset = Number(offsetSemana) || 0;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = Session.getScriptTimeZone();

  const hoje = new Date();
  hoje.setHours(12, 0, 0, 0);
  const diaSemana = hoje.getDay(); // 0 = Dom, 1 = Seg...
  const diffSegunda = (diaSemana === 0 ? -6 : 1 - diaSemana) + (offset * 7);

  const segunda = new Date(hoje);
  segunda.setDate(hoje.getDate() + diffSegunda);

  const idSemana = Utilities.formatDate(segunda, tz, "yyyy-MM-dd");
  const nomesDias = ["Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado", "Domingo"];
  const rotinasPadrao = prefRotinasPadrao_(ss);   // v6.5: vem de Perfil e ajustes (aba Preferências)

  const rotinasCustom = obterMapaRotinasCustom();
  const dadosFases = fasesLer_(ss);                      // v7.1: fase da semana e dias de recesso
  const dias = [];
  const datasIsoSemana = [];

  for (let i = 0; i < 7; i++) {
    const d = new Date(segunda);
    d.setDate(segunda.getDate() + i);
    const iso = Utilities.formatDate(d, tz, "yyyy-MM-dd");
    const fmt = Utilities.formatDate(d, tz, "dd/MM");
    const nomeDia = nomesDias[i];

    datasIsoSemana.push(iso);
    const faseDia = faseDoDia_(ss, iso, dadosFases);      // v7.1
    dias.push({
      nome: nomeDia,
      dataIso: iso,
      dataFmt: fmt,
      rotina: rotinasCustom[iso] || rotinasPadrao[nomeDia] || "🏠 Home-Office",
      recesso: !!(faseDia && faseDia.recesso)
    });
  }

  const intervaloTexto = `${dias[0].dataFmt} a ${dias[6].dataFmt}`;
  const agendaSalva = {};
  const concluidos = {};

  // Primeiro o histórico de verdade (Sessões/Séries): é ele que diz, treino a treino, o que foi feito.
  const temHistoricoNoDia = {};
  const valsProg = obterLinhasProgresso_(ss);
  if (valsProg) {
    for (let i = 1; i < valsProg.length; i++) {
      const dRow = valsProg[i][0];
      if (!dRow) continue;
      const dIso = (dRow instanceof Date)
        ? Utilities.formatDate(dRow, tz, "yyyy-MM-dd")
        : String(dRow).trim().substring(0, 10);

      if (datasIsoSemana.includes(dIso)) {
        const trNome = String(valsProg[i][1] || "").trim();
        if (trNome) {
          concluidos[`${dIso}_${trNome}`] = true;
          concluidos[`${dIso}_${limparPrefixoTreino(trNome)}`] = true;
          temHistoricoNoDia[dIso] = true;
        }
      }
    }
  }

  const sheetAgenda = obterAba_(ss, "Agenda");
  if (sheetAgenda) {
    const valores = sheetAgenda.getDataRange().getValues();
    for (let i = 1; i < valores.length; i++) {
      const rowData = valores[i][1];
      if (!rowData) continue;
      const dataIsoRow = (rowData instanceof Date)
        ? Utilities.formatDate(rowData, tz, "yyyy-MM-dd")
        : String(rowData).trim().substring(0, 10);

      if (datasIsoSemana.includes(dataIsoRow)) {
        const turno = String(valores[i][3] || "").trim();
        const t1 = String(valores[i][4] || "").trim() || null;
        const t2 = String(valores[i][5] || "").trim() || null;
        const status = String(valores[i][6] || "Planejado").trim();

        if (status === "Afastamento_Lesao" || turno === "Afastamento" || t1 === "🩹 Afastamento por Lesão") {
          // Mantém a rotina de trabalho (Presencial/Home-Office/Livre) intacta e separa o status clínico
          const diaObj = dias.find(dd => dd.dataIso === dataIsoRow);
          if (diaObj && String(diaObj.rotina || "").includes("Afastamento")) {
            diaObj.rotina = rotinasPadrao[diaObj.nome] || "🏠 Home-Office";
          }
          agendaSalva[`${dataIsoRow}_Afastamento`] = {
            t1: "🩹 Afastamento por Lesão",
            t2: null,
            status: "Afastamento_Lesao"
          };
          continue;
        }

        const key = `${dataIsoRow}_${turno}`;
        agendaSalva[key] = { t1: t1, t2: t2, status: status };

        // A Agenda tem UMA coluna de status para DOIS treinos. Com dois treinos no mesmo turno,
        // concluir um marcava os dois. Agora o status da linha só vale quando não há como distinguir:
        // um treino só na linha, ou nenhum registro no histórico daquele dia (dados antigos).
        if (status.toLowerCase() === "concluído" || status.toLowerCase() === "concluido") {
          const doisTreinos = Boolean(t1 && t2);
          [t1, t2].filter(Boolean).forEach(tt => {
            const limpo = limparPrefixoTreino(tt);
            const temRegistro = Boolean(concluidos[`${dataIsoRow}_${tt}`] || concluidos[`${dataIsoRow}_${limpo}`]);
            if (doisTreinos && temHistoricoNoDia[dataIsoRow] && !temRegistro) return;
            concluidos[`${dataIsoRow}_${tt}`] = true;
            concluidos[`${dataIsoRow}_${limpo}`] = true;
          });
        }
      }
    }
  }

  return {
    offsetAtual: offset,
    idSemana: idSemana,
    intervaloTexto: intervaloTexto,
    dias: dias,
    agendaSalva: agendaSalva,
    concluidos: concluidos,
    rotinaFixa: lerRotinaFixa_(),
    desafios: getDesafiosFuturos(),
    fase: faseDoDia_(ss, idSemana, dadosFases),          // v7.1
    rotuloFase: faseRotulo_(faseDoDia_(ss, idSemana, dadosFases)),
    papeis: fasePapeis_(ss),                             // v7.2: fichas por papel (porquê e conselheiro do Oogway)
    termometro: faseTermometro_(ss, Utilities.formatDate(new Date(), tz, "yyyy-MM-dd")),
    planoOogway: oogResumoLembrete_(ss)                  // v7.5: plano ativo (para o lembrete de revisão)
  };
}

/**
 * Compromissos semanais fixos da aba Rotina (editável direto na planilha).
 * Colunas: Rotina_ID | Dia_Semana | Turno | Modalidade_ID | Ficha_ID | Tipo (fixo/possível) | Presencial | Status | Ativa.
 * @returns {?Array<{diaNum: number, turno: string, ficha: string, tipo: ("fixo"|"possivel"), presencial: boolean}>}
 *   diaNum: 0 = domingo … 6 = sábado. null se a aba não existir (o app usa então a rotina padrão).
 */
function lerRotinaFixa_() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const aba = obterAba_(ss, "Rotina");
    if (!aba) return null;
    const norm = v => String(v || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().trim();
    const dias = { domingo: 0, segunda: 1, terca: 2, quarta: 3, quinta: 4, sexta: 5, sabado: 6 };
    const turnos = { manha: "Manhã", tarde: "Tarde", noite: "Noite" };
    const fichas = {}, mods = {};
    datLer_(ss, "Fichas").forEach(r => { fichas[String(r[0])] = String(r[1]); });
    datLer_(ss, "Modalidades").forEach(r => { mods[String(r[0])] = String(r[1]); });
    const out = [];
    aba.getDataRange().getValues().slice(1).forEach(r => {
      if (!r[0] || norm(r[8]) === "nao") return;
      const dn = dias[norm(r[1]).replace(/-feira$/, "")], tn = turnos[norm(r[2])];
      if (dn === undefined || !tn) return;
      const ficha = fichas[String(r[4])] || mods[String(r[3])] || "";
      if (!ficha) return;
      out.push({ diaNum: dn, turno: tn, ficha: ficha, tipo: norm(r[5]) === "fixo" ? "fixo" : "possivel", presencial: norm(r[6]) === "sim" });
    });
    return out;
  } catch (e) {
    return null;
  }
}

/**
 * Grava a grade de uma semana na aba Agenda, substituindo todas as linhas daquela semana.
 * Usa lock e, se a gravação falhar, restaura as linhas anteriores.
 * @param {string} idSemana Segunda-feira da semana (AAAA-MM-DD).
 * @param {Object<string,{t1: ?string, t2: ?string, status: string}>} agendaMemoria Slots "AAAA-MM-DD_Turno"
 *   (Turno = Manhã | Tarde | Noite); a chave "AAAA-MM-DD_Afastamento" marca afastamento por lesão.
 * @returns {string} Mensagem de sucesso.
 * @throws {Error} Semana ou dados inválidos, lock ocupado ou falha na gravação.
 */
function salvarAgendaNoBanco(idSemana, agendaMemoria) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = obterAba_(ss, "Agenda");
  if (!sheet) throw new Error("Aba 'Agenda' não encontrada.");
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(idSemana || ""))) throw new Error("Identificador da semana inválido.");
  if (!agendaMemoria || typeof agendaMemoria !== "object" || Array.isArray(agendaMemoria)) throw new Error("Dados da agenda inválidos.");

  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) throw new Error("A agenda está sendo atualizada em outra operação. Tente novamente.");
  try {
    const tz = Session.getScriptTimeZone();
    const segunda = new Date(idSemana + "T12:00:00");
    if (isNaN(segunda.getTime())) throw new Error("Data-base da semana inválida.");
    const datasPermitidas = new Set();
    for (let d = 0; d < 7; d++) {
      const dia = new Date(segunda); dia.setDate(segunda.getDate() + d);
      datasPermitidas.add(Utilities.formatDate(dia, tz, "yyyy-MM-dd"));
    }

    const nomesDias = ["Domingo", "Segunda-feira", "Terça-feira", "Quarta-feira", "Quinta-feira", "Sexta-feira", "Sábado"];
    const novasLinhas = [];
    Object.keys(agendaMemoria).sort().forEach(key => {
      const partes = key.split("_");
      if (partes.length !== 2) throw new Error("Slot de agenda inválido: " + key);
      const dataIso = partes[0], turno = partes[1];
      if (!datasPermitidas.has(dataIso)) throw new Error("A data " + dataIso + " não pertence à semana selecionada.");
      if (!["Manhã", "Tarde", "Noite", "Afastamento"].includes(turno)) throw new Error("Turno inválido: " + turno);
      const item = agendaMemoria[key];
      if (!item || typeof item !== "object") throw new Error("Conteúdo inválido no slot " + key);
      const t1 = String(item.t1 || "").trim(), t2 = String(item.t2 || "").trim();
      if (!t1 && !t2) return;
      if (t1 && t2 && t1 === t2) throw new Error("O mesmo treino está duplicado no slot " + key);
      const dObj = new Date(dataIso + "T12:00:00");
      novasLinhas.push([idSemana, dataIso, nomesDias[dObj.getDay()] || "", turno, t1, t2, item.status || "Planejado"]);
    });

    // Remove exclusivamente as linhas cuja coluna A corresponde à semana salva.
    // Mantém uma cópia das linhas-alvo para restaurá-las se a gravação falhar.
    const dados = sheet.getDataRange().getValues();
    const linhasSemanaOriginais = dados.slice(1).filter(row => {
      const valorId = row[0];
      const idLinha = valorId instanceof Date ? Utilities.formatDate(valorId, tz, "yyyy-MM-dd") : String(valorId || "").trim().substring(0, 10);
      return idLinha === idSemana;
    });
    try {
      for (let i = dados.length - 1; i >= 1; i--) {
        const valorId = dados[i][0];
        const idLinha = valorId instanceof Date ? Utilities.formatDate(valorId, tz, "yyyy-MM-dd") : String(valorId || "").trim().substring(0, 10);
        if (idLinha === idSemana) sheet.deleteRow(i + 1);
      }
      if (novasLinhas.length) {
        const inicio = sheet.getLastRow() + 1;
        sheet.getRange(inicio, 1, novasLinhas.length, 7).setValues(novasLinhas);
      }
    } catch (erroGravacao) {
      // Reverte apenas o conteúdo da semana em edição; outras semanas ficam intactas.
      try {
        const atual = sheet.getDataRange().getValues();
        for (let i = atual.length - 1; i >= 1; i--) {
          const valorId = atual[i][0];
          const idLinha = valorId instanceof Date ? Utilities.formatDate(valorId, tz, "yyyy-MM-dd") : String(valorId || "").trim().substring(0, 10);
          if (idLinha === idSemana) sheet.deleteRow(i + 1);
        }
        if (linhasSemanaOriginais.length) sheet.getRange(sheet.getLastRow() + 1, 1, linhasSemanaOriginais.length, Math.max(7, linhasSemanaOriginais[0].length)).setValues(linhasSemanaOriginais.map(row => {
          const copia = row.slice(0, 7); while (copia.length < 7) copia.push(""); return copia;
        }));
      } catch (erroRollback) {
        throw new Error("Falha ao salvar a agenda e também ao restaurar a semana anterior. Preserve o backup e confira a aba Agenda. Detalhe: " + erroGravacao.message);
      }
      throw erroGravacao;
    }
    return "Pergaminho da semana salvo com sucesso!";
  } finally {
    lock.releaseLock();
  }
}

/**
 * Apaga todas as linhas de uma semana na aba Agenda.
 * @param {string} idSemana Segunda-feira da semana (AAAA-MM-DD).
 * @returns {string} Mensagem com quantas linhas saíram.
 */
function limparAgendaSemana(idSemana) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = obterAba_(ss, "Agenda");
  if (!sheet) throw new Error("Aba Agenda não encontrada.");
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(idSemana || ""))) throw new Error("Identificador da semana inválido.");
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) throw new Error("A agenda está sendo atualizada em outra operação. Tente novamente.");
  try {
    const tz = Session.getScriptTimeZone();
    const dados = sheet.getDataRange().getValues();
    let removidas = 0;
    for (let i = dados.length - 1; i >= 1; i--) {
      const valorId = dados[i][0];
      const rId = valorId instanceof Date ? Utilities.formatDate(valorId, tz, "yyyy-MM-dd") : String(valorId || "").trim().substring(0, 10);
      if (rId === idSemana) { sheet.deleteRow(i + 1); removidas++; }
    }
    return `Semana purificada com sucesso! (${removidas} registros removidos)`;
  } finally {
    lock.releaseLock();
  }
}
