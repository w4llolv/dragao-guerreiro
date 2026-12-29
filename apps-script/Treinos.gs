/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Registro de treinos
 * ============================================================================
 * Grava a execução de um treino (Sessões + Séries via Dados.gs, relato clínico em
 * Lesões e status Concluído na Agenda), com reversão completa em caso de erro,
 * e desfaz o registro de um treino.
 */

/**
 * Salva a execução de um treino numa única chamada: séries em Sessões/Séries, relato clínico
 * em Lesões (se houver) e status "Concluído" nos slots da Agenda daquele dia.
 * Valida tudo antes de escrever, usa lock contra gravações simultâneas e, se qualquer passo falhar,
 * desfaz o que esta tentativa escreveu.
 * @param {{dataIso: string, nomeTreino: string, horaInicio?: string, horaFim?: string, pernas?: string,
 *   itens: Array<{exercicio: string, valor: number, unidade: string, observacao: string, substitui?: string, tempoSeg?: number, teste?: boolean, nota?: string, circuito?: Array<{partes: Array<{id: string, reps: number}>}>}>,
 *   clinico?: {dor: number, inchaco?: string, observacoes?: string, localAfetado?: string, linkRm?: string}}} payload
 *   Dados da tela de execução. pernas = "leves" | "ok" | "pesadas"; dor de 0 a 3.
 * @returns {{sucesso: boolean, mensagem: string, clinicoSalvo: boolean}}
 * @throws {Error} Dados inválidos ou falha na gravação (já revertida).
 */
function salvarExecucaoCompleta(payload) {
  if (!payload || !Array.isArray(payload.itens) || !payload.itens.length) {
    throw new Error("Não há registros de treino para salvar.");
  }
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) throw new Error("O sistema está salvando outra operação. Tente novamente em alguns segundos.");

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetLes = obterAba_(ss, "Lesões");

  let lesStart = 0, lesCount = 0;
  let regNovo = null;
  const statusAgendaAlterados = [];
  try {
    const tz = Session.getScriptTimeZone();
    const dataIso = String(payload.dataIso || Utilities.formatDate(new Date(), tz, "yyyy-MM-dd"));
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dataIso)) throw new Error("Data da execução inválida.");
    const nomeTreino = String(payload.nomeTreino || "Treino").trim();
    if (!nomeTreino) throw new Error("Nome do treino não informado.");

    const linhas = payload.itens.map(item => {
      if (!item || !String(item.exercicio || "").trim()) throw new Error("Foi encontrado um exercício sem nome.");
      const valor = Number(String(item.valor ?? 0).replace(',', '.'));
      if (!Number.isFinite(valor) || valor < 0) throw new Error("Valor inválido no exercício " + item.exercicio + ".");
      return [dataIso, nomeTreino, String(item.exercicio).trim(), valor, String(item.unidade || ""), String(item.observacao || "")];
    });

    // v8.6: voltas de um circuito, só com as partes feitas
    const circuitoDoItem = item => !Array.isArray(item.circuito) ? null : item.circuito.map(v => ({
      partes: ((v && v.partes) || []).map(p => ({ id: String(p.id || "").trim().toUpperCase(), reps: Math.round(Number(p.reps)) || 0 })).filter(p => p.id && p.reps > 0)
    })).filter(v => v.partes.length);

    const clin = payload.clinico || null;
    if (clin) {
      if (!sheetLes) throw new Error("Aba 'Lesões' não encontrada; o registro clínico não foi salvo.");
      const dor = Number(clin.dor) || 0;
      if (dor < 0 || dor > 3) throw new Error("Nível de dor inválido.");
      garantirCabecalhosClinicos(sheetLes);
    }

    // Sessões + Séries (gravarExecucaoNova_ devolve o que escreveu, para reverter em caso de erro)
    const hInicio = /^\d{2}:\d{2}$/.test(String(payload.horaInicio || "")) ? String(payload.horaInicio) : "";
    const hFim = /^\d{2}:\d{2}$/.test(String(payload.horaFim || "")) ? String(payload.horaFim) : "";
    // Termômetro de pernas ("leves" | "ok" | "pesadas"), opcional
    const pernas = ["leves", "ok", "pesadas"].indexOf(String(payload.pernas || "")) >= 0 ? String(payload.pernas) : "";
    regNovo = gravarExecucaoNova_(ss, dataIso, nomeTreino, linhas.map((l, i) => ({ exercicio: l[2], valor: l[3], unidade: l[4], observacao: l[5], substitui: String(payload.itens[i].substitui || "").trim(), tempoSeg: Number(payload.itens[i].tempoSeg) || 0, teste: payload.itens[i].teste === true, nota: String(payload.itens[i].nota || "").replace(/[\[\]|]/g, " ").trim().slice(0, 140), circuito: circuitoDoItem(payload.itens[i]) })), "app", { inicio: hInicio, fim: hFim, pernas: pernas });

    if (clin) {
      const dor = Number(clin.dor) || 0;
      const localAfetado = clin.localAfetado || (dor >= 2 ? "Tornozelo" : "");
      const grauInicial = dor === 3 ? "Aguardando Exame / RM" : "";
      const statusInicial = dor === 3 ? "Restrição Parcial (Só Superiores)" : (dor === 2 ? "Alerta Leve (Cautela)" : "Recuperado");
      lesStart = sheetLes.getLastRow() + 1;
      lesCount = 1;
      sheetLes.getRange(lesStart, 1, 1, 10).setValues([[
        dataIso, nomeTreino, dor, clin.inchaco || "Não", clin.observacoes || "",
        localAfetado, grauInicial, clin.linkRm || "", statusInicial, ""
      ]]);
    }

    // Atualiza somente os slots correspondentes à execução salva.
    const sheetAgenda = obterAba_(ss, "Agenda");
    if (sheetAgenda) {
      const rows = sheetAgenda.getDataRange().getValues();
      const nomeLimpo = limparPrefixoTreino(nomeTreino).toLowerCase();
      for (let i = 1; i < rows.length; i++) {
        const rData = rows[i][1];
        if (!rData) continue;
        const rIso = rData instanceof Date ? Utilities.formatDate(rData, tz, "yyyy-MM-dd") : String(rData).trim().substring(0, 10);
        if (rIso !== dataIso) continue;
        const t1 = limparPrefixoTreino(rows[i][4]).toLowerCase();
        const t2 = limparPrefixoTreino(rows[i][5]).toLowerCase();
        if (t1 === nomeLimpo || t2 === nomeLimpo) {
          statusAgendaAlterados.push({ linha: i + 1, valorAnterior: rows[i][6] });
          sheetAgenda.getRange(i + 1, 7).setValue("Concluído");
        }
      }
    }

    return { sucesso: true, mensagem: "Treino e registros complementares salvos com sucesso.", clinicoSalvo: !!clin };
  } catch (e) {
    // Reverte apenas as alterações desta tentativa; não limpa nem reescreve a planilha.
    try { statusAgendaAlterados.forEach(item => obterAba_(ss, "Agenda").getRange(item.linha, 7).setValue(item.valorAnterior)); } catch (_) {}
    try { if (lesCount && lesStart) sheetLes.deleteRows(lesStart, lesCount); } catch (_) {}
    try { reverterExecucaoNova_(ss, regNovo); } catch (_) {}
    throw new Error("Não foi possível concluir o salvamento: " + (e.message || e));
  } finally {
    lock.releaseLock();
  }
}

/**
 * Desfaz o registro de um treino: apaga a sessão e as séries daquele dia e, se o outro treino
 * do mesmo turno também não tiver registro, volta o slot da Agenda para "Planejado".
 * @param {string} dataIso Data do treino (AAAA-MM-DD).
 * @param {string} nomeTreino Nome da ficha.
 * @returns {{sucesso: boolean, mensagem: string, dataIso?: string, nomeTreino?: string}}
 */
function excluirRegistroTreino(dataIso, nomeTreino) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { sucesso: false, mensagem: "O sistema está ocupado. Tente de novo em alguns segundos." };
  try {
    const data = String(dataIso || "").trim();
    const treino = String(nomeTreino || "").trim();
    if (!/^\d{4}-\d{2}-\d{2}$/.test(data)) return { sucesso: false, mensagem: "Data inválida." };
    if (!treino) return { sucesso: false, mensagem: "Informe o treino." };

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = Session.getScriptTimeZone();
    const alvo = limparPrefixoTreino(treino).toLowerCase();
    // 1) Sessões/Séries
    const r = datExcluirSessao_(ss, data, treino);
    const sessoes = r.sessoes, series = r.series;

    if (!sessoes) {
      return { sucesso: false, mensagem: "Não encontrei registro desse treino nesta data." };
    }

    // 2) Agenda: só volta para Planejado se o outro treino da linha também não tiver registro
    const agenda = obterAba_(ss, "Agenda");
    let agendaAjustada = false;
    if (agenda && agenda.getLastRow() > 1) {
      const rows = agenda.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        const rData = rows[i][1];
        if (!rData) continue;
        const rIso = rData instanceof Date ? Utilities.formatDate(rData, tz, "yyyy-MM-dd") : String(rData).trim().substring(0, 10);
        if (rIso !== data) continue;
        const t1 = String(rows[i][4] || "").trim(), t2 = String(rows[i][5] || "").trim();
        const casa1 = t1 && limparPrefixoTreino(t1).toLowerCase() === alvo;
        const casa2 = t2 && limparPrefixoTreino(t2).toLowerCase() === alvo;
        if (!casa1 && !casa2) continue;
        const outro = casa1 ? t2 : t1;
        const outroAindaFeito = outro ? datTemSessao_(ss, data, outro) : false;
        if (!outroAindaFeito && /conclu/i.test(String(rows[i][6] || ""))) {
          agenda.getRange(i + 1, 7).setValue("Planejado");
          agendaAjustada = true;
        }
      }
    }

    const msg = "Registro desfeito: " + sessoes + " sessão(ões) e " + series + " série(s)" + (agendaAjustada ? ". A Agenda voltou para Planejado." : ".");
    console.log(msg + " [" + data + " · " + treino + "]");
    return { sucesso: true, mensagem: msg, dataIso: data, nomeTreino: treino };
  } catch (e) {
    console.error("Erro em excluirRegistroTreino: " + e.toString());
    return { sucesso: false, mensagem: e.message };
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}
