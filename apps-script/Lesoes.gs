/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Tenda de Cura (lesões e relatório clínico)
 * ============================================================================
 * Aba Lesões: um registro por episódio de dor ou lesão, complementado depois com
 * laudo, link de exame e status clínico. A lesão ativa restringe o Planejador.
 */

/**
 * Dados do Relatório de Consulta (Tenda de Cura): episódios clínicos, resumo e carga de treino
 * por tipo de atividade no período. Só leitura.
 * @param {number} dias Dias para trás a partir de hoje (0 = todo o histórico).
 * @returns {{geradoEm: string, periodoDias: number, inicio: string, episodios: Object[], resumo: Object, carga: Object}}
 */
function getRelatorioMedico(dias) {
  return datComMemoria_(() => memRelatorioMedico_(dias));
}

/** Corpo de getRelatorioMedico: roda dentro de datComMemoria_ (v8.7). */
function memRelatorioMedico_(dias) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), tz = Session.getScriptTimeZone();
  const hojeIso = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
  const ms = 86400000;
  const isoDe = (d) => Utilities.formatDate(d, tz, "yyyy-MM-dd");
  const soma = (iso, n) => { const [a, m, d] = iso.split("-").map(Number); return isoDe(new Date(a, m - 1, d + n, 12)); };
  const nDias = Number(dias) || 0;
  const inicioIso = nDias > 0 ? soma(hojeIso, -nDias) : "1900-01-01";

  // --- classificação de sessões ---
  const biblioteca = getBibliotecaTreinos();
  const mapaCat = obterMapaCategoriasTreinos_(biblioteca);
  const grupoPorNome = {};
  biblioteca.forEach(t => { [t.nome, t.nomeExibicao].forEach(n => { grupoPorNome[normalizarChaveModalidade_(n)] = t.grupo; }); });
  const classificar = (nome) => {
    const bruto = normalizarChaveModalidade_(nome), limpo = normalizarChaveModalidade_(limparPrefixoTreino(nome));
    const cat = mapaCat[bruto] || mapaCat[limpo] || "";
    const texto = bruto + " " + limpo;
    let tipo = "Outro";
    if (/kung fu/.test(texto)) tipo = "Kung Fu";
    else if (/tai chi|chi kung/.test(texto)) tipo = "Tai Chi / Chi Kung";
    else if (cat === "futebol" || /futebol/.test(texto)) tipo = "Futebol";
    else if (cat === "fisioterapia" || /fisioterapia/.test(texto)) tipo = "Fisioterapia";
    else if (/pre-?hab|preven[cç][aã]o de tornozelo/.test(texto) || cat.indexOf("ativacao") >= 0) tipo = "Ativação / Pre-hab";
    else if (cat === "funcional" || /funcional/.test(texto)) tipo = "Funcional";
    else if (cat === "corrida" || /corrida|esteira|caminhada/.test(texto)) tipo = "Corrida / Caminhada";
    else if (cat === "cardio" || /bike/.test(texto)) tipo = "Bike / Cardio";
    else if (cat === "academia" || cat === "musculacao" || /(superiores|inferiores|full body)/.test(texto)) tipo = "Musculação";
    const g = String(grupoPorNome[bruto] || grupoPorNome[limpo] || "").toUpperCase();
    return { tipo: tipo, alto: g === "A", grupo: g };
  };

  // --- sessões do período (data + treino) e km ---
  const sessoes = {};   // chave -> { iso, treino, tipo, alto }
  let km = 0;
  (obterLinhasProgresso_(ss) || []).slice(1).forEach(r => {
    const iso = datIso_(r[0], tz);
    if (!iso || iso < soma(inicioIso, -8) || iso > hojeIso) return;   // 8 dias a mais para olhar a carga anterior ao 1º episódio
    const nome = limparPrefixoTreino(r[1]); if (!nome) return;
    const k = iso + "|" + nome.toLowerCase();
    if (!sessoes[k]) { const c = classificar(r[1]); sessoes[k] = { iso: iso, treino: nome, tipo: c.tipo, alto: c.alto }; }
    const un = normalizarChaveModalidade_(r[4]), ex = normalizarChaveModalidade_(r[2]);
    const v = parseFloat(String(r[3] || "0").replace(",", ".")) || 0;
    if (iso >= inicioIso && v > 0 && (un === "km" || (/corrida/.test(normalizarChaveModalidade_(r[1])) && /distancia/.test(ex)))) km += v;
  });
  const lista = Object.keys(sessoes).map(k => sessoes[k]).sort((a, b) => a.iso.localeCompare(b.iso));
  const noPeriodo = lista.filter(s => s.iso >= inicioIso);
  const porTipo = {};
  noPeriodo.forEach(s => { porTipo[s.tipo] = (porTipo[s.tipo] || 0) + 1; });
  const diasAtivos = {}; noPeriodo.filter(s => s.tipo !== "Ativação / Pre-hab").forEach(s => { diasAtivos[s.iso] = true; });
  const altoImpacto = noPeriodo.filter(s => s.alto).length;
  const fisio = noPeriodo.filter(s => s.tipo === "Fisioterapia").map(s => s.iso);

  // --- episódios clínicos ---
  const episodios = [];
  const abaLes = obterAba_(ss, "Lesões");
  if (abaLes) abaLes.getDataRange().getValues().slice(1).forEach(r => {
    if (!r[0]) return;
    const iso = datIso_(r[0], tz);
    if (iso < inicioIso || iso > hojeIso) return;
    const dor = normalizarNivelFuncionalDor(r[2]);
    const alta = r[9] ? datIso_(r[9], tz) : "";
    const ant = lista.filter(s => s.iso >= soma(iso, -7) && s.iso <= iso);
    const diasQuedaAlta = alta ? Math.round((new Date(alta + "T12:00:00") - new Date(iso + "T12:00:00")) / ms) : null;
    episodios.push({
      data: iso, atividade: limparPrefixoTreino(r[1]), dor: dor, inchaco: String(r[3] || "Não"), obs: String(r[4] || "").trim(),
      local: String(r[5] || "").trim(), grau: String(r[6] || "").trim(), linkRm: String(r[7] || "").trim(),
      status: String(r[8] || "").trim(), alta: alta, diasAteAlta: diasQuedaAlta,
      cargaAnterior: {
        sessoes: ant.length, altoImpacto: ant.filter(s => s.alto).length,
        lista: ant.map(s => s.iso.split("-").reverse().slice(0, 2).join("/") + " " + s.treino)
      }
    });
  });
  episodios.sort((a, b) => a.data.localeCompare(b.data));

  // --- afastamentos marcados na Agenda ---
  let diasAfastamento = 0;
  const abaAg = obterAba_(ss, "Agenda");
  if (abaAg) abaAg.getDataRange().getValues().slice(1).forEach(r => {
    if (String(r[6] || "").trim() !== "Afastamento_Lesao" || !r[1]) return;
    const iso = datIso_(r[1], tz); if (iso >= inicioIso && iso <= hojeIso) diasAfastamento++;
  });

  // --- resumo ---
  const contar = (campo) => { const m = {}; episodios.forEach(e => { const k = e[campo] || "(não informado)"; m[k] = (m[k] || 0) + 1; }); return Object.keys(m).map(k => ({ nome: k, qtd: m[k] })).sort((a, b) => b.qtd - a.qtd); };
  const ativo = episodios.filter(e => !e.alta && e.dor >= 2).slice(-1)[0] || null;
  const comRm = episodios.filter(e => e.linkRm).slice(-1)[0] || null;
  const primeiraSessao = noPeriodo.length ? noPeriodo[0].iso : hojeIso;   // não divide por semanas anteriores ao primeiro registro
  const semanas = Math.max(1, (new Date(hojeIso + "T12:00:00") - new Date(primeiraSessao + "T12:00:00")) / ms / 7);
  return {
    geradoEm: hojeIso, periodoDias: nDias, inicio: nDias > 0 ? inicioIso : primeiraSessao,
    episodios: episodios,
    resumo: {
      totalEpisodios: episodios.length, nivel3: episodios.filter(e => e.dor >= 3).length, nivel2: episodios.filter(e => e.dor === 2).length,
      comInchaco: episodios.filter(e => /^sim/i.test(e.inchaco)).length,
      porLocal: contar("local"), porAtividade: contar("atividade"),
      emAndamento: ativo ? { data: ativo.data, local: ativo.local, status: ativo.status, grau: ativo.grau } : null,
      ultimoExame: comRm ? { data: comRm.data, grau: comRm.grau, link: comRm.linkRm } : null,
      diasAfastamento: diasAfastamento
    },
    carga: {
      sessoes: noPeriodo.length, diasAtivos: Object.keys(diasAtivos).length, sessoesPorSemana: Math.round(noPeriodo.length / semanas * 10) / 10,
      porTipo: Object.keys(porTipo).map(k => ({ tipo: k, qtd: porTipo[k] })).sort((a, b) => b.qtd - a.qtd),
      altoImpacto: altoImpacto, km: Math.round(km * 10) / 10,
      fisioterapia: { sessoes: fisio.length, ultima: fisio.length ? fisio[fisio.length - 1] : "" }
    }
  };
}

/**
 * Normaliza o nível de dor para a escala funcional 0–3 (aceita número ou texto antigo).
 * @param {*} valorBruto Valor da coluna "Nível de Dor".
 * @returns {number} 0 (sem dor), 1 (incômodo), 2 (alerta) ou 3 (lesão).
 */
function normalizarNivelFuncionalDor(valorBruto) {
  if (valorBruto === null || valorBruto === undefined || valorBruto === "") return 0;
  const str = String(valorBruto).trim();

  if (str.startsWith("0") || str.toLowerCase().includes("zero")) return 0;
  if (str.startsWith("1") && str.length > 2) return 1;
  if (str.startsWith("2") && str.length > 2) return 2;
  if (str.startsWith("3") && str.length > 2) return 3;

  const num = Number(str);
  if (isNaN(num)) return 0;
  if (num <= 0) return 0;
  if (num <= 3) return num;
  if (num <= 4) return 2;
  return 3;
}

/**
 * Garante as colunas clínicas da aba Lesões (Local_Afetado, Grau_Laudo, Link_RM,
 * Status_Clinico, Data_Alta), criando as que faltarem.
 * @param {Sheet} sheet Aba Lesões.
 */
function garantirCabecalhosClinicos(sheet) {
  try {
    const lastCol = sheet.getLastColumn();
    if (lastCol < 10) {
      const headersAtuais = sheet.getRange(1, 1, 1, 10).getValues()[0];
      const padrao = [
        "Data",
        "Treino",
        "Nível de Dor (0-3)",
        "Houve Inchaço?",
        "Observações",
        "Local_Afetado",
        "Grau_Laudo",
        "Link_RM",
        "Status_Clinico",
        "Data_Alta"
      ];
      let mudou = false;
      for (let c = 0; c < 10; c++) {
        if (!headersAtuais[c]) {
          headersAtuais[c] = padrao[c];
          mudou = true;
        }
      }
      if (mudou) {
        sheet.getRange(1, 1, 1, 10).setValues([headersAtuais]);
      }
    }
  } catch (e) {
    // Continua sem bloquear
  }
}

/**
 * Cria um registro clínico ou complementa o mais recente (laudo, link de exame, status, alta).
 * @param {{rowIndex?: number, dataIso?: string, treino?: string, dor?: number, inchaco?: string, observacoes?: string,
 *   localAfetado?: string, grauLaudo?: string, linkRm?: string, statusClinico?: string, dataAlta?: string}} payload
 *   Dados do formulário. Com rowIndex, complementa a linha existente; sem, cria um registro novo.
 * @returns {{sucesso: boolean, lesoes: Object[]}} Lista atualizada (ver getLesoesRecentes).
 */
function salvarOuComplementarDossieLesao(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = obterAba_(ss, "Lesões");
  if (!sheet) throw new Error("Aba 'Lesões' não encontrada.");

  garantirCabecalhosClinicos(sheet);

  const tz = Session.getScriptTimeZone();
  const dataIso = payload.dataIso || Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
  const treino = payload.treino || "Avaliação Médica";
  const nivelDor = payload.dor !== undefined ? Number(payload.dor) : 3;
  const inchaco = payload.inchaco || "Não";
  const obs = payload.observacoes || "";
  const localAfetado = payload.localAfetado || "Tornozelo";
  const grauLaudo = payload.grauLaudo || (nivelDor === 3 ? "Aguardando Exame / RM" : "");
  const linkRm = payload.linkRm || "";
  const statusClinico = payload.statusClinico || "Restrição Parcial (Só Superiores)";
  let dataAlta = payload.dataAlta || "";

  if (statusClinico === "Alta / Recuperado" && !dataAlta) {
    dataAlta = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
  }

  const rowIndex = Number(payload.rowIndex) || 0;
  if (rowIndex >= 2 && rowIndex <= sheet.getLastRow()) {
    sheet.getRange(rowIndex, 1, 1, 10).setValues([[
      dataIso,
      treino,
      nivelDor,
      inchaco,
      obs,
      localAfetado,
      grauLaudo,
      linkRm,
      statusClinico,
      dataAlta
    ]]);
  } else {
    sheet.appendRow([
      dataIso,
      treino,
      nivelDor,
      inchaco,
      obs,
      localAfetado,
      grauLaudo,
      linkRm,
      statusClinico,
      dataAlta
    ]);
  }

  return {
    sucesso: true,
    lesoes: getLesoesRecentes()
  };
}

/**
 * Histórico clínico (últimos 30 registros) com fase clínica, dias de afastamento (só nível 3)
 * e dados do laudo. A lesão ativa mais recente restringe o Planejador e a grade.
 * @returns {Object[]} Registros: {rowIndex, data, dataFmt, treino, dor, dorOriginal, inchaco, obs, localAfetado, grauLaudo,
 *   linkRm, statusClinico, ...}.
 */
function getLesoesRecentes() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = obterAba_(ss, "Lesões");
  if (!sheet) return [];

  const tz = Session.getScriptTimeZone();
  const dados = sheet.getDataRange().getValues();
  const registrosBrutos = [];

  // Lê todas as datas marcadas como Afastamento_Lesao na aba Agenda
  const datasAfastamentoSet = new Set();
  const sheetAgenda = obterAba_(ss, "Agenda");
  if (sheetAgenda) {
    const valsAg = sheetAgenda.getDataRange().getValues();
    for (let i = 1; i < valsAg.length; i++) {
      const st = String(valsAg[i][6] || "").trim();
      const tr = String(valsAg[i][4] || "").trim();
      const tn = String(valsAg[i][3] || "").trim();
      if (st === "Afastamento_Lesao" || tn === "Afastamento" || tr.includes("Afastamento")) {
        const dRaw = valsAg[i][1];
        if (dRaw) {
          const dIso = (dRaw instanceof Date)
            ? Utilities.formatDate(dRaw, tz, "yyyy-MM-dd")
            : String(dRaw).trim().substring(0, 10);
          datasAfastamentoSet.add(dIso);
        }
      }
    }
  }

  const rotinasCustom = obterMapaRotinasCustom();
  Object.keys(rotinasCustom).forEach(dIso => {
    if (String(rotinasCustom[dIso]).includes("Afastamento")) {
      datasAfastamentoSet.add(dIso);
    }
  });

  const datasAfastamentoList = Array.from(datasAfastamentoSet).sort();
  const hojeIso = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");

  for (let i = 1; i < dados.length; i++) {
    const dVal = dados[i][0];
    if (!dVal) continue;
    const dataIso = (dVal instanceof Date)
      ? Utilities.formatDate(dVal, tz, "yyyy-MM-dd")
      : String(dVal).trim().substring(0, 10);

    const dorBruta = dados[i][2];
    const dorNivel = normalizarNivelFuncionalDor(dorBruta);
    const localAfetado = String(dados[i][5] || "").trim() || (dorNivel >= 2 ? "Tornozelo" : "");
    const grauLaudo = String(dados[i][6] || "").trim() || (dorNivel === 3 ? "Aguardando Exame / RM" : "");
    const linkRm = String(dados[i][7] || "").trim();
    let statusClinico = String(dados[i][8] || "").trim();
    const rawAlta = dados[i][9];
    const dataAlta = rawAlta
      ? ((rawAlta instanceof Date) ? Utilities.formatDate(rawAlta, tz, "yyyy-MM-dd") : String(rawAlta).trim().substring(0, 10))
      : "";

    if (!statusClinico) {
      if (dorNivel === 3) {
        statusClinico = dataAlta ? "Alta / Recuperado" : "Restrição Parcial (Só Superiores)";
      } else if (dorNivel === 2) {
        statusClinico = "Alerta Leve (Cautela)";
      } else {
        statusClinico = "Recuperado";
      }
    }

    registrosBrutos.push({
      rowIndex: i + 1,
      data: dataIso,
      dataFmt: dataIso.split('-').reverse().join('/'),
      treino: String(dados[i][1] || ""),
      dor: dorNivel,
      dorOriginal: dorBruta,
      inchaco: String(dados[i][3] || "Não"),
      obs: String(dados[i][4] || ""),
      localAfetado: localAfetado,
      grauLaudo: grauLaudo,
      linkRm: linkRm,
      statusClinico: statusClinico,
      dataAlta: dataAlta,
      diasAfastamento: 0
    });
  }

  // Calcula os dias de afastamento ESTRITAMENTE para lesões de Nível 3 (que exigem exame/médico)
  const indicesNivel3 = [];
  registrosBrutos.forEach((reg, idx) => {
    if (reg.dor === 3) indicesNivel3.push(idx);
  });

  indicesNivel3.forEach((idxReg, pos) => {
    const reg = registrosBrutos[idxReg];
    const proxIdxNivel3 = (pos + 1 < indicesNivel3.length) ? indicesNivel3[pos + 1] : -1;
    const limiteSuperior = reg.dataAlta
      ? reg.dataAlta
      : (proxIdxNivel3 !== -1 ? registrosBrutos[proxIdxNivel3].data : "2099-12-31");

    reg.diasAfastamento = datasAfastamentoList.filter(d => d >= reg.data && d <= limiteSuperior).length;
  });

  return registrosBrutos.slice(-30);
}
