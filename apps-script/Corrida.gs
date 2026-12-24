/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Corrida: perfil e dados do Plano da prova
 * ============================================================================
 * O perfil NÃO é digitado: sai do histórico real (Sessões + Séries). Assim o
 * plano se adapta sozinho à fadiga, ao volume recente e ao tempo sem correr.
 *
 * Funções usadas pelo app:
 *   • getPlanoCorridaDados()  — perfil + próxima prova, numa ida só ao servidor
 *   • getPerfilCorrida()      — só o perfil
 */

/** Quanto tempo de histórico olhar, em dias. */
const COR_JANELA_DIAS = 180;
/** Abaixo disso a corrida não conta como "volume" (é aquecimento, teste de esteira etc.). */
const COR_KM_VOLUME = 5;

/**
 * IDs dos exercícios de corrida, pela coluna Grupo do catálogo (com o nome como reserva).
 * @param {Spreadsheet} ss Planilha.
 * @returns {Object<string, boolean>} Exercicio_ID → true.
 */
function corExerciciosDeCorrida_(ss) {
  const ids = {};
  const aba = obterAba_(ss, EST_ABAS.exercicios);
  if (!aba || aba.getLastRow() < 2) return ids;
  const nCols = Math.max(11, aba.getLastColumn());
  const dados = aba.getRange(1, 1, aba.getLastRow(), nCols).getValues();
  const cab = dados[0].map(v => String(v || "").trim().toLowerCase());
  const colGrupo = cab.indexOf("grupo");
  for (let i = 1; i < dados.length; i++) {
    const id = String(dados[i][0] || "").trim();
    const nome = String(dados[i][1] || "").trim();
    if (!id || !nome) continue;
    const grupo = colGrupo >= 0 ? String(dados[i][colGrupo] || "").trim().toLowerCase() : "";
    const ehCorrida = grupo === "corrida" || /^(corrida|esteira)\b/i.test(nome);
    if (ehCorrida && !/caminhada/i.test(nome)) ids[id] = nome;
  }
  return ids;
}

/**
 * Perfil de corrida calculado do histórico (Séries com distância).
 * @returns {{corridas: Object[], maiorKm: number, maiorIso: string, maiorRitmoSeg: number, ritmoMedioSeg: number,
 *   kmUltimas4Semanas: number, semanasSemCorrer: ?number, semanasSemVolume: ?number, totalCorridas: number}}
 */
function getPerfilCorrida() {
  const vazio = { corridas: [], maiorKm: 0, maiorIso: "", maiorRitmoSeg: 0, ritmoMedioSeg: 0,
    kmUltimas4Semanas: 0, semanasSemCorrer: null, semanasSemVolume: null, totalCorridas: 0 };
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = Session.getScriptTimeZone();
    const hojeIso = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
    const limiteIso = Utilities.formatDate(new Date(new Date().getTime() - COR_JANELA_DIAS * 86400000), tz, "yyyy-MM-dd");

    const exCorrida = corExerciciosDeCorrida_(ss);
    const m = datCarregar_(ss);
    const porSessao = {};
    m.series.forEach(s => { if (exCorrida[s.ex]) (porSessao[s.sessao] = porSessao[s.sessao] || []).push(s); });

    const corridas = [];
    m.sessoes.forEach(se => {
      const lista = porSessao[se.id];
      if (!lista || !lista.length) return;
      if (!se.iso || se.iso < limiteIso || se.iso > hojeIso) return;
      let km = 0, tempoSeg = 0;
      lista.forEach(s => {
        const d = Number(s.dist); if (!isNaN(d) && d > 0) km += d;
        const t = Number(s.tempo); if (!isNaN(t) && t > 0) tempoSeg += t;
      });
      if (km <= 0) return;
      const ficha = m.fichas[se.ficha];
      corridas.push({
        iso: se.iso,
        km: Math.round(km * 100) / 100,
        tempoSeg: Math.round(tempoSeg),
        ritmoSeg: tempoSeg > 0 ? Math.round(tempoSeg / km) : 0,
        ficha: ficha ? ficha.nome : ""
      });
    });
    corridas.sort((a, b) => b.iso.localeCompare(a.iso));
    if (!corridas.length) return vazio;

    const difSemanas = iso => Math.floor(Math.round((new Date(hojeIso + "T12:00:00") - new Date(iso + "T12:00:00")) / 86400000) / 7);
    const comVolume = corridas.filter(c => c.km >= COR_KM_VOLUME);

    // Maior distância recente e o ritmo dela
    let maior = corridas[0];
    corridas.forEach(c => { if (c.km > maior.km) maior = c; });

    // Ritmo médio: ponderado por km, só corridas com volume e cronometradas, nas últimas 12 semanas
    const limiteRitmoIso = Utilities.formatDate(new Date(new Date().getTime() - 84 * 86400000), tz, "yyyy-MM-dd");
    const paraRitmo = comVolume.filter(c => c.ritmoSeg > 0 && c.iso >= limiteRitmoIso);
    const fonteRitmo = paraRitmo.length ? paraRitmo : comVolume.filter(c => c.ritmoSeg > 0);
    let ritmoMedio = 0;
    if (fonteRitmo.length) {
      const somaKm = fonteRitmo.reduce((a, c) => a + c.km, 0);
      ritmoMedio = Math.round(fonteRitmo.reduce((a, c) => a + c.ritmoSeg * c.km, 0) / somaKm);
    }

    const iso28 = Utilities.formatDate(new Date(new Date().getTime() - 28 * 86400000), tz, "yyyy-MM-dd");
    return {
      corridas: corridas.slice(0, 30),
      maiorKm: maior.km,
      maiorIso: maior.iso,
      maiorRitmoSeg: maior.ritmoSeg,
      ritmoMedioSeg: ritmoMedio,
      kmUltimas4Semanas: Math.round(corridas.filter(c => c.iso >= iso28).reduce((a, c) => a + c.km, 0) * 10) / 10,
      semanasSemCorrer: difSemanas(corridas[0].iso),
      semanasSemVolume: comVolume.length ? difSemanas(comVolume[0].iso) : 8,
      totalCorridas: corridas.length
    };
  } catch (e) {
    console.error("getPerfilCorrida: " + e.toString());
    return vazio;
  }
}

/**
 * Perfil de corrida + a próxima prova de corrida pendente + estado do Modo Prova,
 * para o app montar o Plano da prova numa ida só (o plano semana a semana é calculado no cliente).
 * @returns {{hojeIso: string, perfil: Object, prova: ?{nome: string, dataIso: string, km: number, metaTempo: string, rowIndex: number}, modoProva?: Object}}
 */
function getPlanoCorridaDados() {
  try {
    const tz = Session.getScriptTimeZone();
    const hojeIso = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
    const provas = listarDesafiosNormalizados_()
      .filter(d => d.status !== "Concluído" && /corrida/i.test(d.tipo || "") && d.dataIso && d.dataIso >= hojeIso)
      .sort((a, b) => a.dataIso.localeCompare(b.dataIso));
    const p = provas[0] || null;
    return {
      hojeIso: hojeIso,
      perfil: getPerfilCorrida(),
      prova: p ? { nome: p.nome, dataIso: p.dataIso, km: Number(p.distanciaKm) || 0,
        metaTempo: p.metaTempo || "", rowIndex: p.rowIndex } : null,
      modoProva: exaModoProva_()                       // v7.4
    };
  } catch (e) {
    console.error("getPlanoCorridaDados: " + e.toString());
    return { hojeIso: "", perfil: getPerfilCorrida(), prova: null };
  }
}

/**
 * Garante as colunas Distancia_km e Meta_Tempo na aba Desafios (roda ao salvar um desafio).
 * @param {Sheet} sheet Aba Desafios.
 */
function corGarantirColunasDesafios_(sheet) {
  if (!sheet) return;
  const nCols = Math.max(6, sheet.getLastColumn());
  const cab = sheet.getRange(1, 1, 1, nCols).getValues()[0].map(v => String(v || "").trim().toLowerCase());
  const faltando = [];
  if (cab.indexOf("distancia_km") < 0 && cab.indexOf("distância_km") < 0) faltando.push("Distancia_km");
  if (cab.indexOf("meta_tempo") < 0) faltando.push("Meta_Tempo");
  if (!faltando.length) return;
  let col = nCols;
  // escreve depois da última coluna que tem cabeçalho
  while (col > 0 && !String(sheet.getRange(1, col).getValue() || "").trim()) col--;
  faltando.forEach((nome, i) => sheet.getRange(1, col + 1 + i).setValue(nome));
  SpreadsheetApp.flush();
}
