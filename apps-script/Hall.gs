/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Sagrado Hall (desafios, metas e conquistas)
 * ============================================================================
 * Desafios (aba Desafios), metas mensais (aba Config, colunas A e B), conquistas do
 * mês ou do ano (getDadosConquistas) e o detalhe de cada modalidade
 * (getDetalheModalidadeHall). Cada sessão é classificada pela regra da ficha
 * (Fichas › Conta_Dia_Ativo, Conta_Musculacao, Meta_Hall) e, nas fichas antigas
 * sem regra, pelo nome e pela categoria.
 */

/**
 * Lê a aba Desafios (com tolerância a datas em texto ou Date) e normaliza cada linha.
 * Ordena pendentes por data e calcula os dias restantes.
 * @returns {Array<{rowIndex: number, dataIso: string, dataFmt: string, nome: string, tipo: string, diasRestantes: number,
 *   status: string, dataConclusaoFmt: string, dataConclusaoIso: string, observacoes: string, distanciaKm: number,
 *   metaTempo: string, podeConcluir: boolean}>}
 */
function listarDesafiosNormalizados_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = obterAba_(ss, "Desafios");
  if (!sheet) return [];

  const tz = Session.getScriptTimeZone();
  const hoje = new Date();
  hoje.setHours(0, 0, 0, 0);
  const dados = sheet.getDataRange().getValues();
  if (!dados || dados.length < 2) return [];

  const cabecalhos = dados[0].map(v => String(v || '').trim().toLowerCase());
  const colStatus = cabecalhos.indexOf('status');
  const colConclusao = cabecalhos.indexOf('data_conclusao');
  const colObservacoes = cabecalhos.indexOf('observações') >= 0
    ? cabecalhos.indexOf('observações')
    : cabecalhos.indexOf('observacoes');
  const possuiCamposConclusao = colStatus >= 0 && colConclusao >= 0;
  const acharCol = (...nomes) => { for (const n of nomes) { const i = cabecalhos.indexOf(n); if (i >= 0) return i; } return -1; };
  const colDistancia = acharCol('distancia_km', 'distância_km', 'distancia', 'distância');
  const colMetaTempo = acharCol('meta_tempo', 'meta tempo');
  const desafios = [];

  for (let i = 1; i < dados.length; i++) {
    const linha = dados[i];
    const rawDate = linha[0];
    const nome = String(linha[1] || '').trim();
    const tipo = String(linha[2] || '').trim();
    if (!nome) continue;

    let dObj = rawDate instanceof Date ? new Date(rawDate) : new Date(String(rawDate || '').trim() + 'T00:00:00');
    if (!rawDate || isNaN(dObj.getTime())) dObj = null;
    if (dObj) dObj.setHours(0, 0, 0, 0);

    const diffDias = dObj ? Math.round((dObj.getTime() - hoje.getTime()) / 86400000) : null;
    const statusBruto = colStatus >= 0 ? String(linha[colStatus] || '').trim() : '';
    const status = /conclu[ií]do/i.test(statusBruto) ? 'Concluído' : 'Pendente';
    const rawConclusao = colConclusao >= 0 ? linha[colConclusao] : null;
    let dataConclusaoFmt = '';
    let dataConclusaoIso = '';
    if (rawConclusao) {
      const dc = rawConclusao instanceof Date ? new Date(rawConclusao) : new Date(rawConclusao);
      if (!isNaN(dc.getTime())) {
        dataConclusaoFmt = Utilities.formatDate(dc, tz, 'dd/MM/yyyy');
        dataConclusaoIso = Utilities.formatDate(dc, tz, 'yyyy-MM-dd');
      }
    }

    desafios.push({
      rowIndex: i + 1,
      dataIso: dObj ? Utilities.formatDate(dObj, tz, 'yyyy-MM-dd') : '',
      dataFmt: dObj ? Utilities.formatDate(dObj, tz, 'dd/MM/yyyy') : 'Data a definir',
      nome: nome,
      tipo: tipo,
      diasRestantes: diffDias,
      status: status,
      dataConclusaoFmt: dataConclusaoFmt,
      dataConclusaoIso: dataConclusaoIso,
      observacoes: colObservacoes >= 0 ? String(linha[colObservacoes] || '').trim() : '',
      distanciaKm: colDistancia >= 0 ? (Number(String(linha[colDistancia] || '').replace(',', '.')) || 0) : 0,
      metaTempo: colMetaTempo >= 0 ? String(linha[colMetaTempo] || '').trim() : '',
      podeConcluir: possuiCamposConclusao && status !== 'Concluído'
    });
  }
  return desafios;
}

/**
 * Desafios pendentes, do mais próximo ao mais distante (Palácio, Planejador e destaque do Hall).
 * @returns {Object[]} Mesmo formato de listarDesafiosNormalizados_.
 */
function getDesafiosFuturos() {
  try {
    return listarDesafiosNormalizados_()
      .filter(d => d.status !== 'Concluído')
      .sort((a, b) => {
        if (a.diasRestantes === null) return 1;
        if (b.diasRestantes === null) return -1;
        return a.diasRestantes - b.diasRestantes;
      });
  } catch (e) {
    console.error('Erro ao carregar desafios pendentes: ' + e.message);
    return [];
  }
}

/**
 * Histórico paginado dos desafios concluídos, do mais recente ao mais antigo
 * (data de conclusão; na falta, data do evento e linha).
 * @param {number} offset Quantos pular.
 * @param {number} limite Quantos trazer (1 a 20).
 * @returns {{sucesso: boolean, items: Object[], total: number, offset: number, limite: number, hasMore: boolean}}
 */
function getDesafiosConcluidosPaginado(offset, limite) {
  try {
    const inicio = Math.max(0, Number(offset) || 0);
    const tamanho = Math.min(20, Math.max(1, Number(limite) || 3));
    const todos = listarDesafiosNormalizados_()
      .filter(d => d.status === 'Concluído')
      .sort((a, b) => {
        const da = a.dataConclusaoIso || a.dataIso || '';
        const db = b.dataConclusaoIso || b.dataIso || '';
        if (da !== db) return db.localeCompare(da);
        return b.rowIndex - a.rowIndex;
      });
    const items = todos.slice(inicio, inicio + tamanho);
    return {
      sucesso: true,
      items: items,
      total: todos.length,
      offset: inicio,
      limite: tamanho,
      hasMore: inicio + items.length < todos.length
    };
  } catch (e) {
    console.error('Erro ao carregar histórico de desafios: ' + e.message);
    return { sucesso: false, items: [], total: 0, offset: 0, limite: 3, hasMore: false };
  }
}

/**
 * Marca um desafio como concluído, com data e comentário.
 * @param {number} rowIndex Linha do desafio na aba Desafios.
 * @param {string} dataConclusaoIso Data da conclusão (AAAA-MM-DD).
 * @param {string} observacoes Comentário (resultado, como foi).
 * @returns {{sucesso: boolean, mensagem: string, desafios?: Object[], jaConcluido?: boolean}}
 */
function marcarDesafioConcluido(rowIndex, dataConclusaoIso, observacoes) {
  const lock = LockService.getScriptLock();
  try {
    const linha = Number(rowIndex);
    if (!Number.isInteger(linha) || linha < 2) {
      return { sucesso: false, mensagem: 'Registro de desafio inválido.' };
    }
    const dataTexto = String(dataConclusaoIso || '').trim();
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dataTexto)) {
      return { sucesso: false, mensagem: 'Informe uma data de conclusão válida.' };
    }
    const partes = dataTexto.split('-').map(Number);
    const dataConclusao = new Date(partes[0], partes[1] - 1, partes[2], 12, 0, 0);
    if (dataConclusao.getFullYear() !== partes[0] || dataConclusao.getMonth() !== partes[1] - 1 || dataConclusao.getDate() !== partes[2]) {
      return { sucesso: false, mensagem: 'A data informada não é válida.' };
    }

    lock.waitLock(10000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = obterAba_(ss, 'Desafios');
    if (!sheet) return { sucesso: false, mensagem: 'A aba Desafios não foi encontrada.' };
    if (linha > sheet.getLastRow()) return { sucesso: false, mensagem: 'Registro de desafio não encontrado.' };

    const ultimaColuna = sheet.getLastColumn();
    const cabecalhos = sheet.getRange(1, 1, 1, ultimaColuna).getValues()[0].map(v => String(v || '').trim().toLowerCase());
    const colStatus = cabecalhos.indexOf('status') + 1;
    const colConclusao = cabecalhos.indexOf('data_conclusao') + 1;
    const colObservacoes = (cabecalhos.indexOf('observações') >= 0 ? cabecalhos.indexOf('observações') : cabecalhos.indexOf('observacoes')) + 1;
    if (!colStatus || !colConclusao) {
      return { sucesso: false, mensagem: 'A aba Desafios precisa conter Status e Data_Conclusao.' };
    }

    const nome = String(sheet.getRange(linha, 2).getValue() || '').trim();
    if (!nome) return { sucesso: false, mensagem: 'O desafio selecionado não possui nome.' };

    const statusAtual = String(sheet.getRange(linha, colStatus).getValue() || '').trim();
    if (/conclu[ií]do/i.test(statusAtual)) {
      return { sucesso: true, desafios: getDesafiosFuturos(), jaConcluido: true, mensagem: 'Este desafio já estava concluído.' };
    }

    sheet.getRange(linha, colStatus).setValue('Concluído');
    sheet.getRange(linha, colConclusao).setValue(dataConclusao).setNumberFormat('dd/MM/yyyy');
    const obs = String(observacoes || '').trim().slice(0, 1000);
    if (colObservacoes && obs) sheet.getRange(linha, colObservacoes).setValue(obs);
    SpreadsheetApp.flush();
    return { sucesso: true, desafios: getDesafiosFuturos() };
  } catch (e) {
    console.error('Erro ao concluir desafio: ' + e.message);
    return { sucesso: false, mensagem: e.message };
  } finally {
    try { lock.releaseLock(); } catch (ignorado) { }
  }
}

/**
 * ============================================================================
 * v3.4 — DESAFIOS: criar, editar e excluir pelo app
 * ============================================================================
 */

/**
 * Posição (1-based) das colunas da aba Desafios pelo cabeçalho, tolerante a variações de nome.
 * @param {Sheet} sheet Aba Desafios.
 * @returns {{data: number, nome: number, tipo: number, status: number, conclusao: number, observacoes: number, distancia: number, metaTempo: number}}
 *   As seis primeiras caem na posição padrão (1 a 6) se o cabeçalho não for achado; distancia e metaTempo ficam 0.
 */
function desColunas_(sheet) {
  const cab = sheet.getRange(1, 1, 1, Math.max(6, sheet.getLastColumn())).getValues()[0]
    .map(v => String(v || "").trim().toLowerCase());
  const achar = (...nomes) => { for (const n of nomes) { const i = cab.indexOf(n); if (i >= 0) return i + 1; } return 0; };
  return {
    data: achar("data") || 1,
    nome: achar("nome do evento", "nome") || 2,
    tipo: achar("tipo") || 3,
    status: achar("status") || 4,
    conclusao: achar("data_conclusao", "data conclusao") || 5,
    observacoes: achar("observações", "observacoes") || 6,
    distancia: achar("distancia_km", "distância_km", "distancia", "distância"),
    metaTempo: achar("meta_tempo", "meta tempo")
  };
}

/**
 * Cria (sem rowIndex) ou edita (com rowIndex) um desafio.
 * @param {{rowIndex?: number, nome: string, dataIso: string, tipo: string, observacoes?: string, distanciaKm?: number, metaTempo?: string}} payload
 *   tipo: Futebol | Corrida | Kung Fu | Outros. distância e meta de tempo valem para corrida.
 * @returns {{sucesso: boolean, mensagem: string, desafios?: Object[]}}
 */
function salvarDesafio(payload) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { sucesso: false, mensagem: "O sistema está ocupado. Tente de novo." };
  try {
    const p = payload || {};
    const nome = String(p.nome || "").trim().slice(0, 200);
    const tipo = String(p.tipo || "").trim().slice(0, 60);
    const dataIso = String(p.dataIso || "").trim();
    const obs = String(p.observacoes || "").trim().slice(0, 1000);
    if (!nome) return { sucesso: false, mensagem: "Dê um nome ao desafio." };
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dataIso)) return { sucesso: false, mensagem: "Escolha uma data válida." };
    if (!tipo) return { sucesso: false, mensagem: "Escolha o tipo do desafio." };

    const partes = dataIso.split("-").map(Number);
    const data = new Date(partes[0], partes[1] - 1, partes[2], 12, 0, 0);
    if (data.getFullYear() !== partes[0] || data.getMonth() !== partes[1] - 1 || data.getDate() !== partes[2]) {
      return { sucesso: false, mensagem: "A data informada não existe." };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = obterAba_(ss, "Desafios");
    if (!sheet) return { sucesso: false, mensagem: "A aba Desafios não foi encontrada." };
    // v4.0: provas de corrida guardam distância e meta de tempo, que alimentam o plano regressivo.
    try { corGarantirColunasDesafios_(sheet); } catch (_) {}
    const col = desColunas_(sheet);
    const distKm = Math.max(0, Math.min(500, Number(String(p.distanciaKm == null ? "" : p.distanciaKm).replace(",", ".")) || 0));
    const metaTempo = String(p.metaTempo || "").trim().slice(0, 20);

    let linha = Number(p.rowIndex) || 0;
    const editando = Number.isInteger(linha) && linha >= 2 && linha <= sheet.getLastRow();
    if (!editando) {
      linha = sheet.getLastRow() + 1;
      sheet.getRange(linha, col.status).setValue("Pendente");
    }
    sheet.getRange(linha, col.data).setValue(data).setNumberFormat("yyyy-mm-dd");
    sheet.getRange(linha, col.nome).setValue(nome);
    sheet.getRange(linha, col.tipo).setValue(tipo);
    if (col.observacoes) sheet.getRange(linha, col.observacoes).setValue(obs);
    if (col.distancia) sheet.getRange(linha, col.distancia).setValue(distKm > 0 ? distKm : "");
    if (col.metaTempo) sheet.getRange(linha, col.metaTempo).setValue(metaTempo);
    SpreadsheetApp.flush();

    return { sucesso: true, mensagem: editando ? "Desafio atualizado." : "Desafio criado.", desafios: getDesafiosFuturos() };
  } catch (e) {
    console.error("Erro em salvarDesafio: " + e.toString());
    return { sucesso: false, mensagem: e.message };
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

/**
 * Exclui um desafio, conferindo o nome para não apagar a linha errada se a planilha mudou.
 * @param {number} rowIndex Linha do desafio.
 * @param {string} nomeConfirmacao Nome esperado na linha.
 * @returns {{sucesso: boolean, mensagem: string, desafios?: Object[]}}
 */
function excluirDesafio(rowIndex, nomeConfirmacao) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { sucesso: false, mensagem: "O sistema está ocupado. Tente de novo." };
  try {
    const linha = Number(rowIndex);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = obterAba_(ss, "Desafios");
    if (!sheet) return { sucesso: false, mensagem: "A aba Desafios não foi encontrada." };
    if (!Number.isInteger(linha) || linha < 2 || linha > sheet.getLastRow()) {
      return { sucesso: false, mensagem: "Desafio não encontrado. Recarregue a tela e tente de novo." };
    }
    const col = desColunas_(sheet);
    const nomeAtual = String(sheet.getRange(linha, col.nome).getValue() || "").trim();
    // Confere o nome antes de apagar: a linha pode ter mudado de lugar desde que a tela carregou.
    if (nomeConfirmacao && normChaveExata_(nomeAtual) !== normChaveExata_(nomeConfirmacao)) {
      return { sucesso: false, mensagem: "A lista mudou desde que você abriu a tela. Recarregue e tente de novo." };
    }
    sheet.deleteRows(linha, 1);
    SpreadsheetApp.flush();
    return { sucesso: true, mensagem: "Desafio excluído: " + nomeAtual, desafios: getDesafiosFuturos() };
  } catch (e) {
    console.error("Erro em excluirDesafio: " + e.toString());
    return { sucesso: false, mensagem: e.message };
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

/**
 * Lê e Salva a Meta Ativa na aba Config
 */
/**
 * Metas mensais padrão do Hall (usadas quando a aba Config não tem valor).
 * @returns {{kungFu: number, futebol: number, corrida: number, musculacao: number, funcional: number, diasAtivos: number}}
 */
function obterMetasHallPadrao() {
  return {
    kungFu: 8,
    futebol: 4,
    corrida: 15,
    musculacao: 10,
    funcional: 4,
    diasAtivos: 20
  };
}

/**
 * Bloco A1:B7 da aba Config (cabeçalho + uma linha por meta).
 * @param {Object} m Metas no formato de obterMetasHallPadrao.
 * @returns {Array<Array<*>>} 7 linhas × 2 colunas.
 */
function linhasMetasHall_(m) {
  return [
    ["Meta_Hall_Modalidade", "Valor_Mensal"],
    ["kungFu", m.kungFu],
    ["futebol", m.futebol],
    ["corrida", m.corrida],
    ["musculacao", m.musculacao],
    ["funcional", m.funcional],
    ["diasAtivos", m.diasAtivos]
  ];
}

/**
 * Configuração do Hall: metas mensais (aba Config, A1:B7) e ordem/visibilidade das conquistas
 * (Preferências › hall_metas). Se a aba Config estiver vazia, grava as metas padrão.
 * Planilha que ainda tem as metas em D1:E7 (até a v7.7): o bloco é movido para A1:B7 na primeira leitura.
 * @returns {{metasHall: Object, hallVisao: Array<{chave: string, visivel: boolean}>}}
 */
function getConfigApp() {
  const metasPadrao = obterMetasHallPadrao();
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = obterAba_(ss, "Config");
    if (!sheet) return { metasHall: metasPadrao, hallVisao: hallMetasVisao_(ss) };

    // Metas mensais na aba Config: coluna A (chave) e B (valor), linhas 2 a 7. Vazia: grava as padrão.
    const metasHall = { ...metasPadrao };
    let rangeMetas = sheet.getRange(1, 1, 7, 2).getValues();
    if (!rangeMetas[0][0] && sheet.getLastColumn() >= 4) {
      const antigo = sheet.getRange(1, 4, 7, 2).getValues();              // posição antiga (D1:E7)
      if (antigo[0][0]) {
        sheet.getRange(1, 1, 7, 2).setValues(antigo);
        sheet.getRange(1, 4, 7, 2).clearContent();
        rangeMetas = antigo;
      }
    }
    if (!rangeMetas[0][0]) {
      sheet.getRange(1, 1, 7, 2).setValues(linhasMetasHall_(metasPadrao));
    } else {
      for (let r = 1; r < rangeMetas.length; r++) {
        const chave = String(rangeMetas[r][0] || "").trim();
        const val = parseFloat(String(rangeMetas[r][1] || "0").replace(',', '.'));
        if (chave && !isNaN(val) && val > 0) metasHall[chave] = val;
      }
    }

    return { metasHall: metasHall, hallVisao: hallMetasVisao_(ss) };
  } catch (e) {
    return { metasHall: metasPadrao, hallVisao: [] };
  }
}

/**
 * Grava as metas mensais do Hall na aba Config (A1:B7). Valores vazios ou zero viram o padrão.
 * @param {Object} novasMetas {kungFu, futebol, corrida, musculacao, funcional, diasAtivos}.
 * @returns {{sucesso: boolean, metasHall?: Object, erro?: string}}
 */
function salvarMetasHallConfig(novasMetas) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = obterAba_(ss, "Config");
    const padrao = obterMetasHallPadrao();
    const m = {
      kungFu: Number(novasMetas.kungFu) || padrao.kungFu,
      futebol: Number(novasMetas.futebol) || padrao.futebol,
      corrida: Number(novasMetas.corrida) || padrao.corrida,
      musculacao: Number(novasMetas.musculacao) || padrao.musculacao,
      funcional: Number(novasMetas.funcional) || padrao.funcional,
      diasAtivos: Number(novasMetas.diasAtivos) || padrao.diasAtivos
    };

    if (sheet) sheet.getRange(1, 1, 7, 2).setValues(linhasMetasHall_(m));
    return { sucesso: true, metasHall: m };
  } catch (e) {
    return { sucesso: false, erro: e.toString() };
  }
}

/**
 * Classifica uma sessão de ficha antiga (sem regras na aba Fichas) para o Hall, pelo nome e pela categoria.
 * Ativação em casa não conta; Kung Fu é só Kung Fu (Tai Chi e Chi Kung ficam fora); fisioterapia e funcional
 * contam no Funcional; academia/superiores/inferiores contam na Musculação.
 * @param {string} nomeTreino Nome do treino.
 * @param {Object<string,string>} mapaCategorias Nome normalizado → categoria.
 * @returns {{ignorar: boolean, kungFu: boolean, futebol: boolean, funcional: boolean, musculacao: boolean}}
 */
function classificarSessaoHall_(nomeTreino, mapaCategorias) {
  const bruto = normalizarChaveModalidade_(nomeTreino);
  const limpo = normalizarChaveModalidade_(limparPrefixoTreino(nomeTreino));
  const categoria = (mapaCategorias || {})[bruto] || (mapaCategorias || {})[limpo] || "";
  // Palavras-chave usam o nome completo (nomes legados como "Academia | Superiores 4 | Completo Base"
  // têm mais de um separador e o nome "limpo" perderia a parte útil).
  const texto = bruto + " " + limpo;

  // Blocos de ativação/prevenção em casa não contam como dia ativo.
  const ehAtivacaoCasa = /pre-?hab|preven[cç][aã]o de tornozelo/.test(texto) || (categoria ? categoria.includes("ativacao") : false);

  const ehKungFu = /kung fu/.test(texto);
  const ehFutebol = categoria === "futebol" || /futebol/.test(texto);
  // Funcional (fisioterapia e similares) passou a ter meta própria, separada da musculação.
  const ehFuncional = categoria
    ? (categoria === "fisioterapia" || categoria === "funcional")
    : /fisioterapia|funcional/.test(texto);
  const ehMusculacao = categoria
    ? (categoria === "academia" || categoria === "musculacao")
    : /(superiores|inferiores|full body|bi-set|fortalecimento|academia|musculacao)/.test(texto);

  return {
    ignorar: ehAtivacaoCasa,
    kungFu: ehKungFu,
    futebol: !ehKungFu && ehFutebol,
    funcional: !ehKungFu && !ehFutebol && ehFuncional,
    musculacao: !ehKungFu && !ehFutebol && !ehFuncional && ehMusculacao
  };
}

/**
 * Indicadores do Hall para um mês ou para o ano (visão anual acumulada).
 * O ano do primeiro registro começa no mês do primeiro registro; a meta anual = meta mensal × meses do período.
 * @param {number} mes 1 a 12; 0 = visão anual.
 * @param {number} ano Ano (AAAA).
 * @param {Object[]=} bibliotecaOpcional Biblioteca já carregada.
 * @returns {{sucesso: boolean, ehAnual?: boolean, ano?: number, mesInicioAnual?: number, multiplicadorMeta?: number,
 *   metasBase?: Object, modalidades?: {kungFu: number, futebol: number, musculacao: number, funcional: number},
 *   totalKm?: number, diasAtivos?: number, resumoMensal?: Object[], erro?: string}}
 */
function getDadosConquistas(mes, ano, bibliotecaOpcional) {
  return datComMemoria_(() => memDadosConquistas_(mes, ano, bibliotecaOpcional));
}

/** Corpo de getDadosConquistas: roda dentro de datComMemoria_ (v8.7). */
function memDadosConquistas_(mes, ano, bibliotecaOpcional) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = Session.getScriptTimeZone();
    const mAlvo = Number(mes); // 0 = visão anual acumulada | 1..12 = visão mensal
    const aAlvo = Number(ano);
    const ehAnual = (mAlvo === 0);
    const mapaCategorias = obterMapaCategoriasTreinos_(bibliotecaOpcional);

    // Passo 1: uma linha por sessão (Sessões/Séries) e o primeiro mês com registros.
    const linhas = [];
    let primeiroAno = 0, primeiroMes = 0;
    hallLinhasNovo_(ss, tz, mapaCategorias).forEach(l => {
      if (!primeiroAno || l.rAno < primeiroAno || (l.rAno === primeiroAno && l.rMes < primeiroMes)) { primeiroAno = l.rAno; primeiroMes = l.rMes; }
      linhas.push(l);
    });

    const mesInicioAnual = (primeiroAno && aAlvo === primeiroAno) ? primeiroMes : 1;
    const multiplicadorMeta = ehAnual ? (13 - mesInicioAnual) : 1;

    const diasAtivosSet = new Set();
    const sessoesSelecionadas = new Set();
    const sessoesModalidades = { kungFu: new Set(), futebol: new Set(), musculacao: new Set(), funcional: new Set() };
    const mapaMeses = {};
    let totalKm = 0;

    // Passo 2: agrega. O gráfico sempre recebe o histórico mensal do ano;
    // os indicadores de metas respeitam o mês selecionado ou o acumulado anual.
    linhas.forEach(l => {
      if (l.rAno !== aAlvo || l.rMes < mesInicioAnual) return;

      const cls = l.cls || classificarSessaoHall_(l.treino, mapaCategorias);
      if (cls.ignorar) return;

      if (!mapaMeses[l.rMes]) {
        mapaMeses[l.rMes] = {
          diasSet: new Set(), sessoesSet: new Set(),
          kungFuSet: new Set(), futebolSet: new Set(), musculacaoSet: new Set(), funcionalSet: new Set(),
          km: 0
        };
      }
      const infoMes = mapaMeses[l.rMes];
      if (!cls.semDia) infoMes.diasSet.add(l.dIso);     // v7.0: Kit Tornozelo conta no Funcional, não como dia ativo

      const treinoLower = l.treino.toLowerCase();
      const chaveSessao = l.chaveSessao || `${l.dIso}_${limparPrefixoTreino(treinoLower)}`;
      const ehKm = l.kmDireto === undefined && (l.exercicio.includes("distância") || l.exercicio.includes("distancia") || treinoLower.includes("corrida") || treinoLower.includes("esteira"));
      const kmLinha = l.kmDireto !== undefined ? l.kmDireto : (ehKm && l.valor > 0 ? l.valor : 0);

      infoMes.km += kmLinha;

      if (!infoMes.sessoesSet.has(chaveSessao)) {
        infoMes.sessoesSet.add(chaveSessao);
        if (cls.kungFu) infoMes.kungFuSet.add(chaveSessao);
        else if (cls.futebol) infoMes.futebolSet.add(chaveSessao);
        else if (cls.funcional) infoMes.funcionalSet.add(chaveSessao);
        else if (cls.musculacao) infoMes.musculacaoSet.add(chaveSessao);
      }

      if (ehAnual || l.rMes === mAlvo) {
        if (!cls.semDia) diasAtivosSet.add(l.dIso);
        totalKm += kmLinha;
        if (!sessoesSelecionadas.has(chaveSessao)) {
          sessoesSelecionadas.add(chaveSessao);
          if (infoMes.kungFuSet.has(chaveSessao)) sessoesModalidades.kungFu.add(chaveSessao);
          if (infoMes.futebolSet.has(chaveSessao)) sessoesModalidades.futebol.add(chaveSessao);
          if (infoMes.musculacaoSet.has(chaveSessao)) sessoesModalidades.musculacao.add(chaveSessao);
          if (infoMes.funcionalSet.has(chaveSessao)) sessoesModalidades.funcional.add(chaveSessao);
        }
      }
    });

    const nomesMeses = ["", "Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"];
    const resumoMensal = [];
    for (let mesRef = mesInicioAnual; mesRef <= 12; mesRef++) {
      const info = mapaMeses[mesRef];
      resumoMensal.push({
        mesNum: mesRef,
        mesNome: nomesMeses[mesRef],
        diasAtivos: info ? info.diasSet.size : 0,
        sessoes: info ? info.sessoesSet.size : 0,
        kungFu: info ? info.kungFuSet.size : 0,
        futebol: info ? info.futebolSet.size : 0,
        musculacao: info ? info.musculacaoSet.size : 0,
        funcional: info ? info.funcionalSet.size : 0,
        km: info ? Math.round(info.km * 10) / 10 : 0
      });
    }

    const cfg = getConfigApp();
    return {
      sucesso: true,
      ehAnual: ehAnual,
      ano: aAlvo,
      mesInicioAnual: mesInicioAnual,
      multiplicadorMeta: multiplicadorMeta,
      metasBase: cfg.metasHall || obterMetasHallPadrao(),
      modalidades: {
        kungFu: sessoesModalidades.kungFu.size,
        futebol: sessoesModalidades.futebol.size,
        musculacao: sessoesModalidades.musculacao.size,
        funcional: sessoesModalidades.funcional.size
      },
      totalKm: Math.round(totalKm * 10) / 10,
      diasAtivos: diasAtivosSet.size,
      resumoMensal: resumoMensal
    };
  } catch (e) {
    console.error('Erro em getDadosConquistas: ' + e.toString());
    return { sucesso: false, erro: e.toString() };
  }
}

/**
 * v8.9: resumo de um mês fechado: metas com o mês anterior ao lado e até quatro curiosidades.
 * As metas são as atuais (o app não guarda as antigas). Só leitura.
 * @param {number=} mes 1 a 12 (vazio ou 0 = último mês fechado).
 * @param {number=} ano Ano (AAAA).
 * @returns {{sucesso: boolean, mes?: number, ano?: number, nome?: string, nomeAnterior?: string, temAnterior?: boolean, temProximo?: boolean,
 *   sessoes?: number, batidas?: number, metas?: Array<{chave: string, rotulo: string, unidade: string, atual: number, meta: number, anterior: ?number}>,
 *   curiosidades?: Array<{antes: string, destaque: string, depois: string}>, mensagem?: string}}
 *   nomeAnterior = "" quando não há registro do mês anterior.
 */
function getResumoMes(mes, ano) {
  return datComMemoria_(() => memResumoMes_(mes, ano));
}

/** Corpo de getResumoMes: roda dentro de datComMemoria_ (v8.9). */
function memResumoMes_(mes, ano) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = Session.getScriptTimeZone();
    const hoje = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd").split("-").map(Number);
    const chaveMes = p => p.ano * 12 + p.mes - 1;                                  // meses corridos: vira o ano sem caso especial
    const deChave = k => ({ ano: Math.floor(k / 12), mes: k % 12 + 1 });
    const ultimo = chaveMes({ ano: hoje[0], mes: hoje[1] }) - 1;                   // último mês fechado
    const pedido = Number(mes) >= 1 && Number(mes) <= 12 && Number(ano) > 0 ? chaveMes({ ano: Number(ano), mes: Number(mes) }) : ultimo;
    const mapaCategorias = obterMapaCategoriasTreinos_();

    // dias ativos e primeiro mês com registro
    let primeiro = Infinity;
    const diasPorMes = {}, sessoesPorMes = {};
    hallLinhasNovo_(ss, tz, mapaCategorias).forEach(l => {
      const k = chaveMes({ ano: l.rAno, mes: l.rMes });
      if (k < primeiro) primeiro = k;
      if (l.cls.ignorar) return;
      sessoesPorMes[k] = (sessoesPorMes[k] || 0) + 1;
      if (!l.cls.semDia) (diasPorMes[k] = diasPorMes[k] || new Set()).add(l.dIso);
    });
    const alvo = Math.max(Math.min(pedido, ultimo), Math.min(primeiro, ultimo));   // só meses fechados e com histórico
    const NOMES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"];
    const p = deChave(alvo), pAnt = deChave(alvo - 1), temMesAnterior = alvo - 1 >= primeiro;

    // metas: mesmos números do Hall, na ordem e com as modalidades visíveis de lá
    const valores = q => {
      const d = memDadosConquistas_(q.mes, q.ano);
      if (!d.sucesso) throw new Error(d.erro);
      return { diasAtivos: d.diasAtivos, corrida: d.totalKm, kungFu: d.modalidades.kungFu, futebol: d.modalidades.futebol, musculacao: d.modalidades.musculacao, funcional: d.modalidades.funcional };
    };
    const cfg = getConfigApp(), atual = valores(p), anterior = temMesAnterior ? valores(pAnt) : null;
    const ROTULOS = { diasAtivos: "Dias ativos", kungFu: "Kung Fu", futebol: "Futebol", corrida: "Corrida", musculacao: "Musculação", funcional: "Funcional" };
    const visao = cfg.hallVisao || [];
    const chaves = ["diasAtivos"].concat(visao.length ? visao.filter(v => v.visivel !== false).map(v => v.chave) : ["kungFu", "futebol", "corrida", "musculacao", "funcional"]);
    const metas = chaves.filter(c => ROTULOS[c]).map(c => ({
      chave: c, rotulo: ROTULOS[c], unidade: c === "corrida" ? "km" : "", atual: Number(atual[c]) || 0, meta: Number(cfg.metasHall[c]) || 0,
      anterior: anterior ? Number(anterior[c]) || 0 : null
    })).filter(x => x.meta > 0);
    const parte = x => Math.min(1, x.atual / x.meta);
    metas.sort((a, b) => parte(b) - parte(a));                                     // batidas primeiro; empate mantém a ordem do Hall

    return {
      sucesso: true, mes: p.mes, ano: p.ano, nome: NOMES[p.mes - 1], nomeAnterior: temMesAnterior ? NOMES[pAnt.mes - 1] : "",
      temAnterior: temMesAnterior, temProximo: alvo < ultimo, sessoes: sessoesPorMes[alvo] || 0,
      batidas: metas.filter(x => x.atual >= x.meta).length, metas: metas,
      curiosidades: hallCuriosidadesMes_(ss, p, diasPorMes[alvo], temMesAnterior ? diasPorMes[alvo - 1] : null, temMesAnterior ? NOMES[pAnt.mes - 1] : "")
    };
  } catch (e) {
    console.error("Erro em getResumoMes: " + (e.stack || e));
    return { sucesso: false, mensagem: e.message };
  }
}

/**
 * v8.9: maior sequência de dias corridos.
 * @param {?Set<string>} dias Datas (AAAA-MM-DD).
 * @returns {number}
 */
function hallMaiorSequencia_(dias) {
  let maior = 0, corrente = 0, antes = "";
  Array.from(dias || []).sort().forEach(iso => {
    corrente = antes && faseSomarDias_(antes, 1) === iso ? corrente + 1 : 1;
    antes = iso;
    if (corrente > maior) maior = corrente;
  });
  return maior;
}

/**
 * v8.9: curiosidades do mês: dias seguidos, recordes, flexões (ou volume) e o exercício mais repetido.
 * Recorde = valor maior que o de todos os meses anteriores, na mesma unidade; a primeira vez não conta.
 * @param {Spreadsheet} ss Planilha.
 * @param {{mes: number, ano: number}} p Mês do resumo.
 * @param {?Set<string>} dias Dias ativos do mês.
 * @param {?Set<string>} diasAntes Dias ativos do mês anterior (null = sem registro).
 * @param {string} nomeAntes Nome do mês anterior.
 * @returns {Array<{antes: string, destaque: string, depois: string}>} De zero a quatro frases.
 */
function hallCuriosidadesMes_(ss, p, dias, diasAntes, nomeAntes) {
  const out = [];
  const prefixo = p.ano + "-" + String(p.mes).padStart(2, "0");
  const milhar = n => String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, ".");

  const seq = hallMaiorSequencia_(dias), seqAntes = hallMaiorSequencia_(diasAntes);
  if (seq >= 2) {
    const dif = seq - seqAntes;
    out.push({ antes: "Treinou ", destaque: seq + " dias seguidos",
      depois: !diasAntes ? "" : dif > 0 ? ", " + dif + " a mais que em " + nomeAntes : dif < 0 ? " (em " + nomeAntes + " foram " + seqAntes + ")" : ", igual a " + nomeAntes });
  }

  const antesPor = {}, noMes = {}, vezes = {};
  obterLinhasProgresso_(ss).slice(1).forEach(l => {
    const iso = String(l[0]), nome = String(l[2] || ""), un = normTexto_(l[4]);
    if (!nome || iso.slice(0, 7) > prefixo) return;
    if (["kg", "nivel", "reps", "seg", "min"].indexOf(un) < 0) return;             // corrida e aulas já estão nas metas
    const k = nome + "|" + (un === "min" ? "seg" : un), v = Number(l[3]) * (un === "min" ? 60 : 1);
    const mapa = iso.slice(0, 7) === prefixo ? noMes : antesPor;
    if (mapa[k] === undefined || v > mapa[k]) mapa[k] = v;
    if (mapa === noMes) { vezes[nome] = vezes[nome] || {}; vezes[nome][iso + "|" + l[1]] = true; }
  });
  const recordes = Array.from(new Set(Object.keys(noMes).filter(k => antesPor[k] > 0 && noMes[k] > antesPor[k]).map(k => k.split("|")[0])));
  if (recordes.length) {
    out.push({ antes: "Bateu ", destaque: recordes.length + (recordes.length === 1 ? " recorde" : " recordes"),
      depois: ": " + (recordes.length <= 3 ? recordes.join(", ").replace(/, ([^,]*)$/, " e $1") : recordes.slice(0, 2).join(", ") + " e mais " + (recordes.length - 2)) });
  }

  const m = datCarregar_(ss), mapaEx = histMapaExercicios_(ss), doMes = {};
  m.sessoes.forEach(se => { if (se.iso.slice(0, 7) === prefixo) doMes[se.id] = true; });
  let flexoes = 0, volume = 0;
  m.series.forEach(s => {
    if (!doMes[s.sessao]) return;
    const reps = Number(s.reps) || 0, carga = Number(s.carga) || 0;
    if (/^flexao\b/.test(normTexto_(m.exercicios[s.ex]))) flexoes += reps;
    if (carga > 0) volume += carga * reps * ((mapaEx[String(s.ex).toUpperCase()] || {}).fator || 1);
  });
  if (flexoes >= 20) out.push({ antes: "Fez ", destaque: milhar(flexoes) + " flexões", depois: " no mês" });
  else if (volume >= 1) out.push({ antes: "Levantou ", destaque: milhar(volume) + " kg", depois: " somando todas as séries" });

  const top = Object.keys(vezes).map(n => ({ n: n, q: Object.keys(vezes[n]).length })).sort((a, b) => b.q - a.q || a.n.localeCompare(b.n))[0];
  if (top && top.q >= 3) out.push({ antes: "Exercício mais repetido: ", destaque: top.n, depois: ", em " + top.q + " treinos" });
  return out;
}

/**
 * Segunda-feira da semana de uma data.
 * @param {string} iso Data (AAAA-MM-DD).
 * @returns {string} Segunda-feira (AAAA-MM-DD).
 */
function hallSegundaIso_(iso) {
  const d = new Date(iso + 'T12:00:00');
  const wd = d.getDay();
  d.setDate(d.getDate() - (wd === 0 ? 6 : wd - 1));
  return Utilities.formatDate(d, 'GMT', 'yyyy-MM-dd');
}

/**
 * Ritmo em segundos por km como texto "m:ss /km".
 * @param {number} segPorKm Segundos por quilômetro.
 * @returns {string} "" se inválido.
 */
function hallRitmoTexto_(segPorKm) {
  if (!segPorKm || !isFinite(segPorKm) || segPorKm <= 0) return '';
  const m = Math.floor(segPorKm / 60), s = Math.round(segPorKm - m * 60);
  return (s === 60 ? (m + 1) + ':00' : m + ':' + (s < 10 ? '0' + s : s)) + ' /km';
}

/**
 * Detalhe de uma conquista do Hall (todo o histórico, mesmas regras de classificação):
 * totais, sequências semanais, últimas 12 semanas, últimos 6 meses, desafios, sessões recentes e,
 * conforme a modalidade, recordes de carga (musculação) ou estatísticas de corrida.
 * @param {string} chave "corrida" | "kungFu" | "futebol" | "musculacao" | "funcional".
 * @returns {Object} {sucesso, chave, titulo, total, sequenciaAtual, melhorSequencia, ultima, semanas[], meses[],
 *   recordes?[], corrida?, desafios, recentes[]} ou {sucesso: false, erro}.
 */
function getDetalheModalidadeHall(chave) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = Session.getScriptTimeZone();
    const mapa = obterMapaCategoriasTreinos_();
    const hojeIso = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    const titulos = { corrida: 'Corrida', kungFu: 'Kung Fu', futebol: 'Futebol', musculacao: 'Musculação', funcional: 'Funcional' };
    if (!titulos[chave]) return { sucesso: false, erro: 'Modalidade desconhecida.' };

    const m = datCarregar_(ss);
    // ritmo por sessão (segundos por km), a partir das séries com distância e tempo
    const ritmoPorSessao = {};
    const tmp = {};
    m.series.forEach(s => {
      const dist = Number(s.dist), tempo = Number(s.tempo);
      if (dist > 0 && tempo > 0) { const t = tmp[s.sessao] = tmp[s.sessao] || { d: 0, t: 0 }; t.d += dist; t.t += tempo; }
    });
    Object.keys(tmp).forEach(k => { ritmoPorSessao[k] = tmp[k].t / tmp[k].d; });

    const sessoes = [];
    hallLinhasNovo_(ss, tz, mapa).forEach(l => {
      const c = l.cls || {};
      if (c.ignorar) return;
      const ehCorrida = (Number(l.kmDireto) > 0) || /corrida|esteira/i.test(l.treino || '');
      let pertence = false;
      if (chave === 'corrida') pertence = ehCorrida && !c.kungFu && !c.futebol;
      else if (chave === 'kungFu') pertence = !!c.kungFu;
      else if (chave === 'futebol') pertence = !!c.futebol;
      else if (chave === 'funcional') pertence = !!c.funcional;
      else pertence = !!c.musculacao && !ehCorrida;
      if (!pertence) return;
      sessoes.push({ id: l.chaveSessao, dIso: l.dIso, treino: String(l.treino || '').replace(/^[^|]*\|\s*/, ''), km: Math.round((Number(l.kmDireto) || 0) * 100) / 100, segKm: ritmoPorSessao[l.chaveSessao] || 0 });
    });
    sessoes.sort((a, b) => a.dIso.localeCompare(b.dIso));

    const res = { sucesso: true, chave: chave, titulo: titulos[chave], total: sessoes.length, primeira: sessoes.length ? sessoes[0].dIso : '', ultima: sessoes.length ? sessoes[sessoes.length - 1].dIso : '' };

    // semanas (últimas 12) e meses (últimos 6)
    const porSemana = {}, porMes = {};
    sessoes.forEach(s => {
      const w = hallSegundaIso_(s.dIso);
      (porSemana[w] = porSemana[w] || { n: 0, km: 0 }); porSemana[w].n++; porSemana[w].km += s.km;
      const mk = s.dIso.substring(0, 7);
      (porMes[mk] = porMes[mk] || { n: 0, km: 0 }); porMes[mk].n++; porMes[mk].km += s.km;
    });
    const semanas = [];
    let cursor = new Date(hallSegundaIso_(hojeIso) + 'T12:00:00');
    cursor.setDate(cursor.getDate() - 7 * 11);
    for (let i = 0; i < 12; i++) {
      const k = Utilities.formatDate(cursor, 'GMT', 'yyyy-MM-dd');
      const w = porSemana[k] || { n: 0, km: 0 };
      semanas.push({ ini: k, n: w.n, km: Math.round(w.km * 10) / 10 });
      cursor.setDate(cursor.getDate() + 7);
    }
    res.semanas = semanas;
    const nomesMes = ['', 'Jan', 'Fev', 'Mar', 'Abr', 'Mai', 'Jun', 'Jul', 'Ago', 'Set', 'Out', 'Nov', 'Dez'];
    const meses = [];
    const hj = hojeIso.split('-');
    let ano = parseInt(hj[0], 10), mes = parseInt(hj[1], 10);
    for (let i = 0; i < 6; i++) {
      const k = ano + '-' + (mes < 10 ? '0' + mes : mes);
      const w = porMes[k] || { n: 0, km: 0 };
      meses.unshift({ chave: k, nome: nomesMes[mes], n: w.n, km: Math.round(w.km * 10) / 10 });
      mes--; if (mes === 0) { mes = 12; ano--; }
    }
    res.meses = meses;

    // sequência de semanas seguidas com pelo menos 1 sessão
    const chavesSem = Object.keys(porSemana).sort();
    let melhor = 0, corrente = 0, anterior = null;
    chavesSem.forEach(k => {
      if (anterior) { const dif = Math.round((new Date(k + 'T12:00:00') - new Date(anterior + 'T12:00:00')) / 86400000); corrente = dif === 7 ? corrente + 1 : 1; } else corrente = 1;
      if (corrente > melhor) melhor = corrente;
      anterior = k;
    });
    let atual = 0;
    let w = new Date(hallSegundaIso_(hojeIso) + 'T12:00:00');
    if (!porSemana[Utilities.formatDate(w, 'GMT', 'yyyy-MM-dd')]) w.setDate(w.getDate() - 7);   // semana corrente ainda vazia não quebra a sequência
    while (porSemana[Utilities.formatDate(w, 'GMT', 'yyyy-MM-dd')]) { atual++; w.setDate(w.getDate() - 7); }
    res.sequenciaAtual = atual; res.melhorSequencia = melhor;

    res.recentes = sessoes.slice(-8).reverse().map(s => ({ dIso: s.dIso, treino: s.treino, km: s.km, ritmo: hallRitmoTexto_(s.segKm) }));

    // desafios da modalidade
    const tipoRe = { corrida: /corrida/i, kungFu: /kung/i, futebol: /futebol/i, musculacao: /^$/, funcional: /^$/ }[chave];
    const desafios = listarDesafiosNormalizados_().filter(d => tipoRe.test(d.tipo || ''));
    res.desafios = {
      concluidos: desafios.filter(d => d.status === 'Concluído').length,
      pendentes: desafios.filter(d => d.status !== 'Concluído' && d.diasRestantes !== null && d.diasRestantes >= 0)
        .sort((a, b) => a.diasRestantes - b.diasRestantes).slice(0, 3).map(d => ({ nome: d.nome, dataFmt: d.dataFmt, diasRestantes: d.diasRestantes }))
    };

    if (chave === 'corrida') {
      const comKm = sessoes.filter(s => s.km > 0);
      const totalKm = comKm.reduce((a, s) => a + s.km, 0);
      const maior = comKm.slice().sort((a, b) => b.km - a.km)[0] || null;
      const semOrd = Object.keys(porSemana).sort((a, b) => porSemana[b].km - porSemana[a].km)[0];
      const mesOrd = Object.keys(porMes).sort((a, b) => porMes[b].km - porMes[a].km)[0];
      const comRitmo = sessoes.filter(s => s.segKm > 0 && s.km >= 3).sort((a, b) => a.segKm - b.segKm)[0] || null;
      const metas = (getConfigApp().metasHall) || obterMetasHallPadrao();
      const kmMes = (porMes[hojeIso.substring(0, 7)] || { km: 0 }).km;
      res.corrida = {
        totalKm: Math.round(totalKm * 10) / 10,
        mediaKm: comKm.length ? Math.round(totalKm / comKm.length * 10) / 10 : 0,
        maior: maior ? { km: maior.km, dIso: maior.dIso } : null,
        melhorSemana: semOrd ? { ini: semOrd, km: Math.round(porSemana[semOrd].km * 10) / 10 } : null,
        melhorMes: mesOrd ? { chave: mesOrd, km: Math.round(porMes[mesOrd].km * 10) / 10 } : null,
        melhorRitmo: comRitmo ? { ritmo: hallRitmoTexto_(comRitmo.segKm), dIso: comRitmo.dIso, km: comRitmo.km } : null,
        kmMes: Math.round(kmMes * 10) / 10,
        metaMes: Number(metas.corrida) || 0
      };
    }

    if (chave === 'musculacao') {
      const idsSessao = {}; sessoes.forEach(s => { idsSessao[s.id] = s.dIso; });
      const porEx = {};
      m.series.forEach(s => {
        const dIso = idsSessao[s.sessao]; const carga = Number(s.carga);
        if (!dIso || !s.ex || !(carga > 0)) return;
        const e = porEx[s.ex] = porEx[s.ex] || { dias: {}, melhor: { carga: 0 } };
        const dd = e.dias[dIso] = Math.max(e.dias[dIso] || 0, carga);
        if (carga > e.melhor.carga) e.melhor = { carga: carga, reps: Number(s.reps) || 0, dIso: dIso };
      });
      const lista = Object.keys(porEx).map(id => {
        const e = porEx[id]; const dias = Object.keys(e.dias).sort();
        return { exercicio: m.exercicios[id] || id, sessoes: dias.length, melhor: e.melhor.carga, reps: e.melhor.reps, dIso: e.melhor.dIso,
          primeira: e.dias[dias[0]], ultima: e.dias[dias[dias.length - 1]] };
      }).sort((a, b) => b.sessoes - a.sessoes || b.melhor - a.melhor).slice(0, 12);
      res.recordes = lista;
    }
    return res;
  } catch (e) {
    console.error('Erro em getDetalheModalidadeHall: ' + e.toString());
    return { sucesso: false, erro: e.message };
  }
}
