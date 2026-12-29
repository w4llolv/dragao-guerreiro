/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Camada de dados (Sessões e Séries)
 * ============================================================================
 * Todo o histórico de treinos mora em duas abas:
 *   Sessões — uma linha por treino realizado (data, ficha, modalidade, horário, pernas);
 *   Séries  — uma linha por série (exercício, carga, reps, tempo, distância, nível).
 * Este módulo lê o modelo inteiro em memória (datCarregar_), reconstrói a tabela plana
 * usada pelas telas (obterLinhasProgresso_), classifica sessões para o Hall
 * (hallLinhasNovo_), grava uma execução com possibilidade de reversão
 * (gravarExecucaoNova_ / reverterExecucaoNova_) e apaga o registro de um treino.
 *
 * Depende de Base.gs (normalização, EST_ABAS, EST_CAB, estId_).
 */

// ---------------------------------------------------------------------------------------
// Leitura
// ---------------------------------------------------------------------------------------
/** v8.7: abas já lidas nesta consulta (nome da aba → linhas); null fora de datComMemoria_. */
let DAT_MEMORIA_ = null;

/**
 * v8.7: roda uma consulta lendo cada aba uma vez só. Enquanto ela roda, datLer_ guarda as linhas em memória.
 * Só para consultas: função que grava na planilha não deve rodar aqui dentro, para nunca ler dado velho.
 * Consultas aninhadas aproveitam a mesma memória; no fim, tudo é descartado.
 * @param {function(): *} consulta Função a rodar.
 * @returns {*} O que a consulta devolver.
 */
function datComMemoria_(consulta) {
  if (DAT_MEMORIA_) return consulta();
  DAT_MEMORIA_ = {};
  try { return consulta(); }
  finally { DAT_MEMORIA_ = null; }
}

/**
 * Lê uma aba inteira, sem o cabeçalho e sem as linhas com a primeira coluna vazia.
 * @param {Spreadsheet} ss Planilha.
 * @param {string} nome Nome da aba (busca tolerante via obterAba_).
 * @returns {Array<Array<*>>} Linhas de dados (vazio se a aba não existir).
 */
function datLer_(ss, nome) {
  if (DAT_MEMORIA_ && DAT_MEMORIA_[nome]) return DAT_MEMORIA_[nome].map(r => r.slice());   // cópia: quem chama pode alterar
  const aba = obterAba_(ss, nome);
  const linhas = aba ? aba.getDataRange().getValues().slice(1).filter(r => r[0] !== "" && r[0] !== null) : [];
  if (DAT_MEMORIA_) DAT_MEMORIA_[nome] = linhas.map(r => r.slice());
  return linhas;
}

/**
 * Converte uma célula de data em texto ISO.
 * @param {(Date|string)} v Valor da célula.
 * @param {string} tz Fuso do script.
 * @returns {string} "AAAA-MM-DD".
 */
function datIso_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, "yyyy-MM-dd");
  return String(v || "").trim().substring(0, 10);
}

/**
 * Carrega o modelo de dados completo em memória (uma leitura por aba).
 * @param {Spreadsheet} ss Planilha.
 * @returns {{modalidades: Object<string,Object>, fichas: Object<string,Object>, fichaPorChave: Object<string,Object>,
 *   exercicios: Object<string,string>, exPorChave: Object<string,string>, apTreino: Object<string,string>, apEx: Object<string,string>,
 *   sessoes: Object[], series: Object[]}}
 *   fichas/exercicios por ID; *PorChave por nome normalizado; ap* = apelidos (nome antigo → ID);
 *   sessoes: {id, iso, ficha, mod, origem, obs, pernas, linhaPlanilha, ...}; series: {sessao, ex, ordem, n, carga, reps, tempo, dist, nivel, obs}.
 */
function datCarregar_(ss) {
  const tz = Session.getScriptTimeZone();
  const m = { modalidades: {}, fichas: {}, fichaPorChave: {}, exercicios: {}, exPorChave: {}, apTreino: {}, apEx: {}, sessoes: [], series: [] };
  datLer_(ss, EST_ABAS.modalidades).forEach(r => { m.modalidades[String(r[0])] = { id: String(r[0]), nome: String(r[1]), ativo: String(r[2]), musc: String(r[3]), meta: String(r[4]) }; });
  datLer_(ss, EST_ABAS.fichas).forEach(r => {
    const f = { id: String(r[0]), nome: String(r[1]), modId: String(r[2] || ""), ativo: String(r[6] || ""), musc: String(r[7] || ""), meta: String(r[8] || ""), status: String(r[9] || "") };
    m.fichas[f.id] = f; m.fichaPorChave[normChaveExata_(f.nome)] = f;
  });
  // v5.2: nome → ID ignora exercícios "mesclados" (quem responde por eles é o apelido) e prefere ativo a arquivado
  const arquivadoPorChave = {};
  datLer_(ss, EST_ABAS.exercicios).forEach(r => {
    const id = String(r[0]), k = normChaveExata_(r[1]), st = String(r[6] || "").trim().toLowerCase();
    m.exercicios[id] = String(r[1]);
    if (st === "mesclado") return;
    if (st === "arquivado") { if (!m.exPorChave[k]) { m.exPorChave[k] = id; arquivadoPorChave[k] = true; } return; }
    if (!m.exPorChave[k] || arquivadoPorChave[k]) { m.exPorChave[k] = id; delete arquivadoPorChave[k]; }
  });
  datLer_(ss, EST_ABAS.apelidos).forEach(r => {
    const k = normChaveExata_(r[2]);
    // v5.2: aceita "Exercício", "exercicio" etc. — a fusão da v3.7 gravava sem acento e esses apelidos eram ignorados
    const tipo = normTexto_(r[1]);
    if (tipo === "treino") { if (r[4]) m.apTreino[k] = String(r[4]); }
    else if (tipo === "exercicio" && !r[3] && r[4]) m.apEx[k] = String(r[4]);
  });
  datLer_(ss, EST_ABAS.sessoes).forEach((r, i) => {
    m.sessoes.push({ id: String(r[0]), iso: datIso_(r[1], tz), ficha: String(r[4] || ""), mod: String(r[5] || ""), origem: String(r[6] || ""), obs: String(r[8] || ""), pernas: String(r[10] || "").trim().toLowerCase(), linhaPlanilha: i + 2 });
  });
  datLer_(ss, EST_ABAS.series).forEach(r => {
    m.series.push({ id: String(r[0]), sessao: String(r[1]), ex: String(r[2] || ""), ordem: Number(r[3]) || 0, n: Number(r[4]) || 0,
      carga: r[6], reps: r[7], tempo: r[8], dist: r[9], nivel: r[10], obs: String(r[11] || "") });
  });
  return m;
}

/**
 * Número arredondado em 2 casas, como texto.
 * @param {*} n Valor numérico.
 * @returns {string}
 */
function datFmtNum_(n) { return String(Math.round(Number(n) * 100) / 100); }

/**
 * Texto de uma série no padrão que o app grava ("S1: 20kg×10", "S1: Nv.3×12", "S1: 15 reps", "S1: 60s").
 * @param {{n: number, carga: *, reps: *, nivel: *, tempo: *}} s Série lida de Séries.
 * @returns {string} Texto da série ("" se não houver valor).
 */
function datTextoSerie_(s) {
  const tem = v => v !== "" && v !== null && v !== undefined;
  if (tem(s.carga)) return "S" + s.n + ": " + datFmtNum_(s.carga) + "kg×" + datFmtNum_(tem(s.reps) ? s.reps : 0);
  if (tem(s.nivel)) return "S" + s.n + ": Nv." + datFmtNum_(s.nivel) + "×" + datFmtNum_(tem(s.reps) ? s.reps : 0);
  if (tem(s.reps)) return "S" + s.n + ": " + datFmtNum_(s.reps) + " reps";
  if (tem(s.tempo)) return "S" + s.n + ": " + datFmtNum_(s.tempo) + "s";
  return "";
}

/**
 * v8.9: peso da tornozeleira anotado na série ("tornozeleira: 2 kg por perna"). Não entra na carga nem no volume.
 * @param {string} obs Observação da série.
 * @returns {number} Quilos por perna (0 se não houver).
 */
function datTornozeleira_(obs) {
  const r = String(obs || "").match(/tornozeleira:\s*(\d+(?:[.,]\d+)?)\s*kg/i);
  return r ? Number(r[1].replace(",", ".")) : 0;
}

/**
 * Histórico em formato de tabela plana, reconstruído a partir de Sessões e Séries:
 * uma linha por exercício de cada sessão. É a base de leitura das telas de semana, ficha,
 * histórico de cargas e relatório clínico.
 * @param {Spreadsheet} ss Planilha.
 * @returns {Array<Array<*>>} Cabeçalho + linhas [Data ISO, Treino, Exercício, Valor, Unidade, Observações, Valor sem teste].
 *   Valor/Unidade = melhor carga (kg), nível, distância (km), tempo (seg ou min) ou reps;
 *   Observações = "[S1: ... | S2: ...]" quando há várias séries.
 *   v8.5: Valor sem teste = o mesmo valor ignorando séries de teste de limite e, desde a v8.6, de circuito
 *   ("" se só houve esse tipo de série). É o que vira sugestão das próximas séries.
 */
function obterLinhasProgresso_(ss) {
  const m = datCarregar_(ss);
  const porSessao = {};
  m.series.forEach(s => { (porSessao[s.sessao] = porSessao[s.sessao] || []).push(s); });
  const out = [["Data", "Treino", "Exercício", "Valor_Numerico", "Unidade_Medida", "Observacoes_Texto", "Valor_Sem_Teste"]];
  const ordenadas = m.sessoes.slice().sort((a, b) => a.iso.localeCompare(b.iso) || a.id.localeCompare(b.id));
  ordenadas.forEach(se => {
    const ficha = m.fichas[se.ficha];
    const nomeTreino = ficha ? ficha.nome : "";
    const serSes = (porSessao[se.id] || []).slice().sort((a, b) => a.ordem - b.ordem || a.n - b.n);
    if (!serSes.length) { out.push([se.iso, nomeTreino, "", 1, "sessão", se.obs, 1]); return; }
    const grupos = [];
    const mapa = {};
    serSes.forEach(s => {
      const k = s.ex || ("?" + s.ordem);
      if (!mapa[k]) { mapa[k] = { ex: s.ex, series: [] }; grupos.push(mapa[k]); }
      mapa[k].series.push(s);
    });
    const modNome = ficha && m.modalidades[ficha.modId] ? normTexto_(m.modalidades[ficha.modId].nome) : "";
    grupos.forEach(g => {
      const nomeEx = g.ex ? (m.exercicios[g.ex] || "") : "";
      const tem = v => v !== "" && v !== null && v !== undefined;
      const max = campo => g.series.reduce((acc, s) => tem(s[campo]) && Number(s[campo]) > acc ? Number(s[campo]) : acc, 0);
      let valor = 0, unidade = "";
      if (g.series.some(s => tem(s.carga))) { valor = max("carga"); unidade = "kg"; }
      else if (g.series.some(s => tem(s.nivel))) { valor = max("nivel"); unidade = "nível"; }
      else if (g.series.some(s => tem(s.dist))) { valor = max("dist"); unidade = "km"; }
      else if (g.series.some(s => tem(s.tempo))) {
        const seg = max("tempo");
        if (/cardio/.test(modNome) || seg >= 300) { valor = Math.round(seg / 60 * 100) / 100; unidade = "min"; } else { valor = seg; unidade = "seg"; }
      }
      else if (g.series.some(s => tem(s.reps))) { valor = max("reps"); unidade = "reps"; }
      const textos = g.series.map(datTextoSerie_).filter(Boolean);
      const multi = g.series.length > 1 || g.series.some(s => tem(s.carga) && tem(s.reps));
      const obsLivre = g.series.map(s => circSemMarca_(s.obs)).filter(o => o && !/^origem:|reps não registradas|^exercício:/.test(o) && !/ · origem:/.test(o)).join(" · ");
      let obs;
      if (multi && textos.length) obs = "[" + textos.join(" | ") + "]";
      else obs = circSemMarca_(g.series[0].obs).replace(/\s*·?\s*origem: Progresso L\d+/, "").replace(/reps não registradas/, "").replace(/^[\s·]+|[\s·]+$/g, "");
      if (!obs && !multi) obs = obsLivre;
      let semTeste = valor;
      const foraDaSugestao = s => /teste de limite/i.test(s.obs) || !!circDaObs_(s.obs);
      if (g.series.some(foraDaSugestao)) {
        const campo = { kg: "carga", "nível": "nivel", km: "dist", reps: "reps", seg: "tempo", min: "tempo" }[unidade];
        const v = g.series.filter(s => !foraDaSugestao(s) && tem(s[campo])).map(s => Number(s[campo]));
        semTeste = v.length ? Math.max.apply(null, v) : "";
        if (semTeste !== "" && unidade === "min") semTeste = Math.round(semTeste / 60 * 100) / 100;
      }
      out.push([se.iso, nomeTreino, nomeEx, valor, unidade, obs, semTeste]);
    });
  });
  return out;
}

// ---------------------------------------------------------------------------------------
// Hall
// ---------------------------------------------------------------------------------------
/**
 * Uma linha por sessão, já classificada para o Hall (dia ativo, Kung Fu, futebol, funcional, musculação).
 * A regra vem da ficha (Conta_Dia_Ativo, Conta_Musculacao, Meta_Hall) ou, nas fichas sem regra, do nome.
 * @param {Spreadsheet} ss Planilha.
 * @param {string} tz Fuso do script.
 * @param {Object<string,string>} mapaCategorias Nome normalizado da ficha → categoria (obterMapaCategoriasTreinos_).
 * @returns {Array<{dIso: string, rAno: number, rMes: number, treino: string, cls: Object, chaveSessao: string, kmDireto: number}>}
 */
function hallLinhasNovo_(ss, tz, mapaCategorias) {
  const m = datCarregar_(ss);
  const kmPorSessao = {};
  m.series.forEach(s => { if (s.dist !== "" && s.dist !== null && Number(s.dist) > 0) kmPorSessao[s.sessao] = (kmPorSessao[s.sessao] || 0) + Number(s.dist); });
  const out = [];
  m.sessoes.forEach(se => {
    const partes = se.iso.split("-");
    const ficha = m.fichas[se.ficha];
    if (!ficha || partes.length < 3) return;
    const mod = m.modalidades[ficha.modId] || {};
    let cls;
    const ativo = ficha.ativo || mod.ativo || "";
    if (ativo) {
      const musc = ficha.musc || mod.musc || "NÃO";
      const meta = ficha.meta || "";
      // v7.0: "não conta como dia ativo" + meta definida (Kit Tornozelo) = conta na meta, mas não no dia ativo
      cls = { ignorar: ativo === "NÃO" && !meta, semDia: ativo === "NÃO" && !!meta, kungFu: meta === "kungFu", futebol: meta === "futebol", funcional: meta === "funcional",
        musculacao: musc === "SIM" && meta !== "kungFu" && meta !== "futebol" && meta !== "funcional" };
    } else {
      cls = classificarSessaoHall_(ficha.nome, mapaCategorias);   // fichas legadas sem regras
    }
    out.push({ dIso: se.iso, rAno: parseInt(partes[0], 10), rMes: parseInt(partes[1], 10), treino: ficha.nome, exercicio: "", valor: 0,
      cls: cls, chaveSessao: se.id, kmDireto: kmPorSessao[se.id] || 0 });
  });
  return out;
}

// ---------------------------------------------------------------------------------------
// Gravação (chamada por salvarExecucaoCompleta, em Treinos.gs)
// ---------------------------------------------------------------------------------------
/**
 * Converte um exercício enviado pelo app (valor, unidade e texto das séries) em séries individuais.
 * @param {number} valor Valor principal (melhor carga, nível, km, minutos...).
 * @param {string} unidade Unidade ("kg", "nível", "km", "min", "seg", "reps", "sessão").
 * @param {string} obs Texto "[S1: ... | S2: ...]" ou observação livre.
 * @param {number} tempoSeg Tempo total em segundos (corrida/esteira), quando houver.
 * @returns {Array<{n: number, carga: *, reps: *, tempo: *, dist: *, nivel: *, obs: string}>} Séries a gravar.
 */
function datSeriesDeLinha_(valor, unidade, obs, tempoSeg) {
  const u = normTexto_(unidade);
  const p = normParseSeries_(obs);
  const series = [];
  if (p.formato === "series" || p.formato === "series_parcial") {
    const corpo = String(obs).match(/^\[\s*(S\d+\s*:[^\]]*)\]$/i)[1];
    corpo.split("|").map(x => x.trim()).filter(Boolean).forEach(seg => {
      const r = normParseSegmento_(seg);
      series.push(r.ok ? { carga: r.carga, reps: r.reps, tempo: r.tempo, dist: "", nivel: r.nivel, obs: "" }
                       : { carga: "", reps: "", tempo: "", dist: "", nivel: "", obs: "série não lida: " + seg });
    });
    return series;
  }
  const livre = obs && !/^conclu/i.test(obs) ? obs : "";
  const s = { carga: "", reps: "", tempo: "", dist: "", nivel: "", obs: livre };
  if (u === "kg") s.carga = valor;
  else if (u === "reps") s.reps = valor;
  else if (u === "seg") s.tempo = valor;
  else if (u === "min") s.tempo = Math.round(valor * 60);
  else if (u === "km") { s.dist = valor; if (Number(tempoSeg) > 0) s.tempo = Math.round(Number(tempoSeg)); }   // corrida/esteira: distância + tempo => ritmo
  else if (u === "nivel") s.nivel = valor;
  else s.obs = (s.obs ? s.obs + " · " : "") + "valor " + valor + " " + unidade;
  return [s];
}

/**
 * Gerador de IDs sequenciais para uma aba (lê o maior número da coluna A uma vez).
 * @param {Sheet} aba Aba com IDs na coluna A.
 * @param {string} prefixo Prefixo (SE, SR, FI, EX, AP, OG...).
 * @param {number} largura Dígitos mínimos.
 * @returns {function(): string} Função que devolve o próximo ID a cada chamada.
 */
function datProximoId_(aba, prefixo, largura) {
  const v = aba.getLastRow() > 1 ? aba.getRange(2, 1, aba.getLastRow() - 1, 1).getValues() : [];
  let max = 0;
  v.forEach(r => { const n = parseInt(String(r[0]).replace(/\D/g, ""), 10); if (n > max) max = n; });
  return function () { max++; return estId_(prefixo, max, largura); };
}

/**
 * Grava a execução de um treino em Sessões e Séries. Cria a ficha ou o exercício como
 * "pendente_revisao" se o nome não existir. Origem_Exercicio de cada série: "planejado" (está na ficha),
 * "extra" (acrescentado no treino) ou "substituto" (trocado na hora; o original vai na observação).
 * Se já houver sessão da mesma ficha no dia, acrescenta as séries a ela.
 * @param {Spreadsheet} ss Planilha.
 * @param {string} dataIso Data do treino (AAAA-MM-DD).
 * @param {string} nomeTreino Nome da ficha.
 * @param {Array<{exercicio: string, valor: number, unidade: string, observacao: string, substitui: string, tempoSeg: number, teste: boolean, nota: string}>} itens Exercícios.
 *   nota (v8.5): texto curto gravado na 1ª série (ex.: "lado mais fraco: esquerdo · outro lado: 12 reps").
 *   v8.9: a nota também leva o peso da tornozeleira ("tornozeleira: 2 kg por perna").
 *   circuito (v8.6): voltas [{partes: [{id, reps}]}]; cada parte vira uma série do exercício real.
 * @param {string} origemSessao Origem gravada na sessão ("app").
 * @param {{inicio: string, fim: string, pernas: string}} horas Horário (HH:MM) e termômetro de pernas.
 * @returns {{sesInicio: number, sesQtd: number, serInicio: number, serQtd: number, fichaInicio: number, fichaQtd: number,
 *   exInicio: number, exQtd: number, sessaoAlterada: ?Object}} O que foi escrito, para reverterExecucaoNova_.
 */
function gravarExecucaoNova_(ss, dataIso, nomeTreino, itens, origemSessao, horas) {
  horas = horas || {};
  const origem = origemSessao || "app";
  const abaSes = obterAba_(ss, EST_ABAS.sessoes), abaSer = obterAba_(ss, EST_ABAS.series);
  const abaFi = obterAba_(ss, EST_ABAS.fichas), abaEx = obterAba_(ss, EST_ABAS.exercicios);
  const reg = { sesInicio: 0, sesQtd: 0, serInicio: 0, serQtd: 0, fichaInicio: 0, fichaQtd: 0, exInicio: 0, exQtd: 0, sessaoAlterada: null };
  const m = datCarregar_(ss);

  // Ficha
  const chaveT = normChaveExata_(nomeTreino), chaveLimpa = normChaveExata_(limparPrefixoTreino(nomeTreino));
  let fichaId = (m.fichaPorChave[chaveT] || m.fichaPorChave[chaveLimpa] || {}).id || m.apTreino[chaveT] || m.apTreino[chaveLimpa] || "";
  if (!fichaId) {
    const novoId = datProximoId_(abaFi, "FI", 3)();
    reg.fichaInicio = abaFi.getLastRow() + 1; reg.fichaQtd = 1;
    abaFi.getRange(reg.fichaInicio, 1, 1, EST_CAB.fichas.length).setValues([[novoId, nomeTreino, "", "", "Criada pelo app durante um treino — revisar.", "", "", "", "", "pendente_revisao"]]);
    fichaId = novoId;
  }
  const ficha = m.fichas[fichaId] || { modId: "" };

  // Exercícios
  const proxEx = datProximoId_(abaEx, "EX", 3);
  const novosEx = [];
  const resolverEx = nome => {
    const k = normChaveExata_(nome);
    const viaApelido = m.apEx[k] && m.exercicios[m.apEx[k]] !== undefined ? m.apEx[k] : "";   // apelido para ID que não existe é ignorado
    const id = m.exPorChave[k] || viaApelido || "";
    if (id) return id;
    const novo = proxEx();
    novosEx.push([novo, nome, "", "", "", "", "pendente_revisao", "App (criado durante treino)"]);
    m.exPorChave[k] = novo;
    return novo;
  };
  // v8.6: confere as partes dos circuitos antes de gravar qualquer coisa
  itens.forEach(it => (it.circuito || []).forEach(v => v.partes.forEach(p => {
    if (m.exercicios[p.id] === undefined) throw new Error("O circuito \"" + it.exercicio + "\" usa um exercício que não existe mais (" + p.id + ").");
  })));
  const itensRes = itens.map(it => ({ it: it, exId: resolverEx(String(it.exercicio).trim()) }));
  if (novosEx.length) {
    reg.exInicio = abaEx.getLastRow() + 1; reg.exQtd = novosEx.length;
    abaEx.getRange(reg.exInicio, 1, novosEx.length, EST_CAB.exercicios.length).setValues(novosEx);
  }

  // v5.4: comentário digitado numa sessão simples (Kung Fu, futebol…) passa a ficar na aba Sessões.
  // Antes ele só ia para o Progresso e não aparecia no histórico.
  const comentarioSessao = itens
    .filter(it => normTexto_(it.unidade) === "sessao")
    .map(it => String(it.observacao || "").trim())
    .filter(o => o && normTexto_(o) !== "concluido")
    .join(" · ");

  // Sessão (reaproveita a do mesmo dia/ficha)
  let sessao = m.sessoes.filter(s => s.iso === dataIso && s.ficha === fichaId)[0];
  let sessaoId;
  if (sessao) {
    sessaoId = sessao.id;
    if (horas.inicio || horas.fim) {
      const cel = abaSes.getRange(sessao.linhaPlanilha, 3, 1, 2), atuais = cel.getValues()[0];
      if (!atuais[0] && !atuais[1]) cel.setValues([[horas.inicio || "", horas.fim || ""]]);
    }
    if (sessao.origem === "agenda") {
      const range = abaSes.getRange(sessao.linhaPlanilha, 7, 1, 4);
      reg.sessaoAlterada = { linha: sessao.linhaPlanilha, antes: range.getValues()[0] };
      const antes = reg.sessaoAlterada.antes.slice();
      range.setValues([[origem, antes[1], antes[2], ""]]);
    }
    if (comentarioSessao) {
      const celObs = abaSes.getRange(sessao.linhaPlanilha, 9);
      const atual = String(celObs.getValue() || "").trim();
      if (atual.indexOf(comentarioSessao) < 0) celObs.setValue(atual ? atual + " · " + comentarioSessao : comentarioSessao);
    }
  } else {
    sessaoId = datProximoId_(abaSes, "SE", 4)();
    const [a, mth, d] = dataIso.split("-").map(Number);
    reg.sesInicio = abaSes.getLastRow() + 1; reg.sesQtd = 1;
    abaSes.getRange(reg.sesInicio, 1, 1, EST_CAB.sessoes.length).setValues([[sessaoId, new Date(a, mth - 1, d, 12, 0, 0), horas.inicio || "", horas.fim || "", fichaId, ficha.modId || "", origem, "", comentarioSessao, ""]]);
    abaSes.getRange(reg.sesInicio, 2).setNumberFormat("yyyy-mm-dd");
  }
  // v7.0: termômetro de pernas na coluna K da aba Sessões
  if (horas.pernas) datGravarPernas_(abaSes, sessao ? sessao.linhaPlanilha : reg.sesInicio, horas.pernas);

  // Séries
  const existentes = m.series.filter(s => s.sessao === sessaoId);
  let ordem = existentes.reduce((mx, s) => Math.max(mx, s.ordem), 0);
  const ordemPorEx = {};
  existentes.forEach(s => { ordemPorEx[s.ex] = s.ordem; });
  const serieN = {};
  existentes.forEach(s => { serieN[s.ex] = Math.max(serieN[s.ex] || 0, s.n); });
  const proxSer = datProximoId_(abaSer, "SR", 5);
  const planejado = {};
  datLer_(ss, EST_ABAS.fichaEx).forEach(r => { planejado[r[0] + "|" + r[2]] = true; });
  const linhasSer = [];
  itensRes.forEach(x => {
    const unidade = String(x.it.unidade || "");
    if (normTexto_(unidade) === "sessao") return;               // presença: só a sessão, sem série
    const valor = Number(String(x.it.valor ?? 0).replace(",", ".")) || 0;
    if (x.it.circuito && x.it.circuito.length) {              // v8.6: cada parte é uma série do exercício real
      const circId = String(x.exId).toUpperCase();
      let volta = existentes.reduce((mx, s) => { const c = circDaObs_(s.obs); return c && c.id === circId ? Math.max(mx, c.volta) : mx; }, 0);
      const trocado = String(x.it.substitui || "").trim();
      const origemEx = trocado ? "substituto" : (planejado[fichaId + "|" + x.exId] ? "planejado" : "extra");
      x.it.circuito.forEach((v, iV) => {
        volta++;
        const total = v.partes.reduce((t, p) => t + p.reps, 0);
        v.partes.forEach((p, iP) => {
          if (!ordemPorEx[p.id]) ordemPorEx[p.id] = ++ordem;
          serieN[p.id] = (serieN[p.id] || 0) + 1;
          const obsP = circMarca_(circId, volta, total) + (trocado && !iV && !iP ? " · substitui: " + trocado : "");
          linhasSer.push([proxSer(), sessaoId, p.id, ordemPorEx[p.id], serieN[p.id], origemEx, "", p.reps, "", "", "", obsP]);
        });
      });
      return;
    }
    if (!ordemPorEx[x.exId]) ordemPorEx[x.exId] = ++ordem;
    const subst = String(x.it.substitui || "").trim();
    datSeriesDeLinha_(valor, unidade, String(x.it.observacao || "").trim(), x.it.tempoSeg).forEach((s, iS) => {
      serieN[x.exId] = (serieN[x.exId] || 0) + 1;
      let obsSerie = (subst && iS === 0) ? (s.obs ? s.obs + " · " : "") + "substitui: " + subst : s.obs;
      if (x.it.nota && iS === 0) obsSerie = (obsSerie ? obsSerie + " · " : "") + x.it.nota;   // v8.5: lado mais fraco
      if (x.it.teste) obsSerie = (obsSerie ? obsSerie + " · " : "") + "teste de limite";   // v6.2: Evolução marca a sessão como teste
      linhasSer.push([proxSer(), sessaoId, x.exId, ordemPorEx[x.exId], serieN[x.exId], subst ? "substituto" : (planejado[fichaId + "|" + x.exId] ? "planejado" : "extra"),
        s.carga, s.reps, s.tempo, s.dist, s.nivel, obsSerie]);
    });
  });
  if (linhasSer.length) {
    reg.serInicio = abaSer.getLastRow() + 1; reg.serQtd = linhasSer.length;
    abaSer.getRange(reg.serInicio, 1, linhasSer.length, EST_CAB.series.length).setValues(linhasSer);
  }
  return reg;
}

/** v7.0: grava "leves" | "ok" | "pesadas" na coluna K (Pernas) da aba Sessões, criando o cabeçalho se faltar. */
const DAT_COL_PERNAS = 11;
/**
 * Grava o termômetro de pernas (coluna K de Sessões), criando o cabeçalho se faltar.
 * @param {Sheet} abaSes Aba Sessões.
 * @param {number} linha Linha da sessão.
 * @param {string} valor "leves" | "ok" | "pesadas" ("" não grava).
 */
function datGravarPernas_(abaSes, linha, valor) {
  if (!linha || !valor) return;
  const cab = abaSes.getRange(1, DAT_COL_PERNAS);
  if (String(cab.getValue() || "").trim() !== "Pernas") cab.setValue("Pernas");
  abaSes.getRange(linha, DAT_COL_PERNAS).setValue(valor);
}

/**
 * Desfaz o que gravarExecucaoNova_ escreveu (linhas novas e a sessão alterada).
 * Cada passo é isolado: uma falha não impede os demais.
 * @param {Spreadsheet} ss Planilha.
 * @param {?Object} reg Registro devolvido por gravarExecucaoNova_ (null não faz nada).
 */
function reverterExecucaoNova_(ss, reg) {
  if (!reg) return;
  const tenta = f => { try { f(); } catch (_) {} };
  tenta(() => { if (reg.serQtd) obterAba_(ss, EST_ABAS.series).deleteRows(reg.serInicio, reg.serQtd); });
  tenta(() => { if (reg.sesQtd) obterAba_(ss, EST_ABAS.sessoes).deleteRows(reg.sesInicio, reg.sesQtd); });
  tenta(() => { if (reg.sessaoAlterada) obterAba_(ss, EST_ABAS.sessoes).getRange(reg.sessaoAlterada.linha, 7, 1, 4).setValues([reg.sessaoAlterada.antes]); });
  tenta(() => { if (reg.exQtd) obterAba_(ss, EST_ABAS.exercicios).deleteRows(reg.exInicio, reg.exQtd); });
  tenta(() => { if (reg.fichaQtd) obterAba_(ss, EST_ABAS.fichas).deleteRows(reg.fichaInicio, reg.fichaQtd); });
}

// ---------------------------------------------------------------------------------------
// Desfazer o registro de um treino
// ---------------------------------------------------------------------------------------
/**
 * Apaga as sessões de uma ficha numa data e todas as séries delas.
 * @param {Spreadsheet} ss Planilha.
 * @param {string} dataIso Data (AAAA-MM-DD).
 * @param {string} nomeTreino Nome da ficha (aceita nome antigo via Apelidos).
 * @returns {{achou: boolean, sessoes: number, series: number, nomeFicha: string}}
 */
function datExcluirSessao_(ss, dataIso, nomeTreino) {
  const abaSes = obterAba_(ss, EST_ABAS.sessoes), abaSer = obterAba_(ss, EST_ABAS.series);
  if (!abaSes || !abaSer) return { achou: false, sessoes: 0, series: 0, nomeFicha: "" };

  const m = datCarregar_(ss);
  const chave = normChaveExata_(nomeTreino), chaveLimpa = normChaveExata_(limparPrefixoTreino(nomeTreino));
  const ficha = m.fichaPorChave[chave] || m.fichaPorChave[chaveLimpa] || null;
  const fichaId = ficha ? ficha.id : (m.apTreino[chave] || m.apTreino[chaveLimpa] || "");
  if (!fichaId) return { achou: false, sessoes: 0, series: 0, nomeFicha: "" };

  const alvos = m.sessoes.filter(s => s.iso === dataIso && s.ficha === fichaId);
  if (!alvos.length) return { achou: false, sessoes: 0, series: 0, nomeFicha: ficha ? ficha.nome : "" };
  const ids = {};
  alvos.forEach(s => { ids[s.id] = true; });

  // Séries: acha as linhas pelo Sessao_ID e apaga de baixo para cima.
  let series = 0;
  if (abaSer.getLastRow() > 1) {
    const col = abaSer.getRange(2, 2, abaSer.getLastRow() - 1, 1).getValues();
    const linhas = [];
    col.forEach((r, i) => { if (ids[String(r[0] || "")]) linhas.push(i + 2); });
    linhas.sort((a, b) => b - a).forEach(l => { abaSer.deleteRows(l, 1); series++; });
  }
  alvos.map(s => s.linhaPlanilha).sort((a, b) => b - a).forEach(l => abaSes.deleteRows(l, 1));
  return { achou: true, sessoes: alvos.length, series: series, nomeFicha: ficha ? ficha.nome : nomeTreino };
}

/**
 * Diz se existe sessão registrada de uma ficha numa data.
 * @param {Spreadsheet} ss Planilha.
 * @param {string} dataIso Data (AAAA-MM-DD).
 * @param {string} nomeTreino Nome da ficha.
 * @returns {boolean}
 */
function datTemSessao_(ss, dataIso, nomeTreino) {
  if (!nomeTreino) return false;
  const m = datCarregar_(ss);
  const chave = normChaveExata_(nomeTreino), chaveLimpa = normChaveExata_(limparPrefixoTreino(nomeTreino));
  const ficha = m.fichaPorChave[chave] || m.fichaPorChave[chaveLimpa] || null;
  const fichaId = ficha ? ficha.id : (m.apTreino[chave] || m.apTreino[chaveLimpa] || "");
  if (!fichaId) return false;
  return m.sessoes.some(s => s.iso === dataIso && s.ficha === fichaId);
}
