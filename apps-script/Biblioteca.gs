/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Biblioteca de fichas e catálogo de exercícios
 * ============================================================================
 * Monta a Biblioteca (fichas ativas e arquivadas com seus exercícios) a partir das abas
 * Fichas, Ficha_Exercícios, Exercícios e Modalidades, aplicando a prescrição da fase
 * (Fases.gs) e o termômetro de pernas. Também classifica cada exercício no modo de
 * registro certo (carga × reps, nível × reps, tempo, distância, sessão), monta a ficha
 * de execução (getDetalhesTreino), o catálogo de troca e o histórico de cargas.
 */

/**
 * Tira o prefixo de categoria do nome de um treino ("Academia | Força A" → "Força A")
 * e espaços sobrando.
 * @param {string} nome Nome do treino como aparece na Agenda ou no histórico.
 * @returns {string} Nome de exibição.
 */
function limparPrefixoTreino(nome) {
  let str = String(nome || "").trim();
  if (str.includes('|')) {
    str = str.split('|').pop().trim();
  }
  return str;
}

/**
 * Nomes equivalentes de um exercício, para juntar históricos gravados com nomes diferentes
 * (ex.: "Flexão (Punho)", "Flexão de Braço" e "Flexões").
 * @param {string} nomeExercicio Nome do exercício.
 * @returns {string[]} Lista de nomes em minúsculas (inclui o próprio).
 */
function obterSinonimosExercicio(nomeExercicio) {
  const nome = String(nomeExercicio || "").trim();
  const mapa = {
    "Tríceps Corda na Polia ou Testa": ["Tríceps Corda na Polia ou Testa", "Tríceps Corda ou Testa"],
    "Remada Baixa ou Curvada": ["Remada Baixa ou Curvada", "Remada Curvada ou Baixa"],
    "Flexão de Braço": ["Flexão de Braço", "Flexões", "Supino Reto ou Flexão de Braço"],
    "Flexão (Punho)": ["Flexão (Punho)", "Flexão de Braço", "Flexões"],
    "Abdominal circuito": ["Abdominal circuito", "Abdominais"],
    "Isometria no Cavalo": ["Isometria no Cavalo", "Tempo de Cavalo"],
    "Deslocamento Lateral com Mini-Band": ["Deslocamento Lateral com Mini-Band", "Deslocamento Lateral com Mini-band"],
    "Eversão de tornozelo com Mini-Band": ["Eversão de tornozelo com Mini-Band", "Eversão e Inversão com Elástico"],
    "Inversão de tornozelo com Mini-Band": ["Inversão de tornozelo com Mini-Band", "Eversão e Inversão com Elástico"],
    "Bike Regenerativa": ["Bike Regenerativa", "Tempo de Ciclismo", "Ciclismo", "Cardio | Bike Regenerativa"],
    "Bike Intervalada": ["Bike Intervalada", "Tempo de Ciclismo", "Ciclismo", "Cardio | Bike Intervalada"],
    "Tempo de Ciclismo": ["Tempo de Ciclismo", "Bike Regenerativa", "Bike Intervalada", "Ciclismo"],
    "Distância de Corrida": ["Distância de Corrida", "Corrida Regenerativa", "Corrida Intervalada", "Corrida Longão", "Corrida Prova"]
  };
  return mapa[nome] || [nome];
}

/**
 * Decide como o exercício é registrado na tela de execução e em que unidade.
 * Ordem das regras: corrida/esteira (distância + tempo), bike/cardio (minutos), natação, sessão
 * (futebol, aula de arte marcial, fisioterapia genérica, quadra), isometria (segundos),
 * nível × reps (máquinas com nível/elástico), peso corporal (reps) e, por padrão, carga × reps.
 * @param {string} nomeExercicio Nome do exercício.
 * @param {string} seriesReps Prescrição ("3x 10 a 12", "3x 30 seg", "-").
 * @param {string} categoria Modalidade da ficha (Musculação, Corrida, Artes Marciais...).
 * @returns {{modoInput: ("carga_reps"|"nivel_reps"|"peso_corporal"|"isometria"|"dist_tempo"|"unico"|"sessao"), unidadePadrao: string}}
 */
function classificarModoInput(nomeExercicio, seriesReps, categoria) {
  const ex = String(nomeExercicio || "").toLowerCase();
  const sr = String(seriesReps || "").toLowerCase();
  const cat = String(categoria || "").toLowerCase();

  // Corrida (rua e esteira): distância + tempo opcional, para o app calcular o ritmo.
  if (cat.includes("corrida") || ex.includes("esteira")) return { modoInput: "dist_tempo", unidadePadrao: "km" };
  if (cat.includes("cardio") || ex.includes("bike") || ex.includes("ciclismo")) return { modoInput: "unico", unidadePadrao: "min" };
  // Fisioterapia genérica ("Fisioterapia" sem exercícios) é só a sessão; com exercícios cadastrados, cada um é registrado como força/tempo.
  const fisioGenerica = cat.includes("fisioterapia") && (ex === "fisioterapia" || sr === "" || sr === "-");
  if (cat.includes("natacao") || cat.includes("nataç")) return { modoInput: "unico", unidadePadrao: "min" };
  // v6.2: em Artes Marciais só a aula em si é "sessão" (prescrição "-" ou vazia). Exercícios da ficha
  // de Kung Fu (flexões, abdominais, cavalo, barra) seguem a regra normal e registram séries.
  const arteSessao = cat.includes("artes marciais") && (sr === "" || sr === "-");
  if (cat.includes("futebol") || fisioGenerica || arteSessao || cat.includes("quadra e areia")) return { modoInput: "sessao", unidadePadrao: "sessão" };

  if (
    sr.includes("seg") ||
    ex.includes("prancha") ||
    ex.includes("isométric") ||
    ex.includes("isometric") ||
    ex.includes("cavalo") ||
    ex.includes("equilíbrio") ||
    ex.includes("equilibrio") ||
    ex.includes("hollow") ||
    ex.includes("suspensão") ||
    ex.includes("suspensao") ||
    ex.includes("pendurar") ||         // v8.5
    ex.includes("copenhagen")
  ) {
    return { modoInput: "isometria", unidadePadrao: "seg" };
  }

  // Máquinas orientadas por Nível (Cadeira Extensora, Cadeira Flexora e Leg Press)
  if (
    ex.includes("cadeira extensora") ||
    ex.includes("cadeira flexora") ||
    ex.includes("leg press")
  ) {
    return { modoInput: "nivel_reps", unidadePadrao: "nível" };
  }

  if (
    ex.includes("flexão") ||
    ex.includes("flexao") ||
    ex.includes("barra fixa") ||
    ex.includes("abdominal") ||
    ex.includes("tibial") ||
    ex.includes("aterrissagem") ||
    ex.includes("mini-band") ||
    ex.includes("miniband") ||
    ex.includes("trx") ||
    ex.includes("salto") ||
    ex.includes("slider") ||
    ex.includes("elástico") ||
    ex.includes("elastico") ||
    ex.includes("lombar no solo") ||
    ex.includes("remada invertida") ||
    ex.includes("pike") ||
    ex.includes("mountain") ||
    ex.includes("bird dog") ||
    ex.includes("superman") ||
    ex.includes("elevação de joelhos") ||
    ex.includes("elevação de pernas") ||
    ex.includes("elevacao de joelhos") ||
    ex.includes("elevacao de pernas") ||
    ex.includes("alcance unipodal") ||
    ex.includes("transição cavalo") ||
    ex.includes("chute") ||
    ex.includes("nórdico") ||          // v7.0
    ex.includes("nordico") ||
    ex.includes("dead bug")
  ) {
    return { modoInput: "peso_corporal", unidadePadrao: "reps" };
  }

  return { modoInput: "carga_reps", unidadePadrao: "kg" };
}

/**
 * Diz se o exercício é unilateral (registro por lado), pelo nome ou pela prescrição ("5 por lado").
 * v8.5: a descrição da FICHA não entra mais (ela citava "búlgaro" e marcava todos os exercícios como unilaterais).
 * @param {string} nomeExercicio Nome do exercício.
 * @param {string} descricao Prescrição da linha.
 * @returns {boolean}
 */
function verificarUnilateral(nomeExercicio, descricao) {
  const txt = (String(nomeExercicio || "") + " " + String(descricao || "")).toLowerCase();
  return txt.includes("unilateral") || txt.includes("unipodal") || txt.includes("búlgaro") || txt.includes("bulgaro") ||
    txt.includes("afundo") || txt.includes("uma perna") || txt.includes("alternada") || txt.includes("abdução de quadril") ||
    txt.includes("extensão de quadril") || txt.includes("chute") || txt.includes("por lado") ||
    txt.includes("por perna") || txt.includes("por braço") || txt.includes("copenhagen") || txt.includes("prancha lateral");   // v8.5
}

/**
 * Catálogo de exercícios indexado pelo nome em minúsculas (fonte única: aba Exercícios).
 * Alternativa_A é guardada como ID (EX-xxx) e volta aqui como nome. Nomes antigos (Apelidos)
 * apontam para a mesma entrada.
 * @param {Spreadsheet} ss Planilha.
 * @returns {Object<string, {id: string, focoMuscular: string, comoFazer: string, linkMidia: string, equipamento: string,
 *   prescricao: string, grupo: string, alternativaA: string, status: string}>}
 */
function obterMapaGuiaExercicios(ss) {
  const mapa = {};
  const abaEx = obterAba_(ss, EST_ABAS.exercicios);
  if (!abaEx || abaEx.getLastRow() < 2) return mapa;
  const dados = abaEx.getRange(2, 1, abaEx.getLastRow() - 1, 12).getValues();
  const nomePorId = {};
  const fora = {}, circuitos = circLer_(ss);             // v8.6
  dados.forEach(r => { const id = String(r[0] || "").trim().toUpperCase(); if (id) { nomePorId[id] = String(r[1] || "").trim(); fora[id] = excForaDeCirculacao_(r[6]); } });
  dados.forEach(r => {
    const nomeEx = String(r[1] || "").trim();
    if (!nomeEx) return;
    const status = String(r[6] || "").trim().toLowerCase();
    if (status === "mesclado" || status === "arquivado") return;   // saiu de circulação
    const alt = String(r[11] || "").trim();
    const altEhId = /^EX-\d+$/i.test(alt);
    mapa[nomeEx.toLowerCase()] = {
      id: String(r[0] || "").trim(),
      exercicio: nomeEx,
      focoMuscular: String(r[2] || "").trim(),
      comoFazer: String(r[3] || "").trim(),
      linkMidia: String(r[4] || "").trim(),
      status: status || "ativo",
      equipamento: String(r[8] || "").trim(),
      prescricao: String(r[9] || "").trim(),
      grupo: String(r[10] || "").trim(),
      alternativaA: altEhId ? (nomePorId[alt.toUpperCase()] || "") : alt,
      alternativaId: altEhId ? alt.toUpperCase() : "",
      circuito: (circuitos[String(r[0] || "").trim().toUpperCase()] || []).filter(p => nomePorId[p.id])
        .map(p => ({ id: p.id, nome: nomePorId[p.id], reps: p.reps, fora: !!fora[p.id] }))   // v8.6: partes do circuito ([] = exercício comum)
    };
  });
  return mapa;
}

/**
 * v8.6: modo de registro de um exercício ou circuito. Circuito = uma linha por volta, com um campo de
 * repetições por exercício.
 * @param {Object} info Entrada de obterMapaGuiaExercicios ({} se não estiver no catálogo).
 * @param {string} nome Nome.
 * @param {string} seriesReps Prescrição (as repetições de "2x 18+6+6" valem sobre as do cadastro).
 * @param {string} categoria Modalidade da ficha.
 * @returns {{modoInput: string, unidadePadrao: string, circuito?: Array<{id: string, nome: string, curto: string, reps: number}>}}
 */
function modoDoExercicio_(info, nome, seriesReps, categoria) {
  const def = (info && info.circuito) || [];
  if (!def.length) return classificarModoInput(nome, seriesReps, categoria);
  const porId = {};
  def.forEach(p => { porId[p.id] = p; });
  const partes = circPartesDaPrescricao_(seriesReps, def).filter(p => !porId[p.id].fora);   // parte arquivada não entra
  const usadas = partes.length ? partes : def;
  const curtos = circNomesCurtos_(usadas.map(p => porId[p.id].nome));
  return { modoInput: "circuito", unidadePadrao: "reps", circuito: usadas.map((p, i) => ({ id: p.id, nome: porId[p.id].nome, curto: curtos[i], reps: p.reps })) };
}

/**
 * Etiquetas funcionais de uma ficha (superiores, pernas, push, pull, ombros, braços, core, cardio,
 * mobilidade, impacto, recuperação),
 * inferidas pela categoria, pelos exercícios e pelo foco muscular. Usadas nos filtros da Biblioteca.
 * @param {{categoria: string, nome: string, exercicios: Object[]}} treino Ficha da Biblioteca.
 * @returns {string[]} Perfis da ficha.
 */
function inferirPerfisTreino_(treino) {
  const normalizar = v => String(v || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
  const categoria = normalizar(treino.categoria);
  const texto = normalizar([treino.nome, treino.descricao, ...(treino.exercicios || []).flatMap(e => [e.exercicio, e.focoMuscular, e.descricaoLinha])].join(" "));
  const perfis = new Set();

  if (/quadriceps|glute|isquiotib|posterior da coxa|panturrilha|gastrocnemio|tibial|tornozelo|joelho|perna|leg press|agachamento|afundo/.test(texto)) perfis.add("pernas");
  if (/peitoral|peito|costas|dorsal|latissimo|romboide|biceps|triceps|deltoide|ombro|supino|remada|puxada|braco|flexao de braco/.test(texto)) perfis.add("superiores");
  if (/peitoral|peito|supino|flexao de braco|triceps|deltoide anterior|desenvolvimento/.test(texto)) perfis.add("push");
  if (/costas|dorsal|latissimo|romboide|biceps|remada|puxada|deltoide posterior/.test(texto)) perfis.add("pull");
  if (/deltoide|ombro/.test(texto)) perfis.add("ombros");
  if (/biceps|triceps|braco/.test(texto)) perfis.add("bracos");
  if (/core|abdomen|abdominal|prancha|lombar|eretores da espinha/.test(texto)) perfis.add("core");
  if (/corrida|esteira|cardio|futebol|aerobic|cardiorrespir|bike|ciclismo|hiit|fartlek/.test(texto) || categoria.includes("corrida") || categoria.includes("cardio") || categoria.includes("futebol")) perfis.add("cardio");
  if (String(treino.grupo || "").toUpperCase() === "A" || /impacto|salto|explos|sprint|tiros|mudanca de direcao/.test(texto)) perfis.add("impacto");
  if (/mobilidade|tai chi|chi kung|alongamento|controle respiratorio|equilibrio|propriocepcao/.test(texto) || categoria.includes("artes marciais")) perfis.add("mobilidade");
  if (String(treino.grupo || "").toUpperCase() === "C" || categoria.includes("fisioterapia") || categoria.includes("funcional") || /regenerativ|recuperacao|reabilitacao|pre-hab|prehab/.test(texto)) perfis.add("recuperacao");
  return Array.from(perfis);
}

/**
 * Biblioteca completa de fichas (ativas e arquivadas) com os exercícios, a prescrição do dia
 * (fase + termômetro de pernas), perfis e resumo de equipamento.
 * @returns {Object[]} Fichas: {fichaId, nome, nomeExibicao, categoria, categoriaNome, papeis[], grupo, descricao, icone, status,
 *   arquivada, faseNota, avisoFicha, exercicios[], perfis[], equipamentos[], equipamentoResumo, daParaCasa}.
 *   categoria = nome original da modalidade (regras); categoriaNome = nome mostrado (v8.1); papeis = papéis da ficha (FASE_PAPEIS).
 */
function getBibliotecaTreinos() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const bruto = bibliotecaDasFichas_(ss);
  bruto.forEach(treino => {
    treino.perfis = inferirPerfisTreino_(treino);
    const resumo = resumirEquipamentoFicha_(treino);
    treino.equipamentos = resumo.lista;
    treino.equipamentoResumo = resumo.resumo;
    treino.daParaCasa = resumo.daParaCasa;
  });
  return bruto;
}

/**
 * Monta um exercício de ficha no formato usado pela tela (guia, modo de registro, unilateral).
 * @param {Object} mapaGuia Resultado de obterMapaGuiaExercicios.
 * @param {string} exercicio Nome do exercício.
 * @param {string} seriesReps Prescrição.
 * @param {string} descricao Descrição da ficha.
 * @param {string} categoria Modalidade da ficha.
 * @returns {{exercicio: string, seriesReps: string, descricaoLinha: string, focoMuscular: string, comoFazer: string,
 *   linkYoutube: string, modoInput: string, unidadePadrao: string, equipamento: string, ehUnilateral: boolean}}
 */
function itemDeFicha_(mapaGuia, exercicio, seriesReps, descricao, categoria) {
  const infoGuia = mapaGuia[exercicio.toLowerCase()] || {};
  const configInput = modoDoExercicio_(infoGuia, exercicio, seriesReps, categoria);
  return {
    exercicio: exercicio,
    seriesReps: seriesReps,
    descricaoLinha: descricao,
    focoMuscular: infoGuia.focoMuscular || "",
    comoFazer: infoGuia.comoFazer || descricao || "",
    linkYoutube: infoGuia.linkMidia || "",
    modoInput: configInput.modoInput,
    unidadePadrao: configInput.unidadePadrao,
    equipamento: infoGuia.equipamento || "",
    ehUnilateral: verificarUnilateral(exercicio, seriesReps),
    circuito: configInput.circuito || null
  };
}

/**
 * Lê as fichas pelas abas Fichas, Ficha_Exercícios, Exercícios e Modalidades (tudo por ID).
 * Aplica a prescrição da fase de hoje (Prescrições por Fase e semana leve) e, se o termômetro de
 * pernas estiver ativo, tira 1 série dos exercícios de perna das fichas de musculação do grupo A.
 * Fichas "pendente_revisao" (criadas durante um treino) e fichas sem exercícios ficam de fora.
 * @param {Spreadsheet} ss Planilha.
 * @returns {Object[]} Fichas no formato da Biblioteca (sem perfis/equipamento; ver getBibliotecaTreinos).
 */
function bibliotecaDasFichas_(ss) {
  const mapaGuia = obterMapaGuiaExercicios(ss);
  const nomeEx = {}, foraEx = {};
  datLer_(ss, EST_ABAS.exercicios).forEach(r => {
    const id = String(r[0]).trim().toUpperCase();
    nomeEx[id] = String(r[1] || "").trim();
    if (excForaDeCirculacao_(r[6])) foraEx[id] = true;       // v8.5: arquivado ou fundido
  });
  const nomeMod = {}, exibMod = {};
  datLer_(ss, EST_ABAS.modalidades).forEach(r => {
    nomeMod[String(r[0]).trim()] = String(r[1] || "").trim();
    exibMod[String(r[0]).trim()] = String(r[8] || "").trim() || String(r[1] || "").trim();   // v8.1: nome dado no app
  });
  // v8.1: papéis de cada ficha (pelo ID) para as regras da tela não dependerem do nome
  const papelPorFicha = {};
  const papeis = fasePapeis_(ss);
  Object.keys(papeis).forEach(p => { (papelPorFicha[papeis[p].id] = papelPorFicha[papeis[p].id] || []).push(p); });
  const porFicha = {};
  datLer_(ss, EST_ABAS.fichaEx).forEach(r => {
    const fid = String(r[0]).trim();
    (porFicha[fid] = porFicha[fid] || []).push({ ordem: Number(r[1]) || 0, ex: String(r[2] || "").trim().toUpperCase(), presc: String(r[3] === undefined ? "" : r[3]).trim() });
  });
  // v7.1: prescrição da fase de hoje (aba Prescrições por Fase + semana leve)
  const hojeIso = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  const fase = faseDoDia_(ss, hojeIso);
  const prescFase = fase && fase.tipo ? prescricoesFase_(ss) : {};
  // v7.2: termômetro de pernas (2 quintas de Kung Fu com pernas pesadas → −1 série de perna na ficha de perna)
  const termo = faseTermometro_(ss, hojeIso);
  const musEx = termo.ativo ? txMapaExercicios_(ss) : {};
  const lista = [];
  datLer_(ss, EST_ABAS.fichas).forEach(r => {
    const id = String(r[0]).trim(), nome = String(r[1] || "").trim();
    const st = String(r[9] || "ativa").trim().toLowerCase() || "ativa";
    if (!id || !nome || (st !== "ativa" && st !== "arquivada")) return;     // fichas "a revisar" criadas num treino ficam de fora
    const todos = (porFicha[id] || []).slice().sort((a, b) => a.ordem - b.ordem).filter(x => nomeEx[x.ex]);
    if (!todos.length) return;
    // v8.5: exercício arquivado não entra no treino do dia; a ficha avisa para você trocar (se todos estiverem
    // arquivados, a ficha continua como está, para não sumir da Biblioteca)
    const ativos = todos.filter(x => !foraEx[x.ex]);
    const itens = ativos.length ? ativos : todos;
    const saiu = ativos.length ? todos.filter(x => foraEx[x.ex]).map(x => nomeEx[x.ex]) : [];
    const categoria = nomeMod[String(r[2] || "").trim()] || "";          // nome original: usado nas regras
    const categoriaNome = exibMod[String(r[2] || "").trim()] || categoria; // v8.1: nome mostrado na tela
    const descricao = String(r[4] || "").trim();
    const ehMusc = String(r[7] || "").trim().toUpperCase() === "SIM";
    let faseNota = "";
    itens.forEach(x => {
      x.prescBase = x.presc;
      const aj = faseAjustarPrescricao_(x.presc, id, x.ex, fase, ehMusc, prescFase);
      if (aj.mudou) { x.presc = aj.presc; faseNota = fase.icone + " Prescrição da fase " + fase.nome + (fase.leve && ehMusc ? " · semana leve" : ""); }
    });
    if (termo.ativo && ehMusc && String(r[3] || "").trim().toUpperCase() === "A") {
      let cortou = false;
      itens.forEach(x => {
        const prim = (musEx[x.ex] || {}).p || [];
        if (!prim.some(c => FASE_MUSC_PERNA.indexOf(c) >= 0)) return;
        const novo = String(x.presc).replace(/(\d+)(\s*[xX])/, (mm, n, xx) => Math.max(1, Number(n) - 1) + xx);
        if (novo !== x.presc) { x.presc = novo; cortou = true; }
      });
      if (cortou) faseNota = (faseNota ? faseNota + " · " : "") + "🦵 −1 série de perna (pernas pesadas no Kung Fu)";
    }
    lista.push({
      fichaId: id, faseNota: faseNota,
      avisoFicha: saiu.length ? "⚠️ Fora do treino (arquivado): " + saiu.join(", ") + ". Troque em Pergaminhos › ficha › Editar." : "",
      status: st, arquivada: st === "arquivada", categoria: categoria, categoriaNome: categoriaNome, papeis: papelPorFicha[id] || [],
      nome: nome, nomeExibicao: limparPrefixoTreino(nome),
      grupo: String(r[3] || "C").trim().toUpperCase() || "C", descricao: descricao, icone: String(r[5] || "⚡").trim() || "⚡",
      exercicios: itens.map(x => Object.assign(itemDeFicha_(mapaGuia, nomeEx[x.ex], x.presc, descricao, categoria), x.presc !== x.prescBase ? { prescricaoBase: x.prescBase } : {}))
    });
  });
  return lista;
}

/** Equipamento que não precisa de academia: o que ele tem em casa ou leva no corpo. */
const BIB_EQUIP_CASA = /^(solo|peso corporal|el[aá]stico|mini-?band|bosu|disco|tornozeleira|prancha de flex|degrau|parede|rua|cama el[aá]stica|slider|aquabag|bola|corda|casa|campo|quadra|areia|piscina)/i;

/**
 * Resume o equipamento de uma ficha: lista sem repetição, rótulo curto para o cartão e se a
 * ficha inteira dá para fazer fora da academia.
 * @param {{exercicios: Object[]}} treino Ficha da Biblioteca.
 * @returns {{lista: string[], resumo: string, daParaCasa: boolean}}
 */
function resumirEquipamentoFicha_(treino) {
  const vistos = {}, lista = [];
  let todosCasa = true, temAlgum = false;
  (treino.exercicios || []).forEach(e => {
    const eq = String(e.equipamento || "").trim();
    if (!eq) { todosCasa = false; return; }          // sem informação: não dá para prometer que faz em casa
    temAlgum = true;
    const k = eq.toLowerCase();
    if (!vistos[k]) { vistos[k] = true; lista.push(eq); }
    if (!BIB_EQUIP_CASA.test(eq)) todosCasa = false;
  });
  const resumo = !lista.length ? "" : lista.length <= 2 ? lista.join(" · ") : lista[0] + " +" + (lista.length - 1);
  return { lista: lista, resumo: resumo, daParaCasa: temAlgum && todosCasa };
}

/**
 * Detalhes do Treino + Histórico de Cargas e Séries (Com suporte a Bike/Cardio e Kung Fu Exame)
 */
/**
 * Normaliza o nome de uma categoria/modalidade (sem acento, minúsculo) para comparação.
 * @param {string} valor Nome da categoria.
 * @returns {string}
 */
function normalizarChaveModalidade_(valor) {
  return String(valor || "")
    .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
    .toLowerCase().trim();
}

/**
 * Mapa nome da ficha → categoria (modalidade), pelos nomes completo e de exibição.
 * @param {Object[]=} bibliotecaOpcional Biblioteca já carregada (evita reler as abas).
 * @returns {Object<string,string>} Chaves e valores normalizados.
 */
function obterMapaCategoriasTreinos_(bibliotecaOpcional) {
  const mapa = {};
  const biblioteca = Array.isArray(bibliotecaOpcional) ? bibliotecaOpcional : getBibliotecaTreinos();
  biblioteca.forEach(t => {
    const categoria = normalizarChaveModalidade_(t.categoria);
    [t.nome, t.nomeExibicao].forEach(nome => {
      const chave = normalizarChaveModalidade_(nome);
      if (chave) mapa[chave] = categoria;
    });
  });
  return mapa;
}

/**
 * Contexto do histórico de um treino: separa Kung Fu, academia, corrida, cardio, futebol,
 * fisioterapia e artes marciais, para o mesmo exercício não misturar cargas de contextos diferentes.
 * @param {string} nomeTreino Nome do treino.
 * @param {string} categoriaConhecida Categoria já conhecida ("" para buscar no mapa).
 * @param {Object<string,string>} mapaCategorias Resultado de obterMapaCategoriasTreinos_.
 * @returns {string} Chave do contexto ("kungfu", "academia", "corrida"...) ou "".
 */
function obterChaveModalidade_(nomeTreino, categoriaConhecida, mapaCategorias) {
  const bruto = normalizarChaveModalidade_(nomeTreino);
  const limpo = normalizarChaveModalidade_(limparPrefixoTreino(nomeTreino));
  const categoria = normalizarChaveModalidade_(categoriaConhecida || (mapaCategorias || {})[bruto] || (mapaCategorias || {})[limpo] || "");

  // Kung Fu é separado da Academia e das demais práticas marciais.
  if (bruto.includes("kung fu") || limpo.includes("kung fu")) return "kungfu";
  if (bruto.startsWith("academia") || categoria.includes("academia") || categoria.includes("musculacao") ||
      /(^|\s)(superior|superiores|inferior|inferiores|full body|musculacao)(\s|$)/.test(bruto)) return "academia";
  if (bruto.startsWith("corrida") || bruto.startsWith("esteira") || categoria.includes("corrida")) return "corrida";
  if (bruto.startsWith("cardio") || categoria.includes("cardio")) return "cardio";
  if (bruto.startsWith("futebol") || categoria.includes("futebol")) return "futebol";
  if (bruto.startsWith("fisioterapia") || categoria.includes("fisioterapia") || categoria.includes("funcional")) return "fisioterapia";
  if (categoria.includes("artes marciais")) return "artesmarciais";
  if (categoria) return categoria.replace(/\s+/g, "_");
  return "";
}

/**
 * Acha a ficha atual a partir de um nome antigo (ficha renomeada), pelos Apelidos de treino.
 * @param {Spreadsheet} ss Planilha.
 * @param {string} nomeTreino Nome antigo.
 * @param {Object[]} biblioteca Biblioteca carregada.
 * @returns {?Object} A ficha da Biblioteca, ou null.
 */
function fichaPorApelido_(ss, nomeTreino, biblioteca) {
  try {
    const chaves = [normChaveExata_(nomeTreino), normChaveExata_(limparPrefixoTreino(nomeTreino))];
    const ap = datLer_(ss, EST_ABAS.apelidos).filter(r => normTexto_(r[1]) === "treino" && String(r[4] || "").trim() && chaves.indexOf(normChaveExata_(r[2])) >= 0)[0];
    if (!ap) return null;
    const fi = datLer_(ss, EST_ABAS.fichas).filter(r => String(r[0]).trim() === String(ap[4]).trim())[0];
    const alvo = normChaveExata_(limparPrefixoTreino(fi ? fi[1] : ap[5]));
    return biblioteca.find(b => normChaveExata_(b.nomeExibicao) === alvo) || null;
  } catch (e) { return null; }
}

/**
 * Ficha de execução de um treino: exercícios com última carga, último texto de séries, recorde
 * pessoal (PR), guia, fator de volume e músculos; histórico bruto e se mostra o mapa muscular.
 * Aceita nome antigo da ficha; se não achar, devolve uma sessão vazia com o nome pedido.
 * @param {string} nomeTreino Nome da ficha.
 * @param {Object=} fichaOverride Ficha já montada (ex.: um exercício avulso para troca).
 * @returns {{nome: string, modalidade: string, descricao: string, exercicios: Object[], historicoBruto: Array[], mostrarMapaMuscular: boolean}}
 *   Cada exercício: {exercicio, seriesReps, focoMuscular, comoFazer, linkYoutube, modoInput, unidadePadrao, ehUnilateral,
 *   fatorVolume, musculos, cargaAnterior, ultimoValorNum, ultimaObsSeries, recordePessoal}.
 */
function getDetalhesTreino(nomeTreino, fichaOverride) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const biblioteca = getBibliotecaTreinos();
  const nomeLimpo = limparPrefixoTreino(nomeTreino);

  let ficha = fichaOverride || biblioteca.find(b => b.nome === nomeTreino || b.nomeExibicao === nomeLimpo) || fichaPorApelido_(ss, nomeTreino, biblioteca);
  if (!ficha) {
    ficha = {
      nome: nomeTreino,
      nomeExibicao: nomeLimpo,
      descricao: "Sessão de treino",
      categoria: "",
      exercicios: []
    };
  }

  const mapaCategorias = obterMapaCategoriasTreinos_(biblioteca);
  const modalidade = obterChaveModalidade_(nomeTreino, ficha.categoria, mapaCategorias);
  const dadosProg = obterLinhasProgresso_(ss);
  const historicoBruto = {};
  const historicoLowerMap = {};
  const ultimoValorNumMap = {};
  const ultimaObsSeriesMap = {};
  const recordePessoalMap = {};
  // v6.2: exercícios de força (séries) leem o histórico de TODAS as modalidades: a flexão do exame
  // de Kung Fu e a da academia são o mesmo exercício. Corrida, bike e sessões seguem por modalidade.
  // v8.5: último valor e recorde por unidade ("10 kg" não vira "10 reps") e sem o teste de limite no último valor
  // (o máximo do teste não vira a sugestão das séries; o recorde continua contando o teste).
  const G = { hist: {}, ult: {}, obs: {}, pr: {} };
  const UN_MODO = { carga_reps: "kg", nivel_reps: "nivel", peso_corporal: "reps", isometria: "seg" };

  if (dadosProg) {
    for (let i = 1; i < dadosProg.length; i++) {
      const trRowRaw = String(dadosProg[i][1] || "").trim();
      const trRowLimpo = limparPrefixoTreino(trRowRaw).toLowerCase();
      const modalidadeLinha = obterChaveModalidade_(trRowRaw, "", mapaCategorias);
      const exRow = String(dadosProg[i][2] || "").trim();
      if (!exRow && !trRowLimpo) continue;

      const valRaw = dadosProg[i][3];
      const numVal = parseFloat(String(valRaw).replace(',', '.')) || 0;
      const unidade = String(dadosProg[i][4] || "").trim();
      const obs = String(dadosProg[i][5] || "").trim();
      const formatado = `${valRaw} ${unidade}`.trim();

      if (exRow && unidade.toLowerCase() !== "sessão") {
        const chavesG = Array.from(new Set([exRow.toLowerCase()].concat(obterSinonimosExercicio(exRow).map(x => x.toLowerCase()))));
        chavesG.forEach(chave => {
          G.hist[chave] = formatado; G.obs[chave] = obs;
          const emMin = normTexto_(unidade) === "min", un = emMin ? "seg" : normTexto_(unidade), k = chave + "|" + un;
          const val = emMin ? Math.round(numVal * 60) : numVal;
          const semTeste = dadosProg[i][6];                 // "" = a sessão só teve teste de limite ou circuito
          if (semTeste !== "") G.ult[k] = emMin ? Math.round(Number(semTeste) * 60) : Number(semTeste);
          if (G.pr[k] === undefined || val > G.pr[k]) G.pr[k] = val;
        });
      }
      if (modalidade && modalidadeLinha !== modalidade) continue;

      if (exRow) {
        const exLower = exRow.toLowerCase();
        const sinonimosLinha = obterSinonimosExercicio(exRow).map(x => x.toLowerCase());
        const chavesExercicio = Array.from(new Set([exLower].concat(sinonimosLinha)));
        historicoBruto[exRow] = formatado;
        chavesExercicio.forEach(chave => {
          historicoLowerMap[chave] = formatado;
          ultimoValorNumMap[chave] = numVal;
          ultimaObsSeriesMap[chave] = obs;
          if (recordePessoalMap[chave] === undefined || numVal > recordePessoalMap[chave]) {
            recordePessoalMap[chave] = numVal;
          }
        });
      }

      // Fallback indexado pelo nome do treino (ex: Bike Regenerativa -> Tempo de Ciclismo)
      if (trRowLimpo && unidade.toLowerCase() !== "sessão") {
        historicoLowerMap[`treino:${trRowLimpo}`] = formatado;
        ultimoValorNumMap[`treino:${trRowLimpo}`] = numVal;
        if (obs) ultimaObsSeriesMap[`treino:${trRowLimpo}`] = obs;
        if (!recordePessoalMap[`treino:${trRowLimpo}`] || numVal > recordePessoalMap[`treino:${trRowLimpo}`]) {
          recordePessoalMap[`treino:${trRowLimpo}`] = numVal;
        }
      }
    }
  }

  const qtdExerciciosFicha = (ficha.exercicios || []).length;
  const chaveTreinoFallback = `treino:${limparPrefixoTreino(ficha.nome).toLowerCase()}`;

  const mapaEquipFator = obterMapaGuiaExercicios(ss);   // v5.3: equipamento → fator de volume
  const txMapa = txMapaExercicios_(ss);                  // v6.0: tipo de carga e músculos por exercício
  const txDe = nome => txMapa[String((mapaEquipFator[String(nome || "").toLowerCase()] || {}).id || "").toUpperCase()] || null;
  const mCirc = (ficha.exercicios || []).some(e => e.modoInput === "circuito") ? datCarregar_(ss) : null;   // v8.6
  const exerciciosEnriquecidos = (ficha.exercicios || []).map(item => {
    const sinonimos = obterSinonimosExercicio(item.exercicio).map(s => s.toLowerCase());
    // Se a ficha tem apenas 1 exercício (ex: Bike Regenerativa ou Corrida), aceita também o histórico daquele treino
    if (qtdExerciciosFicha === 1 && !ficha.semFallbackTreino) {
      sinonimos.push(chaveTreinoFallback);
    }

    let cargaAnt = "Sem registro";
    let ultVal = "";
    let ultObs = "";
    let pr = 0;
    const forca = ["carga_reps", "nivel_reps", "peso_corporal", "isometria"].indexOf(item.modoInput) >= 0;
    const H = forca ? G.hist : historicoLowerMap, U = forca ? G.ult : ultimoValorNumMap;
    const O = forca ? G.obs : ultimaObsSeriesMap, P = forca ? G.pr : recordePessoalMap;

    for (let s of sinonimos) {
      const chaveNum = forca ? s + "|" + UN_MODO[item.modoInput] : s;
      if (H[s] !== undefined) {
        ultVal = U[chaveNum] !== undefined ? U[chaveNum] : (forca ? ultVal : U[chaveNum]);
        if (item.modoInput === "nivel_reps" && ultVal !== "") {
          cargaAnt = `Nível ${ultVal}`;
        } else {
          cargaAnt = H[s];
        }
      }
      if (O[s]) {
        ultObs = O[s];
      }
      if (P[chaveNum] && P[chaveNum] > pr) {
        pr = P[chaveNum];
      }
    }

    if (item.modoInput === "circuito") {        // v8.6: última vez e maior volta sem pausa
      const hist = circHistorico_(mCirc, String((mapaEquipFator[item.exercicio.toLowerCase()] || {}).id || "").toUpperCase());
      const ultima = hist.length ? hist[hist.length - 1].voltas : [];
      cargaAnt = ultima.length ? Math.max.apply(null, ultima.map(v => v.total)) + " reps seguidas" : "Sem registro";
      ultObs = ultima.map(circTextoVolta_).join(" · ");
      ultVal = "";
      pr = hist.reduce((mx, h) => h.voltas.reduce((a, v) => Math.max(a, v.total), mx), 0);
    }

    return {
      circuito: item.circuito || null,
      exercicio: item.exercicio,
      seriesReps: item.seriesReps,
      focoMuscular: item.focoMuscular,
      comoFazer: item.comoFazer,
      linkYoutube: item.linkYoutube,
      modoInput: item.modoInput,
      unidadePadrao: item.unidadePadrao,
      ehUnilateral: item.ehUnilateral,
      cargaOpcional: item.modoInput === "carga_reps" && /eleva[cç][aã]o p[eé]lvica/i.test(item.exercicio),   // v8.5: sem peso, grava as reps
      fatorVolume: txDe(item.exercicio) ? txDe(item.exercicio).fator : histFatorVolume_(item.exercicio, (mapaEquipFator[String(item.exercicio || "").toLowerCase()] || {}).equipamento || ""),
      musculos: txDe(item.exercicio) ? { p: txDe(item.exercicio).p, s: txDe(item.exercicio).s } : txMusculosDoTexto_(item.focoMuscular),
      cargaAnterior: cargaAnt,
      ultimoValorNum: ultVal,
      ultimaObsSeries: ultObs,
      recordePessoal: pr
    };
  });

  // v6.2: o antigo "Modo Exame" fixo do Kung Fu saiu. Os exercícios do pós-aula agora estão na
  // ficha de Kung Fu (Ficha_Exercícios / Arsenal) e chegam acima como exercícios normais.

  return {
    nome: ficha.nome,
    modalidade: modalidade,
    descricao: ficha.descricao || "Execute os exercícios com atenção à postura e estabilidade.",
    exercicios: exerciciosEnriquecidos,
    historicoBruto: historicoBruto,
    mostrarMapaMuscular: txMostrarMapaFicha_(ss, ficha.nome)   // v6.0: só musculação e fisio
  };
}

/**
 * Última data em que cada ficha foi feita (usada para ordenar a Biblioteca e variar os treinos).
 * @returns {Object<string,string>} Nome da ficha em minúsculas → "AAAA-MM-DD".
 */
function getUltimasExecucoesFichas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), tz = Session.getScriptTimeZone();
  const linhas = obterLinhasProgresso_(ss) || [];
  const mapa = {};
  linhas.slice(1).forEach(r => {
    const iso = datIso_(r[0], tz), k = limparPrefixoTreino(r[1]).toLowerCase();
    if (iso && k && (!mapa[k] || iso > mapa[k])) mapa[k] = iso;
  });
  return mapa;
}

/**
 * FASE 2B: troca / inclusão de exercício durante o treino.
 * Devolve os exercícios de força disponíveis para substituição (Arsenal + aba Exercícios),
 * com foco muscular, para o app sugerir alternativas do mesmo grupo.
 */
const EXCLUI_TROCA_ = /corrida|esteira|bike|caminhada|ciclismo|futebol|kung ?fu|chi ?kung|tai ?chi|fisioterapia|ativa[cç][aã]o|v[oô]lei|futev[oô]lei|nata[cç][aã]o/i;

/**
 * Exercícios de força disponíveis para trocar ou acrescentar num treino em andamento
 * (catálogo + exercícios das fichas), sem corrida, bike, futebol, aulas e fisioterapia.
 * @returns {Array<{exercicio: string, focoMuscular: string, modoInput: string, unidadePadrao: string, grupo: string,
 *   equipamento: string, alternativaA: string, casa: boolean, seriesReps: string, usadoEm: string[]}>} Em ordem alfabética.
 */
function getCatalogoTroca() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const guia = obterMapaGuiaExercicios(ss);
  const mapa = {};
  const SEM_EQUIP_ = /solo|peso corporal|el[aá]stico|bosu|tornozeleira|prancha de flex|degrau|parede/i;
  const COM_EQUIP_ = /smith|polia|halter|barra|banco|anilha|w4|m[aá]quina|rack/i;
  const consider = (nome, categoria, seriesReps, treino) => {
    nome = String(nome || "").trim();
    if (!nome || EXCLUI_TROCA_.test(nome)) return;
    const gInfo = guia[nome.toLowerCase()] || {};
    if (!String(seriesReps || "").trim() && gInfo.prescricao) seriesReps = gInfo.prescricao;
    const cfg = modoDoExercicio_(gInfo, nome, seriesReps, categoria);
    if (["carga_reps", "nivel_reps", "peso_corporal", "isometria", "circuito"].indexOf(cfg.modoInput) < 0) return;
    const k = nome.toLowerCase();
    if (!mapa[k]) {
      const g = guia[k] || {};   // grupo, equipamento e alternativa vêm da aba Exercícios
      mapa[k] = {
        exercicio: nome, focoMuscular: g.focoMuscular || "", modoInput: cfg.modoInput, unidadePadrao: cfg.unidadePadrao,
        grupo: g.grupo || "", equipamento: g.equipamento || "", alternativaA: g.alternativaA || "",
        casa: !!(g.equipamento && SEM_EQUIP_.test(g.equipamento) && !COM_EQUIP_.test(g.equipamento.replace(/\(.*?\)/g, ""))),
        partes: circNomesCurtos_((g.circuito || []).map(p => p.nome)),        // v8.6
        seriesReps: String(seriesReps || "").trim() || (cfg.modoInput === "isometria" ? "3x30seg" : "3x10"), usadoEm: []
      };
    }
    if (treino && mapa[k].usadoEm.indexOf(treino) < 0) mapa[k].usadoEm.push(treino);
    if (!mapa[k].seriesReps || mapa[k].seriesReps === "-") mapa[k].seriesReps = String(seriesReps || "").trim() || mapa[k].seriesReps;
  };
  getBibliotecaTreinos().forEach(t => (t.exercicios || []).forEach(e => consider(e.exercicio, t.categoria, e.prescricaoBase || e.seriesReps, t.nomeExibicao)));
  Object.keys(guia).forEach(k => consider(guia[k].exercicio || k, "", "", ""));
  return Object.keys(mapa).map(k => mapa[k]).sort((a, b) => a.exercicio.localeCompare(b.exercicio, "pt-BR"));
}

/**
 * Monta a ficha de UM exercício (última carga, PR e guia) para entrar num treino em andamento.
 * Exercício fora do catálogo volta em carga × reps e é criado como "pendente_revisao" ao salvar.
 * @param {string} nomeTreino Treino em andamento (define o contexto do histórico).
 * @param {string} nomeExercicio Exercício escolhido.
 * @param {string} seriesRepsSugerido Prescrição sugerida.
 * @param {boolean=} doCatalogo v8.5: a prescrição veio do catálogo (na semana leve, reduz as séries como no resto da ficha).
 * @returns {Object} Um item no formato de getDetalhesTreino().exercicios.
 */
function getExercicioParaTroca(nomeTreino, nomeExercicio, seriesRepsSugerido, doCatalogo) {
  const nome = String(nomeExercicio || "").trim();
  if (!nome) throw new Error("Informe o nome do exercício.");
  const guia = obterMapaGuiaExercicios(SpreadsheetApp.getActiveSpreadsheet())[nome.toLowerCase()] || {};
  let sr = String(seriesRepsSugerido || "3x10").trim();
  if (doCatalogo) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const fase = faseDoDia_(ss, Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd"));
    const k = normChaveExata_(limparPrefixoTreino(nomeTreino));
    const ficha = fase && fase.leve ? datLer_(ss, EST_ABAS.fichas).filter(r => normChaveExata_(limparPrefixoTreino(r[1])) === k)[0] : null;
    if (ficha && String(ficha[7] || "").trim().toUpperCase() === "SIM") sr = faseReduzirSeries_(sr, fase.volume);
  }
  const cfg = modoDoExercicio_(guia, nome, sr, "");
  const modo = ["carga_reps", "nivel_reps", "peso_corporal", "isometria", "circuito"].indexOf(cfg.modoInput) >= 0 ? cfg : { modoInput: "carga_reps", unidadePadrao: "kg" };
  const fichaTmp = {
    nome: nomeTreino, nomeExibicao: limparPrefixoTreino(nomeTreino), descricao: "", categoria: "", semFallbackTreino: true,
    exercicios: [{
      exercicio: nome, seriesReps: sr, descricaoLinha: "", focoMuscular: guia.focoMuscular || "", comoFazer: guia.comoFazer || "",
      linkYoutube: guia.linkMidia || "", modoInput: modo.modoInput, unidadePadrao: modo.unidadePadrao, circuito: modo.circuito || null, ehUnilateral: verificarUnilateral(nome, sr)
    }]
  };
  const det = getDetalhesTreino(nomeTreino, fichaTmp);
  return det.exercicios[0];
}

/**
 * Histórico de um exercício para o gráfico de evolução, juntando sinônimos e, se pedido,
 * filtrando pelo contexto (academia, Kung Fu...).
 * @param {string} nomeExercicio Nome do exercício.
 * @param {string} modalidadeFiltro Contexto ("" = todos).
 * @returns {Array<{data: string, cargaNum: number, cargaBruta: string, detalheSeries: string}>} Em ordem cronológica.
 */
function getHistoricoCargas(nomeExercicio, modalidadeFiltro) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dados = obterLinhasProgresso_(ss);
  if (!dados) return [];

  const tz = Session.getScriptTimeZone();
  const sinonimos = obterSinonimosExercicio(nomeExercicio).map(s => s.toLowerCase());
  const nomeLimpoAlvo = limparPrefixoTreino(nomeExercicio).toLowerCase();
  if (!sinonimos.includes(nomeLimpoAlvo)) sinonimos.push(nomeLimpoAlvo);

  const mapaCategorias = obterMapaCategoriasTreinos_();
  const modalidadeAlvo = modalidadeFiltro
    ? obterChaveModalidade_(modalidadeFiltro, "", mapaCategorias) || normalizarChaveModalidade_(modalidadeFiltro)
    : "";

  const resultado = [];

  for (let i = 1; i < dados.length; i++) {
    const nomeTreinoRaw = String(dados[i][1] || "").trim();
    const tr = limparPrefixoTreino(nomeTreinoRaw).toLowerCase();
    const modalidadeLinha = obterChaveModalidade_(nomeTreinoRaw, "", mapaCategorias);
    if (modalidadeAlvo && modalidadeLinha !== modalidadeAlvo) continue;

    const ex = String(dados[i][2] || "").trim().toLowerCase();
    const unidade = String(dados[i][4] || "").trim();

    if (sinonimos.includes(ex) || (sinonimos.includes(tr) && unidade.toLowerCase() !== "sessão")) {
      const dataVal = dados[i][0];
      const dataFmt = (dataVal instanceof Date)
        ? Utilities.formatDate(dataVal, tz, "dd/MM")
        : String(dataVal).substring(5, 10).split('-').reverse().join('/');

      const valNum = parseFloat(String(dados[i][3] || "0").replace(',', '.')) || 0;
      const obs = String(dados[i][5] || "").trim();

      resultado.push({
        data: dataFmt,
        cargaNum: valNum,
        cargaBruta: `${valNum} ${unidade}`,
        detalheSeries: obs
      });
    }
  }
  return resultado;
}

/**
 * Catálogo para a tela de exercícios: todos os exercícios (inclusive fora de ficha), com guia,
 * fichas em que aparecem e status.
 * @returns {{sucesso: boolean, exercicios?: Object[], resumo?: Object, erro?: string}}
 *   Cada exercício: {id, exercicio, focoMuscular, comoFazer, linkMidia, equipamento, grupo, prescricao, alternativaA, fichas[], status, noGuia}.
 */
function getCatalogoExercicios() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const guia = obterMapaGuiaExercicios(ss);
    const mapa = {};

    const registrar = nome => {
      const chave = String(nome || "").trim().toLowerCase();
      if (!chave) return null;
      if (!mapa[chave]) {
        const g = guia[chave] || {};
        mapa[chave] = {
          id: g.id || "",
          exercicio: String(nome).trim(),
          focoMuscular: g.focoMuscular || "",
          comoFazer: g.comoFazer || "",
          linkMidia: g.linkMidia || "",
          equipamento: g.equipamento || "",
          grupo: g.grupo || "",
          prescricao: g.prescricao || "",
          alternativaA: g.alternativaA || "",
          circuito: (g.circuito || []).map(p => p.nome),     // v8.6
          fichas: [],
          status: "ativo",
          noGuia: Boolean(guia[chave])
        };
      }
      return mapa[chave];
    };

    Object.keys(guia).forEach(k => registrar(guia[k].exercicio || k));

    // Em quais fichas cada exercício aparece e a prescrição de lá (v6.4: vem da Biblioteca, por ID)
    getBibliotecaTreinos().forEach(t => (t.exercicios || []).forEach(e => {
      const item = registrar(e.exercicio);
      if (!item) return;
      if (item.fichas.indexOf(t.nomeExibicao) < 0) item.fichas.push(t.nomeExibicao);
      if (!item.prescricao && e.seriesReps && e.seriesReps !== "-") item.prescricao = e.prescricaoBase || e.seriesReps;   // v8.5: a da ficha, não a da semana leve
      if (!item.grupo && t.categoria) item.grupo = t.categoria;
    }));

    // Status (exercícios criados durante um treino nascem como "pendente_revisao")
    const abaEx = obterAba_(ss, EST_ABAS.exercicios);
    if (abaEx && abaEx.getLastRow() > 1) {
      const dados = abaEx.getRange(2, 1, abaEx.getLastRow() - 1, 8).getValues();
      dados.forEach(r => {
        const st = String(r[6] || "").trim().toLowerCase();
        if (st === "mesclado" || st === "arquivado") return;     // fundidos e arquivados somem da biblioteca
        const item = registrar(r[1]);
        if (!item) return;
        if (!item.id && r[0]) item.id = String(r[0]).trim();
        if (st && st !== "ativo") item.status = st;
        if (!item.focoMuscular && r[2]) item.focoMuscular = String(r[2]).trim();
        if (!item.comoFazer && r[3]) item.comoFazer = String(r[3]).trim();
        if (!item.linkMidia && r[4]) item.linkMidia = String(r[4]).trim();
      });
    }

    const lista = Object.keys(mapa).map(k => mapa[k]);
    lista.forEach(it => {
      if (!it.grupo) it.grupo = "Sem grupo";
      it.emFicha = it.fichas.length > 0;
      it.temMidia = Boolean(it.linkMidia);
    });
    lista.sort((a, b) => a.exercicio.localeCompare(b.exercicio, "pt-BR"));

    const semGrupo = lista.filter(i => i.grupo === "Sem grupo").length;
    return {
      sucesso: true,
      exercicios: lista,
      resumo: {
        total: lista.length,
        semFicha: lista.filter(i => !i.emFicha).length,
        semMidia: lista.filter(i => !i.temMidia).length,
        pendentes: lista.filter(i => i.status === "pendente_revisao").length,
        semGrupo: semGrupo
      }
    };
  } catch (e) {
    console.error("Erro em getCatalogoExercicios: " + e.toString());
    return { sucesso: false, erro: e.message, exercicios: [], resumo: {} };
  }
}

/**
 * Arquiva ou reativa uma ficha. Ficha arquivada some da Biblioteca e do planejamento,
 * mas continua no histórico e no Hall.
 * @param {string} nomeFicha Nome da ficha.
 * @param {boolean} arquivar true arquiva; false reativa.
 * @returns {{sucesso: boolean, mensagem: string, arquivada?: boolean}}
 */
function definirStatusFicha(nomeFicha, arquivar) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { sucesso: false, mensagem: "O sistema está ocupado. Tente de novo." };
  try {
    const nome = String(nomeFicha || "").trim();
    if (!nome) return { sucesso: false, mensagem: "Informe a ficha." };
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const abaFi = obterAba_(ss, EST_ABAS.fichas);
    if (!abaFi) return { sucesso: false, mensagem: "A aba Fichas não foi encontrada." };

    const alvo = normChaveExata_(limparPrefixoTreino(nome));
    const dados = abaFi.getRange(1, 1, abaFi.getLastRow(), EST_CAB.fichas.length).getValues();
    let linha = 0;
    for (let i = 1; i < dados.length; i++) {
      if (normChaveExata_(limparPrefixoTreino(dados[i][1])) === alvo) { linha = i + 1; break; }
    }
    if (!linha) return { sucesso: false, mensagem: "Ficha não encontrada na aba Fichas." };

    abaFi.getRange(linha, 10).setValue(arquivar ? "arquivada" : "ativa");
    SpreadsheetApp.flush();
    return {
      sucesso: true,
      arquivada: Boolean(arquivar),
      mensagem: arquivar
        ? "\"" + limparPrefixoTreino(nome) + "\" foi arquivada. O histórico continua no Hall."
        : "\"" + limparPrefixoTreino(nome) + "\" voltou para a biblioteca."
    };
  } catch (e) {
    console.error("Erro em definirStatusFicha: " + e.toString());
    return { sucesso: false, mensagem: e.message };
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}
