/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Taxonomia: movimentos, músculos e tipo de carga
 * ============================================================================
 * Cada linha da aba Exercícios aponta para um MOVIMENTO (coluna M, aba Movimentos),
 * e o movimento diz quais músculos trabalha (primários e secundários). Assim
 * "Desenvolvimento com Halteres" e "Desenvolvimento no Smith" contam para os mesmos
 * músculos, com progressão de carga separada por equipamento.
 *
 * Coluna N da aba Exercícios — Tipo_Carga:
 *   "por lado" (halteres e unilaterais: o volume conta os dois lados), "total" (barra,
 *   Smith, máquina, polia), "peso corporal", "nível" (elástico, máquina com níveis),
 *   "tempo", "assistido".
 *
 * Os 16 grupos musculares (TX_MUSCULOS) são fixos no código. Sem movimento, os
 * músculos saem do texto de Foco_Muscular (TX_PALAVRAS).
 */

const TX_ABA_MOVIMENTOS = "Movimentos";
const TX_COL_MOV = 13;       // M
const TX_COL_TIPO = 14;      // N
const TX_TIPOS_CARGA = ["por lado", "total", "peso corporal", "nível", "tempo", "assistido"];

/** Os 16 grupos do mapa: código, nome, vista. */
const TX_MUSCULOS = [
  ["peito", "Peitoral", "frente"], ["ombros", "Ombros", "ambas"], ["biceps", "Bíceps", "frente"],
  ["triceps", "Tríceps", "costas"], ["antebraco", "Antebraço", "ambas"], ["abdomen", "Abdômen", "frente"],
  ["obliquos", "Oblíquos", "frente"], ["trapezio", "Trapézio", "costas"], ["dorsais", "Dorsais (costas)", "costas"],
  ["lombar", "Lombar", "costas"], ["gluteos", "Glúteos", "costas"], ["quadriceps", "Quadríceps", "frente"],
  ["posteriores", "Posteriores da coxa", "costas"], ["adutores", "Adutores", "frente"],
  ["panturrilha", "Panturrilha", "costas"], ["tornozelo", "Tornozelo / tibial", "frente"]
];

/** Palavras do Foco_Muscular → código do músculo. A ordem no texto decide o principal. */
const TX_PALAVRAS = [
  [/triceps sural|gastrocnem|soleo|panturrilh|aquiles/, "panturrilha"],
  [/peitoral|peito/, "peito"],
  [/deltoide|ombro/, "ombros"],
  [/bicep/, "biceps"],
  [/tricep/, "triceps"],
  [/antebraco|punho|pegada forte/, "antebraco"],
  [/obliqu/, "obliquos"],
  [/abdom|reto abdominal|transverso|\bcore\b/, "abdomen"],
  [/trapezi/, "trapezio"],
  [/latissimo|dorsal|dorso|costas|romboide/, "dorsais"],
  [/lombar|eretor/, "lombar"],
  [/glute/, "gluteos"],
  [/quadricep/, "quadriceps"],
  [/isquio|posterior(es)? da coxa|cadeia posterior/, "posteriores"],
  [/adutor/, "adutores"],
  [/tornozelo|tibial|fibular|inversor/, "tornozelo"]
];

/**
 * Músculos a partir de um texto livre (Foco_Muscular): o primeiro citado é o principal.
 * @param {string} texto Texto.
 * @returns {{p: string[], s: string[]}} Códigos de TX_MUSCULOS (principal e secundários).
 */
function txMusculosDoTexto_(texto) {
  const t = normTexto_(String(texto || "").replace(/\(.*?\)/g, m => " " + m.slice(1, -1) + " "));
  const achados = [];
  let resto = t;
  TX_PALAVRAS.forEach(([re, cod]) => {
    const m = re.exec(resto);
    if (!m) return;
    if (!achados.some(a => a.cod === cod)) achados.push({ cod: cod, pos: m.index });
    resto = resto.replace(new RegExp(re.source, "g"), w => " ".repeat(w.length));   // "tríceps sural" não vira tríceps
  });
  achados.sort((a, b) => a.pos - b.pos);
  return { p: achados.slice(0, 1).map(a => a.cod), s: achados.slice(1).map(a => a.cod) };
}

/**
 * Lista de códigos de músculo de uma célula ("quadriceps, gluteos").
 * @param {*} v Valor da célula.
 * @returns {string[]}
 */
function txListaCodigos_(v) {
  const validos = {};
  TX_MUSCULOS.forEach(m => { validos[m[0]] = true; });
  return String(v || "").split(/[,;/]+/).map(x => normTexto_(x).replace(/\s+/g, "")).filter(x => validos[x]);
}

/**
 * Normaliza o tipo de carga para um dos valores de TX_TIPOS_CARGA.
 * @param {*} v Valor da célula Tipo_Carga.
 * @returns {string} Tipo normalizado ou "".
 */
function txNormTipo_(v) {
  const t = normTexto_(v);
  if (!t) return "";
  if (/lado|halter|unilat/.test(t)) return "por lado";
  if (/corporal/.test(t)) return "peso corporal";
  if (/nivel/.test(t)) return "nível";
  if (/tempo/.test(t)) return "tempo";
  if (/assist/.test(t)) return "assistido";
  return "total";
}

/**
 * Fator de volume: "por lado" conta os dois lados (2). Sem tipo definido, usa a regra por nome/equipamento.
 * @param {string} tipoCarga Tipo normalizado.
 * @param {string} nome Nome do exercício.
 * @param {string} equipamento Equipamento.
 * @returns {number} 1 ou 2.
 */
function txFatorVolume_(tipoCarga, nome, equipamento) {
  const tipo = txNormTipo_(tipoCarga);
  if (tipo) return tipo === "por lado" ? 2 : 1;
  return histFatorVolume_(nome, equipamento);
}

/**
 * Tudo o que o app precisa saber de cada exercício, por ID. Músculos vêm do movimento (aba Movimentos);
 * sem movimento, do Foco_Muscular; em último caso, do Grupo.
 * @param {Spreadsheet} ss Planilha.
 * @returns {Object<string, {nome: string, equipamento: string, status: string, movId: string, movimento: string,
 *   tipoCarga: string, fator: number, p: string[], s: string[], circuito?: boolean}>}
 */
function txMapaExercicios_(ss) {
  const abaEx = obterAba_(ss, EST_ABAS.exercicios);
  const out = {};
  if (!abaEx || abaEx.getLastRow() < 2) return out;
  const movs = {};
  const abaMov = obterAba_(ss, TX_ABA_MOVIMENTOS);
  if (abaMov && abaMov.getLastRow() > 1) {
    abaMov.getRange(2, 1, abaMov.getLastRow() - 1, 5).getValues().forEach(r => {
      const id = String(r[0] || "").trim().toUpperCase();
      if (id) movs[id] = { nome: String(r[1] || "").trim(), p: txListaCodigos_(r[3]), s: txListaCodigos_(r[4]) };
    });
  }
  const largura = Math.max(TX_COL_TIPO, Math.min(abaEx.getLastColumn(), TX_COL_TIPO));
  abaEx.getRange(2, 1, abaEx.getLastRow() - 1, largura).getValues().forEach(r => {
    const id = String(r[0] || "").trim().toUpperCase();
    if (!id) return;
    const nome = String(r[1] || "").trim(), equip = String(r[8] || "").trim();
    const movId = String(r[TX_COL_MOV - 1] || "").trim().toUpperCase();
    const tipo = txNormTipo_(r[TX_COL_TIPO - 1]);
    const mov = movs[movId];
    let mus = mov && (mov.p.length || mov.s.length) ? { p: mov.p, s: mov.s } : txMusculosDoTexto_(r[2]);
    if (!mus.p.length && !mus.s.length) mus = txMusculosDoTexto_(r[10]);   // último recurso: o Grupo
    out[id] = { nome: nome, equipamento: equip, status: String(r[6] || "").trim().toLowerCase() || "ativo", movId: mov ? movId : "", movimento: mov ? mov.nome : "",
      tipoCarga: tipo, fator: txFatorVolume_(tipo, nome, equip), p: mus.p, s: mus.s };
  });
  // v8.6: o circuito trabalha os músculos das partes dele
  const circ = circLer_(ss);
  Object.keys(circ).forEach(id => {
    if (!out[id]) return;
    const m = circMusculos_(circ[id].map(p => p.id), out);
    out[id].p = m.p; out[id].s = m.s; out[id].circuito = true;
  });
  return out;
}

/**
 * Diz se a ficha mostra o mapa muscular (musculação e fisioterapia).
 * @param {Spreadsheet} ss Planilha.
 * @param {string} nomeTreino Nome da ficha.
 * @returns {boolean}
 */
function txMostrarMapaFicha_(ss, nomeTreino) {
  const fichas = datLer_(ss, EST_ABAS.fichas);
  const mods = {};
  datLer_(ss, EST_ABAS.modalidades).forEach(r => { mods[String(r[0])] = { nome: String(r[1]), musc: String(r[3]) }; });
  const k1 = normChaveExata_(nomeTreino), k2 = normChaveExata_(limparPrefixoTreino(nomeTreino));
  const f = fichas.filter(r => { const k = normChaveExata_(r[1]); return k === k1 || k === k2; })[0];
  const texto = normTexto_(nomeTreino);
  if (/fisio/.test(texto)) return true;
  if (!f) return /superiores|inferiores|full body|academia|muscula/.test(texto);
  const mod = mods[String(f[2])] || {};
  return String(f[7]).toUpperCase() === "SIM" || String(mod.musc).toUpperCase() === "SIM" || /fisio/.test(normTexto_(mod.nome)) || /fisio/.test(normTexto_(f[1]));
}
