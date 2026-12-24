/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Integridade dos dados
 * ============================================================================
 * Menu 🐉 da planilha (e ⚙ › Backup e manutenção, no app):
 *
 *   Verificar integridade dos dados → SÓ LÊ. Lista referência quebrada: séries e
 *     linhas de ficha apontando para exercício inexistente ou fundido, alternativas
 *     e apelidos órfãos.
 *
 *   Reparar referências… → mostra o que vai mudar e pede confirmação; se confirmar,
 *     faz um backup e corrige. Pode rodar quantas vezes quiser.
 *
 * Também converte a coluna Alternativa_A de nome para ID (EX-xxx), caso alguém
 * digite um nome nela à mão.
 */

/**
 * IDs que sumiram da aba Exercícios (linhas apagadas em 14/11) e para onde vão.
 *   para: ID que herda as referências · nomeEsperado: trava de segurança —
 *   se o exercício de destino tiver outro nome, o mapeamento é ignorado.
 *   recriar: devolve a linha ao catálogo como "arquivado", com o histórico intacto.
 *
 * EX-046: troque a linha por { para: "EX-026", nomeEsperado: "Eversão de tornozelo com Mini-Band" }
 * se preferir somar aquelas 2 séries à Eversão com Mini-Band.
 */
const INT_IDS_MORTOS = {
  "EX-100": { para: "EX-045", nomeEsperado: "Agachamento no Smith" },
  "EX-046": { recriar: { nome: "Eversão e Inversão com Elástico" } }
};

/** Nomes antigos (de antes das renomeações de 14/11) e o exercício que os substituiu. */
const INT_NOMES_ANTIGOS = {
  "Barra Fixa": { para: "EX-006", nomeEsperado: "Barra Fixa Pegada Neutra" },
  "Rosca Direta (Halteres ou Barra)": { para: "EX-040", nomeEsperado: "Rosca Direta com halteres" },
  "Agachamento na máquina": { para: "EX-045", nomeEsperado: "Agachamento no Smith" }
};

// ---------------------------------------------------------------------------
// Análise (não grava nada)
// ---------------------------------------------------------------------------
/**
 * Procura referências quebradas sem gravar nada: séries e linhas de ficha apontando para exercício
 * inexistente ou fundido, alternativas por nome (converte para ID), apelidos órfãos e IDs antigos conhecidos.
 * @param {Spreadsheet} ss Planilha.
 * @returns {{ops: Object[], pendentes: string[], avisos: string[]}} ops = correções que repararReferencias aplicaria.
 */
function intAnalisar_(ss) {
  const cat = excLerCatalogo_(ss);
  const ap = excLerApelidos_(ss);
  const A = { problemas: [], ops: [], pendentes: [], avisos: [] };
  if (!cat.aba) { A.problemas.push("A aba Exercícios não foi encontrada."); return A; }

  // --- mapas configurados, com trava de segurança
  const mortos = {};
  const invalidos = {};   // mapas cujo destino mudou: só viram aviso se alguém precisar deles
  const avisar = chave => { if (invalidos[chave]) { A.avisos.push(invalidos[chave]); delete invalidos[chave]; } };
  Object.keys(INT_IDS_MORTOS).forEach(id => {
    const cfg = INT_IDS_MORTOS[id];
    if (excPorId_(cat, id)) return;                                   // o ID existe: nada a fazer
    if (cfg.recriar) { mortos[id.toUpperCase()] = { recriar: cfg.recriar }; return; }
    const alvo = excPorId_(cat, cfg.para);
    if (alvo && alvo.status !== "mesclado" && alvo.chave === normChaveExata_(cfg.nomeEsperado)) mortos[id.toUpperCase()] = { item: alvo };
    else invalidos[id.toUpperCase()] = "Mapa " + id + " → " + cfg.para + " ignorado: o destino não é mais \"" + cfg.nomeEsperado + "\".";
  });
  const nomesExtra = {};
  Object.keys(INT_NOMES_ANTIGOS).forEach(nome => {
    const cfg = INT_NOMES_ANTIGOS[nome];
    const alvo = excPorId_(cat, cfg.para);
    if (alvo && alvo.status !== "mesclado" && alvo.chave === normChaveExata_(cfg.nomeEsperado)) nomesExtra[normChaveExata_(nome)] = alvo.id;
    else invalidos[normChaveExata_(nome)] = "Mapa \"" + nome + "\" → " + cfg.para + " ignorado: o destino não é mais \"" + cfg.nomeEsperado + "\".";
  });
  const recriar = {};    // id → nome, só se o ID for referenciado em algum lugar
  // apelidos já com o reparo aplicado (em memória), para seguir rastros que passam por um ID apagado
  const apR = { aba: ap.aba, linhas: ap.linhas.map(a => {
    const m = mortos[a.destinoId.toUpperCase()];
    return m && m.item ? Object.assign({}, a, { destinoId: m.item.id }) : a;
  }) };

  /** Para um ID de exercício referenciado: { ok } | { para: item } | { recriar } | { perdido } */
  const destinoDeId = bruto => {
    const id = String(bruto || "").trim().toUpperCase();
    const item = excPorId_(cat, id);
    if (item && item.status !== "mesclado") return { ok: true, item: item };
    if (item) {                                                       // mesclado: segue o rastro
      const fim = excResolver_(cat, apR, item.nome);
      return fim ? { para: fim, motivo: "fundido" } : { perdido: true, motivo: "fundido sem destino" };
    }
    const m = mortos[id];
    if (m && m.item) return { para: m.item, motivo: "apagado" };
    if (m && m.recriar) { recriar[id] = m.recriar.nome; return { recriar: true }; }
    avisar(id);
    return { perdido: true, motivo: "apagado" };
  };
  const nomeItem = it => it.nome + " (" + it.id + ")";
  const set = (aba, nomeAba, linha, col, de, para, desc) => A.ops.push({ tipo: "set", aba: aba, nomeAba: nomeAba, linha: linha, col: col, de: de, para: para, desc: desc });
  const del = (aba, nomeAba, linha, desc) => A.ops.push({ tipo: "del", aba: aba, nomeAba: nomeAba, linha: linha, desc: desc });

  // --- A. o próprio catálogo
  const vistosId = {}, vistosNome = {};
  cat.linhas.forEach(it => {
    if (!it.id) A.problemas.push("Exercícios L" + it.linha + ": \"" + it.nome + "\" está sem ID.");
    else if (vistosId[it.id.toUpperCase()]) A.problemas.push("Exercícios: o ID " + it.id + " aparece em duas linhas (L" + vistosId[it.id.toUpperCase()] + " e L" + it.linha + ").");
    else vistosId[it.id.toUpperCase()] = it.linha;
    if (it.status === "mesclado" || !it.chave) return;
    if (vistosNome[it.chave]) A.problemas.push("Exercícios: \"" + it.nome + "\" está duplicado (L" + vistosNome[it.chave] + " e L" + it.linha + "). Use Fundir no app.");
    else vistosNome[it.chave] = it.linha;
  });

  // --- B. Séries (histórico)
  const abaSer = obterAba_(ss, EST_ABAS.series);
  if (abaSer && abaSer.getLastRow() > 1) {
    const perdidos = {};
    abaSer.getRange(2, 3, abaSer.getLastRow() - 1, 1).getValues().forEach((v, i) => {
      const id = String(v[0] || "").trim();
      if (!id) return;
      const d = destinoDeId(id);
      if (d.para) set(abaSer, "Séries", i + 2, 3, id, d.para.id, "Histórico " + id + " (" + d.motivo + ") → " + nomeItem(d.para));
      else if (d.perdido) perdidos[id] = (perdidos[id] || 0) + 1;
    });
    Object.keys(perdidos).forEach(id => A.pendentes.push("Séries: " + perdidos[id] + " série(s) apontam para " + id + ", que não existe e não tem destino definido."));
  }

  // --- C. Ficha_Exercícios
  const abaFE = obterAba_(ss, EST_ABAS.fichaEx);
  if (abaFE && abaFE.getLastRow() > 1) {
    const dados = abaFE.getRange(2, 1, abaFE.getLastRow() - 1, 4).getValues();
    const temNaFicha = {};
    dados.forEach(d => { temNaFicha[String(d[0]) + "|" + String(d[2]).trim().toUpperCase()] = true; });
    const fichas = {};
    datLer_(ss, EST_ABAS.fichas).forEach(f => { fichas[String(f[0]).trim()] = String(f[1]); });
    dados.forEach((d, i) => {
      const fid = String(d[0] || "").trim(), id = String(d[2] || "").trim();
      if (!fid && !id) return;
      const nomeFicha = fichas[fid] || fid;
      if (fid && !fichas[fid]) A.problemas.push("Ficha_Exercícios L" + (i + 2) + ": a ficha " + fid + " não existe na aba Fichas.");
      if (!id) return;
      const d2 = destinoDeId(id);
      if (d2.para) {
        const k = fid + "|" + d2.para.id.toUpperCase();
        if (temNaFicha[k]) del(abaFE, "Ficha_Exercícios", i + 2, "Ficha \"" + nomeFicha + "\": " + id + " sai (a ficha já tem " + nomeItem(d2.para) + ")");
        else { set(abaFE, "Ficha_Exercícios", i + 2, 3, id, d2.para.id, "Ficha \"" + nomeFicha + "\" ordem " + d[1] + ": " + id + " → " + nomeItem(d2.para)); temNaFicha[k] = true; }
      } else if (d2.perdido) A.pendentes.push("Ficha \"" + nomeFicha + "\" ordem " + d[1] + ": " + id + " não existe e não tem destino definido.");
    });
  }

  // --- C2. v8.6: Circuitos
  const abaCirc = obterAba_(ss, CIRC_ABA);
  if (abaCirc && abaCirc.getLastRow() > 1) {
    abaCirc.getRange(2, 1, abaCirc.getLastRow() - 1, 4).getValues().forEach((d, i) => {
      const id = String(d[2] || "").trim();
      if (!String(d[0] || "").trim() || !id) return;
      if (!excPorId_(cat, String(d[0]))) A.problemas.push("Circuitos L" + (i + 2) + ": o circuito " + d[0] + " não existe na aba Exercícios.");
      const d2 = destinoDeId(id);
      if (d2.para) set(abaCirc, CIRC_ABA, i + 2, 3, id, d2.para.id, "Circuito " + d[0] + ": " + id + " → " + nomeItem(d2.para));
      else if (d2.perdido) A.pendentes.push("Circuito " + d[0] + ": " + id + " não existe e não tem destino definido.");
    });
  }

  // --- D. Alternativa_A (vira ID)
  cat.linhas.forEach(it => {
    if (it.status === "mesclado") return;
    const bruto = String(it.valores[EXC_COL.alt - 1] || "").trim();
    if (!bruto) return;
    let alvo = null, motivo = "";
    if (EXC_ID_RE.test(bruto)) {
      const d = destinoDeId(bruto);
      if (d.ok) alvo = d.item;
      else if (d.para) { alvo = d.para; motivo = bruto + " " + d.motivo; }
      else if (d.recriar) return;
      else { A.pendentes.push("Alternativa de \"" + it.nome + "\": " + bruto + " não existe."); return; }
      if (alvo.id.toUpperCase() === bruto.toUpperCase() && alvo.id.toUpperCase() !== it.id.toUpperCase()) return;   // já está certa
    } else {
      alvo = excResolver_(cat, apR, bruto, nomesExtra);
      if (!alvo) { avisar(normChaveExata_(bruto)); A.pendentes.push("Alternativa de \"" + it.nome + "\": \"" + bruto + "\" não corresponde a nenhum exercício."); return; }
      motivo = "nome → ID";
    }
    if (alvo.id.toUpperCase() === it.id.toUpperCase()) set(cat.aba, "Exercícios", it.linha, EXC_COL.alt, bruto, "", "Alternativa de \"" + it.nome + "\" apontava para ele mesmo: limpa");
    else set(cat.aba, "Exercícios", it.linha, EXC_COL.alt, bruto, alvo.id, "Alternativa de \"" + it.nome + "\": \"" + bruto + "\" → " + nomeItem(alvo) + (motivo ? " (" + motivo + ")" : ""));
  });

  // --- E. Apelidos
  ap.linhas.forEach(a => {
    if (a.tipo !== "Exercício") set(ap.aba, "Apelidos", a.linha, 2, a.tipo, "Exercício", "Apelido \"" + a.nomeAntigo + "\": tipo \"" + a.tipo + "\" → \"Exercício\" (o app só lia com acento)");
    if (!a.destinoId) return;
    const d = destinoDeId(a.destinoId);
    let atual = d.ok ? d.item : null;
    if (d.para) {
      atual = d.para;
      set(ap.aba, "Apelidos", a.linha, 5, a.destinoId, d.para.id, "Apelido \"" + a.nomeAntigo + "\": " + a.destinoId + " (" + d.motivo + ") → " + nomeItem(d.para));
    } else if (d.perdido) { A.pendentes.push("Apelido \"" + a.nomeAntigo + "\" aponta para " + a.destinoId + ", que não existe."); return; }
    if (atual && a.destinoNome !== atual.nome) set(ap.aba, "Apelidos", a.linha, 6, a.destinoNome, atual.nome, "Apelido \"" + a.nomeAntigo + "\": nome de destino atualizado para \"" + atual.nome + "\"");
  });

  // --- linhas a recriar
  Object.keys(recriar).forEach(id => A.ops.unshift({ tipo: "novaLinhaEx", id: id, nome: recriar[id],
    desc: "Catálogo: " + id + " \"" + recriar[id] + "\" volta como arquivado (preserva o histórico)" }));
  return A;
}

/**
 * Texto do resultado da análise para mostrar na planilha.
 * @param {Object} A Resultado de intAnalisar_.
 * @param {string} titulo Título.
 * @returns {string}
 */
function intResumo_(A, titulo) {
  const L = [titulo, ""];
  if (A.ops.length) {
    L.push("CORREÇÕES AUTOMÁTICAS (" + A.ops.length + "):");
    A.ops.forEach(o => L.push("  • " + o.desc));
    L.push("");
  }
  if (A.pendentes.length) {
    L.push("SEM DESTINO DEFINIDO (" + A.pendentes.length + ") — ficam como estão:");
    A.pendentes.forEach(p => L.push("  • " + p));
    L.push("");
  }
  if (A.problemas.length) {
    L.push("OUTROS PONTOS PARA CONFERIR (" + A.problemas.length + "):");
    A.problemas.forEach(p => L.push("  • " + p));
    L.push("");
  }
  if (A.avisos.length) { L.push("AVISOS:"); A.avisos.forEach(p => L.push("  • " + p)); L.push(""); }
  if (!A.ops.length && !A.pendentes.length && !A.problemas.length) L.push("✓ Nenhuma referência quebrada. Está tudo íntegro.");
  return L.join("\n");
}

/**
 * Pergunta Sim/Não na planilha.
 * @param {string} titulo Título.
 * @param {string} texto Corpo.
 * @returns {?boolean} null quando não há interface (rodando pelo editor).
 */
function intConfirmar_(titulo, texto) {
  let ui;
  try { ui = SpreadsheetApp.getUi(); } catch (_) { return null; }
  const corpo = texto.length > 1800 ? texto.slice(0, 1800) + "\n…(lista completa no registro de execução)" : texto;
  return ui.alert(titulo, corpo, ui.ButtonSet.YES_NO) === ui.Button.YES;
}

/**
 * Mostra um aviso na planilha (ou só no log, sem interface).
 * @param {string} titulo Título.
 * @param {string} texto Mensagem.
 */
function intAvisar_(titulo, texto) {
  try { SpreadsheetApp.getUi().alert(titulo, texto.length > 1800 ? texto.slice(0, 1800) + "\n…" : texto, SpreadsheetApp.getUi().ButtonSet.OK); }
  catch (_) { /* sem tela: o texto já foi para o registro */ }
}

// ---------------------------------------------------------------------------
// Menu
// ---------------------------------------------------------------------------
/**
 * Menu 🐉 › Verificar integridade dos dados. Só leitura.
 * @returns {string} Relatório.
 */
function verificarIntegridade() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const A = intAnalisar_(ss);
  const texto = intResumo_(A, "INTEGRIDADE DOS DADOS — " + ss.getName());
  console.log(texto);
  intAvisar_("Integridade dos dados", texto + (A.ops.length ? "\nPara corrigir: menu 🐉 › Reparar referências…" : ""));
  return texto;
}

/**
 * Menu 🐉 › Reparar referências…: mostra as correções, pede confirmação, faz backup e aplica.
 * Pode rodar quantas vezes quiser: o que está certo não é tocado.
 * @returns {string} Resultado.
 */
function repararReferencias() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) throw new Error("Outra operação está em andamento. Tente de novo em instantes.");
  try {
    const A = intAnalisar_(ss);
    const texto = intResumo_(A, "REPARO DE REFERÊNCIAS");
    console.log(texto);
    if (!A.ops.length) { intAvisar_("Reparar referências", texto); return texto; }

    const ok = intConfirmar_("Reparar referências?", texto + "\nUm backup da planilha será criado antes. Aplicar as " + A.ops.length + " correções?");
    if (ok === null) {
      const m = texto + "\nNADA FOI ALTERADO. Para aplicar, rode pelo menu 🐉 › Reparar referências… na planilha (ele pede confirmação).";
      console.log(m); return m;
    }
    if (!ok) return "Cancelado. Nada foi alterado.";

    const backup = criarBackupPlanilha();
    let feitas = 0;
    A.ops.filter(o => o.tipo === "novaLinhaEx").forEach(o => {
      const aba = obterAba_(ss, EST_ABAS.exercicios);
      const linha = new Array(EXC_NCOLS).fill("");
      linha[0] = o.id; linha[1] = o.nome; linha[EXC_COL.status - 1] = "arquivado"; linha[EXC_COL.origem - 1] = "Recriado na v5.2 para preservar o histórico";
      aba.getRange(aba.getLastRow() + 1, 1, 1, EXC_NCOLS).setValues([linha]);
      feitas++;
    });
    A.ops.filter(o => o.tipo === "set").forEach(o => {
      const cel = o.aba.getRange(o.linha, o.col);
      if (String(cel.getValue()).trim() !== String(o.de).trim()) return;     // mudou desde a análise: não encosta
      cel.setValue(o.para); feitas++;
    });
    const dels = A.ops.filter(o => o.tipo === "del").sort((a, b) => a.nomeAba.localeCompare(b.nomeAba) || b.linha - a.linha);
    dels.forEach(o => { o.aba.deleteRows(o.linha, 1); feitas++; });
    SpreadsheetApp.flush();

    const m = "Reparo concluído: " + feitas + " correção(ões). Backup anterior: " + backup;
    console.log(m);
    intAvisar_("Reparo concluído", m + "\n\nRode \"Verificar integridade dos dados\" para conferir.");
    return m;
  } finally { lock.releaseLock(); }
}
