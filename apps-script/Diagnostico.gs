/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Diagnóstico do app
 * ============================================================================
 * Rode pelo menu 🐉 › Diagnóstico do app, ou no editor: diagnosticarApp
 *
 * Responde, em ordem de importância:
 *   1. O JavaScript do Scripts.html compila? (é o que decide se o app abre)
 *   2. O CÓDIGO de cada arquivo HTML chegou inteiro? Compara uma assinatura
 *      calculada ignorando comentários e espaços com a da versão entregue.
 *      "Compila" não prova "está completo"; a assinatura prova.
 *   3. Todas as funções do servidor que o app chama existem? (prova que os .gs
 *      estão lá) e sobrou algum arquivo .gs que já devia ter saído?
 *   4. A página montada pelo doGet está inteira?
 *   5. As fichas estão coerentes? (exercício arquivado, repetição em dias seguidos na semana de 6 dias,
 *      prescrição de fase sem exercício na ficha)
 *
 * Só lê. Não altera nada.
 *
 * A cada entrega, DIAG_VERSAO e DIAG_ASSINATURAS vêm atualizadas neste arquivo.
 * Se você colar os HTML de uma versão e este arquivo de outra, as assinaturas
 * vão divergir — isso não é defeito, é o diagnóstico avisando da mistura.
 */
const DIAG_VERSAO = "v8.9.1";
const DIAG_ASSINATURAS = {
  Index: "d84f398a3a0c649e",
  Estilo: "1a0d645d06e51a40",
  Scripts: "78e72d9f1b89b32c",
  GooglePicker: "34abded183125506"
};

/** Funções do servidor chamadas pelo app (google.script.run). */
const DIAG_FUNCOES_APP = ["definirModoProvaApp", "definirStatusFicha", "encerrarPlanoOogwayApp", "excluirDesafio", "excluirRegistroTreino", "fundirExerciciosApp", "getAppBootstrapData", "getBibliotecaTreinos", "getCatalogoExercicios", "getCategoriasApp", "getCatalogoTroca", "getDadosConquistas", "getDadosSemana", "getDesafiosConcluidosPaginado", "getDetalheModalidadeHall", "getDetalhesTreino", "getEvolucaoExercicio", "getFasesAjustes", "getExercicioParaEditar", "getExercicioParaTroca", "getFechamentoSemana", "getFichaParaEditar", "getLesoesRecentes", "getOogwayPainel", "getPerfilAjustes", "getPlanoCorridaDados", "getRelatorioCorpo", "getRelatorioMedico", "getResumoMes", "getResumoSessao", "getSemanaModelo", "getUltimasExecucoesFichas", "iniciarPlanoOogwayApp", "limparAgendaSemana", "manutencaoApp", "marcarDesafioConcluido", "marcarSemanaLeveApp", "montarFichaDividaApp", "obterConfiguracaoGooglePicker", "registrarResumoPlanoApp", "renomearExercicioApp", "salvarAgendaNoBanco", "salvarCategoriasApp", "salvarCircuitoApp", "salvarDesafio", "salvarExecucaoCompleta", "salvarExercicioApp", "salvarFichaApp", "salvarOuComplementarDossieLesao", "salvarPerfilAjustes", "salvarRecessoApp", "salvarRotinaDia", "salvarVideoExercicioApp", "trocarExercicioNaFichaApp"];

/** Todas as funções de cada arquivo .gs: se faltar alguma, o arquivo não está no projeto (ou chegou incompleto). */
const DIAG_ARQUIVOS = {
  "Agenda.gs": ["obterMapaRotinasCustom", "salvarRotinaDia", "getDadosSemana", "memDadosSemana_", "lerRotinaFixa_", "salvarAgendaNoBanco", "limparAgendaSemana"],
  "Auditoria.gs": ["audBuscar_", "audClassificar_", "auditarPlanilha", "faxinaAbasDescartaveis", "ocultarAbasTecnicas", "mostrarTodasAsAbas"],
  "Base.gs": ["onOpen", "normTexto_", "normChaveExata_", "normParseSeries_", "normNumSerie_", "normParseSegmento_", "estId_"],
  "Biblioteca.gs": ["limparPrefixoTreino", "obterSinonimosExercicio", "classificarModoInput", "verificarUnilateral", "obterMapaGuiaExercicios", "modoDoExercicio_", "inferirPerfisTreino_", "getBibliotecaTreinos", "memBibliotecaTreinos_", "itemDeFicha_", "bibliotecaDasFichas_", "resumirEquipamentoFicha_", "normalizarChaveModalidade_", "obterMapaCategoriasTreinos_", "obterChaveModalidade_", "fichaPorApelido_", "getDetalhesTreino", "memDetalhesTreino_", "getUltimasExecucoesFichas", "getCatalogoTroca", "memCatalogoTroca_", "getExercicioParaTroca", "getCatalogoExercicios", "memCatalogoExercicios_", "definirStatusFicha"],
  "Circuitos.gs": ["circLer_", "circPartesDaPrescricao_", "circNomesCurtos_", "circMarca_", "circDaObs_", "circSemMarca_", "circVoltas_", "circMusculos_", "circHistorico_", "circTextoVolta_", "circGarantir_", "circTrocarBlocoFaixa_", "salvarCircuitoApp"],
  "Corrida.gs": ["corExerciciosDeCorrida_", "getPerfilCorrida", "getPlanoCorridaDados", "corGarantirColunasDesafios_"],
  "Código.gs": ["normalizarNomeAba_", "obterAba_", "doGet", "getVersaoApp", "include", "getAppBootstrapData", "memAppBootstrapData_", "criarBackupPlanilha", "backupRotacionar_", "instalarBackupSemanal", "removerBackupSemanal", "obterConfiguracaoGooglePicker"],
  "Dados.gs": ["datComMemoria_", "datLer_", "datIso_", "datCarregar_", "datFmtNum_", "datTextoSerie_", "datTornozeleira_", "obterLinhasProgresso_", "hallLinhasNovo_", "datSeriesDeLinha_", "datProximoId_", "gravarExecucaoNova_", "datGravarPernas_", "reverterExecucaoNova_", "datExcluirSessao_", "datTemSessao_"],
  "Diagnostico.gs": ["diagnosticarApp", "diagFichas_", "diagAssinatura_", "diagSoCodigo_", "diagLocalizar_"],
  "Exame.gs": ["exaHoraMin_", "exaMelhor_", "getProntidaoExame", "exaModoProva_", "definirModoProvaApp"],
  "Exercicios.gs": ["excForaDeCirculacao_", "excLerCatalogo_", "excPorId_", "excLerApelidos_", "excResolver_", "excRegistrarApelido_", "exRenomear_", "exFundir_", "excRegistrarFusao_", "excComLock_", "renomearExercicioApp", "fundirExerciciosApp", "exDesfazerFusao_", "desfazerFusao"],
  "Fases.gs": ["faseIso_", "faseSomarDias_", "faseSegunda_", "faseDiasEntre_", "fasesLer_", "faseDoDia_", "prescricoesFase_", "faseTrocarExercicio_", "faseReduzirSeries_", "faseAjustarPrescricao_", "faseRotulo_", "fasePapeis_", "faseTermometro_", "faseLerModelo_", "getSemanaModelo", "getFasesAjustes", "salvarRecessoApp"],
  "Fechamento.gs": ["fechIsoHoje_", "fechFmt_", "fechSemanaPadrao_", "fechCalcular_", "getFechamentoSemana", "memFechamentoSemana_", "fechExerciciosDivida_", "fechCtxFichas_", "fechAplicarFicha_", "montarFichaDividaApp", "marcarSemanaLeveApp"],
  "Hall.gs": ["listarDesafiosNormalizados_", "getDesafiosFuturos", "getDesafiosConcluidosPaginado", "marcarDesafioConcluido", "desColunas_", "salvarDesafio", "excluirDesafio", "obterMetasHallPadrao", "linhasMetasHall_", "getConfigApp", "classificarSessaoHall_", "getDadosConquistas", "memDadosConquistas_", "getResumoMes", "memResumoMes_", "hallMaiorSequencia_", "hallCuriosidadesMes_", "hallSegundaIso_", "hallRitmoTexto_", "getDetalheModalidadeHall"],
  "Historico.gs": ["histFatorVolume_", "histMapaExercicios_", "histTem_", "histUltimaTornozeleira_", "histItensSessoes_", "histFichaIdPorNome_", "getResumoSessao", "histHora_", "histExtrasSessao_", "getEvolucaoExercicio"],
  "Integridade.gs": ["intAnalisar_", "intResumo_", "intConfirmar_", "intAvisar_", "verificarIntegridade", "repararReferencias"],
  "Lesoes.gs": ["getRelatorioMedico", "memRelatorioMedico_", "normalizarNivelFuncionalDor", "garantirCabecalhosClinicos", "salvarOuComplementarDossieLesao", "getLesoesRecentes"],
  "Oogway.gs": ["oogAba_", "oogPlanoAtivo_", "oogEncerrar_", "oogEncerrarOrfao_", "oogOpcoes_", "oogRevisao_", "oogDiasPlano_", "getOogwayPainel", "memOogwayPainel_", "iniciarPlanoOogwayApp", "encerrarPlanoOogwayApp", "registrarResumoPlanoApp", "oogResumoLembrete_", "oogAvisosFoco_"],
  "Perfil.gs": ["hallMetasVisao_", "prefLer_", "prefGravar_", "getPreferenciasApp_", "prefRotinasPadrao_", "prefProximoExame_", "prefUltimoBackup_", "getPerfilAjustes", "salvarPerfilAjustes", "manutencaoApp", "fichaModalidades_", "getCategoriasApp", "salvarCategoriasApp", "trocarExercicioNaFichaApp", "getFichaParaEditar", "salvarFichaApp", "getExercicioParaEditar", "salvarExercicioApp", "salvarVideoExercicioApp"],
  "Relatorio.gs": ["relGarantirMetas_", "relCargaImplicita_", "relDataIso_", "relCalcularPeriodo_", "relAlertas_", "relContexto_", "getRelatorioCorpo"],
  "Taxonomia.gs": ["txMusculosDoTexto_", "txListaCodigos_", "txNormTipo_", "txFatorVolume_", "txMapaExercicios_", "txMostrarMapaFicha_"],
  "Treinos.gs": ["salvarExecucaoCompleta", "excluirRegistroTreino"]
};

/** Funções que só existiam em arquivos já aposentados: se aparecerem, o arquivo ainda está no projeto. */
const DIAG_APOSENTADAS = {
  consolidarCatalogo: "Consolidacao.gs", preencherCatalogoExercicios: "Preenchimento.gs",
  corrigirMidiaLink: "Correcao.gs", ajustarDadosV40: "Ajustes_v40.gs", diagnosticarV40: "Diagnostico.gs antigo",
  aplicarAjustesV62: "AjustesV62.gs", limpezaV64: "LimpezaV64.gs", aplicarPlano2027: "Plano2027.gs",
  hallLinhasUnificadas_: "Hall_Modalidades.gs (o conteúdo foi para Hall.gs)",
  taxonomiaGerarProposta: "Taxonomia.gs antigo (substitua pelo novo)",
  formatoNovoAtivo_: "Dados.gs antigo (substitua pelo novo)",
  bibliotecaDoArsenal_: "Código.gs antigo (substitua pelo novo; o conteúdo foi dividido em Biblioteca, Agenda, Treinos, Lesoes e Hall)",
  atualizarPlanilhaV79: "AtualizacaoV79.gs (atualização única da v7.9: rode uma vez e apague)"
};

/**
 * Menu 🐉 › Diagnóstico do app. Só lê. Confere, em ordem: se o JavaScript do Scripts.html compila;
 * se cada arquivo HTML chegou inteiro (assinatura do código sem comentários nem espaços × DIAG_ASSINATURAS);
 * se todas as funções do servidor chamadas pelo app existem; se sobrou arquivo aposentado; e se a página do doGet monta.
 * @returns {string} Relatório (também mostrado na planilha).
 */
function diagnosticarApp() {
  const L = [];
  L.push("============ DIAGNÓSTICO " + DIAG_VERSAO + " ============");

  // ---- 1. o JavaScript compila? ----
  L.push("");
  L.push("--- 1. O APP VAI ABRIR? ---");
  try {
    const bruto = String(HtmlService.createTemplateFromFile("Scripts").getRawContent()).replace(/\n$/, "");
    const abre = bruto.indexOf(">") + 1;
    const fecha = bruto.lastIndexOf("</script");
    const js = bruto.slice(abre, fecha < 0 ? bruto.length : fecha);
    L.push("Scripts.html: " + bruto.length + " caracteres · " + bruto.split("\n").length + " linhas");
    if (fecha < 0) L.push("✗ a marca de fim </script> NÃO existe — o arquivo chegou cortado");
    try {
      new Function(js);
      L.push("compilação: ✓ OK");
    } catch (e) {
      L.push("compilação: ✗ ERRO — o app não abre");
      L.push("   mensagem: " + e.message);
      L.push(diagLocalizar_(js));
    }
  } catch (e) {
    L.push("✗ não consegui ler o Scripts.html: " + e.message);
  }

  // ---- 2. assinatura do código ----
  L.push("");
  L.push("--- 2. O CÓDIGO CHEGOU INTEIRO? ---");
  let divergentes = 0;
  Object.keys(DIAG_ASSINATURAS).forEach(nome => {
    let c;
    try { c = String(HtmlService.createTemplateFromFile(nome).getRawContent()); }
    catch (e) { L.push(nome + ": ✗ não consegui ler — " + e.message); divergentes++; return; }
    const atual = diagAssinatura_(c);
    const ok = atual === DIAG_ASSINATURAS[nome];
    if (!ok) divergentes++;
    const comentarios = (c.match(/\/\*/g) || []).length + (c.match(new RegExp("(^|\\n)\\s*\\/\\/", "g")) || []).length + (c.match(/<!--/g) || []).length;
    L.push(nome + ": " + (ok ? "✓ confere" : "✗ DIFERENTE") + " (" + atual + ")" +
      (comentarios ? "" : " · sem comentários"));
  });
  L.push(divergentes
    ? "→ " + divergentes + " arquivo(s) diferente(s) da " + DIAG_VERSAO + ". Cole de novo o arquivo marcado com ✗, direto do zip."
    : "→ todo o código HTML é exatamente o da " + DIAG_VERSAO + ".");

  // ---- 3. servidor ----
  L.push("");
  L.push("--- 3. ARQUIVOS DO SERVIDOR (.gs) ---");
  const g = typeof globalThis !== "undefined" ? globalThis : this;
  const faltam = DIAG_FUNCOES_APP.filter(n => typeof g[n] !== "function");
  L.push(faltam.length
    ? "✗ faltam " + faltam.length + " função(ões) que o app chama: " + faltam.join(", ")
    : "✓ as " + DIAG_FUNCOES_APP.length + " funções que o app chama existem");
  Object.keys(DIAG_ARQUIVOS).forEach(arq => {
    const lista = DIAG_ARQUIVOS[arq];
    const ausentes = lista.filter(n => typeof g[n] !== "function");
    if (!ausentes.length) return;
    L.push(ausentes.length === lista.length
      ? "✗ " + arq + " NÃO está no projeto. Crie o arquivo e cole o conteúdo do zip."
      : "✗ " + arq + " está incompleto: faltam " + ausentes.join(", "));
  });
  const totalFuncoes = Object.keys(DIAG_ARQUIVOS).reduce((t, a) => t + DIAG_ARQUIVOS[a].length, 0);
  const faltamTodas = Object.keys(DIAG_ARQUIVOS).some(a => DIAG_ARQUIVOS[a].some(n => typeof g[n] !== "function"));
  if (!faltamTodas) L.push("✓ os " + Object.keys(DIAG_ARQUIVOS).length + " arquivos .gs estão completos (" + totalFuncoes + " funções)");
  const sobras = Object.keys(DIAG_APOSENTADAS).filter(n => typeof g[n] === "function").map(n => DIAG_APOSENTADAS[n]);
  L.push(sobras.length ? "! ainda no projeto (pode apagar): " + sobras.join(", ") : "✓ nenhum arquivo aposentado sobrando");

  // ---- 4. a página ----
  L.push("");
  L.push("--- 4. A PÁGINA MONTADA ---");
  try {
    const html = HtmlService.createTemplateFromFile("Index").evaluate().getContent();
    L.push("total: " + html.length + " caracteres · " + html.split("\n").length + " linhas");
    L.push("<script>: " + (html.match(/<script\b/gi) || []).length +
           " abertos / " + (html.match(/<\/script>/gi) || []).length + " fechados");
    L.push("<style>: " + (html.match(/<style\b/gi) || []).length +
           " abertos / " + (html.match(/<\/style>/gi) || []).length + " fechados");
  } catch (e) {
    L.push("✗ o doGet falhou ao montar a página: " + e.message);
  }

  // ---- 5. as fichas ----
  L.push("");
  L.push("--- 5. AS FICHAS (conteúdo da planilha) ---");
  try { diagFichas_().forEach(l => L.push(l)); }
  catch (e) { L.push("! não consegui conferir as fichas: " + e.message); }

  L.push("");
  L.push("============ FIM ============");
  const texto = L.join("\n");
  console.log(texto);
  try { SpreadsheetApp.getUi().alert("Diagnóstico do app", texto, SpreadsheetApp.getUi().ButtonSet.OK); } catch (_) {}
  return texto;
}

/**
 * v8.5: confere o conteúdo das fichas ativas. São avisos sobre a planilha, não defeitos do código.
 *   - exercício arquivado ou fundido que ainda está numa ficha (o app o deixa fora do treino);
 *   - semana de 6 dias (família div6 da Semana Modelo): exercício repetido em dias seguidos;
 *   - Prescrições por Fase de um exercício que não está mais na ficha.
 * @returns {string[]} Linhas do relatório.
 */
function diagFichas_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ex = {}, ficha = {}, itens = {}, out = [];
  datLer_(ss, EST_ABAS.exercicios).forEach(r => { ex[String(r[0]).trim().toUpperCase()] = { nome: String(r[1] || "").trim(), fora: excForaDeCirculacao_(r[6]) }; });
  datLer_(ss, EST_ABAS.fichas).forEach(r => { if (String(r[9] || "ativa").trim().toLowerCase() === "ativa") ficha[String(r[0]).trim()] = String(r[1] || "").trim(); });
  datLer_(ss, EST_ABAS.fichaEx).forEach(r => { const f = String(r[0]).trim(); (itens[f] = itens[f] || []).push(String(r[2] || "").trim().toUpperCase()); });
  const nome = id => (ex[id] || {}).nome || id;
  Object.keys(ficha).forEach(f => (itens[f] || []).forEach(id => { if (!ex[id] || ex[id].fora) out.push("! " + ficha[f] + ": \"" + nome(id) + "\" está arquivado e fica fora do treino. Troque em Pergaminhos › ficha › Editar."); }));
  const circ = circLer_(ss);      // v8.6
  Object.keys(circ).forEach(c => { if (ex[c] && !ex[c].fora) circ[c].forEach(p => { if (!ex[p.id] || ex[p.id].fora) out.push("! Circuito \"" + nome(c) + "\": \"" + nome(p.id) + "\" está arquivado e fica fora da volta."); }); });
  const porDia = {};
  faseLerModelo_(ss).filter(m => m.familia === "div6" && m.academia).forEach(m => { (porDia[m.diaNum] = porDia[m.diaNum] || []).push(m); });
  for (let d = 1; d < 6; d++) {
    (porDia[d] || []).forEach(a => (porDia[d + 1] || []).forEach(b => {
      const rep = (itens[a.fichaId] || []).filter(id => (itens[b.fichaId] || []).indexOf(id) >= 0);
      if (rep.length) out.push("! " + FASE_DIAS[d] + " e " + FASE_DIAS[d + 1] + " (semana de 6 dias) repetem: " + rep.map(nome).join(", ") + ".");
    }));
  }
  Object.keys(prescricoesFase_(ss)).forEach(k => {
    const [f, id, tipo] = k.split("|");
    if (ficha[f] && (itens[f] || []).indexOf(id) < 0) out.push("! Prescrições por Fase: " + nome(id) + " (" + tipo + ") não está na ficha " + ficha[f] + ".");
  });
  return out.length ? out : ["✓ nenhum exercício arquivado nas fichas e circuitos, nenhuma repetição em dias seguidos e prescrições de fase em ordem"];
}

/**
 * Assinatura de um arquivo: SHA-256 (16 primeiros dígitos hex) do código sem comentários e sem espaços.
 * @param {string} conteudo Conteúdo do arquivo.
 * @returns {string}
 */
function diagAssinatura_(conteudo) {
  const texto = diagSoCodigo_(conteudo);
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, texto, Utilities.Charset.UTF_8);
  return bytes.map(b => ((b + 256) % 256).toString(16).padStart(2, "0")).join("").slice(0, 16);
}

/**
 * Tira comentários (HTML, CSS e JavaScript) e todo espaço em branco, reconhecendo textos, templates
 * e expressões regulares (não confunde o // de uma URL com comentário).
 * @param {string} txt Conteúdo.
 * @returns {string}
 */
function diagSoCodigo_(txt) {
  const s = String(txt).replace(/\r\n?/g, "\n");
  const n = s.length;
  const out = [];
  let i = 0, modo = "html";
  const comeca = (p, txtBusca, ignorarCaixa) => {
    const pedaco = s.substr(p, txtBusca.length);
    return ignorarCaixa ? pedaco.toLowerCase() === txtBusca : pedaco === txtBusca;
  };
  const PALAVRAS_REGEX = { "return": 1, "typeof": 1, "case": 1, "do": 1, "else": 1, "in": 1, "of": 1, "new": 1, "delete": 1, "void": 1, "throw": 1, "instanceof": 1, "yield": 1, "await": 1 };

  while (i < n) {
    if (modo === "html") {
      if (comeca(i, "<!--")) { const f = s.indexOf("-->", i + 4); i = f < 0 ? n : f + 3; continue; }
      const m = /^<(script|style)\b[^>]*>/i.exec(s.substr(i, 300));
      if (m) { out.push(m[0]); i += m[0].length; modo = m[1].toLowerCase(); continue; }
      out.push(s[i]); i++; continue;
    }
    if (modo === "style") {
      if (comeca(i, "</style", true)) { modo = "html"; continue; }
      if (comeca(i, "/*")) { const f = s.indexOf("*/", i + 2); i = f < 0 ? n : f + 2; continue; }
      const c = s[i];
      if (c === "'" || c === '"') {
        let j = i + 1;
        while (j < n && s[j] !== c && s[j] !== "\n") j += s[j] === "\\" ? 2 : 1;
        out.push(s.slice(i, j + 1)); i = j + 1; continue;
      }
      out.push(c); i++; continue;
    }
    // ---- JavaScript ----
    let ultimo = "", palavra = "";
    const pilhaTemplate = [];   // profundidade de chaves dentro de cada ${ }
    const fimScript = p => comeca(p, "</script", true);
    const anotar = c => {
      if (/\s/.test(c)) return;
      if (/[\w$]/.test(c)) palavra = /[\w$]/.test(ultimo) ? palavra + c : c; else palavra = "";
      ultimo = c;
    };
    const lerTemplate = () => {          // i está logo depois de ` ou de }
      while (i < n && !fimScript(i)) {
        const c = s[i];
        if (c === "\\") { out.push(s.substr(i, 2)); i += 2; continue; }
        if (c === "`") { out.push(c); i++; return false; }
        if (c === "$" && s[i + 1] === "{") { out.push("${"); i += 2; return true; }
        out.push(c); i++;
      }
      return false;
    };
    while (i < n && !fimScript(i)) {
      const c = s[i];
      if (c === "/" && s[i + 1] === "/") { while (i < n && s[i] !== "\n" && !fimScript(i)) i++; continue; }
      if (c === "/" && s[i + 1] === "*") { const f = s.indexOf("*/", i + 2); i = f < 0 ? n : f + 2; continue; }
      if (c === "'" || c === '"') {
        let j = i + 1;
        while (j < n && s[j] !== c && s[j] !== "\n") j += s[j] === "\\" ? 2 : 1;
        out.push(s.slice(i, j + 1)); i = j + 1; ultimo = "a"; palavra = ""; continue;
      }
      if (c === "`") {
        out.push(c); i++;
        if (lerTemplate()) pilhaTemplate.push(0);
        ultimo = "a"; palavra = ""; continue;
      }
      if (c === "{" && pilhaTemplate.length) { pilhaTemplate[pilhaTemplate.length - 1]++; out.push(c); i++; anotar(c); continue; }
      if (c === "}" && pilhaTemplate.length) {
        if (pilhaTemplate[pilhaTemplate.length - 1] === 0) {
          pilhaTemplate.pop(); out.push(c); i++;
          if (lerTemplate()) pilhaTemplate.push(0);
          ultimo = "a"; palavra = ""; continue;
        }
        pilhaTemplate[pilhaTemplate.length - 1]--; out.push(c); i++; anotar(c); continue;
      }
      if (c === "/") {
        const podeRegex = !ultimo || (/[\w$]/.test(ultimo) ? !!PALAVRAS_REGEX[palavra] : ")]}".indexOf(ultimo) < 0 && ultimo !== "a");
        if (podeRegex) {
          let j = i + 1, classe = false;
          while (j < n && s[j] !== "\n") {
            if (s[j] === "\\") { j += 2; continue; }
            if (s[j] === "[") classe = true;
            else if (s[j] === "]") classe = false;
            else if (s[j] === "/" && !classe) break;
            j++;
          }
          j++;
          while (j < n && /[a-z]/i.test(s[j])) j++;
          out.push(s.slice(i, j)); i = j; ultimo = "a"; palavra = ""; continue;
        }
      }
      out.push(c); i++; anotar(c);
    }
    modo = "html";
  }
  return out.join("").replace(/\s+/g, "");
}

/**
 * Quando o Scripts.html não compila, acha a linha culpada por bisseção.
 * @param {string} js JavaScript do Scripts.html.
 * @returns {string} Descrição do local do erro.
 */
function diagLocalizar_(js) {
  const linhas = js.split("\n");
  const compila = n => {
    try { new Function(linhas.slice(0, n).join("\n")); return true; }
    catch (e) { return !/Invalid regular expression|Invalid or unexpected token|Unterminated/.test(e.message); }
  };
  if (compila(linhas.length)) return "   (o erro não é de token solto; me mande a mensagem acima)";
  let lo = 1, hi = linhas.length;
  while (lo < hi) {
    const meio = Math.floor((lo + hi) / 2);
    if (compila(meio)) lo = meio + 1; else hi = meio;
  }
  const saida = ["   linha provável: " + lo + " (a bisseção erra por poucas linhas)"];
  for (let i = Math.max(1, lo - 6); i <= Math.min(linhas.length, lo + 6); i++) {
    saida.push("   " + (i === lo ? ">>" : "  ") + " L" + i + ": " + linhas[i - 1].slice(0, 110));
  }
  return saida.join("\n");
}
