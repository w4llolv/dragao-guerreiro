/**
 * ============================================================================
 * DRAGÃO GUERREIRO — Entrada do Web App e infraestrutura
 * ============================================================================
 * Ponto de entrada do aplicativo (doGet), carregamento inicial (getAppBootstrapData),
 * acesso às abas por nome tolerante (obterAba_), backup da planilha
 * e configuração do seletor de arquivos do Google (GooglePicker.html).
 *
 * Gatilhos: instalarBackupSemanal() cria um gatilho semanal de backup;
 * removerBackupSemanal() remove.
 */

/**
 * Normaliza o nome de uma aba para busca tolerante (sem acento, minúsculo, espaços simples).
 * getSheetByName() diferencia maiúsculas e acentos; esta forma evita falhas como
 * "Guia de exercícios" × "Guia de Exercícios".
 * @param {string} valor Nome da aba.
 * @returns {string} Nome normalizado.
 */
function normalizarNomeAba_(valor) {
  return String(valor || "")
    .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
    .toLowerCase().replace(/\s+/g, " ").trim();
}

/**
 * Acha uma aba pelo nome exato ou, se não houver, pelo nome normalizado.
 * É a única forma usada pelo app para acessar abas.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss Planilha.
 * @param {string} nome Nome da aba.
 * @returns {?GoogleAppsScript.Spreadsheet.Sheet} A aba, ou null se não existir.
 */
function obterAba_(ss, nome) {
  const exata = ss.getSheetByName(nome);
  if (exata) return exata;
  const alvo = normalizarNomeAba_(nome);
  const abas = ss.getSheets();
  for (let i = 0; i < abas.length; i++) {
    if (normalizarNomeAba_(abas[i].getName()) === alvo) return abas[i];
  }
  return null;
}

/**
 * Ponto de entrada do Web App: renderiza Index.html (que inclui Estilo.html e Scripts.html).
 * @returns {GoogleAppsScript.HTML.HtmlOutput} Página do app, com título, viewport de celular e ícone.
 */
function doGet() {
  const template = HtmlService.createTemplateFromFile('Index');
  return template.evaluate()
    .setTitle('Dragão Guerreiro')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * v8.5: versão do app, mostrada em ⋯ › Sobre. Vem de DIAG_VERSAO (Diagnostico.gs), que muda a cada entrega.
 * @returns {string} Ex.: "8.5".
 */
function getVersaoApp() {
  return String(DIAG_VERSAO).replace(/^v/i, "");
}

/**
 * Inclui um arquivo HTML parcial dentro do template (usado em Index.html como <?!= include('Estilo') ?>).
 * @param {string} filename Nome do arquivo HTML sem extensão.
 * @returns {string} Conteúdo do arquivo.
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Carregamento inicial em uma única chamada: tudo o que a primeira tela precisa.
 * @returns {{hojeIso: string, biblioteca: Object[], semana: Object, lesoes: Object[], desafios: Object[],
 *   config: {metasHall: Object, hallVisao: Object[]}, preferencias: Object, conquistasCacheInicial: Object}}
 *   semana = getDadosSemana(0); conquistasCacheInicial = conquistas do mês atual já calculadas.
 */
function getAppBootstrapData() {
  circGarantir_(SpreadsheetApp.getActiveSpreadsheet());   // v8.6: cria os circuitos na primeira abertura (grava: fica fora da memória)
  return datComMemoria_(memAppBootstrapData_);
}

/** Corpo de getAppBootstrapData: roda dentro de datComMemoria_ (v8.7). */
function memAppBootstrapData_() {
  const tz = Session.getScriptTimeZone();
  const agora = new Date();
  const hojeIso = Utilities.formatDate(agora, tz, "yyyy-MM-dd");
  const mesAtual = agora.getMonth() + 1;
  const anoAtual = agora.getFullYear();

  const biblioteca = getBibliotecaTreinos();

  return {
    hojeIso: hojeIso,
    biblioteca: biblioteca,
    semana: getDadosSemana(0),
    lesoes: getLesoesRecentes(),
    desafios: getDesafiosFuturos(),
    config: getConfigApp(),
    preferencias: getPreferenciasApp_(),           // v6.5: panda, preparo do cronômetro, vibração
    conquistasCacheInicial: {
      [`${anoAtual}_${mesAtual}`]: getDadosConquistas(mesAtual, anoAtual, biblioteca),
      [`${anoAtual}_0`]: getDadosConquistas(0, anoAtual, biblioteca)
    }
  };
}

/**
 * ============================================================================
 * BACKUP AUTOMÁTICO DA PLANILHA (Fase 0)
 * ============================================================================
 * Cria uma cópia datada da planilha (e do script vinculado a ela) no Meu Drive.
 * Usa apenas o escopo "spreadsheets" já existente. As cópias NÃO são apagadas
 * automaticamente: remova as mais antigas de tempos em tempos.
 *
 * Como ativar (uma única vez): no editor do Apps Script, selecione a função
 * instalarBackupSemanal e clique em Executar; autorize se o Google pedir.
 */
/** v5.3: pasta do Drive onde os backups são guardados (o ID está no link da pasta). */
const PASTA_BACKUP_ID = "1oCS1vCTle0u2e0rENe4G3TxG7vo2h98_";

/**
 * Cria uma cópia da planilha na pasta de backups (PASTA_BACKUP_ID) com data e hora no nome.
 * Chamada antes de qualquer operação que apaga ou reescreve dados (reparos, fusões, faxina).
 * @returns {string} URL da cópia criada.
 */
function criarBackupPlanilha() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = Session.getScriptTimeZone();
  const carimbo = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH-mm");
  const nome = "Backup DG " + carimbo + " - " + ss.getName();
  let url, onde, pastaDoBackup = null;
  try {
    const pasta = DriveApp.getFolderById(PASTA_BACKUP_ID);
    url = DriveApp.getFileById(ss.getId()).makeCopy(nome, pasta).getUrl();
    onde = "na pasta " + pasta.getName();
    pastaDoBackup = pasta;
  } catch (e) {
    // sem acesso à pasta (permissão ainda não autorizada ou pasta apagada): não deixa de fazer o backup
    console.warn("Pasta de backup indisponível (" + e.message + "). O backup foi para a raiz do Drive.");
    url = ss.copy(nome).getUrl();
    onde = "na raiz do Drive (a pasta de backup não estava acessível)";
    try { pastaDoBackup = DriveApp.getRootFolder(); } catch (_) {}
  }
  console.log("Backup criado " + onde + ": " + nome + " -> " + url);
  if (pastaDoBackup) backupRotacionar_(pastaDoBackup);
  try { ss.toast("Backup salvo " + onde + ".", "🐉 Backup", 6); } catch (_) {}
  return url;
}

const BACKUP_MANTER = 10;   // v8.0: quantos backups ficam guardados

/**
 * v8.0: mantém só os BACKUP_MANTER backups mais recentes ("Backup DG …") na pasta; os mais antigos vão para
 * a lixeira do Drive (recuperáveis por 30 dias). Só roda depois de um backup novo criado com sucesso e só
 * mexe em arquivos com esse prefixo. Um erro aqui não desfaz o backup.
 * @param {Folder} pasta Pasta onde o backup foi salvo.
 * @returns {number} Quantos foram para a lixeira.
 */
function backupRotacionar_(pasta) {
  try {
    const lista = [];
    const it = pasta.searchFiles('title contains "Backup DG " and trashed = false');
    while (it.hasNext()) {
      const f = it.next();
      if (f.getName().indexOf("Backup DG ") === 0) lista.push({ f: f, t: f.getDateCreated().getTime() });
    }
    if (lista.length <= BACKUP_MANTER) return 0;
    lista.sort((a, b) => b.t - a.t);
    const sobra = lista.slice(BACKUP_MANTER);
    sobra.forEach(x => x.f.setTrashed(true));
    console.log("Rotação: " + sobra.length + " backup(s) antigo(s) foram para a lixeira (ficam " + BACKUP_MANTER + ").");
    return sobra.length;
  } catch (e) {
    console.warn("Rotação dos backups não rodou: " + e.message);
    return 0;
  }
}

/**
 * Instala o gatilho de tempo que roda criarBackupPlanilha aos domingos, por volta das 03h.
 * Não duplica: se já existir, apenas avisa. Rode uma vez pelo editor.
 * @returns {string} Mensagem do resultado.
 */
function instalarBackupSemanal() {
  const existentes = ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === "criarBackupPlanilha");
  if (existentes.length) {
    console.log("O backup semanal já estava instalado (" + existentes.length + " gatilho).");
    return "Backup semanal já instalado.";
  }
  ScriptApp.newTrigger("criarBackupPlanilha")
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.SUNDAY)
    .atHour(3)
    .create();
  console.log("Backup semanal instalado: domingos, por volta das 03h.");
  return "Backup semanal instalado (domingos, por volta das 03h).";
}

/**
 * Remove os gatilhos de backup semanal instalados por instalarBackupSemanal.
 * @returns {string} Quantos gatilhos foram removidos.
 */
function removerBackupSemanal() {
  let removidos = 0;
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "criarBackupPlanilha") {
      ScriptApp.deleteTrigger(t);
      removidos++;
    }
  });
  return removidos + " gatilho(s) de backup removido(s).";
}

/**
 * Dados para o seletor de arquivos do Google (GooglePicker.html), usado para anexar laudos.
 * A chave de API fica nas Propriedades do Script (GOOGLE_PICKER_API_KEY), nunca no HTML.
 * @returns {{apiKey: string, oauthToken: string, appId: string}}
 */
function obterConfiguracaoGooglePicker() {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GOOGLE_PICKER_API_KEY');
  if (!apiKey) {
    throw new Error('A propriedade GOOGLE_PICKER_API_KEY não foi configurada nas Propriedades do script.');
  }

  return {
    apiKey: apiKey,
    oauthToken: ScriptApp.getOAuthToken(),
    appId: '140778703109'
  };
}
