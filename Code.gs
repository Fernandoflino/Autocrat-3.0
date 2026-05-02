// ============================================================
// AUTOCRAT CUSTOM - Sistema de Geração e Envio de Documentos
// Arquivo principal: Code.gs
// ============================================================

// ─────────────────────────────────────────────
// 1. INICIALIZAÇÃO E MENU
// ─────────────────────────────────────────────

/**
 * Função executada automaticamente ao abrir a planilha.
 * Cria o menu personalizado "Autocrat Custom".
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('⚙️ Autocrat Custom')
    .addItem('📋 Abrir Painel', 'abrirPainel')
    .addSeparator()
    .addItem('▶️ Executar Processamento', 'executarProcessamento')
    .addItem('🧪 Testar (1 linha)', 'testarUmaLinha')
    .addSeparator()
    .addItem('📄 Criar Abas Necessárias', 'criarAbas')
    .addToUi();
}

/**
 * Cria as abas CONFIG e MAPEAMENTO caso não existam.
 */
function criarAbas() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();

  // Criar aba CONFIG
  if (!ss.getSheetByName('CONFIG')) {
    var configSheet = ss.insertSheet('CONFIG');
    configSheet.getRange('A1').setValue('Chave');
    configSheet.getRange('B1').setValue('Valor');
    var configKeys = [
      ['TEMPLATE_ID', ''],
      ['PASTA_ID', ''],
      ['NOME_ABA', ''],
      ['NOME_ARQUIVO', ''],
      ['DESTINATARIOS', ''],
      ['NOME_REMETENTE', ''],
      ['CC', ''],
      ['BCC', ''],
      ['ASSUNTO', ''],
      ['CORPO_EMAIL', ''],
      ['ANEXO_FIXO_1', ''],
      ['ANEXO_FIXO_2', ''],
      ['ANEXO_FIXO_3', ''],
      ['ANEXO_POR_LINHA', ''],
      ['LIMITE', '100']
    ];
    configSheet.getRange(2, 1, configKeys.length, 2).setValues(configKeys);
    configSheet.getRange('A1:B1').setFontWeight('bold').setBackground('#4a86e8').setFontColor('white');
    configSheet.setColumnWidth(1, 200);
    configSheet.setColumnWidth(2, 400);
  }

  // Criar aba MAPEAMENTO
  if (!ss.getSheetByName('MAPEAMENTO')) {
    var mapSheet = ss.insertSheet('MAPEAMENTO');
    mapSheet.getRange('A1').setValue('Variável no Template');
    mapSheet.getRange('B1').setValue('Coluna na Planilha');
    mapSheet.getRange('A2').setValue('<<EXEMPLO_VARIAVEL>>');
    mapSheet.getRange('B2').setValue('NomeColuna');
    mapSheet.getRange('A1:B1').setFontWeight('bold').setBackground('#4a86e8').setFontColor('white');
    mapSheet.setColumnWidth(1, 250);
    mapSheet.setColumnWidth(2, 250);
  }

  ui.alert('✅ Abas criadas com sucesso!\n\nAbas disponíveis:\n• CONFIG - Configurações do sistema\n• MAPEAMENTO - Mapeamento de variáveis (opcional)');
}


// ─────────────────────────────────────────────
// 2. ABERTURA DA INTERFACE (SIDEBAR)
// ─────────────────────────────────────────────

/**
 * Abre o painel lateral com a interface de configuração.
 */
function abrirPainel() {
  var html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('⚙️ Autocrat Custom')
    .setWidth(420);
  SpreadsheetApp.getUi().showSidebar(html);
}


// ─────────────────────────────────────────────
// 3. SALVAR E CARREGAR CONFIGURAÇÕES
// ─────────────────────────────────────────────

/**
 * Salva as configurações na aba CONFIG da planilha.
 * @param {Object} config - Objeto com as configurações do formulário.
 * @returns {string} Mensagem de sucesso ou erro.
 */
function salvarConfiguracoes(config) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('CONFIG');

    if (!sheet) {
      criarAbas();
      sheet = ss.getSheetByName('CONFIG');
    }

    var mapa = {
      'TEMPLATE_ID': config.templateId,
      'PASTA_ID': config.pastaId,
      'NOME_ABA': config.nomeAba,
      'NOME_ARQUIVO': config.nomeArquivo,
      'DESTINATARIOS': config.destinatarios,
      'NOME_REMETENTE': config.nomeRemetente,
      'CC': config.cc,
      'BCC': config.bcc,
      'ASSUNTO': config.assunto,
      'CORPO_EMAIL': config.corpoEmail,
      'ANEXO_FIXO_1': config.anexoFixo1 || '',
      'ANEXO_FIXO_2': config.anexoFixo2 || '',
      'ANEXO_FIXO_3': config.anexoFixo3 || '',
      'ANEXO_POR_LINHA': config.anexoPorLinha || '',
      'LIMITE': config.limite || '100'
    };

    var dados = sheet.getDataRange().getValues();

    // Atualiza valores existentes
    for (var i = 1; i < dados.length; i++) {
      var chave = dados[i][0];
      if (mapa.hasOwnProperty(chave)) {
        sheet.getRange(i + 1, 2).setValue(mapa[chave]);
        delete mapa[chave];
      }
    }

    // Adiciona chaves novas se necessário
    for (var key in mapa) {
      sheet.appendRow([key, mapa[key]]);
    }

    Logger.log('Configurações salvas com sucesso.');
    return 'OK';
  } catch (e) {
    Logger.log('Erro ao salvar configurações: ' + e.message);
    return 'ERRO: ' + e.message;
  }
}

/**
 * Carrega as configurações salvas na aba CONFIG.
 * @returns {Object} Objeto com as configurações.
 */
function carregarConfiguracoes() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('CONFIG');

    if (!sheet) return {};

    var dados = sheet.getDataRange().getValues();
    var config = {};

    for (var i = 1; i < dados.length; i++) {
      var chave = dados[i][0];
      var valor = dados[i][1];
      switch (chave) {
        case 'TEMPLATE_ID':    config.templateId = valor; break;
        case 'PASTA_ID':       config.pastaId = valor; break;
        case 'NOME_ABA':       config.nomeAba = valor; break;
        case 'NOME_ARQUIVO':   config.nomeArquivo = valor; break;
        case 'DESTINATARIOS':   config.destinatarios  = valor; break;
        case 'NOME_REMETENTE':  config.nomeRemetente  = valor; break;
        case 'CC':             config.cc = valor; break;
        case 'BCC':            config.bcc = valor; break;
        case 'ASSUNTO':        config.assunto = valor; break;
        case 'CORPO_EMAIL':    config.corpoEmail = valor; break;
        case 'ANEXO_FIXO_1': config.anexoFixo1 = valor; break;
        case 'ANEXO_FIXO_2': config.anexoFixo2 = valor; break;
        case 'ANEXO_FIXO_3': config.anexoFixo3 = valor; break;
        case 'ANEXO_POR_LINHA': config.anexoPorLinha = valor; break;
        case 'LIMITE':         config.limite = valor; break;
      }
    }

    return config;
  } catch (e) {
    Logger.log('Erro ao carregar configurações: ' + e.message);
    return {};
  }
}

/**
 * Retorna os nomes de todas as abas da planilha ativa.
 * @returns {Array} Lista de nomes de abas.
 */
function listarAbas() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets().map(function(s) {
    return s.getName();
  });
}

/**
 * Retorna os cabeçalhos (colunas) de uma aba específica.
 * Usado pelo picker de variáveis no editor de e-mail.
 * @param {string} nomeAba - Nome da aba.
 * @returns {Array} Lista de nomes de colunas.
 */
function getColunasAba(nomeAba) {
  try {
    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(nomeAba);
    if (!sheet) return [];
    var cabecalhos = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    return cabecalhos
      .map(function(h) { return h ? h.toString().trim() : ''; })
      .filter(function(h) { return h.length > 0; });
  } catch(e) {
    Logger.log('Erro em getColunasAba: ' + e.message);
    return [];
  }
}


// ─────────────────────────────────────────────
// 4. EXTRAÇÃO DE ID DO GOOGLE DRIVE
// ─────────────────────────────────────────────

/**
 * Extrai o ID de um arquivo ou pasta a partir de um link ou ID direto do Google Drive.
 * Funciona com qualquer formato de link do Drive, Docs, etc.
 * @param {string} linkOuId - Link completo ou ID direto.
 * @returns {string} ID extraído.
 */
function extrairIdDrive(linkOuId) {
  if (!linkOuId) return '';

  linkOuId = linkOuId.toString().trim();

  // Se já parece um ID (sem /), retorna direto
  if (!linkOuId.includes('/') && !linkOuId.includes('?')) {
    return linkOuId;
  }

  // Padrões de extração de ID
  var padroes = [
    /\/d\/([a-zA-Z0-9_-]{25,})/,          // /d/ID (Docs, Sheets, etc.)
    /\/folders\/([a-zA-Z0-9_-]{25,})/,     // /folders/ID
    /id=([a-zA-Z0-9_-]{25,})/,             // ?id=ID
    /\/file\/d\/([a-zA-Z0-9_-]{25,})/,     // /file/d/ID
    /open\?id=([a-zA-Z0-9_-]{25,})/        // open?id=ID
  ];

  for (var i = 0; i < padroes.length; i++) {
    var match = linkOuId.match(padroes[i]);
    if (match) return match[1];
  }

  // Última tentativa: retorna o valor original
  Logger.log('Não foi possível extrair ID de: ' + linkOuId);
  return linkOuId;
}


// ─────────────────────────────────────────────
// 5. LEITURA DA PLANILHA E MAPEAMENTO
// ─────────────────────────────────────────────

/**
 * Lê os dados da aba especificada e retorna como array de objetos.
 * @param {string} nomeAba - Nome da aba de dados.
 * @returns {Object} { cabecalhos, linhas, indiceEnviado }
 */
function lerDadosPlanilha(nomeAba) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(nomeAba);

  if (!sheet) throw new Error('Aba "' + nomeAba + '" não encontrada.');

  var dados = sheet.getDataRange().getValues();
  if (dados.length < 2) throw new Error('A aba "' + nomeAba + '" não possui dados suficientes.');

  var cabecalhos = dados[0].map(function(h) { return h.toString().trim(); });

  // Garantir que a coluna "Enviado" exista
  var indiceEnviado = cabecalhos.indexOf('Enviado');
  if (indiceEnviado === -1) {
    sheet.getRange(1, cabecalhos.length + 1).setValue('Enviado');
    cabecalhos.push('Enviado');
    indiceEnviado = cabecalhos.length - 1;
  }

  // Garantir que a coluna "Data Envio" exista
  var indiceData = cabecalhos.indexOf('Data Envio');
  if (indiceData === -1) {
    sheet.getRange(1, cabecalhos.length + 1).setValue('Data Envio');
    cabecalhos.push('Data Envio');
    indiceData = cabecalhos.length - 1;
  }

  // Garantir que a coluna "Link PDF" exista
  var indiceLinkPdf = cabecalhos.indexOf('Link PDF');
  if (indiceLinkPdf === -1) {
    sheet.getRange(1, cabecalhos.length + 1).setValue('Link PDF');
    cabecalhos.push('Link PDF');
    indiceLinkPdf = cabecalhos.length - 1;
  }

  return {
    cabecalhos:    cabecalhos,
    linhas:        dados,
    indiceEnviado: indiceEnviado,
    indiceData:    indiceData,
    indiceLinkPdf: indiceLinkPdf,
    sheet:         sheet
  };
}

/**
 * Carrega o mapeamento de variáveis da aba MAPEAMENTO (se existir).
 * @returns {Object} Mapeamento { variavel: nomeColuna } ou null.
 */
function carregarMapeamento() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('MAPEAMENTO');

  if (!sheet) return null;

  var dados = sheet.getDataRange().getValues();
  if (dados.length < 2) return null;

  var mapa = {};
  for (var i = 1; i < dados.length; i++) {
    var variavel = dados[i][0] ? dados[i][0].toString().trim() : '';
    var coluna   = dados[i][1] ? dados[i][1].toString().trim() : '';
    if (variavel && coluna) {
      mapa[variavel] = coluna;
    }
  }

  return Object.keys(mapa).length > 0 ? mapa : null;
}


// ─────────────────────────────────────────────
// 6. SUBSTITUIÇÃO DE VARIÁVEIS
// ─────────────────────────────────────────────

/**
 * Substitui todas as variáveis <<NOME>> em um texto pelos valores correspondentes.
 * @param {string} texto - Texto com variáveis.
 * @param {Object} valores - Objeto { nomeColuna: valor }.
 * @param {Object} mapeamento - Mapeamento opcional de variáveis.
 * @returns {string} Texto com variáveis substituídas.
 */
function substituirVariaveis(texto, valores, mapeamento) {
  if (!texto) return texto;

  texto = texto.toString();

  // Encontra todas as variáveis no formato <<VARIAVEL>>
  var regex = /<<([^>]+)>>/g;
  var match;

  while ((match = regex.exec(texto)) !== null) {
    var varCompleta = match[0];  // ex: <<NOME>>
    var varNome = match[1].trim(); // ex: NOME

    var valor = '';

    if (mapeamento && mapeamento[varCompleta]) {
      // Usa mapeamento explícito
      var colunaMapeada = mapeamento[varCompleta];
      valor = valores[colunaMapeada] !== undefined ? valores[colunaMapeada] : '';
    } else {
      // Correspondência direta pelo nome da coluna
      valor = valores[varNome] !== undefined ? valores[varNome] : '';
    }

    texto = texto.split(varCompleta).join(valor.toString());
    regex.lastIndex = 0; // Reset após substituição
  }

  return texto;
}

/**
 * Constrói um objeto de valores { nomeColuna: valor } para uma linha.
 * @param {Array} cabecalhos - Cabeçalhos da planilha.
 * @param {Array} linha - Valores da linha.
 * @returns {Object} Mapa de valores.
 */
function construirMapaValores(cabecalhos, linha) {
  var valores = {};
  for (var i = 0; i < cabecalhos.length; i++) {
    valores[cabecalhos[i]] = linha[i] !== undefined ? linha[i] : '';
  }
  return valores;
}


// ─────────────────────────────────────────────
// 7. GERAÇÃO DO DOCUMENTO
// ─────────────────────────────────────────────

/**
 * Copia o template, substitui variáveis e converte para PDF.
 * @param {string} templateId - ID do Google Docs template.
 * @param {string} pastaId - ID da pasta de destino no Drive.
 * @param {string} nomeArquivo - Nome do arquivo (com variáveis já substituídas).
 * @param {Object} valores - Valores para substituição.
 * @param {Object} mapeamento - Mapeamento de variáveis.
 * @returns {Blob} PDF gerado.
 */
function gerarDocumento(templateId, pastaId, nomeArquivo, valores, mapeamento) {
  // Copia o template
  var templateFile = DriveApp.getFileById(templateId);
  var pasta = DriveApp.getFolderById(pastaId);
  var copia = templateFile.makeCopy(nomeArquivo + '_temp', pasta);
  var docId = copia.getId();

  try {
    var doc = DocumentApp.openById(docId);
    var body = doc.getBody();
    var header = doc.getHeader();
    var footer = doc.getFooter();

    // Substitui variáveis no corpo
    var regex = /<<([^>]+)>>/g;
    var textoCorpo = body.getText();

    // Substituição direta no corpo do documento
    substituirNoElemento(body, valores, mapeamento);
    if (header) substituirNoElemento(header, valores, mapeamento);
    if (footer) substituirNoElemento(footer, valores, mapeamento);

    doc.saveAndClose();

    // Converte para PDF e salva na pasta de destino
    var pdfBlob = DriveApp.getFileById(docId).getAs('application/pdf');
    pdfBlob.setName(nomeArquivo + '.pdf');

    // Salva o PDF na pasta (apenas o PDF gerado — o anexo fixo NÃO é salvo aqui)
    var pdfFile = pasta.createFile(pdfBlob);
    var linkPdf = pdfFile.getUrl();

    return { blob: pdfBlob, link: linkPdf };

  } finally {
    // Remove o arquivo temporário do Docs
    try { DriveApp.getFileById(docId).setTrashed(true); } catch(e) {}
  }
}

/**
 * Substitui variáveis em um elemento do documento (body, header, footer).
 * @param {DocumentApp.Element} elemento - Elemento do documento.
 * @param {Object} valores - Valores para substituição.
 * @param {Object} mapeamento - Mapeamento de variáveis.
 */
function substituirNoElemento(elemento, valores, mapeamento) {
  // Substitui via replaceText do DocumentApp
  var textoCompleto = elemento.getText();
  var regex = /<<([^>]+)>>/g;
  var match;

  while ((match = regex.exec(textoCompleto)) !== null) {
    var varCompleta = match[0];
    var varNome = match[1].trim();
    var valor = '';

    if (mapeamento && mapeamento[varCompleta]) {
      var colunaMapeada = mapeamento[varCompleta];
      valor = valores[colunaMapeada] !== undefined ? valores[colunaMapeada].toString() : '';
    } else {
      valor = valores[varNome] !== undefined ? valores[varNome].toString() : '';
    }

    // Escapa caracteres especiais para regex
    var escapado = varCompleta.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    elemento.replaceText(escapado, valor);
  }
}


// ─────────────────────────────────────────────
// 8. ENVIO DE E-MAIL
// ─────────────────────────────────────────────

/**
 * Normaliza uma string de e-mails separados por vírgula ou ponto-e-vírgula.
 * @param {string} str - String de e-mails.
 * @returns {string} E-mails separados por vírgula, ou string vazia.
 */
function normalizarEmails(str) {
  if (!str || str.trim() === '') return '';
  return str
    .split(/[,;]+/)
    .map(function(e) { return e.trim(); })
    .filter(function(e) { return e.length > 0; })
    .join(',');
}

/**
 * Envia e-mail com os anexos gerados, saindo da caixa de enviados do usuário.
 * @param {string} destinatarios - E-mails (Para).
 * @param {string} cc - E-mails em cópia (CC). Pode ser vazio.
 * @param {string} bcc - E-mails em cópia oculta (CCO). Pode ser vazio.
 * @param {string} assunto - Assunto do e-mail.
 * @param {string} corpo - Corpo HTML do e-mail.
 * @param {Blob} pdfBlob - PDF gerado como anexo principal.
 * @param {Array<string>} anexosFixosLinks - Lista de links de anexos fixos (pode estar vazia).
 * @param {string} anexoPorLinhaLink - Link de anexo variável da linha atual (pode ser vazio).
 * @param {string} nomeRemetente - Nome do remetente (opcional).
 */
function enviarEmail(destinatarios, cc, bcc, assunto, corpo, pdfBlob, anexosFixosLinks, anexoPorLinhaLink, nomeRemetente) {
  var para = normalizarEmails(destinatarios);
  if (!para) throw new Error('Nenhum destinatário válido encontrado.');

  var anexos = [pdfBlob];

  // Adiciona cada anexo fixo configurado (1, 2 ou 3)
  (anexosFixosLinks || []).forEach(function(link) {
    if (!link || link.trim() === '') return;
    try {
      var anexoId   = extrairIdDrive(link);
      var anexoFile = DriveApp.getFileById(anexoId);
      anexos.push(anexoFile.getBlob());
      Logger.log('Anexo fixo adicionado: ' + anexoFile.getName());
    } catch (e) {
      Logger.log('Aviso: Não foi possível carregar anexo fixo (' + link + '): ' + e.message);
    }
  });

  // Anexo variável por linha (opcional)
  if (anexoPorLinhaLink && anexoPorLinhaLink.toString().trim() !== '') {
    try {
      var anexoLinhaId = extrairIdDrive(anexoPorLinhaLink);
      var anexoLinhaFile = DriveApp.getFileById(anexoLinhaId);
      anexos.push(anexoLinhaFile.getBlob());
      Logger.log('Anexo por linha adicionado: ' + anexoLinhaFile.getName());
    } catch (e) {
      Logger.log('Aviso: Não foi possível carregar anexo por linha (' + anexoPorLinhaLink + '): ' + e.message);
    }
  }

  // Resolve nome do remetente — prioridade: campo configurado > nome real da conta > fallback
  var nomeFinal = (nomeRemetente || '').trim();
  if (!nomeFinal) {
    try {
      var perfil = ContactsApp.getContact(Session.getActiveUser().getEmail());
      nomeFinal = perfil ? perfil.getFullName() : '';
    } catch(e) {}
  }
  if (!nomeFinal) {
    // Fallback: transforma a parte local do e-mail em nome legível (ex: "joao.silva" → "joao silva")
    nomeFinal = Session.getActiveUser().getEmail().split('@')[0].replace(/[._]/g, ' ');
  }

  var opcoes = {
    htmlBody: corpo,
    attachments: anexos,
    name: nomeFinal
    // Nota: o GmailApp sempre envia pelo endereço autenticado do usuário,
    // então o e-mail aparece na caixa de Enviados normalmente, igual ao Autocrat.
  };

  var ccNorm  = normalizarEmails(cc);
  var bccNorm = normalizarEmails(bcc);
  if (ccNorm)  opcoes.cc  = ccNorm;
  if (bccNorm) opcoes.bcc = bccNorm;

  GmailApp.sendEmail(para, assunto, '', opcoes);

  Logger.log('E-mail enviado por: ' + nomeFinal + ' <' + Session.getActiveUser().getEmail() + '>' +
    ' → Para: ' + para +
    (ccNorm  ? ' | CC: '  + ccNorm  : '') +
    (bccNorm ? ' | CCO: ' + bccNorm : ''));
}


// ─────────────────────────────────────────────
// 9. PROCESSAMENTO PRINCIPAL
// ─────────────────────────────────────────────
// Constantes centralizadas para controle de execução resiliente.
var TEMPO_MAXIMO_EXECUCAO = 5 * 60 * 1000;
var PAUSA_ENTRE_EMAILS = 5500;
var MAX_EMAILS_POR_LOTE = 100;
var TEMPO_ENTRE_REEXECUCOES = 1 * 60 * 1000;
var LIMITE_LOGS = 120;

/**
 * Processa todas as linhas pendentes.
 * @param {boolean} apenasUma - Se true, processa apenas a primeira linha pendente (modo teste).
 * @returns {Object} Resultado do processamento.
 */
function processarLinhas(apenasUma) {
  definirEstadoExecucao(true);
  var inicioExecucao = Date.now();
  var config = carregarConfiguracoes();
  var resultado = { enviados: 0, erros: 0, mensagens: [] };
  try {

  // Validações básicas
  var errosConfig = [];
  if (!config.templateId) errosConfig.push('ID do Template não configurado.');
  if (!config.pastaId) errosConfig.push('ID da Pasta de Destino não configurada.');
  if (!config.nomeAba) errosConfig.push('Nome da Aba de Dados não configurado.');
  if (!config.destinatarios) errosConfig.push('Campo de Destinatários não configurado.');
  if (!config.assunto) errosConfig.push('Assunto do e-mail não configurado.');

  if (errosConfig.length > 0) {
    throw new Error('Configuração incompleta:\n• ' + errosConfig.join('\n• '));
  }

  var templateId = extrairIdDrive(config.templateId);
  var pastaId = extrairIdDrive(config.pastaId);
  var limite = parseInt(config.limite) || 100;
  limite = Math.min(limite, MAX_EMAILS_POR_LOTE);
  var nomeArquivoPadrao = config.nomeArquivo || 'Documento_<<linha>>';
  var destinatariosPadrao = config.destinatarios;
  var nomeRemetentePadrao = config.nomeRemetente || '';
  var ccPadrao  = config.cc  || '';
  var bccPadrao = config.bcc || '';
  var assuntoPadrao = config.assunto;
  var corpoPadrao = config.corpoEmail || '';
  // Monta lista de links de anexos fixos (ignora vazios)
  var anexosFixosLinks = [
    config.anexoFixo1 || '',
    config.anexoFixo2 || '',
    config.anexoFixo3 || ''
  ].filter(function(l) { return l.trim() !== ''; });
  var anexoPorLinhaPadrao = config.anexoPorLinha || '';

  // Carrega dados
  var dados = lerDadosPlanilha(config.nomeAba);
  var mapeamento = carregarMapeamento();
  var capacidadeLote = apenasUma ? 1 : calcularCapacidadeDoLote(limite, inicioExecucao);
  var enviadosAntes = contarLinhasEnviadas(dados);
  var pendentesAntes = contarLinhasPendentes(dados);
  var enviadosAcumulados = enviadosAntes;
  var pendentesAcumuladas = pendentesAntes;
  registrarLogRealtime({
    status: apenasUma ? 'Teste iniciado' : 'Execução iniciada',
    enviados: enviadosAntes,
    restantes: pendentesAntes,
    progresso: calcularProgresso(enviadosAntes, dados.linhas.length - 1),
    tempoDecorridoMs: Date.now() - inicioExecucao
  });

  var processados = 0;

  for (var i = 1; i < dados.linhas.length; i++) {
    if (processados >= limite) {
      resultado.mensagens.push('Limite de ' + limite + ' envios atingido.');
      break;
    }
    if (processados >= capacidadeLote) {
      resultado.mensagens.push('Capacidade segura do lote atingida.');
      break;
    }
    if (Date.now() - inicioExecucao >= TEMPO_MAXIMO_EXECUCAO) {
      resultado.mensagens.push('Tempo seguro de execução atingido.');
      break;
    }

    var linha = dados.linhas[i];

    // Pula linhas já enviadas
    if (linha[dados.indiceEnviado] && linha[dados.indiceEnviado].toString().toUpperCase() === 'SIM') {
      continue;
    }

    // Pula linhas completamente vazias
    var linhaVazia = linha.slice(0, dados.cabecalhos.length - 1).every(function(v) { return v === '' || v === null || v === undefined; });
    if (linhaVazia) continue;

    var numLinha = i + 1;
    Logger.log('Processando linha ' + numLinha + '...');
    var destinatarioLog = '';

    try {
      // Constrói mapa de valores para a linha
      var valores = construirMapaValores(dados.cabecalhos, linha);
      valores['linha'] = numLinha; // Variável especial <<linha>>

      // Substitui variáveis em todos os campos de texto
      var nomeArquivo   = substituirVariaveis(nomeArquivoPadrao, valores, mapeamento);
      var destinatarios = substituirVariaveis(destinatariosPadrao, valores, mapeamento);
      destinatarioLog = destinatarios;
      var nomeRemetente = substituirVariaveis(nomeRemetentePadrao, valores, mapeamento);
      var cc            = substituirVariaveis(ccPadrao,  valores, mapeamento);
      var bcc           = substituirVariaveis(bccPadrao, valores, mapeamento);
      var assunto       = substituirVariaveis(assuntoPadrao, valores, mapeamento);
      var corpo         = substituirVariaveis(corpoPadrao, valores, mapeamento);
      var anexoPorLinha = substituirVariaveis(anexoPorLinhaPadrao, valores, mapeamento);

      // Sanitiza nome do arquivo
      nomeArquivo = nomeArquivo.replace(/[\/\\:*?"<>|]/g, '_').trim();
      if (!nomeArquivo) nomeArquivo = 'Documento_linha_' + numLinha;

      // Gera documento PDF e salva na pasta
      var pdfResultado = gerarDocumento(templateId, pastaId, nomeArquivo, valores, mapeamento);

      // Envia e-mail com o PDF gerado (o anexo fixo é adicionado dentro de enviarEmail)
      enviarEmail(destinatarios, cc, bcc, assunto, corpo, pdfResultado.blob, anexosFixosLinks, anexoPorLinha, nomeRemetente);

      // Registra envio na planilha: Enviado + Data/Hora + Link do PDF
      var dataHoraEnvio = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');
      dados.sheet.getRange(i + 1, dados.indiceEnviado  + 1).setValue('SIM');
      dados.sheet.getRange(i + 1, dados.indiceData     + 1).setValue(dataHoraEnvio);
      dados.sheet.getRange(i + 1, dados.indiceLinkPdf  + 1).setValue(pdfResultado.link);

      resultado.enviados++;
      processados++;
      enviadosAcumulados++;
      pendentesAcumuladas = Math.max(0, pendentesAcumuladas - 1);
      resultado.mensagens.push('✅ Linha ' + numLinha + ': Enviado para ' + destinatarios);
      registrarLogRealtime({
        linha: numLinha,
        destinatario: destinatarios,
        enviados: enviadosAcumulados,
        restantes: pendentesAcumuladas,
        progresso: calcularProgresso(enviadosAcumulados, dados.linhas.length - 1),
        status: 'E-mail enviado',
        tempoDecorridoMs: Date.now() - inicioExecucao
      });
      SpreadsheetApp.flush();

      // Pausa para respeitar limites da API
      if (!apenasUma) {
        var tempo = Math.floor(Math.random() * 5000) + 3000;
        // entre 3 e 8 segundos
        Utilities.sleep(tempo);
      }

    } catch (e) {
      resultado.erros++;
      var msgErro = '❌ Linha ' + numLinha + ': ' + e.message;
      resultado.mensagens.push(msgErro);
      Logger.log(msgErro);
      registrarLogRealtime({
        linha: numLinha,
        destinatario: destinatarioLog,
        enviados: enviadosAcumulados,
        restantes: pendentesAcumuladas,
        erros: resultado.erros,
        progresso: calcularProgresso(enviadosAcumulados, dados.linhas.length - 1),
        status: 'Erro na linha',
        erro: e.message,
        tempoDecorridoMs: Date.now() - inicioExecucao
      });

      // Marca erro na planilha
      try {
        dados.sheet.getRange(i + 1, dados.indiceEnviado + 1).setValue('ERRO: ' + e.message.substring(0, 100));
      } catch(e2) {}
    }

    // Modo teste: para após a primeira linha
    if (apenasUma) break;
  }

  if (resultado.enviados === 0 && resultado.erros === 0) {
    resultado.mensagens.push('ℹ️ Nenhuma linha pendente encontrada.');
  }

  Logger.log('Processamento concluído. Enviados: ' + resultado.enviados + ', Erros: ' + resultado.erros);

  var haPendencias = aindaExistemLinhasPendentes(config.nomeAba);
  if (!apenasUma && haPendencias) {
    agendarProximaExecucao();
    resultado.mensagens.push('⏭️ Linhas pendentes detectadas. Continuação agendada automaticamente.');
  } else {
    removerTriggersExistentes();
    if (!apenasUma) resultado.mensagens.push('🏁 Processamento finalizado. Nenhuma pendência restante.');
  }

  registrarLogRealtime({
    status: haPendencias && !apenasUma ? 'Retomada automática agendada' : 'Processamento finalizado',
    enviados: contarLinhasEnviadas(dados),
    restantes: contarLinhasPendentes(dados),
    erros: resultado.erros,
    progresso: calcularProgresso(contarLinhasEnviadas(dados), dados.linhas.length - 1),
    triggerCriado: haPendencias && !apenasUma,
    finalizado: !haPendencias || apenasUma,
    tempoDecorridoMs: Date.now() - inicioExecucao
  });
  return resultado;
  } finally {
    definirEstadoExecucao(false);
  }
}

/**
 * Executa o processamento completo (chamado pelo menu ou botão).
 */
function executarProcessamento() {
  var ui = SpreadsheetApp.getUi();
  try {
    var resultado = processarLinhas(false);
    var msg = 'Processamento concluído!\n\n';
    msg += '✅ Enviados: ' + resultado.enviados + '\n';
    msg += '❌ Erros: ' + resultado.erros + '\n\n';
    msg += resultado.mensagens.slice(0, 10).join('\n');
    if (resultado.mensagens.length > 10) msg += '\n... e mais ' + (resultado.mensagens.length - 10) + ' eventos.';
    ui.alert('📊 Resultado', msg, ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('❌ Erro', e.message, ui.ButtonSet.OK);
    Logger.log('Erro no processamento: ' + e.message);
  }
}

/**
 * Testa o processamento com apenas uma linha (chamado pelo menu ou botão).
 */
function testarUmaLinha() {
  var ui = SpreadsheetApp.getUi();
  var resposta = ui.alert(
    '🧪 Teste - 1 Linha',
    'Isso irá processar apenas a PRIMEIRA linha pendente.\n\nDeseja continuar?',
    ui.ButtonSet.YES_NO
  );

  if (resposta !== ui.Button.YES) return;

  try {
    var resultado = processarLinhas(true);
    var msg = 'Teste concluído!\n\n';
    msg += resultado.mensagens.join('\n');
    ui.alert('🧪 Resultado do Teste', msg, ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('❌ Erro no Teste', e.message, ui.ButtonSet.OK);
    Logger.log('Erro no teste: ' + e.message);
  }
}

/**
 * Função chamada pelo sidebar para executar processamento e retornar resultado.
 * @param {boolean} apenasUma - Modo teste.
 * @returns {Object} Resultado do processamento.
 */
function executarDoSidebar(apenasUma) {
  try {
    return processarLinhas(apenasUma === true);
  } catch (e) {
    return { enviados: 0, erros: 1, mensagens: ['❌ ' + e.message] };
  }
}

/**
 * Calcula capacidade segura do lote com base no tempo máximo e pausa entre envios.
 */
function calcularCapacidadeDoLote(limiteConfigurado, inicioExecucao) {
  var restanteMs = TEMPO_MAXIMO_EXECUCAO - (Date.now() - inicioExecucao);
  var capacidadePorTempo = Math.max(1, Math.floor(restanteMs / Math.max(PAUSA_ENTRE_EMAILS, 1)));
  return Math.max(1, Math.min(limiteConfigurado || MAX_EMAILS_POR_LOTE, MAX_EMAILS_POR_LOTE, capacidadePorTempo));
}

/**
 * Remove triggers antigos e agenda a próxima execução automática.
 */
function agendarProximaExecucao() {
  removerTriggersExistentes();
  ScriptApp.newTrigger('executarProcessamentoAutomatico')
    .timeBased()
    .after(TEMPO_ENTRE_REEXECUCOES)
    .create();
  registrarLogRealtime({ status: 'Trigger de continuação criado', triggerCriado: true });
}

/**
 * Remove todos os triggers de continuação automática existentes.
 */
function removerTriggersExistentes() {
  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'executarProcessamentoAutomatico') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
}

/**
 * Retorna true se ainda houver linhas pendentes de envio.
 */
function aindaExistemLinhasPendentes(nomeAba) {
  var dados = lerDadosPlanilha(nomeAba);
  return contarLinhasPendentes(dados) > 0;
}

/**
 * Trigger de retomada automática do processamento.
 */
function executarProcessamentoAutomatico() {
  processarLinhas(false);
}

/**
 * Registra logs realtime persistentes entre execuções.
 */
function registrarLogRealtime(payload) {
  var props = PropertiesService.getScriptProperties();
  var logs = JSON.parse(props.getProperty('AUTOC_LOGS') || '[]');
  logs.push({
    timestamp: new Date().toISOString(),
    payload: payload || {}
  });
  if (logs.length > LIMITE_LOGS) logs = logs.slice(logs.length - LIMITE_LOGS);
  props.setProperty('AUTOC_LOGS', JSON.stringify(logs));
}

function obterLogsRealtime() {
  return JSON.parse(PropertiesService.getScriptProperties().getProperty('AUTOC_LOGS') || '[]');
}

function limparLogsRealtime() {
  PropertiesService.getScriptProperties().deleteProperty('AUTOC_LOGS');
  return 'OK';
}

function definirEstadoExecucao(rodando) {
  PropertiesService.getScriptProperties().setProperty('AUTOC_EXECUTANDO', rodando ? '1' : '0');
}

function obterEstadoExecucao() {
  return PropertiesService.getScriptProperties().getProperty('AUTOC_EXECUTANDO') === '1';
}

function contarLinhasEnviadas(dados) {
  var total = 0;
  for (var i = 1; i < dados.linhas.length; i++) {
    var status = dados.linhas[i][dados.indiceEnviado];
    if (status && status.toString().toUpperCase() === 'SIM') total++;
  }
  return total;
}

function contarLinhasPendentes(dados) {
  var total = 0;
  for (var i = 1; i < dados.linhas.length; i++) {
    var linha = dados.linhas[i];
    var status = linha[dados.indiceEnviado];
    var linhaVazia = linha.slice(0, dados.cabecalhos.length - 1).every(function(v) { return v === '' || v === null || v === undefined; });
    if (!linhaVazia && (!status || status.toString().toUpperCase() !== 'SIM')) total++;
  }
  return total;
}

function calcularProgresso(enviados, total) {
  if (!total || total <= 0) return 0;
  return Math.min(100, Math.round((enviados / total) * 100));
}
