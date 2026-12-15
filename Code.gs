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
    .addItem('📌 Abrir em painel lateral', 'abrirPainelLateral')
    .addItem('🪟 Abrir em popup grande', 'abrirPainelPopup')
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
      ['LIMITE', '100'],
      ['GERAR_ARQUIVO', 'true']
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
 * Abre o painel no último modo escolhido pelo usuário
 * ('lateral' por padrão, ou 'popup').
 */
function abrirPainel() {
  var modo = 'lateral';
  try {
    modo = PropertiesService.getUserProperties().getProperty('MODO_PAINEL') || 'lateral';
  } catch (e) {}
  abrirPainelModo(modo);
}

/** Abre o painel lateral (e passa a ser o modo padrão). Útil se o popup abrir em branco. */
function abrirPainelLateral() { abrirPainelModo('lateral'); }

/** Abre o popup grande (e passa a ser o modo padrão). */
function abrirPainelPopup() { abrirPainelModo('popup'); }

// Rascunho do formulário: guardado ao trocar entre painel lateral e popup, para o painel
// novo (que recarrega a configuração salva) não perder o que ainda não foi salvo.
// Fica no cache do usuário por 10 min e é lido uma única vez.
var RASCUNHO_TTL_SEG = 600;
var RASCUNHO_PARTE   = 30000; // caracteres por chave (limite do cache: 100 KB por valor)

function rascunhoPrefixo_() {
  return 'AUTOC_RASC_' + SpreadsheetApp.getActiveSpreadsheet().getId() + '_';
}

function limparRascunhoPainel_(cache) {
  var pre = rascunhoPrefixo_();
  var n = parseInt(cache.get(pre + 'N') || '0', 10);
  var chaves = [pre + 'N'];
  for (var i = 0; i < n; i++) chaves.push(pre + i);
  cache.removeAll(chaves);
}

/**
 * Guarda o estado atual do formulário (mesmo formato de coletarForm do painel).
 * @param {Object} cfg - Campos do formulário.
 */
function guardarRascunhoPainel(cfg) {
  var cache = CacheService.getUserCache();
  limparRascunhoPainel_(cache);
  var pre  = rascunhoPrefixo_();
  var json = JSON.stringify(cfg || {});
  var n    = Math.max(1, Math.ceil(json.length / RASCUNHO_PARTE));
  var itens = {};
  for (var i = 0; i < n; i++) itens[pre + i] = json.substring(i * RASCUNHO_PARTE, (i + 1) * RASCUNHO_PARTE);
  itens[pre + 'N'] = String(n);
  cache.putAll(itens, RASCUNHO_TTL_SEG);
  return true;
}

/**
 * Devolve o rascunho guardado (ou null) e o apaga, para ser usado uma só vez.
 */
function consumirRascunhoPainel() {
  var cache = CacheService.getUserCache();
  var pre = rascunhoPrefixo_();
  var n = parseInt(cache.get(pre + 'N') || '0', 10);
  if (!n) return null;
  var json = '';
  for (var i = 0; i < n; i++) {
    var parte = cache.get(pre + i);
    if (parte === null) { limparRascunhoPainel_(cache); return null; } // expirou pela metade
    json += parte;
  }
  limparRascunhoPainel_(cache);
  try { return JSON.parse(json); } catch (e) { return null; }
}

/**
 * Serializa o estado para ser embutido numa tag <script type="application/json">.
 * Escapa < > & e os separadores de linha Unicode, para o conteúdo da configuração
 * (que pode ser editada por colaboradores) nunca fechar o <script> nem injetar HTML.
 */
function serializarEstado_(obj) {
  var BS = String.fromCharCode(92); // barra invertida (evita depender de escapes no código)
  return JSON.stringify(obj)
    .replace(/</g, BS + 'u003c')
    .replace(/>/g, BS + 'u003e')
    .replace(/&/g, BS + 'u0026')
    .split(String.fromCharCode(0x2028)).join(BS + 'u2028') // separadores de linha Unicode
    .split(String.fromCharCode(0x2029)).join(BS + 'u2029');
}

/**
 * Monta o HTML do painel já com abas, configuração, rascunho e colunas embutidos.
 * Assim o painel mostra tudo ao abrir, sem depender de uma ida e volta ao servidor
 * (era essa primeira chamada que às vezes nunca respondia). Se montar o estado
 * falhar, o painel abre mesmo assim e busca os dados pelo caminho antigo.
 */
function montarPainelHtml_() {
  var estadoJson = 'null';
  try {
    estadoJson = serializarEstado_(carregarEstadoInicial());
  } catch (e) {
    Logger.log('Não foi possível embutir o estado inicial: ' + e.message);
  }
  var t = HtmlService.createTemplateFromFile('Sidebar');
  t.estadoJson = estadoJson;
  return t.evaluate();
}

/**
 * Chamada mínima, sem acessar a planilha: o painel a usa para saber se o canal
 * com o servidor está respondendo.
 */
function ping() {
  return { ok: true, t: new Date().getTime() };
}

/**
 * Abre o painel como barra lateral (420px) ou como popup grande.
 * O modo escolhido fica salvo para a próxima abertura.
 * O popup é "modeless": a planilha continua utilizável com ele aberto.
 * @param {string} modo - 'lateral' ou 'popup'.
 */
function abrirPainelModo(modo) {
  modo = (modo === 'popup') ? 'popup' : 'lateral';
  try {
    PropertiesService.getUserProperties().setProperty('MODO_PAINEL', modo);
  } catch (e) {}

  var html = montarPainelHtml_();
  if (modo === 'popup') {
    html.setWidth(1100).setHeight(720);
    SpreadsheetApp.getUi().showModelessDialog(html, '⚙️ Autocrat Custom');
  } else {
    html.setTitle('⚙️ Autocrat Custom').setWidth(420);
    SpreadsheetApp.getUi().showSidebar(html);
  }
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
      'ASSINATURA_EMAIL': config.assinaturaEmail || '',
      'ANEXO_FIXO_1': config.anexoFixo1 || '',
      'ANEXO_FIXO_2': config.anexoFixo2 || '',
      'ANEXO_FIXO_3': config.anexoFixo3 || '',
      'ANEXO_POR_LINHA': config.anexoPorLinha || '',
      'LIMITE': config.limite || '100',
      'GERAR_ARQUIVO': config.gerarArquivo === false ? 'false' : 'true'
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
        case 'DESTINATARIOS':  config.destinatarios  = valor; break;
        case 'NOME_REMETENTE': config.nomeRemetente  = valor; break;
        case 'CC':             config.cc = valor; break;
        case 'BCC':            config.bcc = valor; break;
        case 'ASSUNTO':        config.assunto = valor; break;
        case 'CORPO_EMAIL':    config.corpoEmail = valor; break;
        case 'ASSINATURA_EMAIL': config.assinaturaEmail = valor; break;
        case 'ANEXO_FIXO_1':   config.anexoFixo1 = valor; break;
        case 'ANEXO_FIXO_2':   config.anexoFixo2 = valor; break;
        case 'ANEXO_FIXO_3':   config.anexoFixo3 = valor; break;
        case 'ANEXO_POR_LINHA': config.anexoPorLinha = valor; break;
        case 'LIMITE':         config.limite = valor; break;
        case 'GERAR_ARQUIVO':  config.gerarArquivo = valor.toString().toLowerCase() !== 'false'; break;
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
 * Tudo que o painel precisa para abrir, em UMA chamada ao servidor (cada ida e volta
 * do google.script.run custa de 1 a 2 s): abas, configuração salva, rascunho deixado
 * pela troca de painel (lido uma vez) e as colunas da aba escolhida.
 * Cada parte é independente: se uma falhar, as outras continuam valendo.
 */
function carregarEstadoInicial() {
  var estado = { abas: [], config: null, rascunho: null, colunas: [], colunasAba: '' };
  try { estado.abas = listarAbas(); } catch (e) { Logger.log('listarAbas: ' + e.message); }
  try { estado.config = carregarConfiguracoes(); } catch (e) { Logger.log('carregarConfiguracoes: ' + e.message); }
  try { estado.rascunho = consumirRascunhoPainel(); } catch (e) { Logger.log('rascunho: ' + e.message); }
  var aba = (estado.rascunho && estado.rascunho.nomeAba) || (estado.config && estado.config.nomeAba) || '';
  if (aba) {
    estado.colunas = getColunasAba(aba); // já trata o próprio erro e devolve []
    estado.colunasAba = aba;
  }
  return estado;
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

/**
 * Gera o preview do e-mail usando os dados da primeira linha de dados (linha 2).
 * Somente leitura: não cria colunas nem altera a planilha.
 * Usa as mesmas regras do envio real (MAPEAMENTO, <<linha>>, getValues).
 * @returns {Object} { corpo, assunto, para, cc, bcc, linha, avisos }
 */
function gerarPreviewEmail(nomeAba, corpo, assunto, destinatarios, cc, bcc, anexosCfg) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nomeAba);
  if (!sheet) throw new Error('Aba "' + nomeAba + '" não encontrada.');

  var res = {
    corpo: corpo || '', assunto: assunto || '', para: destinatarios || '',
    cc: cc || '', bcc: bcc || '', linha: 0, avisos: [], anexos: []
  };

  var ultimaCol = sheet.getLastColumn();
  if (sheet.getLastRow() < 2 || ultimaCol < 1) {
    res.avisos.push('A aba não tem dados na linha 2: variáveis sem substituição.');
    res.anexos = listarAnexosPreview(anexosCfg, { linha: 2 }, null, res.avisos);
    return res;
  }

  var dados = sheet.getRange(1, 1, 2, ultimaCol).getValues();
  var cabecalhos = dados[0].map(function(h) { return h ? h.toString().trim() : ''; });
  var valores = construirMapaValores(cabecalhos, dados[1]);
  valores['linha'] = 2;
  var mapeamento = carregarMapeamento();

  // Avisos: variáveis inexistentes ou vazias na linha 2
  var cfgAnexos = anexosCfg || {};
  var textos = [res.corpo, res.assunto, res.para, res.cc, res.bcc,
    cfgAnexos.gerarArquivo === false ? '' : (cfgAnexos.nomeArquivo || ''),
    cfgAnexos.porLinha || ''].join('\n');
  var regex = /<<([^>]+)>>/g, m, vistos = {};
  while ((m = regex.exec(textos)) !== null) {
    var completa = m[0], nome = m[1].trim();
    if (vistos[completa]) continue;
    vistos[completa] = true;
    var av = avaliarVariavel_(completa, m[1], valores, mapeamento);
    if (av.erro === 'funcao') {
      res.avisos.push(completa + ': não existe coluna com esse nome e "' + av.detalhe +
        '" não é uma função (use MAIUSCULA, MINUSCULA ou TITULO)');
    } else if (av.erro === 'coluna') {
      res.avisos.push(av.detalhe === ''
        ? completa + ': falta o nome da coluna dentro dos parênteses'
        : (av.detalhe === nome || av.detalhe === (mapeamento && mapeamento[completa])
          ? completa + ' não existe na aba'
          : completa + ': a coluna "' + av.detalhe + '" não existe na aba'));
    } else if (av.valor.trim() === '') {
      res.avisos.push(completa + ' está vazia na linha 2');
    }
  }

  res.corpo   = substituirVariaveis(res.corpo,   valores, mapeamento);
  res.assunto = substituirVariaveis(res.assunto, valores, mapeamento);
  res.para    = substituirVariaveis(res.para,    valores, mapeamento);
  res.cc      = substituirVariaveis(res.cc,      valores, mapeamento);
  res.bcc     = substituirVariaveis(res.bcc,     valores, mapeamento);
  // Mesmo tratamento do envio real: remove vazios e vírgulas sobrando
  ['para', 'cc', 'bcc'].forEach(function(k) {
    res[k] = normalizarEmails(res[k]).split(',').join(', ');
  });
  res.linha   = 2;
  res.anexos  = listarAnexosPreview(anexosCfg, valores, mapeamento, res.avisos);
  return res;
}

// Extensões de exportação dos arquivos nativos do Google.
// Manter em sincronia com o exportMap de obterBlobOriginal().
var EXT_EXPORTACAO_GOOGLE = {
  'application/vnd.google-apps.spreadsheet':  '.xlsx',
  'application/vnd.google-apps.document':     '.docx',
  'application/vnd.google-apps.presentation': '.pptx'
};

/**
 * Descreve um anexo do Drive (nome, tamanho) para o preview, sem baixar o arquivo.
 * O nome segue a mesma regra do envio real (obterBlobOriginal).
 */
function descreverAnexoDrive(link, origem) {
  var r = { origem: origem, nome: '', tamanho: null, ok: false, erro: '', nota: '' };
  try {
    var arquivo = DriveApp.getFileById(extrairIdDrive(link));
    var nome = arquivo.getName();
    var ext  = EXT_EXPORTACAO_GOOGLE[arquivo.getMimeType()];
    if (ext) {
      r.nome = nome.endsWith(ext) ? nome : nome + ext;
      r.nota = 'convertido no envio';
    } else {
      r.nome = nome;
      r.tamanho = arquivo.getSize();
    }
    r.ok = true;
  } catch (e) {
    r.nome = String(link).substring(0, 60);
    r.erro = 'Arquivo não encontrado ou sem acesso';
  }
  return r;
}

/**
 * Lista os anexos que o envio real incluiria, na mesma ordem:
 * PDF gerado (se habilitado), anexos fixos e anexos por linha.
 * @param {Object} cfg - { gerarArquivo, nomeArquivo, fixos: [], porLinha }
 */
function listarAnexosPreview(cfg, valores, mapeamento, avisos) {
  cfg = cfg || {};
  var lista = [];
  try {
    if (cfg.gerarArquivo !== false) {
      var nome = substituirVariaveis(cfg.nomeArquivo || 'Documento_<<linha>>', valores, mapeamento)
        .replace(/[\/\\:*?"<>|]/g, '_').trim();
      if (!nome) nome = 'Documento_linha_2';
      lista.push({ origem: 'pdf', nome: nome + '.pdf', tamanho: null, ok: true, erro: '',
                   nota: 'gerado no envio' });
    }
    (cfg.fixos || []).forEach(function(l) {
      l = (l || '').toString().trim();
      if (l) lista.push(descreverAnexoDrive(l, 'fixo'));
    });
    var porLinha = substituirVariaveis(cfg.porLinha || '', valores, mapeamento).toString();
    porLinha.split(',').forEach(function(l) {
      l = l.trim();
      if (l) lista.push(descreverAnexoDrive(l, 'linha'));
    });
  } catch (e) {
    if (avisos) avisos.push('Não foi possível listar os anexos: ' + e.message);
  }
  return lista;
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
    /\/folders\/([a-zA-Z0-9_-]{25,})/,    // /folders/ID
    /id=([a-zA-Z0-9_-]{25,})/,            // ?id=ID
    /\/file\/d\/([a-zA-Z0-9_-]{25,})/,    // /file/d/ID
    /open\?id=([a-zA-Z0-9_-]{25,})/       // open?id=ID
  ];

  for (var i = 0; i < padroes.length; i++) {
    var match = linkOuId.match(padroes[i]);
    if (match) return match[1];
  }

  // Última tentativa: retorna o valor original
  Logger.log('Não foi possível extrair ID de: ' + linkOuId);
  return linkOuId;
}

/**
 * Obtém o Blob de um arquivo do Drive preservando o formato original.
 * Para arquivos nativos do Google (Sheets, Docs, etc.), faz exportação
 * forçada no formato desejado via UrlFetchApp em vez de getBlob().
 * @param {DriveApp.File} arquivo - Objeto de arquivo do Drive.
 * @returns {Blob} Blob pronto para ser anexado ao e-mail.
 */
function obterBlobOriginal(arquivo) {
  var mimeType = arquivo.getMimeType();
  var nome     = arquivo.getName();
  var token    = ScriptApp.getOAuthToken();
  var id       = arquivo.getId();

  // Mapa: MIME type nativo do Google → URL de exportação + extensão + MIME destino
  var exportMap = {
    'application/vnd.google-apps.spreadsheet': {
      url:  'https://docs.google.com/spreadsheets/d/' + id + '/export?format=xlsx',
      ext:  '.xlsx',
      mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    },
    'application/vnd.google-apps.document': {
      url:  'https://docs.google.com/document/d/' + id + '/export?format=docx',
      ext:  '.docx',
      mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    },
    'application/vnd.google-apps.presentation': {
      url:  'https://docs.google.com/presentation/d/' + id + '/export/pptx',
      ext:  '.pptx',
      mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
    }
  };

  if (exportMap[mimeType]) {
    var cfg      = exportMap[mimeType];
    var response = UrlFetchApp.fetch(cfg.url, {
      headers: { Authorization: 'Bearer ' + token },
      muteHttpExceptions: true
    });
    if (response.getResponseCode() !== 200) {
      throw new Error('Falha ao exportar arquivo nativo do Google (código ' + response.getResponseCode() + '): ' + nome);
    }
    var nomeFinal = nome.endsWith(cfg.ext) ? nome : nome + cfg.ext;
    return response.getBlob().setName(nomeFinal).setContentType(cfg.mime);
  }

  // Arquivo já está no formato final (ex: .xlsx, .html, .pdf enviado via upload)
  // getBlob() preserva o MIME type original corretamente.
  return arquivo.getBlob();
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

  // Passagem única sobre as variáveis <<VARIAVEL>>. O valor inserido não é
  // reescaneado, então uma célula que contenha "<<X>>" não gera loop infinito.
  return texto.replace(/<<([^>]+)>>/g, function(varCompleta, nomeBruto) {
    return avaliarVariavel_(varCompleta, nomeBruto, valores, mapeamento).valor;
  });
}

// ─────────────────────────────────────────────
// 6.1 FUNÇÕES DE FORMATAÇÃO NAS VARIÁVEIS
//     <<MAIUSCULA(Coluna)>>, <<MINUSCULA(Coluna)>>, <<TITULO(Coluna)>>
// ─────────────────────────────────────────────

// Palavras que ficam em minúscula no nome próprio (exceto a primeira palavra)
var PARTICULAS_NOME_ = { de: 1, da: 1, do: 1, das: 1, dos: 1, e: 1 };

var FUNCOES_VARIAVEL_ = {
  MAIUSCULA: function(v) { return v.toUpperCase(); },
  MINUSCULA: function(v) { return v.toLowerCase(); },
  TITULO:    function(v) { return nomeProprio_(v); }
};

// Outros nomes aceitos para a mesma função (plural e equivalentes do Google Sheets)
var ALIAS_FUNCOES_ = {
  MAIUSCULAS: 'MAIUSCULA', UPPER: 'MAIUSCULA',
  MINUSCULAS: 'MINUSCULA', LOWER: 'MINUSCULA',
  NOMEPROPRIO: 'TITULO',   PROPER: 'TITULO'
};

function temChave_(obj, chave) {
  return Object.prototype.hasOwnProperty.call(obj, chave);
}

/**
 * Nome canônico da função (ignora acento e maiúscula/minúscula) ou null se não existir.
 * Ex.: "maiúscula", "MAIUSCULAS" e "upper" -> "MAIUSCULA".
 */
function nomeFuncaoVariavel_(bruto) {
  var marcas = new RegExp('[' + String.fromCharCode(0x300) + '-' + String.fromCharCode(0x36f) + ']', 'g');
  var n = String(bruto);
  if (typeof n.normalize === 'function') n = n.normalize('NFD').replace(marcas, '');
  n = n.toUpperCase();
  if (temChave_(ALIAS_FUNCOES_, n)) n = ALIAS_FUNCOES_[n];
  return temChave_(FUNCOES_VARIAVEL_, n) ? n : null;
}

/**
 * Nome próprio: primeira letra de cada palavra em maiúscula e o resto em minúscula;
 * de/da/do/das/dos/e ficam em minúscula (menos na primeira palavra). Trata hífen e
 * apóstrofo (Maria-Clara, D'Ávila), mantém II/III/IV em maiúscula e preserva espaços
 * e pontuação.
 */
function nomeProprio_(texto) {
  var primeira = true;
  // \p{L}\p{M}: qualquer letra (inclusive fora do Latin-1) e acentos combinados
  return String(texto).toLowerCase().replace(/[\p{L}\p{M}]+/gu, function(palavra) {
    var ehPrimeira = primeira;
    primeira = false;
    if (!ehPrimeira && temChave_(PARTICULAS_NOME_, palavra)) return palavra;
    if (palavra === 'ii' || palavra === 'iii' || palavra === 'iv') return palavra.toUpperCase();
    return palavra.charAt(0).toUpperCase() + palavra.substring(1);
  });
}

function valorDaColuna_(coluna, valores) {
  if (!temChave_(valores, coluna) || valores[coluna] === undefined) {
    return { valor: '', erro: 'coluna', detalhe: coluna };
  }
  var v = valores[coluna];
  return { valor: (v === null) ? '' : v.toString(), erro: null, detalhe: '' };
}

/**
 * Avalia o texto de dentro de <<...>>: uma coluna ou FUNCAO(expressão), com aninhamento.
 * A coluna com o nome exato sempre vence (colunas como "Valor (R$)" continuam funcionando).
 * @returns {{valor:string, erro:?string, detalhe:string}} erro: 'coluna' | 'funcao' | null
 */
function avaliarExpressao_(expr, valores, profundidade) {
  expr = String(expr).trim();
  if (temChave_(valores, expr) && valores[expr] !== undefined) return valorDaColuna_(expr, valores);

  var m = /^([A-Za-zÀ-ÿ_]+)\s*\(([\s\S]*)\)$/.exec(expr);
  if (m && (profundidade || 0) < 8) {
    var funcao = nomeFuncaoVariavel_(m[1]);
    if (!funcao) return { valor: '', erro: 'funcao', detalhe: m[1] };
    var interno = avaliarExpressao_(m[2], valores, (profundidade || 0) + 1);
    if (interno.erro) return { valor: '', erro: interno.erro, detalhe: interno.detalhe };
    return { valor: FUNCOES_VARIAVEL_[funcao](interno.valor), erro: null, detalhe: '' };
  }
  return { valor: '', erro: 'coluna', detalhe: expr };
}

/**
 * Valor de uma variável <<...>> encontrada no texto. O MAPEAMENTO explícito tem prioridade
 * (sem funções); senão avalia coluna ou função. Usada por e-mail, Docs e preview.
 */
function avaliarVariavel_(varCompleta, nomeBruto, valores, mapeamento) {
  if (mapeamento && mapeamento[varCompleta]) return valorDaColuna_(mapeamento[varCompleta], valores);
  return avaliarExpressao_(nomeBruto, valores, 0);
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

    // Substituição direta no corpo do documento
    substituirNoElemento(body, valores, mapeamento);
    if (header) substituirNoElemento(header, valores, mapeamento);
    if (footer) substituirNoElemento(footer, valores, mapeamento);

    doc.saveAndClose();

    // Converte para PDF e salva na pasta de destino
    var pdfBlob = DriveApp.getFileById(docId).getAs('application/pdf');
    pdfBlob.setName(nomeArquivo + '.pdf');

    var pdfFile = pasta.createFile(pdfBlob);
    var linkPdf = pdfFile.getUrl();

    return { blob: pdfBlob, link: linkPdf };

  } finally {
    try { DriveApp.getFileById(docId).setTrashed(true); } catch(e) {}
  }
}

/**
 * Substitui variáveis em um elemento do documento (body, header, footer).
 */
function substituirNoElemento(elemento, valores, mapeamento) {
  var textoCompleto = elemento.getText();
  var regex = /<<([^>]+)>>/g;
  var match;

  while ((match = regex.exec(textoCompleto)) !== null) {
    var varCompleta = match[0];
    // mesma regra do e-mail: coluna, MAPEAMENTO ou função (MAIUSCULA, MINUSCULA, TITULO)
    var valor = avaliarVariavel_(varCompleta, match[1], valores, mapeamento).valor;

    var escapado = varCompleta.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    elemento.replaceText(escapado, valor);
  }
}


// ─────────────────────────────────────────────
// 8. ENVIO DE E-MAIL
// ─────────────────────────────────────────────

/**
 * Normaliza uma string de e-mails separados por vírgula ou ponto-e-vírgula.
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
 * Envia e-mail com anexos.
 * @returns {Array} Lista de avisos sobre anexos que falharam (não bloqueia o envio).
 */
function enviarEmail(destinatarios, cc, bcc, assunto, corpo, pdfBlob, anexosFixosLinks, anexoPorLinhaLink, nomeRemetente) {
  var para = normalizarEmails(destinatarios);
  if (!para) throw new Error('Nenhum destinatário válido encontrado.');

  var anexos = pdfBlob ? [pdfBlob] : [];

  // Anexos fixos (iguais para todos os envios)
  var avisosAnexo = [];
  (anexosFixosLinks || []).forEach(function(link) {
    if (!link || link.trim() === '') return;
    try {
      var anexoId   = extrairIdDrive(link);
      var anexoFile = DriveApp.getFileById(anexoId);
      var blob = obterBlobOriginal(anexoFile);
      anexos.push(blob);
      Logger.log('Anexo fixo adicionado: ' + anexoFile.getName() + ' (' + blob.getContentType() + ')');
    } catch (e) {
      var msg = 'Anexo fixo não carregado (' + link.substring(0, 60) + '...): ' + e.message;
      Logger.log('Aviso: ' + msg);
      avisosAnexo.push('⚠️ ' + msg);
    }
  });

  // Anexos por linha — suporta múltiplos separados por vírgula (ex: <<Link_HTML>>, <<Link_XLSX>>)
  // obterBlobOriginal() garante que arquivos nativos do Google (Sheets, Docs) sejam
  // exportados no formato correto (.xlsx, .docx) em vez de retornar blob inválido.
  if (anexoPorLinhaLink && anexoPorLinhaLink.toString().trim() !== '') {
    var linksLinha = anexoPorLinhaLink.toString().split(',');
    linksLinha.forEach(function(linkLinha) {
      linkLinha = linkLinha.trim();
      if (!linkLinha) return;
      try {
        var anexoLinhaId   = extrairIdDrive(linkLinha);
        var anexoLinhaFile = DriveApp.getFileById(anexoLinhaId);
        var blob = obterBlobOriginal(anexoLinhaFile);
        anexos.push(blob);
        Logger.log('Anexo por linha adicionado: ' + anexoLinhaFile.getName() + ' (' + blob.getContentType() + ')');
      } catch (e) {
        var msgLinha = 'Anexo por linha não carregado (' + linkLinha.substring(0, 60) + '...): ' + e.message;
        Logger.log('Aviso: ' + msgLinha);
        avisosAnexo.push('⚠️ ' + msgLinha);
      }
    });
  }

  var nomeFinal = (nomeRemetente || '').trim();
  if (!nomeFinal) {
    try {
      var perfil = ContactsApp.getContact(Session.getActiveUser().getEmail());
      nomeFinal = perfil ? perfil.getFullName() : '';
    } catch(e) {}
  }
  if (!nomeFinal) {
    nomeFinal = Session.getActiveUser().getEmail().split('@')[0].replace(/[._]/g, ' ');
  }

  var opcoes = {
    htmlBody: corpo,
    attachments: anexos,
    name: nomeFinal
  };

  var ccNorm  = normalizarEmails(cc);
  var bccNorm = normalizarEmails(bcc);
  if (ccNorm)  opcoes.cc  = ccNorm;
  if (bccNorm) opcoes.bcc = bccNorm;

  GmailApp.sendEmail(para, assunto, '', opcoes);

  Logger.log('E-mail enviado por: ' + nomeFinal + ' <' + Session.getActiveUser().getEmail() + '>'
    + ' → Para: ' + para
    + (ccNorm  ? ' | CC: '  + ccNorm  : '')
    + (bccNorm ? ' | CCO: ' + bccNorm : ''));

  return avisosAnexo;
}



// ─────────────────────────────────────────────
// 9. PROCESSAMENTO PRINCIPAL
// ─────────────────────────────────────────────

// Constantes centralizadas
var TEMPO_MAXIMO_EXECUCAO = 4.5 * 60 * 1000; // 4.5 min — margem segura antes do timeout de 6 min
var PAUSA_ENTRE_EMAILS = 5500;
var MAX_EMAILS_POR_LOTE = 15000;
var TEMPO_ENTRE_REEXECUCOES = 2 * 60 * 1000; // 2 min de pausa — garante que o timeout anterior expirou
var LIMITE_LOGS = 120;

// Motivos de parada que indicam encerramento definitivo (não reagendar)
var PARADAS_DEFINITIVAS = ['coluna_a_vazia', 'limite_atingido', 'parada_solicitada', 'sem_pendencias', 'erro_fatal'];

/**
 * Processa linhas pendentes.
 */
function processarLinhas(apenasUma) {
  definirEstadoExecucao(true);
  limparSolicitacaoParada();
  var inicioExecucao = Date.now();
  var config = carregarConfiguracoes();
  var resultado = { enviados: 0, erros: 0, mensagens: [] };

  try {
    var somenteEmail = config.gerarArquivo === false;

    var errosConfig = [];
    if (!somenteEmail && !config.templateId) errosConfig.push('ID do Template não configurado.');
    if (!somenteEmail && !config.pastaId) errosConfig.push('ID da Pasta de Destino não configurada.');
    if (!config.nomeAba) errosConfig.push('Nome da Aba de Dados não configurado.');
    if (!config.destinatarios) errosConfig.push('Campo de Destinatários não configurado.');
    if (!config.assunto) errosConfig.push('Assunto do e-mail não configurado.');

    if (errosConfig.length > 0) {
      throw new Error('Configuração incompleta:\n• ' + errosConfig.join('\n• '));
    }

    var templateId = extrairIdDrive(config.templateId);
    var pastaId = extrairIdDrive(config.pastaId);
    var limite = parseInt(config.limite) || 100;
    // O limite agora é definido puramente pelo usuário no Sidebar.
    // O script ainda parará sozinho se atingir 4.5 minutos de execução.

    var nomeArquivoPadrao = config.nomeArquivo || 'Documento_<<linha>>';
    var destinatariosPadrao = config.destinatarios;
    var nomeRemetentePadrao = config.nomeRemetente || '';
    var ccPadrao  = config.cc  || '';
    var bccPadrao = config.bcc || '';
    var assuntoPadrao = config.assunto;
    var corpoPadrao = (config.corpoEmail || '') +
      (config.assinaturaEmail ? '<br><br>' + config.assinaturaEmail : '');

    var anexosFixosLinks = [
      config.anexoFixo1 || '',
      config.anexoFixo2 || '',
      config.anexoFixo3 || ''
    ].filter(function(l) { return l.trim() !== ''; });

    var anexoPorLinhaPadrao = config.anexoPorLinha || '';

    var dados = lerDadosPlanilha(config.nomeAba);
    var mapeamento = carregarMapeamento();
    var props = PropertiesService.getScriptProperties();
    var processadosSessao = apenasUma ? 0 : parseInt(props.getProperty('AUTOC_PROCESSADOS_SESSAO') || '0', 10);
    var limiteRestante = Math.max(0, limite - processadosSessao);

    var enviadosAntes = contarLinhasEnviadas(dados);
    var pendentesAntes = contarLinhasPendentes(dados);
    // capacidadeLote controla quantos processar neste lote (baseado no tempo disponível e limite restante na sessão)
    var capacidadeLote = apenasUma ? 1 : Math.min(limiteRestante, calcularCapacidadeDoLote(limite, inicioExecucao));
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
    var motivoParada = "";

    for (var i = 1; i < dados.linhas.length; i++) {
      var linha = dados.linhas[i];

      // ── 1) Regra de parada: coluna A vazia — encerra loop imediatamente ──
      if (linha[0] === '' || linha[0] === null || linha[0] === undefined) {
        resultado.mensagens.push('🛑 Coluna A vazia na linha ' + (i + 1) + '. Processamento encerrado.');
        motivoParada = 'coluna_a_vazia';
        break;
      }

      // ── 2) Skip em memória (rápido, sem I/O): já enviado, erro anterior ou linha vazia ──
      //    Só incrementa 'processados' quando um e-mail for realmente enviado (linha ~718).
      var statusEnviado = linha[dados.indiceEnviado] ? linha[dados.indiceEnviado].toString() : '';
      if (statusEnviado.toUpperCase() === 'SIM') continue;
      if (statusEnviado.toUpperCase().indexOf('ERRO') === 0) continue; // pula erros anteriores sem retentar
      var linhaVazia = linha.slice(0, dados.cabecalhos.length - 1).every(function(v) { return v === '' || v === null || v === undefined; });
      if (linhaVazia) continue;

      // ── 3) Verificações de parada (limite, tempo, PropertiesService) ──
      //    Só chegamos aqui se a linha precisa ser processada.
      if ((processadosSessao + processados) >= limite) {
        resultado.mensagens.push('Limite de ' + limite + ' envios na sessão atingido.');
        motivoParada = 'limite_atingido';
        break;
      }
      if (processados >= capacidadeLote) {
        resultado.mensagens.push('Capacidade segura do lote atingida.');
        motivoParada = 'tempo_atingido';
        break;
      }
      if (Date.now() - inicioExecucao >= TEMPO_MAXIMO_EXECUCAO) {
        resultado.mensagens.push('Tempo seguro de execução atingido.');
        motivoParada = 'tempo_atingido';
        break;
      }
      if (devePararExecucao()) {
        resultado.mensagens.push('⏹️ Execução interrompida por solicitação do usuário.');
        motivoParada = 'parada_solicitada';
        registrarLogRealtime({
          status: 'Parada solicitada pelo usuário',
          enviados: enviadosAcumulados,
          restantes: pendentesAcumuladas,
          progresso: calcularProgresso(enviadosAcumulados, dados.linhas.length - 1),
          finalizado: true,
          tempoDecorridoMs: Date.now() - inicioExecucao
        });
        break;
      }

      var numLinha = i + 1;
      Logger.log('Processando linha ' + numLinha + '...');
      var destinatarioLog = '';

      try {
        var valores = construirMapaValores(dados.cabecalhos, linha);
        valores['linha'] = numLinha;

        var nomeArquivo   = substituirVariaveis(nomeArquivoPadrao, valores, mapeamento);
        var destinatarios = substituirVariaveis(destinatariosPadrao, valores, mapeamento);
        destinatarioLog = destinatarios;
        var nomeRemetente = substituirVariaveis(nomeRemetentePadrao, valores, mapeamento);
        var cc            = substituirVariaveis(ccPadrao,  valores, mapeamento);
        var bcc           = substituirVariaveis(bccPadrao, valores, mapeamento);
        var assunto       = substituirVariaveis(assuntoPadrao, valores, mapeamento);
        var corpo         = substituirVariaveis(corpoPadrao, valores, mapeamento);
        var anexoPorLinha = substituirVariaveis(anexoPorLinhaPadrao, valores, mapeamento);

        var pdfResultado = null;
        if (!somenteEmail) {
          nomeArquivo = nomeArquivo.replace(/[\/\\:*?"<>|]/g, '_').trim();
          if (!nomeArquivo) nomeArquivo = 'Documento_linha_' + numLinha;
          pdfResultado = gerarDocumento(templateId, pastaId, nomeArquivo, valores, mapeamento);
        }

        var avisosAnexo = enviarEmail(destinatarios, cc, bcc, assunto, corpo, pdfResultado ? pdfResultado.blob : null, anexosFixosLinks, anexoPorLinha, nomeRemetente);

        var dataHoraEnvio = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');
        dados.sheet.getRange(i + 1, dados.indiceEnviado  + 1).setValue('SIM');
        dados.sheet.getRange(i + 1, dados.indiceData     + 1).setValue(dataHoraEnvio);
        if (pdfResultado) {
          dados.sheet.getRange(i + 1, dados.indiceLinkPdf + 1).setValue(pdfResultado.link);
        }

        resultado.enviados++;
        processados++;
        if (!apenasUma) {
          props.setProperty('AUTOC_PROCESSADOS_SESSAO', (processadosSessao + processados).toString());
        }
        enviadosAcumulados++;
        pendentesAcumuladas = Math.max(0, pendentesAcumuladas - 1);

        resultado.mensagens.push('✅ Linha ' + numLinha + ': Enviado para ' + destinatarios);

        // Adiciona avisos de anexo que falharam ao log do painel
        (avisosAnexo || []).forEach(function(av) { resultado.mensagens.push(av); });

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

        // Pausa aleatória de 3 a 8 segundos
        if (!apenasUma) {
          var tempo = Math.floor(Math.random() * 5000) + 3000;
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

        try {
          dados.sheet.getRange(i + 1, dados.indiceEnviado + 1).setValue('ERRO: ' + e.message.substring(0, 100));
        } catch(e2) {}
      }

      if (apenasUma) break;
    }

    if (resultado.enviados === 0 && resultado.erros === 0) {
      resultado.mensagens.push('ℹ️ Nenhuma linha pendente encontrada.');
    }

    Logger.log('Processamento concluído. Enviados: ' + resultado.enviados + ', Erros: ' + resultado.erros);

    var haPendencias = aindaExistemLinhasPendentes(config.nomeAba);

    // ── Decisão: reagendar via trigger ou encerrar definitivamente ──
    var triggerCriado = false;

    if (apenasUma) {
      // Modo teste: sempre encerrar, nunca reagendar
      encerrarProcessosETriggers();
      resultado.mensagens.push(haPendencias
        ? '🧪 Teste concluído. Ainda há linhas pendentes.'
        : '🧪 Teste concluído. Nenhuma pendência restante.');

    } else if (motivoParada === 'tempo_atingido' && haPendencias) {
      // Pausou por tempo — ainda há dados → criar trigger para continuar
      agendarProximaExecucao();
      triggerCriado = true;
      resultado.mensagens.push('⏱️ Tempo limite atingido. Processamento pausado e será retomado automaticamente em ~1 minuto.');

    } else if (PARADAS_DEFINITIVAS.indexOf(motivoParada) !== -1 || !haPendencias) {
      // Parada definitiva: limpar TUDO (triggers, flags, estado)
      encerrarProcessosETriggers();
      if (!haPendencias) {
        resultado.mensagens.push('🏁 Processamento finalizado. Todas as linhas foram processadas.');
      } else if (motivoParada === 'coluna_a_vazia') {
        resultado.mensagens.push('🛑 Encerrado: linha em branco encontrada na coluna A.');
      } else if (motivoParada === 'limite_atingido') {
        resultado.mensagens.push('🔢 Encerrado: limite de envios atingido.');
      } else if (motivoParada === 'parada_solicitada') {
        resultado.mensagens.push('⏹️ Encerrado: parada solicitada pelo usuário.');
      }

    } else {
      // Fallback: nenhuma pendência ou situação não mapeada → encerrar
      encerrarProcessosETriggers();
      resultado.mensagens.push('🏁 Processamento finalizado.');
    }

    registrarLogRealtime({
      status: triggerCriado ? 'Aguardando trigger de continuação (~1 min)' : 'Processamento encerrado',
      enviados: contarLinhasEnviadas(dados),
      restantes: contarLinhasPendentes(dados),
      erros: resultado.erros,
      progresso: calcularProgresso(contarLinhasEnviadas(dados), dados.linhas.length - 1),
      triggerCriado: triggerCriado,
      finalizado: !triggerCriado, // só marca finalizado quando NÃO há trigger agendado
      motivoParada: motivoParada || '',
      tempoDecorridoMs: Date.now() - inicioExecucao
    });

    resultado.triggerCriado = triggerCriado;
    return resultado;

  } finally {
    // O finally apenas garante que AUTOC_EXECUTANDO seja desmarcado.
    // NÃO chama encerrarProcessosETriggers() para não deletar trigger recém-criado.
    definirEstadoExecucao(false);
  }
}

/**
 * Executa processamento completo.
 */
function executarProcessamento() {
  iniciarNovaSessao();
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
 * Testa com uma linha.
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
 * Chamada pelo sidebar.
 */
function executarDoSidebar(apenasUma) {
  try {
    if (!apenasUma) iniciarNovaSessao();
    return processarLinhas(apenasUma === true);
  } catch (e) {
    return { enviados: 0, erros: 1, mensagens: ['❌ ' + e.message] };
  }
}

/**
 * Calcula capacidade segura do lote.
 */
function calcularCapacidadeDoLote(limiteConfigurado, inicioExecucao) {
  var restanteMs = TEMPO_MAXIMO_EXECUCAO - (Date.now() - inicioExecucao);
  var capacidadePorTempo = Math.max(1, Math.floor(restanteMs / Math.max(PAUSA_ENTRE_EMAILS, 1)));
  return Math.max(1, Math.min(limiteConfigurado || MAX_EMAILS_POR_LOTE, capacidadePorTempo));
}

/**
 * Agenda próxima execução automática — SOMENTE se ainda houver linhas pendentes.
 * Sempre remove triggers antigos antes de criar um novo (evita acúmulo).
 */
function agendarProximaExecucao() {
  removerTriggersExistentes();
  var config = carregarConfiguracoes();
  if (config.nomeAba && !aindaExistemLinhasPendentes(config.nomeAba)) {
    // Sem pendências: não cria trigger, encerra tudo
    Logger.log('agendarProximaExecucao: sem pendências, trigger não criado.');
    encerrarProcessosETriggers();
    return;
  }
  ScriptApp.newTrigger('executarProcessamentoAutomatico')
    .timeBased()
    .after(TEMPO_ENTRE_REEXECUCOES)
    .create();
  Logger.log('Trigger de continuação criado. Será executado em ~1 minuto.');
  registrarLogRealtime({ status: 'Trigger de continuação criado — retomada em ~1 min', triggerCriado: true });
}

/**
 * Remove triggers antigos.
 */
function removerTriggersExistentes() {
  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'executarProcessamentoAutomatico') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
}

/**
 * Verifica pendências.
 */
function aindaExistemLinhasPendentes(nomeAba) {
  var dados = lerDadosPlanilha(nomeAba);
  return contarLinhasPendentes(dados) > 0;
}

/**
 * Handler de trigger automático.
 */
function executarProcessamentoAutomatico() {
  processarLinhas(false);
}

/**
 * Logs realtime persistentes.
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

/**
 * Retorna estado de execução E logs em UMA única chamada.
 * Reduz o número de execuções registradas no console do Apps Script à metade.
 * @returns {{ rodando: boolean, triggerPendente: boolean, logs: Array }}
 */
function obterDadosStatus() {
  var props = PropertiesService.getScriptProperties();
  var rodando = props.getProperty('AUTOC_EXECUTANDO') === '1';
  var logs    = JSON.parse(props.getProperty('AUTOC_LOGS') || '[]');

  // Verifica se existe trigger de continuação agendado
  var triggers = ScriptApp.getProjectTriggers();
  var triggerPendente = false;
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'executarProcessamentoAutomatico') {
      triggerPendente = true;
      break;
    }
  }

  return { rodando: rodando, triggerPendente: triggerPendente, logs: logs };
}

/**
 * Encerramento definitivo: remove triggers, limpa flags e estado de execução.
 * Chamado SOMENTE em paradas definitivas (coluna vazia, limite, parada manual, fim dos dados).
 * NÃO é chamado no finally de processarLinhas quando um trigger de continuação foi criado.
 */
function encerrarProcessosETriggers() {
  try { removerTriggersExistentes(); }   catch (e) { Logger.log('encerrar: erro ao remover triggers: ' + e.message); }
  try { limparSolicitacaoParada(); }      catch (e) { Logger.log('encerrar: erro ao limpar parada: '   + e.message); }
  try { definirEstadoExecucao(false); }  catch (e) { Logger.log('encerrar: erro ao definir estado: '  + e.message); }
  try { PropertiesService.getScriptProperties().deleteProperty('AUTOC_PROCESSADOS_SESSAO'); } catch (e) {}
  Logger.log('Todos os processos encerrados (triggers + flags limpos).');
}

/**
 * Estado de execução para a UI.
 */
function definirEstadoExecucao(rodando) {
  PropertiesService.getScriptProperties().setProperty('AUTOC_EXECUTANDO', rodando ? '1' : '0');
}

function obterEstadoExecucao() {
  return PropertiesService.getScriptProperties().getProperty('AUTOC_EXECUTANDO') === '1';
}

function solicitarParadaExecucao() {
  PropertiesService.getScriptProperties().setProperty('AUTOC_PARAR', '1');
  // Registra a SOLICITAÇÃO, mas NÃO marca finalizado:true ainda.
  // O processarLinhas irá registrar finalizado:true quando a parada for efetivada.
  registrarLogRealtime({ status: 'Parada solicitada via painel — aguardando confirmação...' });
  return 'OK';
}

function devePararExecucao() {
  return PropertiesService.getScriptProperties().getProperty('AUTOC_PARAR') === '1';
}

function limparSolicitacaoParada() {
  PropertiesService.getScriptProperties().deleteProperty('AUTOC_PARAR');
}

function iniciarNovaSessao() {
  PropertiesService.getScriptProperties().deleteProperty('AUTOC_PROCESSADOS_SESSAO');
}


function contarLinhasEnviadas(dados) {
  var total = 0;
  for (var i = 1; i < dados.linhas.length; i++) {
    if (dados.linhas[i][0] === '' || dados.linhas[i][0] === null || dados.linhas[i][0] === undefined) break;
    var status = dados.linhas[i][dados.indiceEnviado];
    if (status && status.toString().toUpperCase() === 'SIM') total++;
  }
  return total;
}

function contarLinhasPendentes(dados) {
  var total = 0;
  for (var i = 1; i < dados.linhas.length; i++) {
    if (dados.linhas[i][0] === '' || dados.linhas[i][0] === null || dados.linhas[i][0] === undefined) break;
    var linha = dados.linhas[i];
    var statusStr = linha[dados.indiceEnviado] ? linha[dados.indiceEnviado].toString().toUpperCase() : '';
    var linhaVazia = linha.slice(0, dados.cabecalhos.length - 1).every(function(v) { return v === '' || v === null || v === undefined; });
    // Pendente = não vazia, não enviada (SIM) e não com erro anterior (ERRO...)
    if (!linhaVazia && statusStr !== 'SIM' && statusStr.indexOf('ERRO') !== 0) total++;
  }
  return total;
}

function calcularProgresso(enviados, total) {
  if (!total || total <= 0) return 0;
  return Math.min(100, Math.round((enviados / total) * 100));
}
