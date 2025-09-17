/**
 * =================================================================================================
 * MODULE_UTILS - PARTE 1/3: FOUNDATION
 * Funções utilitárias fundamentais e sistema de logging
 * Versão: 5.0-Foundation (F1.2 — Timers OFF)
 * =================================================================================================
 */

var Module_UTILS = (function () {
  // -----------------------------------------------------------------------------------------------
  // Bootstrap de objetos globais (permite anexar props antes do return final)
  // -----------------------------------------------------------------------------------------------
  Module_UTILS = (typeof Module_UTILS === 'object' && Module_UTILS) || {};
  var Utils = (typeof Utils === 'object' && Utils) || {};

  // ===============================
  // CONSTANTES E CONFIGURAÇÕES
  // ===============================
  const CACHE_TIMEOUT_SHEETS = 5 * 60 * 1000; // 5 minutos
  const PREFIXO_LOG = '[UTILS]';

  // ===============================
  // SISTEMA DE CACHE PARA SHEETS
  // ===============================
  var _sheetsCache = {};

  /**
   * Obtém uma sheet com cache automático
   */
  function getCachedSheet(sheetName) {
    const agora = new Date().getTime();

    if (
      _sheetsCache[sheetName] &&
      agora - _sheetsCache[sheetName].timestamp < CACHE_TIMEOUT_SHEETS
    ) {
      return _sheetsCache[sheetName].sheet;
    }

    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sheet = ss.getSheetByName(sheetName);
      if (sheet) {
        _sheetsCache[sheetName] = {
          sheet: sheet,
          timestamp: agora,
        };
      }
      return sheet;
    } catch (error) {
      console.error(`${PREFIXO_LOG} Erro ao obter sheet '${sheetName}': ${error.message}`);
      return null;
    }
  }

  /**
   * Limpa o cache de sheets
   */
  function limparCacheSheets() {
    _sheetsCache = {};
    console.log(`${PREFIXO_LOG} Cache de sheets limpo`);
  }

  // ===============================
  // SISTEMA DE LOG
  // ===============================
  var Logger = (function () {
    var nivel = 'INFO';

    function setNivel(n) {
      nivel = n || 'INFO';
    }

    function info(msg) {
      console.log(`${PREFIXO_LOG} ℹ️ ${msg}`);
    }

    function warn(msg) {
      console.warn(`${PREFIXO_LOG} ⚠️ ${msg}`);
    }

    function error(msg) {
      console.error(`${PREFIXO_LOG} ❌ ${msg}`);
    }

    function success(msg) {
      console.log(`${PREFIXO_LOG} ✅ ${msg}`);
    }

    return {
      setNivel: setNivel,
      info: info,
      warn: warn,
      error: error,
      success: success,
    };
  })();

  // Instância de log do módulo
  var _log = Logger;

  // ===============================
  // TIPAGEM E VALIDAÇÕES
  // ===============================
  function _isObject(v) {
    return v !== null && typeof v === 'object' && !Array.isArray(v);
  }

  function _isString(v) {
    return typeof v === 'string' || v instanceof String;
  }

  function _isNumber(v) {
    return typeof v === 'number' && !isNaN(v);
  }

  function _isFunction(v) {
    return typeof v === 'function';
  }

  function _isRange(v) {
    try {
      return v && _isFunction(v.getA1Notation);
    } catch (e) {
      return false;
    }
  }

  function _validarRange(range) {
    if (!_isRange(range)) {
      _log.error('Range inválido ou indefinido');
      return false;
    }
    return true;
  }

  // ===============================
  // CONVERSÕES DE COLUNAS
  // ===============================

  /**
   * Converte letra da coluna para índice numérico
   */
  function letraParaIndice(entrada) {
    if (typeof entrada === 'number') return entrada;
    if (!entrada || typeof entrada !== 'string') return 1;
    var s = entrada.toUpperCase().trim();
    var sum = 0;
    for (var i = 0; i < s.length; i++) {
      sum = sum * 26 + (s.charCodeAt(i) - 64);
    }
    return sum;
  }

  /**
   * Converte índice numérico para letra da coluna
   */
  function indiceParaLetra(num) {
    if (!_isNumber(num) || num < 1) return 'A';
    var s = '';
    while (num > 0) {
      var mod = (num - 1) % 26;
      s = String.fromCharCode(65 + mod) + s;
      num = Math.floor((num - mod) / 26);
    }
    return s;
  }

  // ===============================
  // A1 Notation Helpers
  // ===============================
  function rangeToA1(sheet, row, col, numRows, numCols) {
    var a = indiceParaLetra(col) + row;
    var b = indiceParaLetra(col + (numCols - 1)) + (row + (numRows - 1));
    return sheet.getName() + '!' + a + ':' + b;
  }

  // ===============================
  // LEITURA E ESCRITA SEGURAS
  // ===============================
  function safeGetValues(range) {
    if (!_validarRange(range)) return [];
    try {
      return range.getValues();
    } catch (e) {
      _log.error('safeGetValues falhou: ' + e.message);
      return [];
    }
  }

  function safeSetValues(range, values) {
    if (!_validarRange(range)) return { success: false, error: 'range_invalido' };
    try {
      range.setValues(values);
      return { success: true };
    } catch (e) {
      _log.error('safeSetValues falhou: ' + e.message);
      return { success: false, error: e.message };
    }
  }

  function safeSetValue(range, value) {
    if (!_validarRange(range)) return { success: false, error: 'range_invalido' };
    try {
      range.setValue(value);
      return { success: true };
    } catch (e) {
      _log.error('safeSetValue falhou: ' + e.message);
      return { success: false, error: e.message };
    }
  }

  function safeClearContent(range) {
    if (!_validarRange(range)) return { success: false, error: 'range_invalido' };
    try {
      range.clearContent();
      return { success: true };
    } catch (e) {
      _log.error('safeClearContent falhou: ' + e.message);
      return { success: false, error: e.message };
    }
  }

  // ===============================
  // HELPERS DE NORMALIZAÇÃO/FORMATAÇÃO
  // ===============================
  function removerMascara(texto) {
    if (texto == null) return '';
    return String(texto).replace(/[.\-\/()\s]/g, '');
  }

  function formatarTelefone(telefone) {
    var t = removerMascara(telefone);
    if (t.length === 10) return `(${t.slice(0, 2)}) ${t.slice(2, 6)}-${t.slice(6)}`;
    if (t.length === 11) return `(${t.slice(0, 2)}) ${t.slice(2, 7)}-${t.slice(7)}`;
    return telefone;
  }

  function formatarCEP(cep) {
    var c = removerMascara(cep);
    if (c.length === 8) return `${c.slice(0, 5)}-${c.slice(5)}`;
    return cep;
  }

  function parseDataBR(str) {
    try {
      if (!str) return null;
      var p = String(str).split('/');
      if (p.length !== 3) return null;
      var d = Number(p[0]),
        m = Number(p[1]) - 1,
        y = Number(p[2]);
      var dt = new Date(y, m, d);
      return isNaN(dt.getTime()) ? null : dt;
    } catch (e) {
      return null;
    }
  }

  function normalizarParaBuscaNumerica(valor) {
    if (valor == null) return '';
    return String(valor).replace(/[^\d]/g, '');
  }
  // ===============================
  // FORMATAÇÃO E ESTADOS VISUAIS (sem temporização)
  // ===============================
var ESTADOS_VISUAIS = {
  // Estados existentes
  sucesso:   { bg: '#E6F4EA', font: '#188038', bold: true },
  alerta:    { bg: '#FEF7E0', font: '#B26A00', bold: true },
  erro:      { bg: '#FDE7E9', font: '#D93025', bold: true },
  info:      { bg: '#E8F0FE', font: '#1A73E8', bold: false },
  destacado: { bg: '#FFF3E0', font: '#5F6368', bold: true },
  neutro:    { bg: null, font: null, bold: false },

  // ✅ NOVOS ESTADOS ADICIONADOS (baseados na sua lista)

  // -- Estados de Progresso (usarão o estilo 'info') --
  em_fila_para_confeccao: { bg: '#E8F0FE', font: '#1A73E8', bold: false },
  internalizado:          { bg: '#E8F0FE', font: '#1A73E8', bold: false },
  analise:                { bg: '#E8F0FE', font: '#1A73E8', bold: false },
  pre_contratacao:        { bg: '#E8F0FE', font: '#1A73E8', bold: false },

  // -- Estados de Pendência (usarão o estilo 'alerta') --
  pendencia_confeccao:    { bg: '#FEF7E0', font: '#B26A00', bold: true },
  pendencia_assinatura:   { bg: '#FEF7E0', font: '#B26A00', bold: true },
  diligencia_analise:     { bg: '#FEF7E0', font: '#B26A00', bold: true },

  // -- Estados de Sucesso/Finalização (usarão o estilo 'sucesso') --
  contratado:             { bg: '#E6F4EA', font: '#188038', bold: true },
  liberacao:              { bg: '#E6F4EA', font: '#188038', bold: true },
  comprovacao:            { bg: '#E6F4EA', font: '#188038', bold: true },

  // -- Estado de Falha (usará o estilo 'erro') --
  indeferido:             { bg: '#FDE7E9', font: '#D93025', bold: true },
};

  // Metadados de formatação aplicada (sem timers)
  var _formatacaoMetadata = {}; // chave: A1 -> { estado, ts }
  var _contadorMetadata = 0;

  function _chaveRange(range) {
    try {
      return range.getA1Notation();
    } catch (e) {
      return 'UNKNOWN';
    }
  }

  function _obterMetadata(range) {
    var k = _chaveRange(range);
    return _formatacaoMetadata[k] || null;
  }

  function _registrarMetadata(range, estado) {
    var k = _chaveRange(range);
    _formatacaoMetadata[k] = { estado: estado, ts: Date.now() };
    _contadorMetadata++;
  }

  function _removerMetadata(range) {
    var k = _chaveRange(range);
    if (_formatacaoMetadata[k]) {
      delete _formatacaoMetadata[k];
      _contadorMetadata--;
    }
  }

  function _validarEstado(estado) {
    return !!ESTADOS_VISUAIS[estado];
  }

  function _gerarChaveUnica(range) {
    try {
      var sh = range.getSheet();
      return sh.getName() + '!' + range.getA1Notation();
    } catch (e) {
      return 'UNKNOWN!RANGE';
    }
  }

  // ===============================
  // APLICAÇÃO DE ESTADO VISUAL (SEM TEMPORIZAÇÃO)
  // ===============================
  function aplicarEstadoVisual(range, estado, opts) {
    if (!_validarRange(range)) return { success: false, error: 'range_invalido' };
    if (!_validarEstado(estado)) estado = 'neutro';
    var cfg = ESTADOS_VISUAIS[estado];

    try {
      // null ⇒ limpa para o padrão da planilha
      if (cfg.bg === null)  range.setBackground(null);  else range.setBackground(cfg.bg);
      if (cfg.font === null) range.setFontColor(null);  else range.setFontColor(cfg.font);
      range.setFontWeight(cfg.bold ? 'bold' : 'normal');
      _registrarMetadata(range, estado);
      if (opts && opts.mensagem) {
        _log.info('Estado aplicado: ' + estado + ' — ' + opts.mensagem);
      }
      return { success: true, data: { estado } };
    } catch (e) {
      _log.error('aplicarEstadoVisual falhou: ' + e.message);
      return { success: false, error: e.message };
    }
  }

  function limparFormatacaoSistema(range) {
    if (!_validarRange(range)) return { success: false, error: 'range_invalido' };
    try {
      range.setBackground(null).setFontColor(null).setFontWeight('normal');
      _removerMetadata(range);
      return { success: true };
    } catch (e) {
      _log.error('limparFormatacaoSistema falhou: ' + e.message);
      return { success: false, error: e.message };
    }
  }

  function restaurarEstadoOriginal(range) {
    if (!_validarRange(range)) return { success: false, error: 'range_invalido' };
    try {
      var meta = _obterMetadata(range);
      if (meta && meta.estado) {
        return aplicarEstadoVisual(range, meta.estado);
      }
      return { success: true, data: { restaurado: false } };
    } catch (e) {
      _log.error('restaurarEstadoOriginal falhou: ' + e.message);
      return { success: false, error: e.message };
    }
  }

  function aplicarEstadoMultiplo(ranges, estado) {
    if (!Array.isArray(ranges) || ranges.length === 0) {
      return { success: false, error: 'ranges_invalidos' };
    }
    var ok = 0,
      falhas = 0;
    ranges.forEach(function (r) {
      var rOk = aplicarEstadoVisual(r, estado);
      if (rOk && rOk.success) ok++;
      else falhas++;
    });
    return { success: falhas === 0, data: { ok, falhas } };
  }

  function limparFormatacaoMultipla(ranges) {
    if (!Array.isArray(ranges) || ranges.length === 0) {
      return { success: false, error: 'ranges_invalidos' };
    }
    var ok = 0,
      falhas = 0;
    ranges.forEach(function (r) {
      var rOk = limparFormatacaoSistema(r);
      if (rOk && rOk.success) ok++;
      else falhas++;
    });
    return { success: falhas === 0, data: { ok, falhas } };
  }

  // ===============================
  // DEBUG E DIAGNÓSTICOS DE FORMATAÇÃO
  // ===============================
  function listarFormatacaoAtiva() {
    try {
      var lista = [];
      for (var chave in _formatacaoMetadata) {
        var meta = _formatacaoMetadata[chave];
        lista.push({ a1: chave, estado: meta.estado, ts: meta.ts });
      }
      return lista;
    } catch (e) {
      _log.error('listarFormatacaoAtiva falhou: ' + e.message);
      return [];
    }
  }

  function obterEstatisticasFormatacao() {
    try {
      var stats = {
        formatacaoAtiva: Object.keys(_formatacaoMetadata).length,
        timersAtivos: 0, // F1.2 — timers OFF no UTILS
        contadorTotal: _contadorMetadata,
        maisAntiga: null,
        maisRecente: null,
      };

      var tss = Object.keys(_formatacaoMetadata).map(function (k) {
        return _formatacaoMetadata[k].ts;
      });
      if (tss.length > 0) {
        stats.maisAntiga = Math.min.apply(null, tss);
        stats.maisRecente = Math.max.apply(null, tss);
      }
      return stats;
    } catch (e) {
      _log.error('obterEstatisticasFormatacao falhou: ' + e.message);
      return { formatacaoAtiva: 0, timersAtivos: 0, contadorTotal: 0 };
    }
  }

  // ===============================
  // NO-OP (compat F1.1) e LOCK de UI no pipeline
  // ===============================
  function cancelarLimpezaAutomatica(/* range */) {
    return { sucesso: true };
  }

  try {
    // Flag apenas informativa – nada de timers/UI aqui
    Module_UTILS.__LOCK_UI_IN_PIPELINE = true;
  } catch (e) {}

  // ===============================
  // EXPORTS — Parte 1/2 (Foundation + Visual sem timers)
  // ===============================
  Module_UTILS._log = _log;
  Module_UTILS._validarRange = _validarRange;
  Module_UTILS._isRange = _isRange;
  Module_UTILS._gerarChaveUnica = _gerarChaveUnica;

  Module_UTILS.getCachedSheet = getCachedSheet;
  Module_UTILS.limparCacheSheets = limparCacheSheets;

  Module_UTILS.letraParaIndice = letraParaIndice;
  Module_UTILS.indiceParaLetra = indiceParaLetra;
  Module_UTILS.rangeToA1 = rangeToA1;

  Module_UTILS.removerMascara = removerMascara;
  Module_UTILS.formatarTelefone = formatarTelefone;
  Module_UTILS.formatarCEP = formatarCEP;
  Module_UTILS.parseDataBR = parseDataBR;
  Module_UTILS.normalizarParaBuscaNumerica = normalizarParaBuscaNumerica;

  Module_UTILS.safeGetValues = safeGetValues;
  Module_UTILS.safeSetValues = safeSetValues;
  Module_UTILS.safeSetValue = safeSetValue;
  Module_UTILS.safeClearContent = safeClearContent;

  Module_UTILS.aplicarEstadoVisual = aplicarEstadoVisual;
  Module_UTILS.limparFormatacaoSistema = limparFormatacaoSistema;
  Module_UTILS.restaurarEstadoOriginal = restaurarEstadoOriginal;
  Module_UTILS.aplicarEstadoMultiplo = aplicarEstadoMultiplo;
  Module_UTILS.limparFormatacaoMultipla = limparFormatacaoMultipla;
  Module_UTILS.cancelarLimpezaAutomatica = cancelarLimpezaAutomatica;

  Module_UTILS.obterMetadataFormatacao = _obterMetadata;
  Module_UTILS.listarFormatacaoAtiva = listarFormatacaoAtiva;
  Module_UTILS.obterEstatisticasFormatacao = obterEstatisticasFormatacao;

  // Atualiza objeto Utils global (se existir)
  Utils.letraParaIndice = letraParaIndice;
  Utils.indiceParaLetra = indiceParaLetra;
  Utils.rangeToA1 = rangeToA1;

  Utils.removerMascara = removerMascara;
  Utils.formatarTelefone = formatarTelefone;
  Utils.formatarCEP = formatarCEP;
  Utils.parseDataBR = parseDataBR;
  Utils.normalizarParaBuscaNumerica = normalizarParaBuscaNumerica;

  Utils.getCachedSheet = getCachedSheet;
  Utils.limparCacheSheets = limparCacheSheets;

  Utils.aplicarEstadoVisual = aplicarEstadoVisual;
  Utils.limparFormatacaoSistema = limparFormatacaoSistema;
  Utils.restaurarEstadoOriginal = restaurarEstadoOriginal;
  Utils.aplicarEstadoMultiplo = aplicarEstadoMultiplo;
  Utils.limparFormatacaoMultipla = limparFormatacaoMultipla;
  Utils.cancelarLimpezaAutomatica = cancelarLimpezaAutomatica;

  // ===============================
  // LOG DE SUCESSO CONFORMIDADE (Parte 2/3)
  // ===============================
  Module_UTILS._log.success('✅ Module_UTILS Estados Visuais (Parte 2/3) carregado EM CONFORMIDADE com Parte 1');
  Module_UTILS._log.info('✅ ZERO funções sobrescritas - Apenas funções adicionadas');
  Module_UTILS._log.info('⏱️ Timers removidos/desativados por política F1.2 (sem temporização no domínio)');
  Module_UTILS._log.info('✅ Handler e info() originais preservados intactos');
  Module_UTILS._log.info('✅ Estados disponíveis: ' + Object.keys(ESTADOS_VISUAIS).join(', '));
  Module_UTILS._log.info('✅ Sistema pronto para Parte 3/3 - Dropdowns e Interface Final');
  // ===============================
  // PARTE 3/3: DROPDOWNS E INTERFACE (sem UI híbrida; sem timers)
  // ===============================

  /**
   * Cria dropdown em uma célula
   */
  function criarDropdown(range, opcoes, permitirValorCustom) {
    try {
      if (!Module_UTILS._validarRange(range)) {
        return { success: false, error: 'range_invalido' };
      }
      if (!opcoes || !Array.isArray(opcoes) || opcoes.length === 0) {
        return { success: false, error: 'opcoes_invalidas' };
      }

      var rule = SpreadsheetApp.newDataValidation()
        .requireValueInList(opcoes, !!permitirValorCustom)
        .setAllowInvalid(true)
        .setHelpText('Selecione uma opção da lista')
        .build();

      range.setDataValidation(rule);

      var chave = Module_UTILS._gerarChaveUnica(range);
      Module_UTILS._log.success('Dropdown criado: ' + chave + ' com ' + opcoes.length + ' opções');

      return {
        success: true,
        data: { opcoes: opcoes, permitirCustom: !!permitirValorCustom },
      };
    } catch (error) {
      Module_UTILS._log.error('Erro ao criar dropdown: ' + error.message);
      return { success: false, error: error.message };
    }
  }

  /**
   * Remove dropdown de uma célula
   */
  function removerDropdown(range) {
    try {
      if (!Module_UTILS._validarRange(range)) {
        return { success: false, error: 'range_invalido' };
      }
      range.clearDataValidations();
      var chave = Module_UTILS._gerarChaveUnica(range);
      Module_UTILS._log.success('Dropdown removido: ' + chave);
      return { success: true };
    } catch (error) {
      Module_UTILS._log.error('Erro ao remover dropdown: ' + error.message);
      return { success: false, error: error.message };
    }
  }

  /**
   * Cria dropdown com sugestões baseadas em busca
   */
  function criarDropdownSugestoes(range, sugestoes, valorDigitado) {
    try {
      if (!Array.isArray(sugestoes) || sugestoes.length === 0) {
        return removerDropdown(range);
      }

      var opcoesFiltradas = sugestoes;
      if (valorDigitado && valorDigitado.length > 0) {
        opcoesFiltradas = sugestoes.filter(function (opcao) {
          return opcao.toString().toLowerCase().indexOf(valorDigitado.toLowerCase()) !== -1;
        });
      }

      if (opcoesFiltradas.length === 0) {
        return removerDropdown(range);
      }

      return criarDropdown(range, opcoesFiltradas, true);
    } catch (error) {
      Module_UTILS._log.error('Erro ao criar dropdown de sugestões: ' + error.message);
      return { success: false, error: error.message };
    }
  }

  /**
   * Resetar interface da célula (sem timers/UI híbrida; apenas visual+validação)
   */
  function resetarInterfaceCelula(range) {
    if (!Module_UTILS._validarRange(range)) {
      return { success: false, error: 'range_invalido' };
    }
    try {
      // 1) Remover dropdown/validações
      range.clearDataValidations();
      // 2) Limpar formatação do sistema
      limparFormatacaoSistema(range);
      // 3) Compat F1.1: no-op (evita ReferenceError)
      Module_UTILS.cancelarLimpezaAutomatica(range);
      return { success: true };
    } catch (e) {
      return { success: false, error: e.message };
    }
  }

  /**
   * Coordenar estado + dropdown na mesma célula
   */
  function coordenarEstadoDropdown(range, estado, opcoes, permitirValorCustom) {
    if (!Module_UTILS._validarRange(range)) {
      return { success: false, error: 'range_invalido' };
    }
    var resEstado = aplicarEstadoVisual(range, estado || 'neutro');
    var resDrop = null;
    if (Array.isArray(opcoes) && opcoes.length > 0) {
      resDrop = criarDropdown(range, opcoes, permitirValorCustom);
    } else {
      // Se não há opções, remova qualquer validação prévia
      removerDropdown(range);
      resDrop = { success: true, data: { removido: true } };
    }
    return {
      success: !!(resEstado && resEstado.success && resDrop && resDrop.success),
      data: { estado: estado || 'neutro', dropdown: resDrop && resDrop.data },
    };
  }

  /**
   * Diagnóstico simples da interface
   */
  function diagnosticarInterface(range) {
    try {
      if (!Module_UTILS._validarRange(range)) {
        return null;
      }

      var fontWeight = range.getFontWeight ? range.getFontWeight() : 'normal';
      var diagnostic = {
        a1: range.getA1Notation ? range.getA1Notation() : 'UNKNOWN',
        visual: {
          bg: range.getBackground ? range.getBackground() : null,
          font: range.getFontColor ? range.getFontColor() : null,
          bold: String(fontWeight).toLowerCase() === 'bold',
        },
        dataValidation: range.getDataValidation() !== null,
        metadata: _obterMetadata(range),
        timerAtivo: false, // F1.2 — timers OFF no UTILS
      };

      return diagnostic;
    } catch (e) {
      Module_UTILS._log.error('diagnosticarInterface falhou: ' + e.message);
      return null;
    }
  }
  // ===============================
  // EXPORTS — Parte 3 (Dropdowns & Interface)
  // ===============================
  Module_UTILS.criarDropdown = criarDropdown;
  Module_UTILS.removerDropdown = removerDropdown;
  Module_UTILS.criarDropdownSugestoes = criarDropdownSugestoes;
  Module_UTILS.coordenarEstadoDropdown = coordenarEstadoDropdown;
  Module_UTILS.resetarInterfaceCelula = resetarInterfaceCelula;
  Module_UTILS.diagnosticarInterface = diagnosticarInterface;

  // Marcação informativa do sistema
  Module_UTILS._diagnosticarInterface = diagnosticarInterface;
  Module_UTILS._parte3Carregada = true;
  Module_UTILS._versaoParte3 = '5.0-DropdownsInterface';
  Module_UTILS._sistemaCompleto = true;

  // Atualiza objeto Utils global (se existir)
  Utils.criarDropdown = criarDropdown;
  Utils.removerDropdown = removerDropdown;
  Utils.criarDropdownSugestoes = criarDropdownSugestoes;
  Utils.coordenarEstadoDropdown = coordenarEstadoDropdown;
  Utils.resetarInterfaceCelula = resetarInterfaceCelula;
  Utils.diagnosticarInterface = diagnosticarInterface;

  // ===============================
  // LOG DE SUCESSO E CONFORMIDADE — Parte 3/3
  // ===============================
  Module_UTILS._log.success('✅ Module_UTILS Dropdowns e Interface (Parte 3/3) carregado EM CONFORMIDADE');
  Module_UTILS._log.info('✅ ZERO funções sobrescritas - Apenas funções adicionadas');
  Module_UTILS._log.info('✅ Handler e info() das partes anteriores preservados intactos');
  Module_UTILS._log.info('✅ Sistema de interface centralizada COMPLETO');
  Module_UTILS._log.info('✅ Dropdowns: criar, remover, sugestões, coordenação');
  Module_UTILS._log.info('ℹ️ Alertas híbridos: mover para VISOES (UI centralizada)');
  Module_UTILS._log.info('✅ Coordenação: estado + dropdown sincronizados; Timers OFF (F1.2)');
  Module_UTILS._log.success('🎉 Module_UTILS 5.1 SISTEMA COMPLETO (F1.2 — sem timers no domínio) carregado!');

  // -----------------------------------------------------------------------------------------------
  // RETURN FINAL DO MÓDULO
  // -----------------------------------------------------------------------------------------------
  return Module_UTILS;
})();
// Compatibilidade global (somente se ainda não existir Utils)
if (typeof Utils === 'undefined' && typeof Module_UTILS !== 'undefined') {
  var Utils = {
    letraParaIndice: Module_UTILS.letraParaIndice,
    indiceParaLetra: Module_UTILS.indiceParaLetra,
    rangeToA1: Module_UTILS.rangeToA1,
    removerMascara: Module_UTILS.removerMascara,
    formatarTelefone: Module_UTILS.formatarTelefone,
    formatarCEP: Module_UTILS.formatarCEP,
    parseDataBR: Module_UTILS.parseDataBR,
    normalizarParaBuscaNumerica: Module_UTILS.normalizarParaBuscaNumerica,
    getCachedSheet: Module_UTILS.getCachedSheet,
    limparCacheSheets: Module_UTILS.limparCacheSheets,
    aplicarEstadoVisual: Module_UTILS.aplicarEstadoVisual,
    limparFormatacaoSistema: Module_UTILS.limparFormatacaoSistema,
    restaurarEstadoOriginal: Module_UTILS.restaurarEstadoOriginal,
    aplicarEstadoMultiplo: Module_UTILS.aplicarEstadoMultiplo,
    limparFormatacaoMultipla: Module_UTILS.limparFormatacaoMultipla,
    cancelarLimpezaAutomatica: Module_UTILS.cancelarLimpezaAutomatica,
    criarDropdown: Module_UTILS.criarDropdown,
    removerDropdown: Module_UTILS.removerDropdown,
    criarDropdownSugestoes: Module_UTILS.criarDropdownSugestoes,
    coordenarEstadoDropdown: Module_UTILS.coordenarEstadoDropdown,
    resetarInterfaceCelula: Module_UTILS.resetarInterfaceCelula,
    diagnosticarInterface: Module_UTILS.diagnosticarInterface,
  };
}
