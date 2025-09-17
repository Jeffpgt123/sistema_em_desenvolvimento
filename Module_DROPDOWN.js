// =================================================================================================
// Module_DROPDOWN.js — F1.2 (contrato padronizado + DataValidation no módulo)
// =================================================================================================
// Regras F1.2 aplicadas:
// - Contrato de retorno: { success, error?, data?, actions? }
// - Sem UI/temporização no domínio (apenas DataValidation aqui é permitido)
// - Dispatcher executa somente actions de dados (clearContent/setValue/etc.); validações são aplicadas no módulo
// - Compatível com CONFIG.SHEETS handlers 'dropdown_hierarquico', 'dropdown_fonte', 'dropdown_modalidade'
// =================================================================================================

var Module_DROPDOWN = (function () {

  // -----------------------------------------------------------------------------------------------
  // Info do módulo
  // -----------------------------------------------------------------------------------------------
  var MODULO_INFO = {
    nome: 'Module_DROPDOWN',
    versao: '4.0-F1.2',
    descricao: 'Dropdowns (DataValidation) hierárquicos e simples, dirigidos por CONFIG',
    autor: 'Sistema Universal'
  };

  // -----------------------------------------------------------------------------------------------
  // Cache interno
  // -----------------------------------------------------------------------------------------------
  var _cache = {
    dadosHierarquicos: {}, // por aba de destino (sheetName)
  };

  // -----------------------------------------------------------------------------------------------
  // Utilitários
  // -----------------------------------------------------------------------------------------------
  function _asIndex(col) {
    if (typeof col === 'number') return col; // já 1-based
    if (!col) return 0;
    try {
      if (typeof Module_UTILS !== 'undefined' && Module_UTILS.letraParaIndice) {
        return Module_UTILS.letraParaIndice(col);
      }
    } catch (e) {}
    // fallback simples para letras (A=1, B=2, ...)
    var s = String(col).toUpperCase().trim();
    var code = s.charCodeAt(0);
    if (code >= 65 && code <= 90) return (code - 65) + 1;
    return parseInt(col, 10) || 0;
  }

  function _getSheet(nome) {
    try {
      if (typeof Module_UTILS !== 'undefined' && typeof Module_UTILS.getCachedSheet === 'function') {
        return Module_UTILS.getCachedSheet(nome);
      }
      var ss = SpreadsheetApp.getActive();
      return ss.getSheetByName(nome);
    } catch (e) {
      return null;
    }
  }

  function _uniqueStrings(arr) {
    var map = Object.create(null);
    var out = [];
    for (var i = 0; i < arr.length; i++) {
      var v = (arr[i] == null ? '' : String(arr[i])).trim();
      if (!v) continue;
      if (!map[v]) {
        map[v] = true;
        out.push(v);
      }
    }
    return out;
  }

  function _buildRuleFromList(list) {
    return SpreadsheetApp.newDataValidation()
      .requireValueInList(list, true)
      .setAllowInvalid(true)
      .build();
  }

  function _applyValidationToRange(sheet, rowStart, colIndex, list) {
    if (!sheet || !colIndex || colIndex < 1) return;
    var lastRow = sheet.getMaxRows();
    if (!lastRow || lastRow < rowStart) lastRow = rowStart;
    var range = sheet.getRange(rowStart, colIndex, lastRow - rowStart + 1);
    if (!list || list.length === 0) {
      range.clearDataValidations();
      return;
    }
    range.setDataValidation(_buildRuleFromList(list));
  }

  function _applyValidationToCell(sheet, row, colIndex, list) {
    if (!sheet || !colIndex || colIndex < 1) return;
    var range = sheet.getRange(row, colIndex, 1, 1);
    if (!list || list.length === 0) {
      range.clearDataValidations();
      return;
    }
    range.setDataValidation(_buildRuleFromList(list));
  }

  // -----------------------------------------------------------------------------------------------
  // Leitura da fonte e construção de hierarquia (ETAPA → SITUAÇÃO → DETALHE)
  // -----------------------------------------------------------------------------------------------
  function _lerDadosDaFonte(fonte) {
    if (!fonte || !fonte.nomeAba) return null;

    var sheetFonte = _getSheet(fonte.nomeAba);
    if (!sheetFonte) return null;

    var colEtapa = _asIndex(fonte.colEtapa);
    var colSituacao = _asIndex(fonte.colSituacao);
    var colDetalhe = _asIndex(fonte.colDetalhe);
    var linhaInicial = fonte.linhaInicial || 2;

    var colMax = Math.max(colEtapa || 0, colSituacao || 0, colDetalhe || 0) || colEtapa || 1;
    var lastRow = sheetFonte.getLastRow();
    if (!lastRow || lastRow < linhaInicial) return {};

    var values = sheetFonte.getRange(linhaInicial, 1, lastRow - linhaInicial + 1, colMax).getValues();

    var hier = {}; // { etapa: { situacoes: { situacao: { detalhes: [] }}}}
    var idxE = (colEtapa || 1) - 1;
    var idxS = (colSituacao || 0) ? colSituacao - 1 : -1;
    var idxD = (colDetalhe || 0) ? colDetalhe - 1 : -1;

    for (var r = 0; r < values.length; r++) {
      var linha = values[r];
      var etapa = (linha[idxE] == null ? '' : String(linha[idxE])).trim();
      if (!etapa) continue;
      var situ = idxS >= 0 ? (linha[idxS] == null ? '' : String(linha[idxS])).trim() : '';
      var det = idxD >= 0 ? (linha[idxD] == null ? '' : String(linha[idxD])).trim() : '';

      if (!hier[etapa]) hier[etapa] = { situacoes: {} };
      if (situ) {
        if (!hier[etapa].situacoes[situ]) hier[etapa].situacoes[situ] = { detalhes: [] };
        if (det) {
          if (hier[etapa].situacoes[situ].detalhes.indexOf(det) === -1) {
            hier[etapa].situacoes[situ].detalhes.push(det);
          }
        }
      }
    }

    return hier;
  }

  // -----------------------------------------------------------------------------------------------
  // Inicialização (aplica validações baseadas na fonte)
  // -----------------------------------------------------------------------------------------------
  function _inicializarAba(sheet, options) {
    try {
      if (!sheet) return false;
      var nomeAba = sheet.getName();
      var linhaInicial = (options && options.linhaInicial) ||
        ((typeof CONFIG !== 'undefined' && CONFIG.SHEETS && CONFIG.SHEETS[nomeAba] && CONFIG.SHEETS[nomeAba].linhaInicial) || 2);

      // Fonte obrigatória
      var fonte = options && options.fonte;
      if (!fonte || !fonte.nomeAba || !fonte.colEtapa) {
        console.warn('DROPDOWN: Fonte inválida ou incompleta.');
        return false;
      }

      // Lê hierarquia/valores
      var hier = _lerDadosDaFonte(fonte);
      if (hier == null) {
        console.warn('DROPDOWN: Não foi possível ler a fonte.');
        return false;
      }

      _cache.dadosHierarquicos[nomeAba] = hier;

      // Caso 1 — Hierárquico (colEtapa + colSituacao [+ colDetalhe])
      if (options.colEtapa && options.colSituacao) {
        var etapas = _uniqueStrings(Object.keys(hier));
        _applyValidationToRange(sheet, linhaInicial, _asIndex(options.colEtapa), etapas);
        // Validações de situação/detalhe serão aplicadas sob demanda no handler
      }
      // Caso 2 — Simples (apenas uma lista)
      else if (options.colEtapa && !options.colSituacao && !options.colDetalhe) {
        var etapasSimples = _uniqueStrings(Object.keys(hier));
        _applyValidationToRange(sheet, linhaInicial, _asIndex(options.colEtapa), etapasSimples);
      }

      // Aviso: qualquer configuração de coloração deve ser tratada em Module_VISOES
      if (options.coloracao && options.coloracao.ativo) {
        console.warn('DROPDOWN: Coloração ignorada por política F1.2 (UI fora do domínio).');
      }

      return true;
    } catch (e) {
      console.error('DROPDOWN: Erro na inicialização: ' + e.message);
      return false;
    }
  }

  // -----------------------------------------------------------------------------------------------
  // Handlers de edição (chamados pelo dispatcher)
  // -----------------------------------------------------------------------------------------------
  function handler(ctx, options) {
    try {
      var sheet = ctx.range.getSheet();
      var nomeAba = sheet.getName();

      // Cláusula de guarda: se não há fonte ou coluna alvo configurada, nada a fazer
      if (!options || !options.fonte || !options.colEtapa) {
        return { success: true, data: { ignorado: true, motivo: 'config_incompleta' } };
      }

      // Garante cache
      var hier = _cache.dadosHierarquicos[nomeAba];
      if (!hier) {
        // tenta reconstruir on-the-fly
        hier = _lerDadosDaFonte(options.fonte) || {};
        _cache.dadosHierarquicos[nomeAba] = hier;
      }

      var colEtapa = _asIndex(options.colEtapa);
      var colSituacao = _asIndex(options.colSituacao);
      var colDetalhe = _asIndex(options.colDetalhe);

      // Edição em coluna de ETAPA (hierárquico)
      if (colSituacao && ctx.col === colEtapa) {
        var etapa = (ctx.value == null ? '' : String(ctx.value)).trim();
        var situacoes = etapa && hier[etapa] ? Object.keys(hier[etapa].situacoes) : [];
        _applyValidationToCell(sheet, ctx.row, colSituacao, _uniqueStrings(situacoes));
        // limpar dependentes (situação e detalhe)
        var acts = [];
        acts.push({ tipo: 'clearContent', linha: ctx.row, coluna: colSituacao });
        if (colDetalhe) {
          acts.push({ tipo: 'clearContent', linha: ctx.row, coluna: colDetalhe });
          // também limpa a validação do detalhe
          _applyValidationToCell(sheet, ctx.row, colDetalhe, []);
        }
        return { success: true, data: { etapa: etapa }, actions: acts };
      }

      // Edição em coluna de SITUAÇÃO (hierárquico)
      if (colSituacao && colDetalhe && ctx.col === colSituacao) {
        var etapaAtual = String(sheet.getRange(ctx.row, colEtapa).getValue() || '').trim();
        var situ = (ctx.value == null ? '' : String(ctx.value)).trim();
        var listaDet = [];
        if (etapaAtual && hier[etapaAtual] && hier[etapaAtual].situacoes[situ]) {
          listaDet = hier[etapaAtual].situacoes[situ].detalhes || [];
        }
        _applyValidationToCell(sheet, ctx.row, colDetalhe, _uniqueStrings(listaDet));
        // limpar dependente (detalhe)
        return { success: true, data: { etapa: etapaAtual, situacao: situ }, actions: [{ tipo: 'clearContent', linha: ctx.row, coluna: colDetalhe }] };
      }

      // Edição na coluna de DETALHE — nada além do sucesso
      if (colDetalhe && ctx.col === colDetalhe) {
        return { success: true };
      }

      // Caso simples (lista única), se for edição na mesma coluna, apenas sucesso
      if (!colSituacao && !colDetalhe && ctx.col === colEtapa) {
        return { success: true };
      }

      // Caso não aplicável
      return { success: true, data: { ignorado: true, motivo: 'coluna_nao_mapeada' } };
    } catch (e) {
      return { success: false, error: { code: 'DROPDOWN_ERRO', message: 'Erro no DROPDOWN: ' + e.message } };
    }
  }

  // -----------------------------------------------------------------------------------------------
  // API pública
  // -----------------------------------------------------------------------------------------------
  return {
    handler: handler,
    info: function () { return MODULO_INFO; },
    manager: {
      inicializar: function (sheet, options) { return _inicializarAba(sheet, options); },
      limparCache: function () { _cache.dadosHierarquicos = {}; return true; }
    }
  };

})();
