// =================================================================================================
// Module_VISOES.js - v3.0 | Centralizador de UI Completo
// Contém: Visões de Colunas, Central de Estilos e Central de Notificações (Modal e Toast).
// =================================================================================================

var Module_VISOES = (function () {

  //================================================================================================
  // PARTE 1: MANIPULAÇÃO DE VISIBILIDADE DE COLUNAS (VISÕES) - [INTACTO]
  //================================================================================================
  
  // ... todo o seu código original para aplicarVisao, handlerVisibilidade, etc., permanece aqui sem NENHUMA alteração ...
  var _cacheVisoes = { visaoAtiva: new Map(), ultimaAlternancia: new Map() };
  function obterHandlerVisoes(nomeAba) { const cfgAba = CONFIG.SHEETS[nomeAba]; if (!cfgAba || !Array.isArray(cfgAba.handlers)) throw new Error('Handlers não encontrados para ' + nomeAba); const encontrados = cfgAba.handlers.filter(h => h && h.modulo === 'Module_VISOES'); if (encontrados.length === 0) throw new Error('Handler de visões não encontrado em ' + nomeAba); return encontrados[0]; }
  function aplicarVisao(nomeAba, nomeVisao) { try { const ss = SpreadsheetApp.getActiveSpreadsheet(); const sheet = ss.getSheetByName(nomeAba); if (!sheet) throw new Error('Aba não encontrada: ' + nomeAba); const handlerVisoes = obterHandlerVisoes(nomeAba); const mapa = handlerVisoes.options.visoes; const key = String(nomeVisao).trim().toUpperCase(); const cfgVisao = mapa[key]; if (!cfgVisao) throw new Error('Visão "' + key + '" não definida em ' + nomeAba); const max = sheet.getMaxColumns(); if (cfgVisao.colunasVisiveis === "TODAS") { sheet.showColumns(1, max); } else { sheet.hideColumns(1, max); cfgVisao.colunasVisiveis.forEach(function(colLetra) { const colNum = Module_UTILS.letraParaIndice(colLetra); if (colNum > 0 && colNum <= max) sheet.showColumns(colNum); }); } _cacheVisoes.visaoAtiva.set(nomeAba, key); console.log('✅ [VISOES] Visão de colunas "%s" aplicada em %s.', key, nomeAba); return true; } catch (e) { console.error('❌ [VISOES] ' + e.message); return false; } }
  function handlerVisibilidade(ctx) { try { var nomeAba = (ctx && ctx.sheetName) ? ctx.sheetName : ''; var preferida = _cacheVisoes.visaoAtiva.get(nomeAba) || 'COMPLETO'; if (nomeAba) aplicarVisao(nomeAba, preferida); return { actions: [] }; } catch (e) { console.warn('handler de visibilidade VISOES falhou: ' + e.message); return { actions: [] }; } }


  //================================================================================================
  // PARTE 2: CENTRAL DE ESTILOS (APLICAR CORES) - [IMPLEMENTAÇÃO COMPLETA]
  //================================================================================================
  
  var _cacheEstilos = { paletas: new Map() };

  /**
   * Obtém e armazena em cache a configuração de cores do CONFIG.js para uma aba.
   * @private
   */
  function _obterPaleta(nomeAba) {
    if (_cacheEstilos.paletas.has(nomeAba)) {
      return _cacheEstilos.paletas.get(nomeAba);
    }
    const handlerDropdown = (CONFIG.SHEETS[nomeAba].handlers || []).find(h => h.options && h.options.coloracao);
    if (handlerDropdown && handlerDropdown.options.coloracao.ativo) {
      const paleta = handlerDropdown.options.coloracao;
      _cacheEstilos.paletas.set(nomeAba, paleta);
      return paleta;
    }
    return null;
  }

  /**
   * Encontra a cor correta para um valor, lidando com herança de situação para detalhe.
   * @private
   */
  function _obterCorDaPaleta(paleta, valorEtapa, valorSituacao, valorDetalhe) {
    const cores = paleta.cores;
    if (cores.detalhes && cores.detalhes[valorDetalhe]) {
      return cores.detalhes[valorDetalhe];
    }
    if (paleta.herancaSituacaoDetalhe && cores.situacoes && cores.situacoes[valorSituacao]) {
      return cores.situacoes[valorSituacao];
    }
    if (cores.etapas && cores.etapas[valorEtapa]) {
      return cores.etapas[valorEtapa];
    }
    return null; // Nenhuma cor encontrada
  }

  /**
   * Aplica estilos visuais a uma linha inteira com base nos valores de status.
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - A aba a ser modificada.
   * @param {number} linha - O número da linha a ser estilizada.
   * @param {Array} rowValues - Array com os valores da linha.
   */
  function aplicarEstilosDaLinha(sheet, linha, rowValues) {
    const paleta = _obterPaleta(sheet.getName());
    if (!paleta) return; // Sem configuração de cores para esta aba

    const colunasConfig = CONFIG.SHEETS[sheet.getName()].colunas;
    const idxEtapa = colunasConfig[paleta.colEtapaNome] - 1;
    const idxSituacao = colunasConfig[paleta.colSituacaoNome] - 1;
    const idxDetalhe = colunasConfig[paleta.colDetalheNome] - 1;

    const valorEtapa = rowValues[idxEtapa] || '';
    const valorSituacao = rowValues[idxSituacao] || '';
    const valorDetalhe = rowValues[idxDetalhe] || '';

    const cor = _obterCorDaPaleta(paleta, valorEtapa, valorSituacao, valorDetalhe);
    const range = sheet.getRange(linha, 1, 1, sheet.getLastColumn());

    if (cor) {
      range.setBackground(cor.fundo).setFontColor(cor.texto);
    } else {
      range.setBackground(null).setFontColor(null); // Reseta para o padrão
    }
  }

  //================================================================================================
  // PARTE 3: CENTRAL DE NOTIFICAÇÕES - [IMPLEMENTAÇÃO COMPLETA]
  //================================================================================================

  /**
   * Exibe um alerta modal (pop-up que trava a tela).
   */
  function exibirNotificacaoModal(titulo, mensagem, tipo = 'info') {
    try {
      const ui = SpreadsheetApp.getUi();
      let tituloFinal = titulo;
      switch (tipo) {
        case 'sucesso': tituloFinal = '✅ ' + titulo; break;
        case 'erro':    tituloFinal = '❌ ' + titulo; break;
        case 'alerta':  tituloFinal = '⚠️ ' + titulo; break;
        default:        tituloFinal = 'ℹ️ ' + titulo; break;
      }
      ui.alert(tituloFinal, mensagem, ui.ButtonSet.OK);
      return { success: true };
    } catch (e) {
      console.error(`[VISOES] Falha ao exibir notificação: ${e.message}`);
      return { success: false, error: e.message };
    }
  }

  /**
   * Exibe uma notificação temporária "toast" (não trava a tela).
   */
  function exibirToast(mensagem, titulo = 'Informação', timeoutSeconds = 5) {
    try {
      SpreadsheetApp.getActiveSpreadsheet().toast(mensagem, titulo, timeoutSeconds);
      return { success: true };
    } catch (e) {
      console.error(`[VISOES] Falha ao exibir toast: ${e.message}`);
      return { success: false, error: e.message };
    }
  }

  //================================================================================================
  // EXPORTS PÚBLICOS DO MÓDULO (INTERFACE PÚBLICA)
  //================================================================================================
  
  // Funções de menu para acesso global (INTACTO)
  if (typeof ScriptApp !== 'undefined') {
      var g = (typeof globalThis !== 'undefined') ? globalThis : this;
      g.aplicarVisaoOperacional_Ativa = () => aplicarVisao(SpreadsheetApp.getActiveSheet().getName(), 'OPERACIONAL');
      g.aplicarVisaoCompleto_Ativa    = () => aplicarVisao(SpreadsheetApp.getActiveSheet().getName(), 'COMPLETO');
      // Adicione outras chamadas de menu globais aqui, se houver
  }

  return {
    // Parte 1 (Intacto)
    handler: handlerVisibilidade,
    aplicarVisao: aplicarVisao,

    // Parte 2 (Implementado)
    aplicarEstilosDaLinha: aplicarEstilosDaLinha,

    // Parte 3 (Implementado)
    exibirNotificacaoModal: exibirNotificacaoModal,
    exibirToast: exibirToast
  };
})();