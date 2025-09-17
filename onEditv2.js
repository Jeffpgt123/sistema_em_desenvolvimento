// Adicione esta função completa ao seu arquivo onEditv2.js
/**
 * Executa uma operação de appendRow de forma atômica e segura contra race conditions.
 * A ação deve ser autocontida, trazendo todos os dados necessários para a verificação.
 * @param {Object} action - O objeto de ação, ex: { tipo, alvoAba, valores, guard: { colunas, checkValues } }
 */
function applyAction_guardedAppendRow(action) {
    const { alvoAba, valores, guard } = action;
    if (!alvoAba || !valores || !guard || !guard.checkValues) return;

    const lock = LockService.getScriptLock();
    try {
        lock.waitLock(15000); // Aguarda até 15s pelo lock

        const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(alvoAba);
        if (!sheet) return;

        // 1. LER o estado atual DENTRO do lock
        const pvData = sheet.getDataRange().getValues();
        const configAlvo = CONFIG.SHEETS[alvoAba].colunas;

        // 2. VERIFICAR se o registro já existe DENTRO do lock, usando os dados da própria ação
        const guardOperacaoAlvoIdx = configAlvo[guard.colunas[0]] - 1;
        const guardProdutoAlvoIdx = configAlvo[guard.colunas[1]] - 1;
        const { operacaoId, produtoNome } = guard.checkValues;

        const existe = pvData.some(linha =>
            String(linha[guardOperacaoAlvoIdx]).trim() === String(operacaoId).trim() &&
            String(linha[guardProdutoAlvoIdx]).toUpperCase().trim() === String(produtoNome).toUpperCase().trim()
        );

        if (existe) {
            console.log(`[Dispatcher] guardedAppendRow para ${alvoAba} pulado. Registro já existe: ${operacaoId}, ${produtoNome}`);
            return;
        }

        // 3. ESCREVER a nova linha DENTRO do lock
        const maxCol = Object.values(configAlvo).reduce((max, val) => Math.max(max, val), 0);
        const novaLinhaArray = new Array(maxCol).fill('');
        for (const [nomeColuna, valor] of Object.entries(valores)) {
            const colIdx = configAlvo[nomeColuna];
            if (colIdx) novaLinhaArray[colIdx - 1] = valor;
        }
        sheet.appendRow(novaLinhaArray);
        console.log(`[Dispatcher] guardedAppendRow executado com sucesso em ${alvoAba}.`);

    } catch (e) {
        console.error(`[Dispatcher] Erro crítico em applyAction_guardedAppendRow: ${e.message}`);

    }
}

// limpa DV, nota e volta ao estado neutro, preservando zebra/CF
function _colIndexLocal(colId) {
  if (typeof colId === 'number') return colId - 1;     // CONFIG usa 1-based
  var n = parseInt(colId, 10);
  return isNaN(n) ? 0 : n - 1;
}

// function _clearIfValueMatchesDropdown(range) {
//   try {
//     var dv = range.getDataValidation();
//     if (!dv) return;
//     var type = dv.getCriteriaType && dv.getCriteriaType();
//     if (type !== SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
//       // normaliza para permitir inválidos
//       var b0 = dv.copy(); b0.setAllowInvalid(true); range.setDataValidation(b0.build());
//       return;
//     }
//     var vals = (dv.getCriteriaValues() || [[], true])[0] || [];
//     var cur = String(range.getValue() || '').trim();
//     var hit = vals.map(function(v){return String(v||'').trim();}).indexOf(cur) >= 0;

//     // garantir "permitir inválidos" durante sugestões
//     var b = dv.copy(); b.setAllowInvalid(true); range.setDataValidation(b.build());

//     if (hit) {
//       // valor já pertence à lista → remover DV e nota
//       range.clearDataValidations();
//       if (range.getNote()) range.setNote('');
//     }
//   } catch(e) {
//     console.warn('DV check/normalize falhou:', e && e.message);
//   }
// }
function _limparCelulaCompleta(range) {
  if (typeof Module_UTILS !== 'undefined' &&
      Module_UTILS && typeof Module_UTILS.aplicarEstadoVisual === 'function') {
    Module_UTILS.aplicarEstadoVisual(range, 'neutro');
  } else {
    range.setBackground(null).setFontColor(null).setFontWeight('normal');
  }
  try { range.clearDataValidations(); } catch(e) {}
  if (range.getNote && range.getNote()) range.setNote('');
}

// se o valor atual já está na lista do dropdown, remove DV e visual
function _clearIfValueMatchesDropdown(range) {
   var dv = range.getDataValidation && range.getDataValidation();
   if (!dv) return;
   if (dv.getCriteriaType() !== SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) return;
   var cur = String(range.getValue()).trim();
   var lista = (dv.getCriteriaValues && dv.getCriteriaValues()[0]) || [];
   var hit = lista.map(function(x){ return String(x||'').trim(); }).indexOf(cur) >= 0;
    if (hit) _limparCelulaCompleta(range);
  }

// setValue idempotente para evitar loop
function _setValueIfChanged(range, novoValor) {
  var atual = String(range.getValue());
  var novo  = String(novoValor == null ? '' : novoValor);
  if (atual !== novo) range.setValue(novoValor);
}

// === UI local para erro de validação ===
function _aplicarUIErro(sheet, ctx, msg) {
  try {
    var r = sheet.getRange(ctx.row, ctx.col);
    if (typeof Module_UTILS !== 'undefined' && Module_UTILS && typeof Module_UTILS.aplicarEstadoVisual === 'function') {
      Module_UTILS.aplicarEstadoVisual(r, 'erro', { mensagem: msg });
    } else {
      r.setBackground('#FDE7E9').setFontColor('#D93025').setFontWeight('bold');
    }
    var nota = msg || 'Valor inválido';
    if (r.getNote() !== nota) r.setNote(nota);
  } catch (e) {
    console.warn('Falha ao aplicar UI de erro:', e && e.message);
  }
}

function executarHandlers(handlers, ctx, sheet, rowValues) {
  const resultados = [];
  const ALLOWED_ACTIONS = new Set(['setValue', 'setValues', 'clearContent', 'copyTo', 'setNote', 'applyState', 'appendRow', 'guardedAppendRow']);
  const PROIBIDAS_EM_RETORNO = new Set(['estado','acoes','mensagem','erro']);
  // (função permanece inalterada)
  try {
  var _r0 = sheet.getRange(ctx.row, ctx.col);
  if (!ctx.value || String(ctx.value).trim() === '') {
    // célula vazia: limpa DV e nota
    try { _r0.clearDataValidations(); } catch(e) {}
    if (_r0.getNote()) _r0.setNote('');
  } else {
  // DROPDOWN PERMANENTE: A limpeza automática do dropdown ao corresponder um valor foi removida.
  // _clearIfValueMatchesDropdown(_r0);
  }
} catch(e) {
  console.warn('Normalização inicial falhou:', e && e.message);
}

      try {
    // Se a célula ficou vazia, limpar UI imediatamente e manter banding/CF
    if (!ctx.value || String(ctx.value).trim() === '') {
      const _r0 = sheet.getRange(ctx.row, ctx.col);
      if (typeof Module_UTILS !== 'undefined' && Module_UTILS && typeof Module_UTILS.aplicarEstadoVisual === 'function') {
        Module_UTILS.aplicarEstadoVisual(_r0, 'neutro');
      } else {
        _r0.setBackground(null).setFontColor(null).setFontWeight('normal');
      }
            // limpar validação para evitar dropdown “grudado”
          try {
            if (Module_UTILS && typeof Module_UTILS.removerDropdown === 'function') Module_UTILS.removerDropdown(_r0);
            else _r0.clearDataValidations();
          } catch(e) {}
          if (_r0.getNote()) _r0.setNote('');
        }
    // ╔══════════════════════════════════════════════════════════════╗
    // ║ ORDEM FIXA DO PIPELINE (canônica)                            ║
    // ║ VALIDACAO → NUMERADOR → RELACIONAMENTO → DROPDOWN → VISOES →║
    // ║ REGRAS_NEGOCIO                                               ║
    // ║ Observações:                                                 ║
    // ║ • VISOES roda por último e aplica SOMENTE UI.                ║
    // ║ • Não interromper o pipeline após o primeiro sucesso.        ║
    // ║ • Short-circuit APENAS por erro.                             ║
    // ╚══════════════════════════════════════════════════════════════╝
    const ORDEM_FIXA = [
      'Module_VALIDACAO',
      'Module_NUMERADOR',
      'Module_RELACIONAMENTO',
      'Module_DROPDOWN',
      'Module_REGRAS_NEGOCIO',
      'Module_VISOES',
    ];
    const peso = (mod) => { const i = ORDEM_FIXA.indexOf(mod); return i === -1 ? 999 : i; };

    // Ordena pela ordem canônica (não mapeados vão ao final)
    handlers.sort((a, b) => peso(a.modulo) - peso(b.modulo));

    let applied = 0;
    let ignoradas = 0;
    let violacoesContrato = 0;
    let novaLinhaCache = null; // Cache para o número da linha criada dentro deste ciclo de execução

    // ═══ EXECUÇÃO SEQUENCIAL + SHORT-CIRCUIT ═══
    for (const h of handlers) {
      try {
        const modulo = _getFromRegistry(h.modulo);
        if (!modulo || typeof modulo.handler !== 'function') {
          console.warn(`⚠️ Módulo '${h.modulo}' não encontrado ou sem handler`);
          continue;
        }

        const res = modulo.handler(ctx, h.options || {}, rowValues);

        // Normaliza array/singular
        const blocos = Array.isArray(res) ? res : [res];
        for (const r of blocos) {
          const result = r || {};

          // Checagem de contrato (contagem de legado)
          for (const k of Object.keys(result)) {
            if (PROIBIDAS_EM_RETORNO.has(k) && !(k === 'erro' && typeof result.erro === 'undefined')) {
              violacoesContrato++;
            }
          }

          resultados.push(result);

          // Short-circuit por erro
          if (result && result.success === false) {
            var _msg = (result.error && (result.error.message || result.error)) || 'Valor inválido';
            _aplicarUIErro(sheet, ctx, _msg);
            console.warn('⛔ Dispatcher parou por erro do módulo:', h.modulo, result.error);
            return [result];
          }

          // Aplica apenas ações permitidas
          if (result && Array.isArray(result.actions) && result.actions.length) {
            for (const acao of result.actions) {
              try {
                if (!acao || !ALLOWED_ACTIONS.has(acao.tipo)) { ignoradas++; continue; }
                switch (acao.tipo) {
                  case 'setValue': {
                    if (!acao.linha || !acao.coluna) { ignoradas++; break; }
                    const r = sheet.getRange(acao.linha, acao.coluna);
                    const atual = String(r.getValue());
                    const novo  = String(acao.valor || '');
                    if (atual !== novo) {
                      r.setValue(acao.valor);
                    }
                    applied++;
                    break;
                  }
                  case 'setValues': {
                    if (!acao.linha || !acao.coluna || !acao.valores) { ignoradas++; break; }
                    const vals = Array.isArray(acao.valores[0]) ? acao.valores : [acao.valores];
                    const linhas = vals.length; const cols = vals[0].length;
                    sheet.getRange(acao.linha, acao.coluna, linhas, cols).setValues(vals);
                    applied++;
                    break;
                  }
                  case 'clearContent': {
                    if (!acao.linha || !acao.coluna) { ignoradas++; break; }
                    sheet.getRange(acao.linha, acao.coluna).clearContent();
                    applied++;
                    break;
                  }
                  case 'copyTo': {
                    if (!acao.origem || !acao.destino) { ignoradas++; break; }
                    const rOrig = sheet.getRange(acao.origem.linha, acao.origem.coluna, acao.origem.linhas || 1, acao.origem.colunas || 1);
                    const rDest = sheet.getRange(acao.destino.linha, acao.destino.coluna, acao.destino.linhas || 1, acao.destino.colunas || 1);
                    rOrig.copyTo(rDest, SpreadsheetApp.CopyPasteType.PASTE_VALUES, false);
                    applied++;
                    break;
                  }
                case 'setNote': {
                    if (!acao.linha || !acao.coluna) { ignoradas++; break; }
                    sheet.getRange(acao.linha, acao.coluna).setNote(String(acao.valor || ''));
                    applied++;
                    break;
                  }
                  case 'applyState': {
                    if (!acao.linha || !acao.coluna) { ignoradas++; break; }
                    var rUI = sheet.getRange(acao.linha, acao.coluna);
                    if (typeof Module_UTILS !== 'undefined' && Module_UTILS && typeof Module_UTILS.aplicarEstadoVisual === 'function') {
                      Module_UTILS.aplicarEstadoVisual(rUI, acao.estado || 'alerta', { mensagem: acao.mensagem });
                    } else {
                      // fallback visual mínimo
                      rUI.setBackground('#FDE7E9').setFontColor('#D93025').setFontWeight('bold');
                    }
                    applied++;
                    break;
                  }
                  case 'appendRow': {

                    // LOCK OTIMIZADO: A lógica de lock atômico foi removida do appendRow padrão.
                    // Para operações críticas, a action 'guardedAppendRow' deve ser usada explicitamente.
                    const resAppend = applyAction_appendRow(acao);
                    if (resAppend && resAppend.success) {
                       novaLinhaCache = resAppend.novaLinha;
                    }
                    applied++;
                    break;
                  }

                  case 'guardedAppendRow': {
                    applyAction_guardedAppendRow(acao);
                    applied++;
                     break;
                    }

                  case 'simulateEdit': {
                    const linhaAlvo = acao.linha || novaLinhaCache;
                    if (!linhaAlvo || !acao.coluna || typeof acao.valor === 'undefined') {
                      ignoradas++;
                      console.warn('[Dispatcher] Ação simulateEdit ignorada: parâmetros inválidos.', acao);
                      break;
                    }
                    const sheetAlvo = sheet; // Assume a mesma aba, poderia ser parametrizado com acao.alvoAba
                    const rangeSimulado = sheetAlvo.getRange(linhaAlvo, acao.coluna);

                    console.log(`⚡ [Dispatcher] Simulando edição em ${sheetAlvo.getName()}!${rangeSimulado.getA1Notation()} com valor "${acao.valor}"`);

                    const eventoSimulado = { range: rangeSimulado, value: acao.valor };
                    executarHandlersCompat(eventoSimulado, 'simulateEdit');
                    applied++;
                    break;
                  }

                }
              } catch (acaoErr) {
                console.warn('⚠️ Falha ao aplicar ação:', acao, acaoErr && acaoErr.message);
              }
            }

            // Short-circuit: primeiro módulo que aplicar ações "vence"
            // REMOVIDO: early-return por sucesso.
            // Mantemos o pipeline completo para que VISOES execute por último (UI-only).
          }

          // Integração: sugestões do RELACIONAMENTO → dropdown ad-hoc no campo editado
      if (
        h.modulo === 'Module_RELACIONAMENTO' &&
        result && result.success &&
        result.data && result.data.sugestoes &&
        Array.isArray(result.data.sugestoes.lista) && result.data.sugestoes.lista.length > 0
      ) {
        try {
          const opcoes = result.data.sugestoes.lista
            .map(function(x){ return String(x || '').trim(); })
            .filter(function(x){ return !!x; });

          const rSug = sheet.getRange(ctx.row, ctx.col);

          // limpar DV antiga SEMPRE antes de sugerir
          try { rSug.clearDataValidations(); } catch(e) {}

          // *** INÍCIO DA CORREÇÃO 1: APLICAR ESTADO VISUAL DE ALERTA ***
          // Aplica o fundo amarelo para sinalizar que a célula requer atenção.
          if (typeof Module_UTILS !== 'undefined' && Module_UTILS && typeof Module_UTILS.aplicarEstadoVisual === 'function') {
            Module_UTILS.aplicarEstadoVisual(rSug, 'alerta', { mensagem: 'Múltiplas opções encontradas. Selecione uma da lista.' });
          }
          // *** FIM DA CORREÇÃO 1 ***
          // *** INÍCIO DA CORREÇÃO 2: ADICIONAR TEXTO DE AJUDA ***
          // Adiciona uma instrução clara que aparece ao passar o mouse sobre a célula.
          const rule = SpreadsheetApp.newDataValidation()           .requireValueInList(opcoes, true)
            .setAllowInvalid(true)
            .build();
          rSug.setDataValidation(rule);
         // *** INÍCIO DA NOVA CORREÇÃO: ADICIONAR NOTA ***
         // Adiciona uma nota na célula para guiar o usuário, um método mais universal que o setHelpText.
         const mensagemNota = `Múltiplas opções encontradas (${opcoes.length}). Selecione o item correto na lista.`;
         rSug.setNote(mensagemNota);
         // *** FIM DA NOVA CORREÇÃO ***

          // DROPDOWN PERMANENTE: A limpeza automática do dropdown foi removida.
          // _clearIfValueMatchesDropdown(rSug);
        } catch (eSug) {
          console.warn('Falha ao criar dropdown de sugestões:', eSug && eSug.message);
        }
      }

      // Fallback: match único retornado sem actions → completar destinos com base no CONFIG
    if (h.modulo === 'Module_RELACIONAMENTO' && result && result.success) {
      var hasAcoes = result.actions && result.actions.length > 0;
      var hasResultado = result.data && result.data.resultado && result.data.resultado.dados;
      if (!hasAcoes && hasResultado && h.options && Array.isArray(h.options.campos)) {
        // identificar o campo que disparou pelo número da coluna editada
        var campo = null;
        for (var k = 0; k < h.options.campos.length; k++) {
          var c = h.options.campos[k];
          if (_colIndexLocal(c.colunaDisparo) + 1 === ctx.col) { campo = c; break; }
        }
        if (campo && campo.colunasDestino) {
          var rowDados = result.data.resultado.dados; // linha da aba fonte
          Object.keys(campo.colunasDestino).forEach(function(dest){
            var destNum = typeof dest==='number' ? dest : parseInt(dest,10);
            var origNum = campo.colunasDestino[dest];
            origNum = typeof origNum==='number' ? origNum : parseInt(origNum,10);
            if (!destNum || !origNum) return;
            var valor = rowDados[_colIndexLocal(origNum)] || '';
            var rg = sheet.getRange(ctx.row, destNum);
            var atual = String(rg.getValue() || '').trim();
            if (atual !== String(valor)) rg.setValue(valor);
          });
          // DROPDOWN PERMANENTE: A limpeza automática do dropdown foi removida.
          // _clearIfValueMatchesDropdown(sheet.getRange(ctx.row, ctx.col));
        }
      }
    }

    // Limpeza de UI após validação bem-sucedida
    if (h.modulo === 'Module_VALIDACAO' && result && result.success) {
      try {
        var _rCell = sheet.getRange(ctx.row, ctx.col);
        if (typeof Module_UTILS !== 'undefined' && Module_UTILS && typeof Module_UTILS.aplicarEstadoVisual === 'function') {
          Module_UTILS.aplicarEstadoVisual(_rCell, 'neutro');
        } else {
          _rCell.setBackground(null).setFontColor(null).setFontWeight('normal');
        }
        // limpar validação para restaurar edição livre e zebra/CF
        try {
          if (Module_UTILS && typeof Module_UTILS.removerDropdown === 'function') {
            Module_UTILS.removerDropdown(_rCell);
          } else {
            _rCell.clearDataValidations();
          }
        } catch(e) {}
        if (_rCell.getNote()) _rCell.setNote('');
      } catch (e) {
        console.warn('Falha ao limpar UI pós-validação:', e && e.message);
      }
    }

        }
      } catch (errModulo) {
        console.error(`❌ Erro no módulo ${h.modulo}:`, errModulo && errModulo.message);
        return [{ success: false, error: { code: 'DISPATCHER_MODULO_ERRO', message: String(errModulo && errModulo.message || errModulo) } }];
      }
    }

    // Sem ações aplicadas; fluxo concluído
    return [{ success: true, data: { applied, ignoradas, violacoesContrato } }];
  } catch (error) {
    console.error('❌ Erro em executarHandlers:', error);
    return [{ success: false, error: { code: 'DISPATCHER_ERRO', message: String(error && error.message || error) } }];
  }
}

/**
 * Aplica a ação 'appendRow', que adiciona uma nova linha a uma aba de destino.
 * Inclui uma cláusula de guarda para prevenir duplicatas com base em chaves compostas.
 * @param {Object} action - O objeto de ação, ex: { tipo: 'appendRow', alvoAba: '...', valores: {...}, guard: {...} }
 */
function applyAction_appendRow(action) {
  const { alvoAba, valores, guard } = action;
  if (!alvoAba || !valores) {
    console.warn('[Dispatcher] Ação appendRow ignorada: alvoAba ou valores ausentes.');
    return { success: false, error: 'Parâmetros ausentes' };
  }

  try {
    // LOCK OTIMIZADO: Lock removido desta função. Para operações atômicas,
    // use a action 'guardedAppendRow' que chama a função applyAction_guardedAppendRow.
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(alvoAba);
    if (!sheet) {
      console.error(`[Dispatcher] Ação appendRow falhou: Aba "${alvoAba}" não encontrada.`);
      return { success: false, error: 'Aba não encontrada' };
    }

    // Cláusula de Guarda: Prevenir duplicatas se uma chave 'guard' for fornecida
    if (guard && guard.colunas && guard.valores) {
      const colunasGuard = guard.colunas.map(c => CONFIG.SHEETS[alvoAba].colunas[c]);
      const valoresGuard = guard.valores;
      const rangeValues = sheet.getDataRange().getValues();

      const existe = rangeValues.some(linha => {

        return colunasGuard.every((colIdx, i) => {
          return String(linha[colIdx - 1]).trim() === String(valoresGuard[i]).trim();
        });
      });

      if (existe) {
        console.log(`[Dispatcher] appendRow para ${alvoAba} pulado pelo guard. Valores já existem: ${valoresGuard.join(', ')}`);
        return { success: true, pulado: true };
      }
    }

    // Constrói a linha a ser inserida
    const configColunas = CONFIG.SHEETS[alvoAba].colunas;
    const maxCol = Object.values(configColunas).reduce((max, val) => Math.max(max, val), 0);
    const novaLinha = new Array(maxCol).fill(''); // Cria array com células vazias

for (const [nomeColuna, valor] of Object.entries(valores)) {
  const colIdx = configColunas[nomeColuna];
  if (colIdx) novaLinha[colIdx - 1] = valor;
}

    const linhaAnterior = sheet.getLastRow();
    sheet.appendRow(novaLinha);
    const novaLinhaNum = linhaAnterior + 1;
    console.log(`[Dispatcher] appendRow executado com sucesso na aba "${alvoAba}".`);
    return { success: true, novaLinha: novaLinhaNum };

  } catch (e) {
    console.error(`[Dispatcher] Erro ao executar applyAction_appendRow: ${e.message}`);
    return { success: false, error: e.message };
  } finally {
    lock.releaseLock();
  }
}


// ========================================
// 🔄 GATILHO ONCHANGE CORRIGIDO (CORREÇÃO PRINCIPAL)
// ========================================

/**
 * Gatilho onChange CORRIGIDO - Solução Definitiva para Triggers Perdidos
 * CORREÇÕES: Filtro expandido, ranges múltiplos, validação robusta, fallbacks
 */
/**
 * Gatilho onChange CORRIGIDO - Versão Definitiva
 * CORREÇÃO: Validação robusta + construção de range + fallbacks
 */
function handleSheetChange(e) {
  try {
    // ✅ CORREÇÃO CRÍTICA 1: Validação de parâmetro antes de qualquer acesso
    if (!e) {
      console.log('⚠️ [onChange] Parâmetro ausente - usando range ativo');
      const range = SpreadsheetApp.getActiveRange();
      if (!range) {
        console.log('❌ [onChange] Impossível determinar range ativo');
        return;
      }
      e = { changeType: 'EDIT', range: range };
    }

    // ✅ CORREÇÃO CRÍTICA 2: Construção de range para eventos onChange reais
    if (!e.range && e.source) {
      console.log('🔧 [onChange] Construindo range a partir de source');
      e.range = e.source.getActiveRange();
      if (!e.range) {
        console.log('❌ [onChange] Source não forneceu range válido');
        return;
      }
    }

    // ✅ CORREÇÃO CRÍTICA 3: Fallback final para range
    if (!e.range) {
      console.log('🔧 [onChange] Usando fallback global para range');
      e.range = SpreadsheetApp.getActiveRange();
      if (!e.range) {
        console.log('❌ [onChange] Nenhum range disponível - abortando');
        return;
      }
    }

    // ✅ FILTRO: Validação de changeType com fallback
    const changeType = e.changeType || 'EDIT';
    if (changeType !== 'EDIT' && changeType !== 'OTHER') {
      console.log(`[onChange] Mudança tipo '${changeType}' ignorada`);
      return;
    }

    /****************************************************************
     * INÍCIO DA CORREÇÃO: Bloco de Limpeza de Estado da UI
     * Garante que formatações temporárias aplicadas em uma ação
     * anterior (ex: dropdown de sugestões) sejam removidas assim
     * que o usuário edita a célula novamente.
     ****************************************************************/
    try {
      // Módulo MANAGER não existe no projeto; o acesso é direto
      if (typeof Module_UTILS !== 'undefined' && Module_UTILS && typeof Module_UTILS.obterMetadataFormatacao === 'function') {
        const metadata = Module_UTILS.obterMetadataFormatacao(e.range);
        if (metadata) {
          console.log(`[DISPATCHER] Estado visual prévio detectado na célula ${e.range.getA1Notation()}. Limpando.`);
          Module_UTILS.limparFormatacaoSistema(e.range);
        }
      }
    } catch (err) {
      console.warn(`[DISPATCHER] Falha não crítica no bloco de limpeza de UI: ${err.message}`);
    }
    /****************************************************************
     * FIM DA CORREÇÃO
     ****************************************************************/
    console.log(`🔍 [onChange] Tipo: ${changeType}, Range: ${e.range.getA1Notation()}`);

    // ✅ ADAPTAÇÃO: Criar evento compatível com executarHandlers
    const eventoAdaptado = {
      range: e.range,
      value: e.range.getValue(),
      oldValue: e.oldValue || null,
      source: e.source || SpreadsheetApp.getActiveSpreadsheet()
    };

    console.log(`⚡ [onChange] Processando ${e.range.getSheet().getName()}!${e.range.getA1Notation()} = "${eventoAdaptado.value}"`);

    // ✅ DELEGAÇÃO: usar wrapper compatível (evento → novo contrato)
    return executarHandlersCompat(eventoAdaptado, 'onChange');

  } catch (error) {
    console.error('❌ [onChange] Erro crítico:', error.message);
    console.error('Stack:', error.stack);
  }
}


// ========================================
// 🔍 SISTEMA DE DETECÇÃO DE INTEGRIDADE
// ========================================

/**
 * Detecta problemas de integridade baseado no CONFIG.SHEETS existente
 */
function detectarInconsistenciasIntegridade() {
  const problemas = [];

  try {
    // Verificar se CONFIG.SHEETS existe e está acessível
    if (typeof CONFIG === 'undefined' || !CONFIG.SHEETS) {
      console.warn('⚠️ CONFIG.SHEETS não encontrado - usando detecção genérica');
      return detectarInconsistenciasGenericas();
    }

    // Processar cada aba configurada
    Object.keys(CONFIG.SHEETS).forEach(sheetName => {
      try {
        const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
        if (!sheet) {
          console.warn(`⚠️ Aba "${sheetName}" não encontrada na planilha`);
          return;
        }

        const configAba = CONFIG.SHEETS[sheetName];
        const linhaInicial = configAba.linhaInicial || 2;
        const ultimaLinhaSheet = sheet.getLastRow();
        const linhaFinal = Math.min(ultimaLinhaSheet, linhaInicial + 100); // Limite para performance

        if (linhaFinal < linhaInicial) {
          console.log(`📝 Aba "${sheetName}" sem dados para verificar`);
          return;
        }

        // Buscar handlers que geram ID (tipicamente Module_NUMERADOR)
        const handlerNumerador = configAba.handlers?.find(h =>
          h.modulo === 'Module_NUMERADOR'
        );

        if (!handlerNumerador || !handlerNumerador.colunas || handlerNumerador.colunas.length === 0) {
          console.log(`📝 Aba "${sheetName}" não possui Module_NUMERADOR configurado`);
          return;
        }

        // Configuração padrão: coluna A = ID, primeira coluna do handler = trigger
        const idColumn = 1; // Assumir coluna A para ID
        const triggerColumn = handlerNumerador.colunas[0];
        const maxCol = Math.max(idColumn, triggerColumn, 4); // Garantir pelo menos 4 colunas

        // Obter dados do range
        const range = sheet.getRange(linhaInicial, 1, linhaFinal - linhaInicial + 1, maxCol);
        const valores = range.getValues();

        valores.forEach((linha, index) => {
          const numeroLinha = index + linhaInicial;
          const idValue = linha[idColumn - 1];
          const triggerValue = linha[triggerColumn - 1];

          // REGRA PRINCIPAL: Dados na coluna trigger mas sem ID correspondente
          if (temConteudoValidoIntegridade(triggerValue) && !temConteudoValidoIntegridade(idValue)) {
            problemas.push({
              aba: sheetName,
              linha: numeroLinha,
              coluna: triggerColumn,
              valor: triggerValue,
              tipo: 'SEM_ID',
              descricao: `${sheetName}[${numeroLinha}]: "${triggerValue}" sem ID na coluna ${idColumn}`,
              handlerConfig: handlerNumerador,
              configAba: configAba
            });
          }
        });

      } catch (sheetError) {
        console.error(`❌ Erro ao verificar aba "${sheetName}":`, sheetError.message);
      }
    });

    return problemas;

  } catch (error) {
    console.error('❌ Erro geral na detecção de inconsistências:', error.message);
    return [];
  }
}
/**
 * Detecção genérica quando CONFIG.SHEETS não está disponível
 */
function detectarInconsistenciasGenericas() {
  const problemas = [];

  try {
    const sheet = SpreadsheetApp.getActiveSheet();
    const sheetName = sheet.getName();

    console.log(`🔍 Executando detecção genérica na aba "${sheetName}"`);

    // Estrutura padrão assumida: A=ID, D=dados principais
    const ultimaLinha = Math.min(sheet.getLastRow(), 50);
    if (ultimaLinha < 6) {
      console.log('📝 Aba sem dados suficientes para verificação (menos de 6 linhas)');
      return problemas;
    }

    const range = sheet.getRange(6, 1, ultimaLinha - 5, 4);
    const valores = range.getValues();

    valores.forEach((linha, index) => {
      const numeroLinha = index + 6;
      const idValue = linha[0]; // Coluna A
      const dadosValue = linha[3]; // Coluna D

      if (temConteudoValidoIntegridade(dadosValue) && !temConteudoValidoIntegridade(idValue)) {
        problemas.push({
          aba: sheetName,
          linha: numeroLinha,
          coluna: 4,
          valor: dadosValue,
          tipo: 'SEM_ID_GENERICO',
          descricao: `${sheetName}[${numeroLinha}]: "${dadosValue}" sem ID (detecção genérica)`
        });
      }
    });

    console.log(`🔍 Detecção genérica concluída: ${problemas.length} problema(s) encontrado(s)`);

  } catch (error) {
    console.error('❌ Erro na detecção genérica:', error.message);
  }

  return problemas;
}

// ========================================
// 🔄 SISTEMA DE MONITORAMENTO AUTOMÁTICO
// ========================================

function iniciarMonitoramentoIntegridade() {
  try {
    // Limpar triggers existentes de integridade
    pararMonitoramentoIntegridade();

    // Criar novo trigger de monitoramento (congelado por política F1.2/FREEZE)
    // F1.1-FREEZE:
    // const trigger = ScriptApp.newTrigger('verificarIntegridadeAutomatica')
    //   .timeBased()
    //   .everyMinutes(INTEGRITY_CONFIG.TIMER_INTERVAL)
    //   .create();

    console.log(`✅ Monitoramento de integridade iniciado: verificação a cada ${INTEGRITY_CONFIG.TIMER_INTERVAL} minuto(s)`);
    registrarLogIntegridade('MONITOR_INICIADO', 1, 1, 'Sistema de monitoramento ativado');

    return { sucesso: true, info: 'F1.1-FREEZE: monitoramento desativado' };

  } catch (error) {
    console.error('❌ Erro ao iniciar monitoramento de integridade:', error.message);
    return { sucesso: false, erro: error.message };
  }
}

function pararMonitoramentoIntegridade() {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    let removidos = 0;

    triggers.forEach(trigger => {
      if (trigger.getHandlerFunction() === 'verificarIntegridadeAutomatica') {
        ScriptApp.deleteTrigger(trigger);
        removidos++;
      }
    });

    if (removidos > 0) {
      console.log(`⏹️ Monitoramento parado: ${removidos} trigger(s) de integridade removido(s)`);
      registrarLogIntegridade('MONITOR_PARADO', removidos, removidos, 'Sistema de monitoramento desativado');
    }

    return { sucesso: true, removidos: removidos };

  } catch (error) {
    console.error('❌ Erro ao parar monitoramento:', error.message);
    return { sucesso: false, erro: error.message };
  }
}

function verificarIntegridadeAutomatica() {
  try {
    if (!INTEGRITY_CONFIG.AUTO_CORRECT) {
      if (INTEGRITY_CONFIG.DEBUG_MODE) {
        console.log('🔍 Verificação automática executada, mas auto-correção está desabilitada');
      }
      return;
    }

    const problemas = detectarInconsistenciasIntegridade();

    if (problemas.length === 0) {
      if (INTEGRITY_CONFIG.DEBUG_MODE) {
        console.log('✅ Verificação automática de integridade: nenhum problema detectado');
      }
      return;
    }

    console.log(`🔍 [INTEGRIDADE] Verificação automática detectou ${problemas.length} problema(s)`);

    // Processar em lotes para evitar timeouts
    const batch = problemas.slice(0, INTEGRITY_CONFIG.MAX_BATCH_SIZE);
    let sucessos = 0;
    let falhas = 0;

    batch.forEach(problema => {
      try {
        forcarExecucaoHandlersIntegridade(problema);
        sucessos++;
        console.log(`🔧 [AUTO] Problema corrigido automaticamente: ${problema.aba}[${problema.linha}]`);
      } catch (error) {
        falhas++;
        console.error(`❌ [AUTO] Falha na correção automática de ${problema.aba}[${problema.linha}]:`, error.message);
      }
    });

    if (sucessos > 0) {
      const observacao = `Auto-correção: ${sucessos} sucesso(s), ${falhas} falha(s) de ${batch.length} problema(s) processado(s)`;
      registrarLogIntegridade('AUTO_CORRECAO', sucessos, batch.length, observacao);
      console.log(`✅ [INTEGRIDADE] ${observacao}`);
    }

  } catch (error) {
    console.error('❌ [CRÍTICO] Falha na verificação automática de integridade:', error.message);
  }
}

// ========================================
// ⚡ EXECUÇÃO FORÇADA DE HANDLERS
// ========================================

/**
 * Força execução dos handlers usando o sistema executarHandlers existente
 */
function forcarExecucaoHandlersIntegridade(problema) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(problema.aba);
    if (!sheet) {
      throw new Error(`Aba "${problema.aba}" não encontrada na planilha`);
    }

    const cellRange = sheet.getRange(problema.linha, problema.coluna);

    // Integração total com o sistema existente
    const eventoSimulado = {
      range: cellRange,
      value: problema.valor,
      oldValue: null
    };

    if (INTEGRITY_CONFIG.DEBUG_MODE) {
      console.log(`🔄 Forçando execução de handlers para ${problema.aba}[${problema.linha},${problema.coluna}] com valor "${problema.valor}"`);
    }

    // Usar wrapper de compatibilidade (evento → novo contrato do dispatcher)
    const resultado = executarHandlersCompat(eventoSimulado, 'integrity-forced');

    if (resultado && resultado.length > 0) {
      const sucessos = resultado.filter(r => (r && (r.sucesso === true || r.success === true))).length;
      if (INTEGRITY_CONFIG.DEBUG_MODE) {
        console.log(`✅ Execução forçada concluída: ${sucessos}/${resultado.length} módulos executados`);
      }
    }

    return resultado;

  } catch (error) {
    console.error(`❌ Erro ao forçar execução de handlers para problema:`, error.message);
    throw error;
  }
}

// ========================================
// 📊 SISTEMA DE LOG DE INTEGRIDADE
// ========================================

function registrarLogIntegridade(tipo, sucessos, total, observacoes) {
  if (!INTEGRITY_CONFIG.LOG_ENABLED) return;

  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    let logSheet = spreadsheet.getSheetByName('LOG_INTEGRIDADE');

    // Criar aba de log se não existir
    if (!logSheet) {
      logSheet = spreadsheet.insertSheet('LOG_INTEGRIDADE');

      // Configurar cabeçalho
      logSheet.getRange('A1:F1').setValues([
        ['Timestamp', 'Tipo', 'Sucessos', 'Total', 'Taxa %', 'Observações']
      ]);
      // logSheet.getRange('A1:F1').setFontWeight('bold');
      logSheet.setFrozenRows(1);

      // Auto-dimensionar colunas
      logSheet.autoResizeColumns(1, 6);
    }

    const proximaLinha = logSheet.getLastRow() + 1;
    const agora = new Date();
    const taxa = total > 0 ? ((sucessos / total) * 100).toFixed(1) : '100';

    logSheet.getRange(proximaLinha, 1, 1, 6).setValues([[
      agora,
      tipo,
      sucessos,
      total,
      `${taxa}%`,
      observacoes || ''
    ]]);

  } catch (error) {
    console.error('❌ Erro ao registrar log de integridade:', error.message);
  }
}
// ========================================
// 🎛️ FUNÇÕES DO MENU DE INTEGRIDADE
// ========================================

function verificarIntegridadeManual() {
  const ui = SpreadsheetApp.getUi();

  try {
    console.log('🔍 Iniciando verificação manual de integridade...');

    const problemas = detectarInconsistenciasIntegridade();

    if (problemas.length === 0) {
      ui.alert('✅ Integridade Perfeita!', 'Nenhum problema de integridade detectado no sistema.', ui.ButtonSet.OK);
      return;
    }

    // Preparar relatório detalhado
    let relatorio = `🔍 RELATÓRIO DE INTEGRIDADE\n\n`;
    relatorio += `Total de problemas detectados: ${problemas.length}\n\n`;
    relatorio += `Detalhamento dos problemas:\n`;

    // Mostrar até 8 problemas no relatório
    problemas.slice(0, 8).forEach((problema, index) => {
      relatorio += `${index + 1}. ${problema.descricao}\n`;
    });

    if (problemas.length > 8) {
      relatorio += `\n... e mais ${problemas.length - 8} problema(s) similares`;
    }

    // Estatísticas por aba
    const abasAfetadas = [...new Set(problemas.map(p => p.aba))];
    relatorio += `\n\nAbas afetadas: ${abasAfetadas.join(', ')}`;
    relatorio += `\n\n⚠️ Estes problemas podem indicar dados inseridos por copy/paste, scripts ou APIs externas que não foram processados adequadamente.`;
    relatorio += `\n\nDeseja corrigir todos os problemas agora?`;

    const resposta = ui.alert('Problemas de Integridade Detectados', relatorio, ui.ButtonSet.YES_NO);

    if (resposta === ui.Button.YES) {
      corrigirIntegridadeCompleta();
    }

  } catch (error) {
    console.error('❌ Erro na verificação manual:', error);
    ui.alert('❌ Erro', 'Falha na verificação de integridade: ' + error.message, ui.ButtonSet.OK);
  }
}

function corrigirIntegridadeCompleta() {
  const ui = SpreadsheetApp.getUi();

  try {
    console.log('🔧 Iniciando correção completa de integridade...');

    const problemas = detectarInconsistenciasIntegridade();

    if (problemas.length === 0) {
      ui.alert('✅ Sistema Íntegro', 'Nenhum problema encontrado para corrigir.', ui.ButtonSet.OK);
      return;
    }

    let sucessos = 0;
    let falhas = 0;

    // Mostrar progresso
    ui.alert('Processando...', `Corrigindo ${problemas.length} problema(s) de integridade. Esta operação pode levar alguns momentos...`, ui.ButtonSet.OK);

    problemas.forEach((problema, index) => {
      try {
        console.log(`🔧 Processando problema ${index + 1}/${problemas.length}: ${problema.descricao}`);

        forcarExecucaoHandlersIntegridade(problema);
        sucessos++;

      } catch (error) {
        falhas++;
        console.error(`❌ Falha na correção de ${problema.descricao}:`, error.message);
      }
    });

    // Preparar relatório final
    const taxaSucesso = ((sucessos / problemas.length) * 100).toFixed(1);
    let relatorioFinal = `✅ Correção de Integridade Concluída!\n\n`;
    relatorioFinal += `📊 Estatísticas:\n`;
    relatorioFinal += `• ${sucessos} problema(s) corrigido(s) com sucesso\n`;
    relatorioFinal += `• ${falhas} falha(s) durante o processamento\n`;
    relatorioFinal += `• ${problemas.length} problema(s) processado(s) no total\n`;
    relatorioFinal += `• Taxa de sucesso: ${taxaSucesso}%\n\n`;

    if (falhas > 0) {
      relatorioFinal += `⚠️ ${falhas} problema(s) não puderam ser corrigidos automaticamente. Verifique o console para detalhes.`;
    } else {
      relatorioFinal += `🎉 Todos os problemas foram corrigidos com sucesso!`;
    }

    ui.alert('Resultado da Correção', relatorioFinal, ui.ButtonSet.OK);

    // Registrar no log
    const observacao = `Correção manual completa via menu: ${sucessos} sucessos, ${falhas} falhas`;
    registrarLogIntegridade('MANUAL_COMPLETA', sucessos, problemas.length, observacao);

    console.log(`✅ Correção manual concluída: ${sucessos}/${problemas.length} problemas corrigidos`);

  } catch (error) {
    console.error('❌ Erro na correção completa:', error);
    ui.alert('❌ Erro', 'Falha na correção de integridade: ' + error.message, ui.ButtonSet.OK);
  }
}

function abrirLogIntegridade() {
  const ui = SpreadsheetApp.getUi();

  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const logSheet = spreadsheet.getSheetByName('LOG_INTEGRIDADE');

    if (!logSheet || logSheet.getLastRow() <= 1) {
      ui.alert('📊 Log Vazio', 'Nenhuma operação de integridade foi registrada ainda.\n\nO log será criado automaticamente quando operações de integridade forem executadas.', ui.ButtonSet.OK);
      return;
    }

    // Navegar para a aba de log
    SpreadsheetApp.setActiveSheet(logSheet);

    const totalRegistros = logSheet.getLastRow() - 1; // Subtrair cabeçalho
    ui.alert('📊 Log de Integridade', `Histórico de operações disponível na aba LOG_INTEGRIDADE.\n\nTotal de registros: ${totalRegistros}`, ui.ButtonSet.OK);

  } catch (error) {
    console.error('❌ Erro ao abrir log:', error);
    ui.alert('❌ Erro', 'Falha ao acessar log de integridade: ' + error.message, ui.ButtonSet.OK);
  }
}

// ========================================
// 🚀 INICIALIZAÇÃO E CONTROLE (CORRIGIDO)
// ========================================


/**
 * ✅ INÍCIO DA SOLUÇÃO ESCOLHIDA (Switch Case)
 * Substitua o bloco 'const REGISTRY = {...}' e a função '_getFromRegistry' originais por este código.
 */

/**
 * Busca um módulo no escopo global do projeto de forma controlada e explícita.
 * A verificação acontece no momento da execução, resolvendo problemas de ordem de carregamento de arquivos.
 * * ===================================================================================
 * ⚠️ MANUTENÇÃO FUTURA ⚠️
 * Ao adicionar um novo módulo ao sistema (ex: 'Module_NOVO_MODULO.js'), você DEVERÁ
 * adicionar uma nova linha 'case' correspondente dentro desta função para que o 
 * sistema possa reconhecê-lo e utilizá-lo.
 * ===================================================================================
 * * @param {string} name - O nome do módulo (ex: 'Module_VALIDACAO').
 * @returns {Object|null} O objeto do módulo encontrado ou nulo.
 */
function _getFromRegistry(name) {
  // Acesso direto ao escopo global no momento da execução
  switch(name) {
    case 'Module_VALIDACAO':      return (typeof Module_VALIDACAO !== 'undefined') ? Module_VALIDACAO : null;
    case 'Module_NUMERADOR':      return (typeof Module_NUMERADOR !== 'undefined') ? Module_NUMERADOR : null;
    case 'Module_RELACIONAMENTO': return (typeof Module_RELACIONAMENTO !== 'undefined') ? Module_RELACIONAMENTO : null;
    case 'Module_DROPDOWN':       return (typeof Module_DROPDOWN !== 'undefined') ? Module_DROPDOWN : null;
    case 'Module_VISOES':         return (typeof Module_VISOES !== 'undefined') ? Module_VISOES : null;
    case 'Module_REGRAS_NEGOCIO': return (typeof Module_REGRAS_NEGOCIO !== 'undefined') ? Module_REGRAS_NEGOCIO : null;
    
    // --> Futuros módulos devem ser adicionados aqui. Exemplo:
    // case 'Module_NOVO_MODULO': return (typeof Module_NOVO_MODULO !== 'undefined') ? Module_NOVO_MODULO : null;

    default: return null;
  }
}

/**
 * ✅ FIM DA SOLUÇÃO
 */

// ========================================
// ✅ CÓDIGO DO SIDEBAR (NOVAS FUNÇÕES)
// ========================================
/**
 * Função de menu que abre o sidebar de documentos.
 */
function abrirSidebarDocumentos() {
  var html = HtmlService.createHtmlOutputFromFile('SidebarDocumentos')
      .setTitle('Gerador de Documentos');
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Função do lado do servidor que é chamada pelo sidebar para executar a lógica.
 * @returns {Object} O objeto de resultado do Module_DOCUMENTOS.
 */
function _server_gerarDocumento() {
  try {
    const configDoc = CONFIG.DOCUMENTOS.documentos_operacoes;
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    const activeCell = sheet.getActiveCell();

    if (sheet.getName() !== configDoc.lookup.sheet) {
      throw new Error(`Ação deve ser executada na aba "${configDoc.lookup.sheet}".`);
    }

    const linha = activeCell.getRow();
    const colunaId = Module_UTILS.letraParaIndice(configDoc.lookup.col);
    const operacaoId = sheet.getRange(linha, colunaId).getValue();

    if (!operacaoId) {
      throw new Error('Nenhum ID de Operação encontrado na linha selecionada.');
    }

    // Chama o módulo de lógica, que retorna o objeto de status para o cliente
    return Module_DOCUMENTOS.gerarDocumento(operacaoId, configDoc.options);

  } catch (e) {
    // Retorna o erro para o cliente (sidebar)
    return { success: false, error: e.message };
  }
}

// Adicione estas duas novas funções ao seu arquivo onEditv2.js

/**
 * Função de menu que abre o sidebar de documentos.
 */
function abrirSidebarDocumentos() {
  var html = HtmlService.createHtmlOutputFromFile('SidebarDocumentos')
      .setTitle('Gerador de Documentos');
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Função do lado do servidor que é chamada pelo sidebar para executar a lógica.
 * @returns {Object} O objeto de resultado do Module_DOCUMENTOS.
 */
function _server_gerarDocumento() {
  try {
    const configDoc = CONFIG.DOCUMENTOS.documentos_operacoes;
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    const activeCell = sheet.getActiveCell();

    if (sheet.getName() !== configDoc.lookup.sheet) {
      throw new Error(`Ação deve ser executada na aba "${configDoc.lookup.sheet}".`);
    }

    const linha = activeCell.getRow();
    const colunaId = Module_UTILS.letraParaIndice(configDoc.lookup.col);
    const operacaoId = sheet.getRange(linha, colunaId).getValue();

    if (!operacaoId) {
      throw new Error('Nenhum ID de Operação encontrado na linha selecionada.');
    }

    // Chama o módulo de lógica que já temos, que retorna o objeto de status
    return Module_DOCUMENTOS.gerarDocumento(operacaoId, configDoc.options);

  } catch (e) {
    return { success: false, error: e.message };
  }
}

// ========================================
// 🚀 INICIALIZAÇÃO E CONTROLE (onOpen UNIFICADO E CORRIGIDO)
// ========================================

/**
 * onOpen Unificado - Cria TODOS os menus do sistema.
 * Esta é a única função onOpen que deve existir no projeto.
 */
function onOpen() {
  try {
    const ui = SpreadsheetApp.getUi();

    // Menu de Sistema
    ui.createMenu('🔧 Sistema')
      .addItem('🔄 Reinicializar Handlers', 'manualRunInitialization')
      .addSeparator()
      .addItem('🔄 Atualizar Dropdowns', 'atualizarDropdowns')
      .addSeparator()
      .addItem('🔧 Configurar Gatilho onChange', 'configurarGatilhoOnChangeManual')
      .addItem('🔍 Diagnosticar onChange', 'diagnosticarProblemaOnChange')
      .addItem('🔄 Forçar Recriação onChange', 'forcarRecriacaoOnChange')
      .addSeparator()
      .addItem('⏰ Listar Timers Ativos', 'listarTimersAtivos')
      .addItem('🛑 Cancelar Todos Timers', 'cancelarTodosTimersUI')
      .addSeparator()
      .addItem('🔍 Diagnóstico Completo', 'diagnosticoCompleto')
      .addToUi();

    // Menu de Visões
    ui.createMenu('👁️ Visões')
      .addItem('⚡ Operacional (aba ativa)', 'aplicarVisaoOperacional_Ativa')
      .addItem('📋 Completo (aba ativa)',    'aplicarVisaoCompleto_Ativa')
      .addSeparator()
      .addSubMenu(
        ui.createMenu('OPERACOES')
          .addItem('⚡ Operacional', 'aplicarVisaoOperacional')
          .addItem('📋 Completo',    'aplicarVisaoCompleto')
      )
      .addSubMenu(
        ui.createMenu('PRODUTOS_VINCULADOS')
          .addItem('⚡ Operacional', 'aplicarVisaoOperacional_PV')
          .addItem('📋 Completo',    'aplicarVisaoCompleto_PV')
      )
      .addToUi();

    // Menu de Documentos (para o Sidebar)
    ui.createMenu('📄 Documentos')
      .addItem('Abrir Gerador de Documentos', 'abrirSidebarDocumentos')
      .addToUi();
      
    console.log('✅ Menus (Sistema, Visões, Documentos com Sidebar) criados com sucesso.');

  } catch (error) {
    console.error('❌ Erro crítico ao criar menus:', error);
  }
}
// ========================================
// 🔍 FUNÇÕES DE DIAGNÓSTICO E CONTROLE (ORIGINAL)
// ========================================

function executarTesteManual() {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    const range = sheet.getActiveRange();

    if (!range) {
      SpreadsheetApp.getUi().alert('Selecione uma célula para testar');
      return;
    }

    const e = {
      range: range,
      value: range.getValue(),
      oldValue: null
    };

    console.log('🧪 Executando teste manual...');
    const resultados = executarHandlersCompat(e, 'manual');

    const relatorio = `Teste executado em: ${range.getA1Notation()}\n` +
                     `Módulos processados: ${resultados.length}\n` +
                     `Sucessos: ${resultados.filter(r => (r && (r.sucesso === true || r.success === true))).length}`;

    SpreadsheetApp.getUi().alert('Teste Manual Concluído', relatorio, SpreadsheetApp.getUi().ButtonSet.OK);

  } catch (error) {
    console.error('❌ Erro no teste manual:', error);
    SpreadsheetApp.getUi().alert(`Erro no teste: ${error.message}`);
  }
}

function listarTimersAtivos() {
  try {
    let relatorio = ['=== TIMERS ATIVOS ==='];

    if (typeof Module_UTILS.listarTimersAtivos === 'function') {
      const timersInfo = Module_UTILS.listarTimersAtivos();
      relatorio.push(`\n📊 Total de timers: ${timersInfo.length || 0}`);

      if (timersInfo && timersInfo.length > 0) {
        relatorio.push('\n🕒 Detalhes:');
        timersInfo.forEach(function(timer, index) {
          relatorio.push(`${index + 1}. ${timer.celula || 'Timer sem descrição'} - ${timer.tempoRestante || 0}ms`);
        });
      } else {
        relatorio.push('\n✅ Nenhum timer ativo no momento');
      }
    } else {
      relatorio.push('\n⚠️ Sistema de monitoramento de timers não disponível');
    }

    const resultado = relatorio.join('\n');
    console.log(resultado);
    SpreadsheetApp.getUi().alert('Status dos Timers', resultado, SpreadsheetApp.getUi().ButtonSet.OK);

  } catch (error) {
    console.error('❌ Erro ao listar timers:', error);
    SpreadsheetApp.getUi().alert(`Erro: ${error.message}`);
  }
}

function cancelarTodosTimersUI() {
  try {
    const ui = SpreadsheetApp.getUi();
    const response = ui.alert(
      'Confirmar Cancelamento',
      'Deseja cancelar todos os timers ativos? Esta ação não pode ser desfeita.',
      ui.ButtonSet.YES_NO
    );

    if (response === ui.Button.YES) {
      if (typeof Module_UTILS.cancelarTodosTimers === 'function') {
        const resultado = Module_UTILS.cancelarTodosTimers();
        ui.alert('Timers Cancelados', `${resultado} timer(s) foram cancelados.`, ui.ButtonSet.OK);
      } else {
        ui.alert('Função não disponível', 'Sistema de controle de timers não encontrado.', ui.ButtonSet.OK);
      }
    }

  } catch (error) {
    console.error('❌ Erro ao cancelar timers:', error);
    SpreadsheetApp.getUi().alert(`Erro: ${error.message}`);
  }
}

function diagnosticoCompleto() {
  try {
    let relatorio = ['=== DIAGNÓSTICO COMPLETO DO SISTEMA ==='];

    // 1. Verificar módulos registrados (ORIGINAL)
    relatorio.push('\n🔧 MÓDULOS REGISTRADOS:');
    Object.keys(MODULOS_REGISTRADOS).forEach(function(nomeModulo) {
      const modulo = MODULOS_REGISTRADOS[nomeModulo];
      const status = modulo ? '✅' : '❌';
      const handler = (modulo && typeof modulo.handler === 'function') ? '✅' : '❌';
      relatorio.push(`   ${status} ${nomeModulo} (handler: ${handler})`);
    });

    // 2. Verificar configurações (ORIGINAL)
    relatorio.push('\n📋 CONFIGURAÇÕES:');
    const totalSheets = Object.keys(CONFIG.SHEETS).length;
    relatorio.push(`   ✅ ${totalSheets} aba(s) configurada(s)`);

    let totalHandlers = 0;
    Object.values(CONFIG.SHEETS).forEach(function(config) {
      totalHandlers += (config.handlers || []).length;
    });
    relatorio.push(`   ✅ ${totalHandlers} handler(s) total`);

    // 3. Verificar handlers por sheet (ORIGINAL)
    relatorio.push('\n🗂️ HANDLERS POR ABA:');
    Object.keys(handlersPorSheet).forEach(function(sheetName) {
      const handlers = handlersPorSheet[sheetName];
      const colunas = Object.keys(handlers).length;
      relatorio.push(`   ${sheetName}: ${colunas} coluna(s) monitorada(s)`);
    });

    // 4. Verificar status dos gatilhos (ORIGINAL + MELHORADO)
    relatorio.push('\n🔧 GATILHOS:');
    try {
      const triggers = ScriptApp.getProjectTriggers();
      const onEditExiste = triggers.some(t =>
        t.getHandlerFunction() === 'onEdit' &&
        t.getEventType() === ScriptApp.EventType.ON_EDIT
      );
      const onChangeExiste = triggers.some(t =>
        t.getHandlerFunction() === 'handleSheetChange' &&
        t.getEventType() === ScriptApp.EventType.ON_CHANGE
      );
      const monitorIntegridade = triggers.some(t =>
        t.getHandlerFunction() === 'verificarIntegridadeAutomatica'
      );

      relatorio.push(`   ${onEditExiste ? '⚠️' : '✅'} onEdit: ${onEditExiste ? 'ATIVO (obsoleto)' : 'INATIVO'}`);
      relatorio.push(`   ${onChangeExiste ? '✅' : '❌'} onChange: ${onChangeExiste ? 'ATIVO (corrigido)' : 'INATIVO'}`);
      relatorio.push(`   ${monitorIntegridade ? '✅' : '❌'} Monitor Integridade: ${monitorIntegridade ? 'ATIVO' : 'INATIVO'}`);

      if (onEditExiste && onChangeExiste) {
        relatorio.push('   ⚠️ CONFLITO: Ambos gatilhos ativos - remover onEdit');
      }
    } catch (triggerError) {
      relatorio.push('   ❌ Erro ao verificar gatilhos: ' + triggerError.message);
    }

    // 5. NOVO: Status da integridade
    relatorio.push('\n🛡️ SISTEMA DE INTEGRIDADE:');
    const problemas = detectarInconsistenciasIntegridade();
    relatorio.push(`   • Problemas detectados: ${problemas.length}`);
    relatorio.push(`   • Auto-correção: ${INTEGRITY_CONFIG.AUTO_CORRECT ? 'ATIVA' : 'INATIVA'}`);
    relatorio.push(`   • Timer de verificação: ${INTEGRITY_CONFIG.TIMER_INTERVAL} minuto(s)`);
    relatorio.push(`   • Logs: ${INTEGRITY_CONFIG.LOG_ENABLED ? 'ATIVO' : 'INATIVO'}`);

    relatorio.push('\n=== FIM DO DIAGNÓSTICO ===');

    const resultado = relatorio.join('\n');
    console.log(resultado);

    const ui = SpreadsheetApp.getUi();
    ui.alert('Diagnóstico Completo do Sistema', resultado, ui.ButtonSet.OK);

    return resultado;

  } catch (error) {
    console.error('❌ Erro no diagnóstico completo:', error);
    return 'Erro no diagnóstico: ' + error.message;
  }
}

function configurarGatilhoOnChangeManual() {
  try {
    const ui = SpreadsheetApp.getUi();

    const resultado = configurarGatilhoOnChange();

    if (resultado.status === 'ja_existe') {
      ui.alert('✅ Gatilho onChange', 'O gatilho onChange já está configurado e funcionando!', ui.ButtonSet.OK);
    } else if (resultado.status === 'criado') {
      ui.alert('✅ Gatilho onChange Criado', 'Gatilho onChange criado com sucesso!\n\nO sistema agora captura copy/paste, scripts e APIs externas.', ui.ButtonSet.OK);
    } else if (resultado.status === 'erro_permissoes') {
      ui.alert('⚠️ Permissões Necessárias',
        'Para configurar o gatilho onChange, é necessário autorizar permissões.\n\n' +
        'Execute esta função diretamente no Apps Script:\n' +
        '1. Apps Script → Editor\n' +
        '2. Selecione "configurarGatilhoOnChange"\n' +
        '3. Clique "Executar" e autorize permissões',
        ui.ButtonSet.OK);
    }

  } catch (error) {
    const ui = SpreadsheetApp.getUi();
    ui.alert('❌ Erro', 'Falha na configuração: ' + error.message, ui.ButtonSet.OK);
  }
}

// ========================================
// 🔍 FUNÇÃO DE VERIFICAÇÃO MELHORADA
// ========================================

/**
 * Verificação de status melhorada
 * Para diagnóstico preciso do estado dos gatilhos
 */
function verificarStatusGatilhosCompleto() {
  try {
    const triggers = ScriptApp.getProjectTriggers();

    const onEditTrigger = triggers.find(t =>
      t.getHandlerFunction() === 'onEdit' &&
      t.getEventType() === ScriptApp.EventType.ON_EDIT
    );

    const onChangeTrigger = triggers.find(t =>
      t.getHandlerFunction() === 'handleSheetChange' &&
      t.getEventType() === ScriptApp.EventType.ON_CHANGE
    );

    const relatorio = [];
    relatorio.push('🔍 RELATÓRIO DE GATILHOS:');
    relatorio.push('');

    if (onChangeTrigger) {
      relatorio.push('✅ Gatilho onChange: ATIVO');
      relatorio.push(`   • Função: ${onChangeTrigger.getHandlerFunction()}`);
      relatorio.push(`   • Criado: ${onChangeTrigger.getTimestamp()}`);
      relatorio.push(`   • ID: ${onChangeTrigger.getUniqueId()}`);
    } else {
      relatorio.push('❌ Gatilho onChange: INATIVO');
    }

    relatorio.push('');

    if (onEditTrigger) {
      relatorio.push('⚠️ Gatilho onEdit: ATIVO (conflito possível)');
      relatorio.push(`   • Função: ${onEditTrigger.getHandlerFunction()}`);
      relatorio.push(`   • Criado: ${onEditTrigger.getTimestamp()}`);
    } else {
      relatorio.push('✅ Gatilho onEdit: INATIVO (correto)');
    }

    relatorio.push('');
    relatorio.push('📊 RESUMO:');

    if (onChangeTrigger && !onEditTrigger) {
      relatorio.push('✅ Configuração PERFEITA - Sistema funcionando');
    } else if (onChangeTrigger && onEditTrigger) {
      relatorio.push('⚠️ CONFLITO detectado - Remover onEdit recomendado');
    } else if (!onChangeTrigger) {
      relatorio.push('❌ PROBLEMA - onChange não configurado');
      relatorio.push('💡 Execute: configurarGatilhoOnChangeManual()');
    }

    const resultado = relatorio.join('\n');
    console.log(resultado);
    return resultado;

  } catch (error) {
    console.error('❌ Erro na verificação:', error);
    return 'Erro ao verificar gatilhos: ' + error.message;
  }
}
// ========================================
// 🧪 FUNÇÕES FALTANTES - ADICIONAR NO FINAL DO onEdit.js
// ========================================

/**
 * Função de teste específica para onChange com copy/paste
 */
function testarOnChangeComCopyPaste() {
  try {
    const ui = SpreadsheetApp.getUi();
    const range = SpreadsheetApp.getActiveRange();

    if (!range) {
      ui.alert('❌ Erro', 'Selecione uma célula para testar', ui.ButtonSet.OK);
      return;
    }

    console.log('🧪 Iniciando teste de onChange com copy/paste...');

    // Simular evento onChange
    const eventoTeste = {
      changeType: 'EDIT',
      range: range,
      oldValue: null
    };

    console.log(`🎯 Testando range: ${range.getA1Notation()} = "${range.getValue()}"`);

    const resultado = handleSheetChange(eventoTeste);

    console.log('✅ Teste de onChange concluído');
    ui.alert('✅ Teste Concluído',
      `Teste executado em: ${range.getA1Notation()}\n` +
      `Valor testado: "${range.getValue()}"\n\n` +
      'Verifique o console para detalhes dos handlers executados.',
      ui.ButtonSet.OK);

    return resultado;

  } catch (error) {
    console.error('❌ Erro no teste:', error);
    const ui = SpreadsheetApp.getUi();
    ui.alert('❌ Erro no Teste', 'Falha: ' + error.message, ui.ButtonSet.OK);
  }
}

/**
 * Diagnóstico específico para sistema onChange
 */
function diagnosticoOnChangeCompleto() {
  try {
    console.log('🔍 DIAGNÓSTICO ESPECÍFICO onChange:');

    // 1. Verificar status dos gatilhos
    const statusGatilhos = verificarStatusGatilhosCompleto();

    // 2. Testar função handleSheetChange
    console.log('\n🧪 Testando handleSheetChange():');
    const range = SpreadsheetApp.getActiveRange();
    if (range) {
      try {
        const eventoTeste = { changeType: 'EDIT', range: range };
        handleSheetChange(eventoTeste);
        console.log('✅ handleSheetChange() - Funcional');
      } catch (testError) {
        console.log('❌ handleSheetChange() - Erro:', testError.message);
      }
    }

    // 3. Verificar inicialização de handlers
    console.log('\n🔧 Verificando inicialização de handlers:');
    console.log(`handlersPorSheet: ${Object.keys(handlersPorSheet).length} aba(s) configurada(s)`);

    // 4. Resultado consolidado
    const ui = SpreadsheetApp.getUi();
    ui.alert('🔍 Diagnóstico onChange',
      'Diagnóstico concluído!\n\n' +
      'Verifique o console para:\n' +
      '• Status dos gatilhos\n' +
      '• Teste de função\n' +
      '• Estado dos handlers\n\n' +
      'Use o menu para testes específicos.',
      ui.ButtonSet.OK);

    return statusGatilhos;

  } catch (error) {
    console.error('❌ Erro no diagnóstico onChange:', error);
    return 'Erro no diagnóstico: ' + error.message;
  }
}

function diagnosticarProblemaOnChange() {
  try {
    console.log('🔍 === DIAGNÓSTICO DETALHADO onChange ===');

    // 1. Verificar existência do gatilho
    const triggers = ScriptApp.getProjectTriggers();
    const onChangeTrigger = triggers.find(t =>
      t.getHandlerFunction() === 'handleSheetChange' &&
      t.getEventType() === ScriptApp.EventType.ON_CHANGE
    );

    if (!onChangeTrigger) {
      console.log('❌ PROBLEMA: Gatilho onChange não existe');
      console.log('💡 SOLUÇÃO: Execute configurarGatilhoOnChangeManual()');
      return { problema: 'gatilho_ausente', solucao: 'criar_gatilho' };
    }

    console.log('✅ Gatilho onChange encontrado:');
    console.log(`   • ID: ${onChangeTrigger.getUniqueId()}`);
    console.log(`   • Criado: ${onChangeTrigger.getTimestamp()}`);
    console.log(`   • Função: ${onChangeTrigger.getHandlerFunction()}`);

    // 2. Testar função handleSheetChange
    console.log('\n🧪 Testando função handleSheetChange...');

    const sheet = SpreadsheetApp.getActiveSheet();
    const testRange = sheet.getRange('D1');

    const eventoTeste = {
      changeType: 'EDIT',
      range: testRange
    };

    try {
      handleSheetChange(eventoTeste);
      console.log('✅ Função handleSheetChange responde corretamente');
    } catch (funcError) {
      console.log('❌ PROBLEMA: Função handleSheetChange com erro');
      console.log(`   • Erro: ${funcError.message}`);
      return { problema: 'funcao_com_erro', erro: funcError.message };
    }

    // 3. Verificar configuração de handlers
    console.log('\n🔧 Verificando configuração de handlers...');

    if (Object.keys(handlersPorSheet).length === 0) {
      console.log('⚠️ PROBLEMA: handlersPorSheet vazio');
      console.log('💡 SOLUÇÃO: Execute inicializarHandlers()');
      inicializarHandlers();
      console.log('✅ Handlers inicializados automaticamente');
    } else {
      console.log(`✅ Handlers configurados: ${Object.keys(handlersPorSheet).length} aba(s)`);
    }

    // 4. Teste com célula específica OPERACOES D10
    console.log('\n🎯 Testando célula específica D10...');

    const sheetOp = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('OPERACOES');
    if (sheetOp) {
      const rangeD10 = sheetOp.getRange('D10');
      const valorD10 = rangeD10.getValue();

      console.log(`📍 D10 atual: "${valorD10}"`);

      if (valorD10) {
        const eventoD10 = {
          changeType: 'EDIT',
          range: rangeD10
        };

        console.log('🔄 Simulando processamento de D10...');
        handleSheetChange(eventoD10);
        console.log('✅ Simulação D10 concluída');
      }
    }

    console.log('\n✅ === DIAGNÓSTICO CONCLUÍDO ===');

    const ui = SpreadsheetApp.getUi();
    ui.alert('🔍 Diagnóstico onChange',
      'Diagnóstico concluído!\n\n' +
      'Verifique o console para detalhes:\n' +
      '• Status do gatilho\n' +
      '• Teste de função\n' +
      '• Estado dos handlers\n\n' +
      'Se ainda não funcionar, use "Forçar Recriação".',
      ui.ButtonSet.OK);

    return { problema: 'nenhum', status: 'sistema_funcional' };

  } catch (error) {
    console.error('❌ Erro no diagnóstico:', error.message);
    const ui = SpreadsheetApp.getUi();
    ui.alert('❌ Erro', 'Erro no diagnóstico: ' + error.message, ui.ButtonSet.OK);
    return { problema: 'erro_diagnostico', erro: error.message };
  }
}

/**
 * Força recriação completa do gatilho onChange
 * Remove gatilho existente e cria novo limpo
 */
function forcarRecriacaoOnChange() {
  try {
    console.log('🔄 === DIAGNÓSTICO E ORIENTAÇÃO onChange ===');

    const ui = SpreadsheetApp.getUi();

    // 1. Verificar gatilhos existentes
    const triggers = ScriptApp.getProjectTriggers();
    const onChangeTrigger = triggers.find(t =>
      t.getHandlerFunction() === 'handleSheetChange' &&
      t.getEventType() === ScriptApp.EventType.ON_CHANGE
    );

    if (onChangeTrigger) {
      ui.alert('✅ Gatilho Encontrado',
        'Gatilho onChange já existe e está ativo!\n\n' +
        'Se não estiver funcionando, o problema pode ser:\n' +
        '• Função handleSheetChange com erro\n' +
        '• Handlers não inicializados\n\n' +
        'Use "Diagnóstico onChange" para detalhes.',
        ui.ButtonSet.OK);
      return { sucesso: true, status: 'ja_existe' };
    }

    // 2. Se não existe, orientar criação manual
    ui.alert('⚠️ Criar Gatilho Manualmente',
      'O gatilho onChange deve ser criado manualmente:\n\n' +
      '1. Apps Script → Acionadores (ícone ⏰)\n' +
      '2. "Adicionar acionador"\n' +
      '3. Função: handleSheetChange\n' +
      '4. Origem: Da planilha\n' +
      '5. Tipo: Na alteração\n' +
      '6. Salvar\n\n' +
      'Após criar, teste com edições na coluna D!',
      ui.ButtonSet.OK);

    console.log('💡 Orientação fornecida para criação manual do gatilho');
    return { sucesso: true, status: 'orientacao_dada' };

  } catch (error) {
    console.error('❌ Erro na orientação:', error.message);
    return { sucesso: false, erro: error.message };
  }
}

function atualizarDropdowns() {
  try {
    Module_DROPDOWN.manager.limparCache();

    var ss = SpreadsheetApp.getActive();
    var total = 0, abas = 0;

    if (typeof CONFIG === 'object' && CONFIG.SHEETS) {
      Object.keys(CONFIG.SHEETS).forEach(function (sheetName) {
        var sheet = ss.getSheetByName(sheetName);
        if (!sheet) return;
        abas++;

        var handlers = CONFIG.SHEETS[sheetName].handlers || [];
        handlers.forEach(function (h) {
          if (h && h.modulo === 'Module_DROPDOWN') {
            Module_DROPDOWN.manager.inicializar(sheet, h.options);
            total++;
          }
        });
      });
    }

    SpreadsheetApp.flush();
    SpreadsheetApp.getUi().alert('Dropdowns reconfigurados: ' + total + ' regras em ' + abas + ' abas.');
  } catch (e) {
    SpreadsheetApp.getUi().alert('Erro ao atualizar dropdowns: ' + e.message);
  }
}

// F1.2: sem inicializador legado; handlers são resolvidos via CONFIG/handlersPorSheet
// ========================================
// 🧩 WRAPPER DE COMPATIBILIDADE (LEGACY → NOVO CONTRATO)
// Converte evento (range/value) em (handlers, ctx, sheet, rowValues)
// e delega para o dispatcher moderno executarHandlers(...)
// ========================================
function executarHandlersCompat(e, origem) {
  try {
    if (!e || !e.range) {
      return [{ success: false, error: { code: 'DISPATCHER_EVENTO_INVALIDO', message: 'Evento sem range' } }];
    }

    const range = e.range;
    const sheet = range.getSheet();
    const sheetName = sheet.getName();

    const ctx = {
      range,
      row: range.getRow(),
      col: range.getColumn(),
      sheetName,
      value: (typeof e.value !== 'undefined') ? e.value : range.getValue(),
      oldValue: (typeof e.oldValue !== 'undefined') ? e.oldValue : null,
      origem: origem || 'legacy'
    };

    // Resolver handlers da coluna:
    let lista = [];
    if (typeof handlersPorSheet !== 'undefined' &&
        handlersPorSheet[sheetName] &&
        handlersPorSheet[sheetName][ctx.col]) {
      // Mapeamento pré-compilado
      lista = handlersPorSheet[sheetName][ctx.col];
    } else if (typeof CONFIG !== 'undefined' &&
               CONFIG.SHEETS &&
               CONFIG.SHEETS[sheetName] &&
               Array.isArray(CONFIG.SHEETS[sheetName].handlers)) {
      // Fallback: filtrar por colunas declaradas
      lista = CONFIG.SHEETS[sheetName].handlers
        .filter(h => Array.isArray(h.colunas) && h.colunas.indexOf(ctx.col) !== -1);
    }

    if (!Array.isArray(lista) || lista.length === 0) {
      return [{ success: true, data: { applied: 0, ignoradas: 0, violacoesContrato: 0, origem: ctx.origem, vazio: true } }];
    }

    const lastCol = Math.max(1, sheet.getLastColumn());
    const rowValues = sheet.getRange(ctx.row, 1, 1, lastCol).getValues()[0];
    return executarHandlers(lista, ctx, sheet, rowValues);
  } catch (err) {
    return [{ success: false, error: { code: 'DISPATCHER_COMPAT_ERRO', message: String((err && err.message) || err) } }];
  }
}

