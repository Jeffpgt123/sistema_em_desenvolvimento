/**
 * Module_RELACIONAMENTO.js - VERSÃO CORRIGIDA
 * @version 3.2-DropdownCorrigido
 * @description Relacionamento entre abas com interface limpa e correção do cenário 3
 * 
 * ✅ CORREÇÕES IMPLEMENTADAS:
 * 1. Cenário 3 (múltiplos resultados) - Return completo com estrutura dropdown
 * 2. Conversão para String garantida nas listas de dropdown
 * 3. Validação arquitetural - apenas retorna dados, não cria interface
 */

var Module_RELACIONAMENTO = (function() {
  const MODULO_INFO = { 
    nome: 'Module_RELACIONAMENTO', 
    versao: '3.2-DropdownCorrigido',
    descricao: 'Relacionamento entre abas com interface limpa e ações delegadas - Dropdown corrigido' 
  };
  
  const _cache = { indices: new Map(), habilitado: true };

  // ═══════════════════════════════════════════════════════════════════
  // 🔧 FUNÇÕES AUXILIARES - Convertors e Indexação
  // ═══════════════════════════════════════════════════════════════════
  
  function _colIdParaIndice(colId) {
    if (typeof colId === 'number') return colId - 1;
    if (typeof colId !== 'string') return 0;
    
    let indice = 0;
    for (let i = 0; i < colId.length; i++) {
      indice = indice * 26 + (colId.charCodeAt(i) - 64);
    }
    return indice - 1;
  }

  function _construirIndiceBusca(abaFonte, colunaChave) {
    const chaveCache = `${abaFonte}[${colunaChave}]`;
    
    if (_cache.habilitado && _cache.indices.has(chaveCache)) {
      console.log(`✅ Índice em cache: ${chaveCache}`);
      return _cache.indices.get(chaveCache);
    }

    console.log(`🔄 Construindo novo índice para ${chaveCache}`);
    const planilha = SpreadsheetApp.getActiveSpreadsheet();
    const aba = planilha.getSheetByName(abaFonte);
    
    if (!aba) {
      console.error(`❌ Aba "${abaFonte}" não encontrada`);
      return new Map();
    }

    const dados = aba.getDataRange().getValues();
    const indiceColuna = _colIdParaIndice(colunaChave);
    const indice = new Map();

    for (let i = 1; i < dados.length; i++) {
      const chave = String(dados[i][indiceColuna] || '').toLowerCase().trim();
      if (chave) {
        if (!indice.has(chave)) {
          indice.set(chave, []);
        }
        indice.get(chave).push({ linha: i + 1, dados: dados[i] });
      }
    }

    if (_cache.habilitado) {
      _cache.indices.set(chaveCache, indice);
      console.log(`💾 Índice salvo no cache: ${indice.size} chaves encontradas`);
    }

    return indice;
  }

  function _executarBuscaInteligente(termo, indice, cfgCampo) {
    const termoLimpo = String(termo).toLowerCase().trim();
    const termoNumerico = termoLimpo.replace(/\D/g, '');
    let resultados = indice.get(termoLimpo) || [];

    // Busca numérica se não encontrou resultado exato
    if (resultados.length === 0 && termoNumerico) {
      for (const [chave, registros] of indice.entries()) {
        const chaveNumerica = chave.replace(/\D/g, '');
        if (chaveNumerica === termoNumerico) {
          resultados.push(...registros);
          break;
        }
      }
    }

    // Busca parcial se habilitada e sem resultados anteriores
    if (resultados.length === 0 && cfgCampo.sugestaoParcial) {
      for (const [chave, registros] of indice.entries()) {
        if (chave.includes(termoLimpo)) {
          resultados.push(...registros);
          if (resultados.length >= (cfgCampo.maxSugestoes || 8)) break;
        }
      }
    }

    return resultados.slice(0, cfgCampo.maxSugestoes || 8);
  }

  function _prepararDropdownSugestoes(resultados, cfgCampo) {
    return resultados.map(resultado => {
      const linha = resultado.dados;
      const opcao = {};
      
      // Prepara dados para dropdown baseado nas colunas de destino
      Object.entries(cfgCampo.colunasDestino).forEach(([dest, orig]) => {
        opcao[dest] = linha[_colIdParaIndice(orig)];
      });
      
      return {
        texto: linha[_colIdParaIndice(cfgCampo.colunaChaveFonte)],
        valor: opcao,
        linha: resultado.linha
      };
    });
  }

  // ═══════════════════════════════════════════════════════════════════
  // ✅ FUNÇÃO PRINCIPAL CORRIGIDA - HANDLER
  // ═══════════════════════════════════════════════════════════════════
  
  function handler(e, options, rowValues) {
    const linha = e.range.getRow();
    const colEdit = e.range.getColumn();
    const campos = options.campos || [];

    for (const cfgCampo of campos) {
      if (_colIdParaIndice(cfgCampo.colunaDisparo) + 1 !== colEdit) continue;
      
      const chave = rowValues[_colIdParaIndice(cfgCampo.colunaDisparo)];
      console.log(`🔗 RELACIONAMENTO: Processando chave "${chave}" na linha ${linha}`);

      // --- CENÁRIO 1: CAMPO VAZIO - LIMPEZA COORDENADA ---
      if (!chave || `${chave}`.trim() === '') {
        // Gerar ações de limpeza apenas para as colunas de destino mapeadas
        const acoesDeLimpeza = Object.keys(cfgCampo.colunasDestino || {}).map(dest => {
          const destNum = typeof dest === 'number' ? dest : parseInt(dest, 10);
          if (!destNum || destNum < 1) return null;
          return { tipo: 'clearContent', linha, coluna: destNum };
        }).filter(Boolean);

        return {
          success: true,
          actions: acoesDeLimpeza
        };
      }

      // --- EXECUÇÃO DA BUSCA ---
      const indice = _construirIndiceBusca(cfgCampo.abaFonte, cfgCampo.colunaChaveFonte);
      const resultados = _executarBuscaInteligente(chave, indice, cfgCampo);

      // --- CENÁRIO 2: UM RESULTADO ENCONTRADO (EXATO OU PARCIAL) - AÇÃO COMPLETA ---
      if (resultados.length === 1) {
        console.log(`✅ Resultado único encontrado - aplicando preenchimento completo`);
        const resultadoUnico = resultados[0];
        const dadosDoResultado = resultadoUnico.dados;
      
        // Prepara ações de preenchimento para TODAS as colunas de destino
        const acoesDePreenchimento = Object.entries(cfgCampo.colunasDestino).map(([dest, orig]) => {
          const destNum = typeof dest === 'number' ? dest : parseInt(dest);
          const valorOriginal = dadosDoResultado[_colIdParaIndice(orig)];
          return {
            tipo: 'setValue',
            linha: linha,
            coluna: destNum,
            valor: valorOriginal || ''
          };
        });
        
        // *** INÍCIO DA ADIÇÃO CRÍTICA ***
        // Adiciona a ação para auto-completar a própria célula que o usuário editou,
        // caso o valor seja diferente (cenário da busca parcial).
        const valorCompletoDaChave = dadosDoResultado[_colIdParaIndice(cfgCampo.colunaChaveFonte)];
        if (chave.toLowerCase().trim() !== valorCompletoDaChave.toLowerCase().trim()) {
           acoesDePreenchimento.push({
                tipo: 'setValue',
                linha: linha,
                coluna: colEdit, // A coluna que foi editada
                valor: valorCompletoDaChave
            });
        }
        // *** FIM DA ADIÇÃO CRÍTICA ***
      
        return {
          success: true,
          data: { resultado: resultadoUnico },
          actions: acoesDePreenchimento
        };
     }
      // --- CENÁRIO 3: MÚLTIPLOS RESULTADOS - SUGESTÕES [CORRIGIDO] ---
      if (resultados.length > 1) {
        console.log(`🟡 ${resultados.length} resultados - preparando sugestões`);
        const dadosDropdown = _prepararDropdownSugestoes(resultados, cfgCampo);
        
        // ✅ CORREÇÃO CRÍTICA: Return completo com estrutura dropdown adequada
        // Retorno data-only (sem UI no domínio) conforme contrato F1.2
        return {
          success: true,
          data: {
            sugestoes: {
              temSugestoes: true,
              lista: dadosDropdown.map(d => String(d.texto || '').trim()).filter(Boolean),
              opcoes: dadosDropdown
            }
          }
        };
      }

      // --- CENÁRIO 4: NENHUM RESULTADO - ERRO ---
      if (resultados.length === 0) {
        console.log(`❌ Nenhum resultado encontrado para "${chave}"`);
        return {
          success: false,
          error: { code: 'RELACIONAMENTO_NAO_ENCONTRADO', message: `Nenhum registro encontrado para "${chave}"` },
          data: { chave }
        };
      }
    }

    // Se chegou até aqui, a coluna editada não possui handler
    return { success: true };
  }

  // ═══════════════════════════════════════════════════════════════════
  // FUNÇÕES DE CONTROLE E CACHE
  // ═══════════════════════════════════════════════════════════════════
  
  function limparCache() {
    _cache.indices.clear();
    console.log('🔄 Cache do Module_RELACIONAMENTO limpo');
  }

  function habilitarCache(habilitar = true) {
    _cache.habilitado = habilitar;
    console.log(`🔄 Cache do Module_RELACIONAMENTO ${habilitar ? 'habilitado' : 'desabilitado'}`);
  }

  function estatisticasCache() {
    return {
      totalIndices: _cache.indices.size,
      habilitado: _cache.habilitado,
      chaves: Array.from(_cache.indices.keys())
    };
  }

  // ═══════════════════════════════════════════════════════════════════
  // INTERFACE PÚBLICA DO MÓDULO
  // ═══════════════════════════════════════════════════════════════════
  
  return {
    // 🎯 Função principal que o dispatcher chama
    handler: handler,
    
    // 📊 Informações sobre o módulo
    info: function() { 
      return {
        ...MODULO_INFO,
        recursos: [
          'Cache inteligente para performance',
          'Busca exata e parcial',
          'Interface limpa (sem UI no domínio)',
          'Delegação de ações ao dispatcher',
          'Coordenação com outros módulos',
          'Dropdown com estrutura corrigida'
        ]
      }; 
    },
    
    // 🔧 Controles de cache e performance
    cache: {
      limpar: limparCache,
      habilitar: habilitarCache,
      estatisticas: estatisticasCache
    },
    
    // 🧪 Funções auxiliares expostas para debug/teste
    _debug: {
      colIdParaIndice: _colIdParaIndice,
      construirIndiceBusca: _construirIndiceBusca,
      executarBuscaInteligente: _executarBuscaInteligente,
      prepararDropdownSugestoes: _prepararDropdownSugestoes
    }
  };
})();

// ═══════════════════════════════════════════════════════════════════
// INICIALIZAÇÃO E LOG DE CARREGAMENTO
// ═══════════════════════════════════════════════════════════════════

if (typeof console !== 'undefined') {
  console.log(`✅ ${Module_RELACIONAMENTO.info().nome} v${Module_RELACIONAMENTO.info().versao} carregado com sucesso`);
  console.log(`📝 Funcionalidade: ${Module_RELACIONAMENTO.info().descricao}`);
  console.log(`🔧 Contrato F1.2 aplicado: { success, error?, data?, actions? }`);
}