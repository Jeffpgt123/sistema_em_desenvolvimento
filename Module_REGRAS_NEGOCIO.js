/**
 * @file Module_REGRAS_NEGOCIO.js
 * @version 3.4-SincronizacaoComGeracaoID
 * @description Motor de regras com sincronização transacional que agora invoca o Module_NUMERADOR para gerar IDs em lote.
 */
const Module_REGRAS_NEGOCIO = (function() {

  let _regrasCompiladas = null;
  let _regrasForamCompiladas = false;

  /**
   * Mapeamento das "habilidades" do motor de regras.
   */
  const _actionFactory = {

    // Funções existentes como 'bloquear' e 'alertar' permanecem aqui...
    bloquear: (regra, ctx, rowValues) => { /* ...código inalterado... */ },
    alertar: (regra, ctx, rowValues) => { /* ...código inalterado... */ },


    /**
     * ✅ HABILIDADE ATUALIZADA: Orquestra uma sincronização completa e atômica.
     * Agora, esta função também é responsável por invocar o Module_NUMERADOR
     * para garantir que cada nova linha receba um ID único e sequencial.
     */
    sincronizar_produtos_vinculados: (regra, ctx, rowValues) => {
        const params = regra.parametros;
        const lock = LockService.getScriptLock();
        try {
            // 1. Adquirir o Lock para toda a operação de sincronização
            lock.waitLock(30000); // Aguarda até 30 segundos, tempo maior para a operação completa.

            const configOrigem = CONFIG.SHEETS[ctx.sheetName].colunas;
            const configAlvo = CONFIG.SHEETS[params.alvoAba].colunas;
            const sheetAlvo = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(params.alvoAba);
            if (!sheetAlvo) {
                console.error(`[Sincronização] Aba alvo "${params.alvoAba}" não encontrada.`);
                return []; // Retorna um array de actions vazio
            }

            // 2. LER ESTADO DESEJADO: Produtos listados em OPERACOES!N
            const nomeColunaMultipla = params.colunaOrigemValorMultiplo;
            const indiceColunaMultipla = configOrigem[nomeColunaMultipla] - 1;
            const produtosDesejados = new Set(
                String(rowValues[indiceColunaMultipla] || '')
                .split(/[,;\|]/)
                .map(s => s.trim().toUpperCase())
                .filter(Boolean)
            );

            // 3. LER ESTADO ATUAL: Produtos já existentes em PV para esta operação
            const idOperacaoOrigem = rowValues[configOrigem.ID - 1];
            const dadosAtuais = sheetAlvo.getDataRange().getValues();
            const idxOperacaoAlvo = configAlvo.OPERACAO_ID_FK - 1;
            const idxProdutoAlvo = configAlvo.PRODUTO_NOME_REF - 1;

            const produtosExistentes = new Set();
            dadosAtuais.forEach(linha => {
                if (String(linha[idxOperacaoAlvo]).trim() === String(idOperacaoOrigem).trim()) {
                    produtosExistentes.add(String(linha[idxProdutoAlvo]).trim().toUpperCase());
                }
            });

            // 4. CALCULAR A DIFERENÇA: Quais produtos precisam ser adicionados?
            const produtosParaAdicionar = [...produtosDesejados].filter(p => !produtosExistentes.has(p));

            if (produtosParaAdicionar.length === 0) {
                console.log(`[Sincronização] Para OP:${idOperacaoOrigem}, nenhum produto novo a adicionar.`);
                return []; // Operação concluída, sem necessidade de escrita.
            }

            console.log(`[Sincronização] Para OP:${idOperacaoOrigem}, adicionando produtos: ${produtosParaAdicionar.join(', ')}`);

            // ✅ PRÓXIMO PASSO: INVOCAR O NUMERADOR ANTES DE CONSTRUIR AS LINHAS
            const configNumeradorAlvo = CONFIG.SHEETS[params.alvoAba].handlers.find(h => h.modulo === 'Module_NUMERADOR');
            let proximoNumeroId = -1;
            if (configNumeradorAlvo && typeof Module_NUMERADOR !== 'undefined' && Module_NUMERADOR.calcularProximoId) {
                proximoNumeroId = Module_NUMERADOR.calcularProximoId(
                    params.alvoAba,
                    configNumeradorAlvo.options.prefixo,
                    configNumeradorAlvo.options.colunaDestino,
                    CONFIG.SHEETS[params.alvoAba].linhaInicial
                );
            }

            // 5. CONSTRUIR DADOS EM LOTE: Para cada novo produto, montar a linha completa.
            const novasLinhasCompletas = produtosParaAdicionar.map((produtoNome, index) => {
                const maxColAlvo = Object.values(configAlvo).reduce((max, val) => Math.max(max, val), 0);
                const novaLinhaArray = new Array(maxColAlvo).fill('');

                // Preenche os dados usando o mapeamento do regrasConfig.js
                for (const [colDestino, colOrigem] of Object.entries(params.mapeamentoValores)) {
                    const indiceDestino = configAlvo[colDestino] - 1;
                    let valor;

                    if (colOrigem === "%%valor_iterado%%") {
                        valor = produtoNome; // O nome do produto da vez
                    } else if (colOrigem === "%%timestamp%%") {
                        valor = new Date(); // A data/hora atual
                    } else {
                        // Busca o valor correspondente na linha da aba OPERACOES
                        valor = rowValues[configOrigem[colOrigem] - 1];
                    }
                    if (indiceDestino >= 0) {
                      novaLinhaArray[indiceDestino] = valor;
                    }
                }

                // ✅ PRÓXIMO PASSO: GERAR E INSERIR O ID ÚNICO NA NOVA LINHA
                if (proximoNumeroId !== -1) {
                    const numeroSequencial = proximoNumeroId + index;
                    const novoId = `${configNumeradorAlvo.options.prefixo}-${String(numeroSequencial).padStart(3, '0')}`;
                    const indiceIdAlvo = configAlvo.ID - 1;
                    if (indiceIdAlvo >= 0) {
                        novaLinhaArray[indiceIdAlvo] = novoId;
                    }
                }

                return novaLinhaArray;
            });

            // 6. ESCREVER EM LOTE: Adicionar todas as novas linhas de uma vez.
            if (novasLinhasCompletas.length > 0) {
                const linhaInicialEscrita = sheetAlvo.getLastRow() + 1;
                const numLinhas = novasLinhasCompletas.length;
                const numColunas = novasLinhasCompletas[0].length;
                sheetAlvo.getRange(linhaInicialEscrita, 1, numLinhas, numColunas).setValues(novasLinhasCompletas);
                console.log(`[Sincronização] ${numLinhas} linha(s) adicionada(s) com sucesso em ${params.alvoAba}.`);
            }

            // Esta função agora realiza a operação diretamente, então não retorna 'actions' para o dispatcher.
            return [];

        } catch (e) {
            console.error(`[Sincronização] Erro crítico durante a operação em lote: ${e.message}`);
            return []; // Em caso de erro, não retorna actions.
        } finally {
            lock.releaseLock();
        }
    }
  };

  /**
   * Processa as regras do `regrasConfig.js` uma única vez.
   */
  const _compilarRegras = () => {
    // ...código inalterado...
    console.log('[REGRAS v3.4] Compilando regras a partir de regrasConfig.js...');
    _regrasCompiladas = new Map();

    if (typeof REGRAS_DE_NEGOCIO === 'undefined' || !Array.isArray(REGRAS_DE_NEGOCIO)) {
      console.warn('[REGRAS v3.4] Arquivo `regrasConfig.js` não encontrado ou inválido.');
      return;
    }

    const regrasAtivas = REGRAS_DE_NEGOCIO.filter(r => r.status === 'ATIVO');
    regrasAtivas.sort((a, b) => (a.prioridade || 99) - (b.prioridade || 99));

    for (const regra of regrasAtivas) {
      if (!_regrasCompiladas.has(regra.abaAlvo)) {
        _regrasCompiladas.set(regra.abaAlvo, []);
      }
      _regrasCompiladas.get(regra.abaAlvo).push(regra);
    }
    _regrasForamCompiladas = true;
    console.log(`[REGRAS v3.4] ${regrasAtivas.length} regras compiladas com sucesso.`);
  };

  /**
   * Avalia uma string de condição de forma segura, fazendo o parsing manual.
   * Esta versão é mais segura que o uso de 'new Function()' pois não executa
   * código arbitrário, limitando-se aos operadores e formatos definidos.
   */
  const _avaliarCondicao = (condicaoString, contexto) => {
    if (!condicaoString || String(condicaoString).trim() === '') {
      return true; // Se não há condição, a regra é sempre aplicável.
    }
    
    try {
      // Divide múltiplas condições (ex: "VALOR > 1000 && SITUACAO == 'APROVADO'")
      const condicoes = condicaoString.split('&&').map(c => c.trim());

      for (const cond of condicoes) {
        // Usa uma expressão regular para extrair as partes da condição
        const match = cond.match(/^(\w+)\s*([><=!]+)\s*(.*)$/);
        if (!match) {
          throw new Error(`Sintaxe de condição inválida: ${cond}`);
        }

        const [, campo, operador, valorEsperadoStr] = match;
        const valorAtual = contexto[campo];
        
        // Remove aspas simples ou duplas do valor esperado
        const valorEsperado = valorEsperadoStr.replace(/^['"]|['"]$/g, '');

        let resultado = false;
        switch (operador) {
          case '>':  resultado = parseFloat(valorAtual) > parseFloat(valorEsperado); break;
          case '<':  resultado = parseFloat(valorAtual) < parseFloat(valorEsperado); break;
          case '>=': resultado = parseFloat(valorAtual) >= parseFloat(valorEsperado); break;
          case '<=': resultado = parseFloat(valorAtual) <= parseFloat(valorEsperado); break;
          case '==': resultado = String(valorAtual || '') == valorEsperado; break;
          case '!=': resultado = String(valorAtual || '') != valorEsperado; break;
          default: throw new Error(`Operador não suportado na condição: ${operador}`);
        }
        
        // Se qualquer uma das condições for falsa, toda a expressão é falsa.
        if (!resultado) {
          return false;
        }
      }
      
      // Se todas as condições passaram, a expressão é verdadeira.
      return true;

    } catch (e) {
      console.error(`[REGRAS] Erro ao avaliar condição "${condicaoString}": ${e.message}`);
      return false; // Em caso de erro na avaliação, a regra não é aplicada por segurança.
    }
  };

  /**
   * Handler principal, otimizado para performance.
   */
  const handler = (ctx, options, rowValues) => {
    if (!_regrasForamCompiladas) {
      _compilarRegras();
    }

    const regrasParaAba = _regrasCompiladas.get(ctx.sheetName);
    if (!regrasParaAba || regrasParaAba.length === 0) {
      return { success: true, actions: [] };
    }

    const configAba = CONFIG.SHEETS[ctx.sheetName];
    const colunasMap = configAba.colunas;
    let actions = [];

    const contexto = {};
    for (const [nome, idx] of Object.entries(colunasMap)) {
      contexto[nome] = rowValues[idx - 1];
    }

    for (const regra of regrasParaAba) {
      const colunaEditadaNome = Object.keys(colunasMap).find(key => colunasMap[key] === ctx.col);
      if (!regra.colunasAlvo || !regra.colunasAlvo.includes(colunaEditadaNome)) {
        continue;
      }

      if (_avaliarCondicao(regra.condicao, contexto)) {
        const actionGenerator = _actionFactory[regra.acao.toLowerCase()];
        if (actionGenerator) {
          // A função actionGenerator agora pode realizar a operação diretamente.
          // O retorno de actions ainda é suportado para outras regras.
          const novasActions = actionGenerator(regra, ctx, rowValues) || [];
          actions = actions.concat(novasActions);
          // Não interrompe mais o loop, permitindo que outras regras (se houver) sejam processadas.
        }
      }
    }
    // Retorna success: true e o array de actions (que será vazio para a sincronização)
    return { success: true, actions };
  };

  return {
    handler,
    info: () => ({ nome: 'Module_REGRAS_NEGOCIO', versao: '3.4-SincronizacaoComGeracaoID' })
  };
})();

