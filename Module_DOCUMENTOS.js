/**
 * @file Module_DOCUMENTOS.js - v3.0 | Lógica de Dados Avançada
 * @description Geração de documentos com uma função _obterDados capaz de realizar buscas relacionais
 * e processar valores dinâmicos, conforme definido no CONFIG.js.
 */
var Module_DOCUMENTOS = (function () {

  const MODULO_INFO = {
    nome: 'Module_DOCUMENTOS',
    versao: '3.0-DadosAvancados',
    descricao: 'Geração de documentos com capacidade de busca relacional.'
  };

  /**
   * Obtém os dados para o template, processando placeholders, buscas relacionais e valores dinâmicos.
   * @private
   * @param {string} operacaoId - O ID da linha principal a ser buscada.
   * @param {Object} config - A configuração completa de 'documentos_operacoes' do CONFIG.js.
   * @returns {Object|null} Um objeto mapeando placeholders aos seus valores finais.
   */
  function _obterDados(operacaoId, config) {
    const mainSheetName = config.lookup.sheet; // 'OPERACOES'
    const mainLookupColName = config.lookup.col;
    const mainLookupColIndex = CONFIG.SHEETS[mainSheetName].colunas[mainLookupColName] - 1;
    const mainSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(mainSheetName);
    if (!mainSheet) throw new Error(`Aba principal "${mainSheetName}" não encontrada.`);

    const mainData = mainSheet.getDataRange().getValues();
    const mainSheetData = mainData.slice(CONFIG.SHEETS[mainSheetName].linhaInicial - 1);
    
    // Encontra a linha principal (da operação)
    let mainRow = null;
    for (let i = 0; i < mainSheetData.length; i++) {
      if (String(mainSheetData[i][mainLookupColIndex]).trim() === String(operacaoId).trim()) {
        mainRow = mainSheetData[i];
        break;
      }
    }
    if (!mainRow) return null;

    const dadosFinais = {};

    // Processa cada placeholder definido na configuração
    for (const placeholder in config.options.placeholders) {
      const phConfig = config.options.placeholders[placeholder];

      // Caso 1: Valor dinâmico (ex: DATA_HOJE)
      if (phConfig.value === 'TODAY') {
        dadosFinais[placeholder] = new Date().toLocaleDateString('pt-BR', { timeZone: 'America/Sao_Paulo' });
        continue;
      }

      // Caso 2: Busca relacional (ex: CONTA_CORRENTE em CLIENTES)
      if (phConfig.ref) {
        const fkColName = phConfig.ref; // 'CLIENTE_ID_FK'
        const fkValue = mainRow[CONFIG.SHEETS[mainSheetName].colunas[fkColName] - 1];
        
        const relatedSheetName = phConfig.aba; // 'CLIENTES'
        const relatedSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(relatedSheetName);
        if (relatedSheet && fkValue) {
          const relatedData = relatedSheet.getDataRange().getValues();
          const relatedSheetData = relatedData.slice(CONFIG.SHEETS[relatedSheetName].linhaInicial - 1);
          const relatedLookupCol = CONFIG.SHEETS[relatedSheetName].colunas['ID'] - 1; // Busca sempre pelo ID na aba relacionada
          
          for (let i = 0; i < relatedSheetData.length; i++) {
            if (String(relatedSheetData[i][relatedLookupCol]).trim() === String(fkValue).trim()) {
              const targetCol = CONFIG.SHEETS[relatedSheetName].colunas[phConfig.col] - 1;
              dadosFinais[placeholder] = relatedSheetData[i][targetCol];
              break;
            }
          }
        }
        continue;
      }

      // Caso 3: Busca direta na aba principal (OPERACOES)
      const colName = phConfig.col;
      const colIndex = CONFIG.SHEETS[mainSheetName].colunas[colName] - 1;
      dadosFinais[placeholder] = mainRow[colIndex];
    }
    
    dadosFinais['ID'] = operacaoId; // Adiciona o ID principal para uso no nome do arquivo
    return dadosFinais;
  }

  function _substituirPlaceholders(body, dados) {
    for (const placeholder in dados) {
      body.replaceText(placeholder, dados[placeholder] || '');
    }
  }

  function gerarDocumento(operacaoId, config) {
    try {
      const configCompleta = CONFIG.DOCUMENTOS.documentos_operacoes;
      const dados = _obterDados(operacaoId, configCompleta);
      if (!dados) { throw new Error(`Dados para a operação "${operacaoId}" não encontrados.`); }

      let placeholdersParaTemplate = { ...dados };

      // Integração com Module_Calc
      const produtoIdParaCalculo = placeholdersParaTemplate['{{PRODUTO_ID_FK}}'];
      const baseDeCalculo = placeholdersParaTemplate['{{VALOR}}'];
      if (produtoIdParaCalculo) {
        const inputCalculo = { produtoId: produtoIdParaCalculo, base: Number(baseDeCalculo) };
        const resultadoCalculo = Module_Calc.compute(inputCalculo);
        if (!resultadoCalculo.ok) {
          throw new Error('Falha no cálculo da tarifa: ' + resultadoCalculo.erro);
        }
        placeholdersParaTemplate['{{VALOR_TARIFA}}'] = resultadoCalculo.valor.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });
        placeholdersParaTemplate['{{PERCENTUAL_APLICADO}}'] = (resultadoCalculo.meta.pct * 100).toFixed(2).replace('.', ',') + '%';
      }

      const templateFile = DriveApp.getFileById(config.templateDocId);
      const outputFolder = DriveApp.getFolderById(config.outFolderId);
      let newDocName = config.output.namePattern;
      Object.keys(placeholdersParaTemplate).forEach(key => {
          const patternKey = key.replace(/{{|}}/g, '');
          const pattern = `\\\${\\\s*${patternKey}\\\s*}`;
          newDocName = newDocName.replace(new RegExp(pattern, "gi"), placeholdersParaTemplate[key]);
      });
      
      const newDocFile = templateFile.makeCopy(newDocName, outputFolder);
      const doc = DocumentApp.openById(newDocFile.getId());
      const body = doc.getBody();
      _substituirPlaceholders(body, placeholdersParaTemplate);
      doc.saveAndClose();

      const pdfBlob = newDocFile.getAs('application/pdf');
      const pdfFile = outputFolder.createFile(pdfBlob).setName(newDocName + '.pdf');
      if (config.keepDocCopy === false) {
        DriveApp.getFileById(newDocFile.getId()).setTrashed(true);
      }

      return {
        success: true,
        fileId: pdfFile.getId(),
        url: pdfFile.getUrl(),
        fileName: pdfFile.getName()
      };
    } catch (e) {
      console.error(`[DOCUMENTOS] Falha ao gerar documento para ${operacaoId}: ${e.message}`);
      return { success: false, error: e.message };
    }
  }

  return {
    gerarDocumento: gerarDocumento,
    info: function() { return MODULO_INFO; }
  };
})();