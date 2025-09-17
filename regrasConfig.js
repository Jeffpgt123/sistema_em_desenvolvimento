/**
 * @fileoverview regrasConfig.js - Configuração de Regras de Negócio
 * @version 2.5.0
 * @description Condição da regra ajustada para garantir o acionamento via dropdown ou inserção manual.
 * @compatibility Module_REGRAS_NEGOCIO v3.3+, onEditv2.js v5.1+
 */

const REGRAS_DE_NEGOCIO = [
  {
    id: 'OPER_N_PARA_PV_001',
    descricao: 'Sincroniza em lote as linhas em PRODUTOS_VINCULados a partir da coluna N de OPERACOES',
    abaAlvo: 'OPERACOES',
    colunasAlvo: ['PRODUTOS_VISUAL'], // Nome correto da coluna N

    // ✅ CORREÇÃO: Removida a condição "PRODUTOS_VISUAL != ''".
    // O handler já é acionado apenas quando há uma edição com valor.
    // Esta condição extra poderia causar falhas dependendo do timing do evento.
    condicao: "",

    acao: 'sincronizar_produtos_vinculados',
    parametros: {
      alvoAba: 'PRODUTOS_VINCULADOS',
      colunaOrigemValorMultiplo: 'PRODUTOS_VISUAL',

      // O mapeamento agora serve como uma "receita" para a nova função construir os dados.
      mapeamentoValores: {
        'OPERACAO_ID_FK': 'ID',
        'CLIENTE_ID_FK':  'CLIENTE_ID_FK',
        'CLIENTE_NOME_REF': 'NOME_CLIENTE',
        'NUM_OPERACAO': 'NUM_OPERACAO',
        'PRODUTO_NOME_REF': '%%valor_iterado%%', // Palavra-chave para o item da lista
        'DATA_ENTRADA': '%%timestamp%%'          // Palavra-chave para a data/hora atual
      }
    },
    status: 'ATIVO',
    prioridade: 1
  }
  // ... outras regras podem ser adicionadas aqui
];

