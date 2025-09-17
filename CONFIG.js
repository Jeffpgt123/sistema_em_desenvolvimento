// Teste de edição local via VS Code
// ═══════════════════════════════════════════════════════════════
// CONFIG.js – Config-Driven Dispatch (Parte 1/3)
// Adaptado à estrutura real das abas conforme "ESTRUTURA ABAS.md"
// Sistema de configuração centralizada para automação Google Sheets
// ═══════════════════════════════════════════════════════════════

// ═══════════════════════════════════════════════════════════════
// SEÇÃO 1: DEFINIÇÃO DE ÍNDICES DAS COLUNAS POR ABA
// ═══════════════════════════════════════════════════════════════
const COLUNAS = {

  // ───────────────────────────────────────────────────────────────
  // ABA CLIENTES: Cadastro principal de empresas e pessoas físicas
  // ───────────────────────────────────────────────────────────────
  CLIENTES: {
    ID:                           1,     // A: Identificador único do cliente (auto-gerado)
    CNPJ_CPF:                     2,     // B: Documento principal (CNPJ ou CPF)
    NOME:                         3,     // C: Razão social ou nome completo
    FATURAMENTO_VALOR:            4,     // D: Faturamento anual declarado
    FATURAMENTO_DATA_REF:         5,     // E: Data de referência do faturamento
    CAPITAL_SOCIAL:               6,      // F: Capital social registrado
    CONTA_CORRENTE:               7,
    ENDERECO_UF:                  8,     // H: Unidade Federativa (estado)
    ENDERECO_LOGRADOURO:          9,     // I: Rua, avenida ou logradouro
    ENDERECO_NUMERO:             10,     // J: Número do endereço
    ENDERECO_CIDADE:             11,     // K: Cidade/município
    ENDERECO_BAIRRO:             12,     // L: Bairro do endereço
    CEP:                         13,     // M: Código de Endereçamento Postal
    COMENTARIO:                  14,     // N: Observações manuais sobre o cliente
    TIMESTAMP:                   15      // O: Data/hora da última modificação
  },

  // ───────────────────────────────────────────────────────────────
  // ABA SOCIOS: Cadastro de sócios vinculados aos clientes
  // ───────────────────────────────────────────────────────────────
  SOCIOS: {
    ID:                           1,     // A: Identificador único do sócio (auto-gerado)
    CLIENTE_ID_FK:                2,     // B: Chave estrangeira para CLIENTES.ID
    CLIENTE_NOME_REF:             3,     // C: Nome do cliente (preenchido automaticamente)
    NOME:                         4,     // D: Nome completo do sócio
    CPF:                          5,     // E: CPF do sócio (obrigatório)
    ENDERECO_LOGRADOURO:          6,     // F: Logradouro do endereço do sócio
    ENDERECO_NUMERO:              7,     // G: Número do endereço do sócio
    ENDERECO_BAIRRO:              8,     // H: Bairro do endereço do sócio
    CEP:                          9,     // I: CEP do endereço do sócio
    UF:                          10,     // J: Estado do endereço do sócio
    TELEFONE:                    11,     // K: Telefone de contato do sócio
    EMAIL:                       12,     // L: E-mail do sócio
    TIMESTAMP:                   13      // M: Data/hora da última modificação
  },

  // ───────────────────────────────────────────────────────────────
  // ABA OPERACOES: Registro de operações financeiras dos clientes
  // ───────────────────────────────────────────────────────────────
  OPERACOES: {
    ID:                        1,        // A: Identificador único da operação (auto-gerado)
    CLIENTE_ID_FK:             2,        // B: Chave estrangeira para CLIENTES.ID
    CNPJ_CPF:                  3,        // C: Documento do cliente (referência visual)
    NOME_CLIENTE:              4,        // D: Nome do cliente (referência visual)
    DATA_SOLICITACAO:          5,        // E: Data de solicitação da operação
    PRODUTO_ID_FK:             6,        // F: Chave estrangeira para PRODUTOS_CADASTRO.ID
    PRODUTO_NOME_REF:          7,        // G: Nome do produto (referência visual)
    VALOR:                     8,        // H: Valor solicitado da operação
    NUM_OPERACAO:              9,        // I: Número interno da operação
    DOCSFLOW_ID:              10,        // J: Código da operação no sistema DocsFlow
    ETAPA:                    11,        // K: Etapa atual da operação no workflow
    SITUACAO:                 12,        // L: Situação principal da operação
    SITUACAO_DETALHE:         13,        // M: Detalhamento da situação
    PRODUTOS_VISUAL:          14,        // N: Resumo visual dos produtos vinculados
    COMENTARIO:               15,        // O: Comentários manuais sobre a operação
    DATA_APROVACAO:           16,        // P: Data de aprovação (se houver)
    TIMESTAMP_OPERACAO:       17,        // Q: Timestamp da última edição da operação
    COMPROV_DATA_SOLICITACAO: 18,        // R: Data de solicitação da comprovação
    COMPROV_TIPO:             19,        // S: Tipo de comprovação exigida
    COMPROV_DATA_FINALIZACAO: 20,        // T: Data de finalização da comprovação
    COMPROV_DOCSFLOW_ID:      21,        // U: ID da comprovação no DocsFlow
    COMPROV_SITUACAO:         22,        // V: Situação da comprovação
    COMPROV_DETALHE:          23,        // W: Detalhe da situação da comprovação
    COMPROV_COMENTARIO:       24,        // X: Comentários sobre a comprovação
    COMPROV_TIMESTAMP:        25         // Y: Timestamp da última edição da comprovação
  },

  // ───────────────────────────────────────────────────────────────
  // ABA PRODUTOS_CADASTRO: Catálogo de produtos financeiros disponíveis
  // ───────────────────────────────────────────────────────────────
  PRODUTOS_CADASTRO: {
    ID:                        1,        // A: Identificador único do produto (auto-gerado)
    NOME:                      2,        // B: Nome comercial do produto
    DESCRICAO:                 3,        // C: Descrição técnica ou comercial
    FONTE:                     4,        // D: Fonte do recurso (ex: FNO, BNDES)
    TAXA_JUROS:                5,        // E: Taxa de juros padrão do produto
    PRAZO_MAXIMO:              6,        // F: Prazo máximo permitido (em meses)
    PRAZO_MINIMO:              7,        // G: Prazo mínimo permitido (em meses)
    VALOR_MINIMO:              8,        // H: Valor mínimo para contratação
    ATIVO:                     9,        // I: Flag que define se produto está disponível
    SIGLA:                    10,        // J: Sigla de referência interna
    OBRIGATORIO:              11,        // K: Flag que define se produto é obrigatório
    TIMESTAMP:                12         // L: Data/hora da última modificação
  },

  // ───────────────────────────────────────────────────────────────
  // ABA PRODUTOS_VINCULADOS: Produtos efetivamente contratados por operação
  // ───────────────────────────────────────────────────────────────
  PRODUTOS_VINCULADOS: {
    ID:                    1,         // A: ID
    OPERACAO_ID_FK:        2,         // B: OPERAÇÃO ID
    CLIENTE_ID_FK:         3,         // C: CLIENTE ID
    CLIENTE_NOME_REF:      4,         // D: CLIENTE
    NUM_OPERACAO:          5,         // E: Nº OPERACAO
    DATA_ENTRADA:          6,         // F: DATA ENTRADA
    PRODUTO_ID_FK:         7,         // G: PRODUTO ID
    PRODUTO_NOME_REF:      8,         // H: PRODUTO NOME
    VALOR:                 9,         // I: VALOR
    ETAPA:                10,         // J: ETAPA ⬅️ **CORRIGIDO**
    SITUACAO:             11,         // K: SITUAÇÃO ⬅️ **CORRIGIDO**
    DETALHE:              12,         // L: DETALHE ⬅️ **CORRIGIDO**
    MODALIDADE_PAGAMENTO: 13,         // M: MOD PAGTO
    DATA_CONTRATACAO:     14,         // N: DAT. CONTRATAÇÃO
    DATA_DEBITO:          15,         // O: DATA DÉBITO
    VIGENCIA:             16,         // P: VIGÊNCIA PROD.
    TIMESTAMP:            17          // Q: TIMESTAMP
  },

  // ───────────────────────────────────────────────────────────────
  // ABA CONFIG_LISTAS: Listas de valores para dropdowns e validações
  // ───────────────────────────────────────────────────────────────
CONFIG_LISTAS: {
  UF:                    1,            // A: Estados (Unidades Federativas)
  VAZIO:                 2,            // B: Coluna reservada/não utilizada
  PROJETISTAS:           3,            // C: Lista de profissionais projetistas
  PROD_CRED_FONTE:       4,            // D: Fontes de crédito por produto
  PROD_DESC:             5,            // E: Descrições detalhadas de produtos
  PROSPEC_PROD_INT:      6,            // F: Produtos de interesse para prospecção
  PROSPEC_PROX_PASSO:    7,            // G: Próximos passos na prospecção
  INTERN_CATEGORIA:      8,            // H: Categorias internas do sistema
  ETAPA:                 9,            // I: Etapas do processo operacional
  SITUACAO:             10,            // J: Situações possíveis por etapa
  DETALHE:              11,            // K: Detalhamentos das situações
  PROD_NOME:            12,            // L: Nomes dos produtos disponíveis
  PROD_PAGTO_METODO:    13,            // M: Métodos de pagamento por produto
  PROD_ETAPA:           14,            // N: Etapas específicas de produtos ⬅️ **ADICIONADA**
  PROD_SITUACAO:        15,            // O: Situações dos produtos ⬅️ **CORRIGIDA: era 14**
  PROD_DETAL_SIT:       16,            // P: Detalhes das situações de produtos ⬅️ **CORRIGIDA: era 15**
  LIM_DESC_CATEGORIA:   17,            // Q: Categorias de descrição de limites ⬅️ **CORRIGIDA: era 16**
  LIM_FASE:             18,            // R: Fases do processo de liberação ⬅️ **CORRIGIDA: era 17**
  LIM_SITUACAO:         19,            // S: Situações da liberação ⬅️ **CORRIGIDA: era 18**
  LIM_DETAL_SIT:        20,            // T: Detalhes das situações de liberação ⬅️ **CORRIGIDA: era 19**
  CAD_DOCS:             21,            // U: Documentos de cadastro ⬅️ **CORRIGIDA: era 20**
  CAD_SIT:              22,            // V: Situações de cadastro ⬅️ **CORRIGIDA: era 21**
  CAD_SIT_DETAL:        23             // W: Detalhes das situações de cadastro ⬅️ **CORRIGIDA: era 22**
}
};

// ═══════════════════════════════════════════════════════════════
// CONFIG.js – Config-Driven Dispatch (nível raiz — até SHEET_NAMES)
// ═══════════════════════════════════════════════════════════════
const CONFIG = {

  // ───────────────────────────────────────────────────────────────
  // Bloco global do VISOES — flags e banner (F1.2)
  // (ADIÇÃO nesta fase; UI centralizada no Module_VISOES)
  // ───────────────────────────────────────────────────────────────
  VISOES: {
    // Logs leves (não afeta dados)
    debug: false,

    // Observação: palette global é opcional nesta fase;
    // cores específicas por aba permanecem definidas na própria aba.
  },

  // ───────────────────────────────────────────────────────────────
  // Lista de todas as abas ativas no sistema
  // ───────────────────────────────────────────────────────────────
  SHEET_NAMES: [
    'CLIENTES',            // Aba de cadastro de clientes
    'SOCIOS',              // Aba de cadastro de sócios
    'OPERACOES',           // Aba de operações financeiras
    'PRODUTOS_VINCULADOS', // Aba de produtos contratados
    'PRODUTOS_CADASTRO'    // Aba de catálogo de produtos
  ],

  // ───────────────────────────────────────────────────────────────
  // Configuração específica por aba
  // ───────────────────────────────────────────────────────────────
  SHEETS: {

    // ═══════════════════════════════════════════════════════════
    // CONFIGURAÇÃO DA ABA CLIENTES
    // ═══════════════════════════════════════════════════════════
    CLIENTES: {
      linhaInicial: 6,                   // Primeira linha de dados (cabeçalho até linha 5)
      maxCol: 15,                        // Última coluna relevante (coluna O)

      // ─────────────────────────────────────────────────────────
      // Mapeamento semântico das colunas (baseado na estrutura de abas)
      // ─────────────────────────────────────────────────────────
      colunas: {
        ID:                   COLUNAS.CLIENTES.ID,                // Col A(1): Identificador único do cliente (auto-gerado)
        DOCUMENTO:            COLUNAS.CLIENTES.CNPJ_CPF,         // Col B(2): Documento principal (CNPJ ou CPF)
        NOME:                 COLUNAS.CLIENTES.NOME,             // Col C(3): Razão social ou nome completo
        FATURAMENTO_VALOR:    COLUNAS.CLIENTES.FATURAMENTO_VALOR,      // Col D(4): Faturamento anual declarado
        FATURAMENTO_DATA_REF: COLUNAS.CLIENTES.FATURAMENTO_DATA_REF,   // Col E(5): Data de referência do faturamento
        CAPITAL_SOCIAL:       COLUNAS.CLIENTES.CAPITAL_SOCIAL,   // Col F(6): Capital social registrado
        CONTA_CORRENTE:       COLUNAS.CLIENTES.CONTA_CORRENTE,   // Col G(7): Número da conta corrente
        END_UF:               COLUNAS.CLIENTES.ENDERECO_UF,      // Col H(8): Unidade Federativa (estado)
        END_LOGRADOURO:       COLUNAS.CLIENTES.ENDERECO_LOGRADOURO,     // Col I(9): Rua, avenida ou logradouro
        END_NUMERO:           COLUNAS.CLIENTES.ENDERECO_NUMERO,         // Col J(10): Número do endereço
        END_CIDADE:           COLUNAS.CLIENTES.ENDERECO_CIDADE,         // Col K(11): Cidade/município
        END_BAIRRO:           COLUNAS.CLIENTES.ENDERECO_BAIRRO,         // Col L(12): Bairro do endereço
        CEP:                  COLUNAS.CLIENTES.CEP,              // Col M(13): Código de Endereçamento Postal
        COMENTARIO:           COLUNAS.CLIENTES.COMENTARIO,       // Col N(14): Observações manuais sobre o cliente
        TIMESTAMP:            COLUNAS.CLIENTES.TIMESTAMP         // Col O(15): Data/hora da última modificação
      },

      // ─────────────────────────────────────────────────────────
      // Handlers que serão executados nos eventos onEdit
      // ─────────────────────────────────────────────────────────
      handlers: [

        // Handler 1: Validação de campos críticos
        {
          nome:   'validacao',                                   // Nome identificador do handler
          modulo: 'Module_VALIDACAO',                           // Módulo que contém a lógica
          colunas: [                                            // Colunas que disparam este handler
            COLUNAS.CLIENTES.CNPJ_CPF,                         // Aba CLIENTES; Col B(2): Documento principal (CNPJ ou CPF)
            COLUNAS.CLIENTES.FATURAMENTO_DATA_REF,             // Aba CLIENTES; Col E(5): Data de referência do faturamento
            COLUNAS.CLIENTES.CAPITAL_SOCIAL                    // Aba CLIENTES; Col F(6): Capital social registrado
          ],
          options: {                                            // Configurações específicas
            colunasValidacao: {                                // Tipos de validação por coluna
              [COLUNAS.CLIENTES.CNPJ_CPF]:            'cpfOuCnpj',      // Valida formato CPF/CNPJ
              [COLUNAS.CLIENTES.FATURAMENTO_DATA_REF]:'data',           // Valida formato data
              [COLUNAS.CLIENTES.CAPITAL_SOCIAL]:      'numeroPositivo'  // Valida número > 0
            }
          }
        }, // Fim do Handler 1 - Validação CLIENTES

        // Handler 2: Geração automática de ID único
        {
          nome:   'numeracao',                                  // Nome identificador do handler
          modulo: 'Module_NUMERADOR',                          // Módulo responsável pela numeração
          colunas: [ COLUNAS.CLIENTES.CNPJ_CPF ],              // Aba CLIENTES; Col B(2): Documento principal (CNPJ ou CPF)
          options: {                                           // Configurações de numeração
            ativo: true,                                       // Handler está ativo
            prefixo:           'CLI',                          // Prefixo do ID gerado
            colunaDestino:     COLUNAS.CLIENTES.ID,           // Col A(1): Coluna onde será inserido o ID
            multiColuna:       true,                           // Monitora múltiplas colunas
            colunasMonitoradas:[ COLUNAS.CLIENTES.CNPJ_CPF ]  // Aba CLIENTES; Col B(2): Documento que dispara numeração
          }
        } // Fim do Handler 2 - Numeração CLIENTES (último handler da aba)

        // ─────────────────────────────────────────────────────────
        // Handlers comentados (temporariamente desativados)
        // ─────────────────────────────────────────────────────────

        // Handler de visões simplificadas (COMENTADO)
        // Motivo: Em fase de desenvolvimento/testes
        // Função: Criaria diferentes visualizações dos dados de clientes
        // Status: Aguardando definição final das visões necessárias
        // {
        //   nome:   'visoes',                                   // Nome do handler de visões
        //   modulo: Module_VISOES,                             // Módulo responsável pelas visões
        //   colunas: [ COLUNAS.CLIENTES.ID ],                  // Coluna que dispara as visões
        //   options: {                                         // Configurações das visões
        //     visoes: {                                        // Definição das visões disponíveis
        //       PADRAO: {                                      // Visão padrão simplificada
        //         nome:           "👤 Dados Clientes",         // Nome exibido na interface
        //         descricao:      "Campos essenciais do cadastro", // Descrição da visão
        //         colunasVisiveis:["A","B","C","D","E","F"],   // Colunas visíveis nesta visão
        //         cor:            "#4CAF50",                   // Cor de identificação (verde)
        //         prioridade:     1                            // Prioridade de exibição
        //       }
        //     }
        //   }
        // },

        // Handler de dropdown de UF (COMENTADO)
        // Motivo: Lista de UFs ainda não implementada na aba CONFIG_LISTAS
        // Função: Dropdown com lista de estados brasileiros
        // Status: Aguardando população da aba CONFIG_LISTAS com os dados de UF
        // Dependência: Coluna A da aba CONFIG_LISTAS deve conter lista de estados
        // {
        //   nome:   'dropdown',                                // Nome do handler de dropdown
        //   modulo: 'Module_DROPDOWN',                        // Módulo responsável pelos dropdowns
        //   colunas: [ COLUNAS.CLIENTES.ENDERECO_UF ],        // Coluna que terá o dropdown (UF)
        //   options: {                                        // Configurações do dropdown
        //     fonte: {                                        // Configuração da fonte de dados
        //       nomeAba: 'CONFIG_LISTAS',                     // Aba que contém a lista de UFs
        //       colEtapa: COLUNAS.CONFIG_LISTAS.UF,           // Coluna A com lista de estados
        //       linhaInicial: 3                               // Primeira linha de dados na lista
        //     },
        //     colEtapa: COLUNAS.CLIENTES.ENDERECO_UF          // Coluna de destino do dropdown
        //   }
        // }
      ]
    }, // Fim da configuração CLIENTES

    // ═══════════════════════════════════════════════════════════
    // CONFIGURAÇÃO DA ABA SOCIOS
    // ═══════════════════════════════════════════════════════════
    SOCIOS: {
      linhaInicial: 6,                    // Primeira linha de dados (cabeçalho até linha 5)
      maxCol: 13,                         // Última coluna relevante (coluna M)

      // ─────────────────────────────────────────────────────────
      // Mapeamento semântico das colunas conforme "ESTRUTURA ABAS.md"
      // ─────────────────────────────────────────────────────────
      colunas: {
        ID:                  COLUNAS.SOCIOS.ID,                   // Col A(1): Identificador único do sócio (auto-gerado)
        CLIENTE_ID_FK:       COLUNAS.SOCIOS.CLIENTE_ID_FK,       // Col B(2): Chave estrangeira para CLIENTES.ID
        CLIENTE_NOME_REF:    COLUNAS.SOCIOS.CLIENTE_NOME_REF,    // Col C(3): Nome do cliente (preenchido automaticamente)
        NOME:                COLUNAS.SOCIOS.NOME,                // Col D(4): Nome completo do sócio
        CPF:                 COLUNAS.SOCIOS.CPF,                 // Col E(5): CPF do sócio (obrigatório)
        END_LOGRADOURO:      COLUNAS.SOCIOS.ENDERECO_LOGRADOURO, // Col F(6): Logradouro do endereço do sócio
        END_NUMERO:          COLUNAS.SOCIOS.ENDERECO_NUMERO,     // Col G(7): Número do endereço do sócio
        END_BAIRRO:          COLUNAS.SOCIOS.ENDERECO_BAIRRO,     // Col H(8): Bairro do endereço do sócio
        CEP:                 COLUNAS.SOCIOS.CEP,                 // Col I(9): CEP do endereço do sócio
        UF:                  COLUNAS.SOCIOS.UF,                  // Col J(10): Estado do endereço do sócio
        TELEFONE:            COLUNAS.SOCIOS.TELEFONE,            // Col K(11): Telefone de contato do sócio
        EMAIL:               COLUNAS.SOCIOS.EMAIL,               // Col L(12): E-mail do sócio
        TIMESTAMP:           COLUNAS.SOCIOS.TIMESTAMP            // Col M(13): Data/hora da última modificação
      },

      // ─────────────────────────────────────────────────────────
      // Handlers ativos para a aba SOCIOS
      // ─────────────────────────────────────────────────────────
      handlers: [

        // Handler 1: Relacionamento Cliente → Sócio
        {
          nome:   'numeracao',                                  // Identificador
          modulo: 'Module_NUMERADOR',                          // Módulo de numeração
          colunas: [ COLUNAS.SOCIOS.CPF ],                     // Dispara quando CPF (E) é editado
          options: {                                           // Configuração
            ativo: true,                                       // Habilitado
            prefixo:           'SOC',                          // Prefixo do ID
            colunaDestino:     COLUNAS.SOCIOS.ID,              // A(1): destino do ID
            multiColuna:       true,                           // Pode observar várias colunas
            colunasMonitoradas:[ COLUNAS.SOCIOS.CPF ]          // Gatilho principal
          }
        },

        {
            nome:   'relacionamento_socios_cliente',
            modulo: 'Module_RELACIONAMENTO',
            colunas: [
                    COLUNAS.SOCIOS.CLIENTE_ID_FK,       // Coluna B: Gatilho para buscar por ID
                  COLUNAS.SOCIOS.CLIENTE_NOME_REF     // Coluna C: Gatilho para buscar por Nome
                  ],
       options: {
         campos: [
      // REGRA 1: Usuário edita o NOME do cliente (Coluna C) para buscar o ID (preenche B)
      {
        colunaDisparo:           COLUNAS.SOCIOS.CLIENTE_NOME_REF,    // Gatilho na Coluna C (Nome)
        abaFonte:                'CLIENTES',
        colunaChaveFonte:        COLUNAS.CLIENTES.NOME,              // Busca pelo Nome na aba CLIENTES
        colunasDestino: {
          // Destinos a serem preenchidos:
          [COLUNAS.SOCIOS.CLIENTE_ID_FK]:    COLUNAS.CLIENTES.ID,     // Preenche a Coluna B (ID_FK) com o ID do Cliente
          [COLUNAS.SOCIOS.CLIENTE_NOME_REF]: COLUNAS.CLIENTES.NOME    // Normaliza a Coluna C com o nome completo
        },
        sobrescreverSePreenchido: true,     // Permite corrigir uma escolha anterior
        sugestaoParcial:          true,     // Habilita a busca por parte do nome
        maxSugestoes:             8         // Limita o número de sugestões
      },
      // REGRA 2: Usuário edita o ID do cliente (Coluna B) para buscar o NOME (preenche C)
      {
        colunaDisparo:           COLUNAS.SOCIOS.CLIENTE_ID_FK,        // Gatilho na Coluna B (ID)
        abaFonte:                'CLIENTES',
        colunaChaveFonte:        COLUNAS.CLIENTES.ID,                 // Busca pelo ID na aba CLIENTES
        colunasDestino: {
          // Destino a ser preenchido:
          [COLUNAS.SOCIOS.CLIENTE_NOME_REF]: COLUNAS.CLIENTES.NOME  // Preenche a Coluna C (Nome) com o nome do Cliente
        },
        sobrescreverSePreenchido: true,
        sugestaoParcial:          false,   // Busca por ID deve ser exata
        maxSugestoes:             1
              }
            ]
          }
        }, // Fim do Handler 1 - Relacionamento SOCIOS

        // Handler 2: Validação de dados do sócio
        {
          nome:   'validacao',                                   // Nome do handler
          modulo: 'Module_VALIDACAO',                           // Módulo de validação
          colunas: [                                            // Colunas a validar
            COLUNAS.SOCIOS.CPF,                                 // Aba SOCIOS; Col E(5): CPF do sócio
            COLUNAS.SOCIOS.CEP,                                 // Aba SOCIOS; Col I(9): CEP do endereço
            COLUNAS.SOCIOS.TELEFONE,                            // Aba SOCIOS; Col K(11): Telefone de contato
            COLUNAS.SOCIOS.EMAIL                                // Aba SOCIOS; Col L(12): E-mail do sócio
          ],
          options: {                                            // Tipos de validação
            colunasValidacao: {                                 // Mapeamento coluna → tipo
              [COLUNAS.SOCIOS.CPF]:       'cpfOuCnpj',         // Valida formato CPF
              [COLUNAS.SOCIOS.CEP]:       'cep',               // Valida formato CEP
              [COLUNAS.SOCIOS.TELEFONE]:  'telefone',          // Valida formato telefone
              [COLUNAS.SOCIOS.EMAIL]:     'email'              // Valida formato e-mail
            }
          }
        } // Fim do Handler 2 - Validação SOCIOS (último handler da aba)

        // ─────────────────────────────────────────────────────────
        // Handler de visões comentado (temporariamente desativado)
        // ─────────────────────────────────────────────────────────

        // Handler de visões para sócios (COMENTADO)
        // Motivo: Funcionalidade de visões ainda em desenvolvimento
        // Função: Permitiria diferentes visualizações dos dados de sócios
        // Status: Aguardando padronização do sistema de visões
        // Benefício futuro: Facilitar análise de dados por diferentes perspectivas
        // {
        //   nome:   'visoes',                                   // Nome do handler de visões
        //   modulo: 'Module_VISOES',                           // Módulo responsável pelas visões
        //   colunas: [ COLUNAS.SOCIOS.ID ],                    // Coluna que dispara as visões
        //   options: {                                         // Configurações das visões
        //     visoes: {                                        // Definição das visões disponíveis
        //       PADRAO: {                                      // Visão padrão dos sócios
        //         nome:           "👥 Sócios",                 // Nome exibido na interface
        //         descricao:      "Dados principais do sócio", // Descrição da visão
        //         colunasVisiveis:[                            // Colunas visíveis nesta visão
        //           "A","B","C","D","E","K","L"                // ID, Cliente, Nome, CPF, Telefone, Email
        //         ],
        //         cor:            "#2196F3",                   // Cor de identificação (azul)
        //         prioridade:     1                            // Prioridade de exibição
        //       }
        //     }
        //   }
        // }
      ]
    },  // Fim da configuração SOCIOS

    // ═══════════════════════════════════════════════════════════
    // CONFIGURAÇÃO DA ABA PRODUTOS_CADASTRO
    // ═══════════════════════════════════════════════════════════
    PRODUTOS_CADASTRO: {
      linhaInicial: 6,                    // Primeira linha de dados (cabeçalho até linha 5)
      maxCol: 12,                         // Última coluna relevante (coluna L)

      // ─────────────────────────────────────────────────────────
      // Mapeamento semântico das colunas conforme tabela PRODUTOS_CADASTRO
      // ─────────────────────────────────────────────────────────
      colunas: {
        ID:                    COLUNAS.PRODUTOS_CADASTRO.ID,                    // Col A(1): Identificador único do produto (auto-gerado)
        NOME:                  COLUNAS.PRODUTOS_CADASTRO.NOME,                  // Col B(2): Nome comercial do produto
        DESCRICAO:             COLUNAS.PRODUTOS_CADASTRO.DESCRICAO,             // Col C(3): Descrição técnica ou comercial
        FONTE:                 COLUNAS.PRODUTOS_CADASTRO.FONTE,                 // Col D(4): Fonte do recurso (ex: FNO, BNDES)
        TAXA_JUROS:            COLUNAS.PRODUTOS_CADASTRO.TAXA_JUROS,            // Col E(5): Taxa de juros padrão do produto
        PRAZO_MAXIMO:          COLUNAS.PRODUTOS_CADASTRO.PRAZO_MAXIMO,          // Col F(6): Prazo máximo permitido (em meses)
        PRAZO_MINIMO:          COLUNAS.PRODUTOS_CADASTRO.PRAZO_MINIMO,          // Col G(7): Prazo mínimo permitido (em meses)
        VALOR_MINIMO:          COLUNAS.PRODUTOS_CADASTRO.VALOR_MINIMO,          // Col H(8): Valor mínimo para contratação
        ATIVO:                 COLUNAS.PRODUTOS_CADASTRO.ATIVO,                 // Col I(9): Flag que define se produto está disponível
        SIGLA:                 COLUNAS.PRODUTOS_CADASTRO.SIGLA,                 // Col J(10): Sigla de referência interna
        OBRIGATORIO:           COLUNAS.PRODUTOS_CADASTRO.OBRIGATORIO,           // Col K(11): Flag que define se produto é obrigatório
        TIMESTAMP:             COLUNAS.PRODUTOS_CADASTRO.TIMESTAMP              // Col L(12): Data/hora da última modificação
      },

      // ─────────────────────────────────────────────────────────
      // Handlers ativos para a aba PRODUTOS_CADASTRO
      // ─────────────────────────────────────────────────────────
      handlers: [

        // Handler 1: Geração automática de ID único
        {
          nome: 'numeracao',                                    // Nome do handler
          modulo: 'Module_NUMERADOR',                          // Módulo de numeração
          colunas: [ COLUNAS.PRODUTOS_CADASTRO.NOME ],         // Aba PRODUTOS_CADASTRO; Col B(2): Nome comercial do produto
          options: {                                           // Configurações de numeração
            ativo: true,                                       // Handler ativo
            prefixo: 'PROD',                                   // Prefixo do ID
            colunaDestino: COLUNAS.PRODUTOS_CADASTRO.ID,       // Col A(1): Destino do ID gerado
            multiColuna: true,                                 // Monitora múltiplas colunas
            colunasMonitoradas: [                              // Colunas que disparam
              COLUNAS.PRODUTOS_CADASTRO.NOME,                  // Aba PRODUTOS_CADASTRO; Col B(2): Nome do produto
              COLUNAS.PRODUTOS_CADASTRO.FONTE                  // Aba PRODUTOS_CADASTRO; Col D(4): Fonte do produto
            ]
          }
        }, // Fim do Handler 1 - Numeração PRODUTOS_CADASTRO

        // Handler 2: Validação de campos operacionais
        {
          nome: 'validacao',                                   // Nome do handler
          modulo: 'Module_VALIDACAO',                         // Módulo de validação
          colunas: [                                          // Colunas a validar
            COLUNAS.PRODUTOS_CADASTRO.TAXA_JUROS,             // Aba PRODUTOS_CADASTRO; Col E(5): Taxa de juros padrão
            COLUNAS.PRODUTOS_CADASTRO.PRAZO_MAXIMO,           // Aba PRODUTOS_CADASTRO; Col F(6): Prazo máximo permitido
            COLUNAS.PRODUTOS_CADASTRO.PRAZO_MINIMO,           // Aba PRODUTOS_CADASTRO; Col G(7): Prazo mínimo permitido
            COLUNAS.PRODUTOS_CADASTRO.VALOR_MINIMO            // Aba PRODUTOS_CADASTRO; Col H(8): Valor mínimo para contratação
          ],
          options: {                                          // Tipos de validação
            colunasValidacao: {                               // Mapeamento coluna → tipo
              [COLUNAS.PRODUTOS_CADASTRO.TAXA_JUROS]:   'percentual',        // Valida percentual
              [COLUNAS.PRODUTOS_CADASTRO.PRAZO_MAXIMO]: 'numeroPositivo',    // Valida número > 0
              [COLUNAS.PRODUTOS_CADASTRO.PRAZO_MINIMO]: 'numeroPositivo',    // Valida número > 0
              [COLUNAS.PRODUTOS_CADASTRO.VALOR_MINIMO]: 'numeroPositivo'     // Valida número > 0
            }
          }
        }, // Fim do Handler 2 - Validação PRODUTOS_CADASTRO

        // Handler 3: Dropdown de fonte de produtos
        {
          nome: 'dropdown_fonte',                              // Nome específico do handler
          modulo: 'Module_DROPDOWN',                          // Módulo de dropdown
          colunas: [ COLUNAS.PRODUTOS_CADASTRO.FONTE ],       // Aba PRODUTOS_CADASTRO; Col D(4): Fonte do recurso (ex: FNO, BNDES)
          options: {                                          // Configurações do dropdown
            fonte: {                                          // Configuração da fonte de dados
              nomeAba: 'CONFIG_LISTAS',                       // Aba que contém as listas
              colEtapa: COLUNAS.CONFIG_LISTAS.PROD_CRED_FONTE, // Aba CONFIG_LISTAS; Col D(4): Fontes de crédito por produto
              linhaInicial: 3                                 // Primeira linha de dados na lista
            },
            colEtapa: COLUNAS.PRODUTOS_CADASTRO.FONTE         // Col D(4): Coluna de destino
          }
        } // Fim do Handler 3 - Dropdown PRODUTOS_CADASTRO (último handler da aba)

        // ─────────────────────────────────────────────────────────
        // Handler de visões comentado (temporariamente desativado)
        // ─────────────────────────────────────────────────────────

        // Handler de visões para produtos (COMENTADO)
        // Motivo: Sistema de visões ainda não implementado no Module_VISOES
        // Função: Permitiria múltiplas visualizações dos produtos cadastrados
        // Status: Aguardando implementação completa do sistema de visões
        // Benefício futuro: Facilitar gestão e análise do catálogo de produtos
        // Visões planejadas: Essencial, Operacional e Completa
        // {
        //   nome: 'visoes',                                    // Nome do handler de visões
        //   modulo: 'Module_VISOES',                          // Módulo responsável pelas visões
        //   colunas: [ COLUNAS.PRODUTOS_CADASTRO.ID ],        // Coluna que dispara as visões
        //   options: {                                        // Configurações das visões
        //     visoes: {                                       // Definição das visões disponíveis
        //
        //       ESSENCIAL: {                                  // Visão com campos principais
        //         nome: "📋 Produtos Essenciais",             // Nome exibido na interface
        //         descricao: "Campos principais para cadastro", // Descrição da visão
        //         colunasVisiveis: [                          // Colunas visíveis nesta visão
        //           "A","B","D","E","F","G","H","I"           // ID, Nome, Fonte, Taxa, Prazos, Valor, Ativo
        //         ],
        //         cor: "#4CAF50",                             // Cor de identificação (verde)
        //         prioridade: 1                               // Prioridade de exibição
        //       },
        //
        //       OPERACIONAL: {                               // Visão focada em operação
        //         nome: "⚙️ Visão Operacional",               // Nome exibido na interface
        //         descricao: "Foco em parâmetros operacionais", // Descrição da visão
        //         colunasVisiveis: [                          // Colunas visíveis nesta visão
        //           "A","B","E","F","G","H","I","K"           // ID, Nome, Taxa, Prazos, Valor, Ativo, Obrigatório
        //         ],
        //         cor: "#FF9800",                             // Cor de identificação (laranja)
        //         prioridade: 2                               // Prioridade de exibição
        //       },
        //
        //       COMPLETA: {                                  // Visão com todas as colunas
        //         nome: "📊 Visão Completa",                 // Nome exibido na interface
        //         descricao: "Todas as colunas visíveis",     // Descrição da visão
        //         colunasVisiveis: "TODAS",                   // Mostra todas as colunas
        //         cor: "#2196F3",                             // Cor de identificação (azul)
        //         prioridade: 3                               // Prioridade de exibição
        //       }
        //     }
        //   }
        // }
      ]
    }, // Fim da configuração PRODUTOS_CADASTRO até linha 400

// ═══════════════════════════════════════════════════════════
    // CONFIGURAÇÃO DA ABA PRODUTOS_VINCULADOS
    // ═══════════════════════════════════════════════════════════
  PRODUTOS_VINCULADOS: {

    // ─────────────────────────────────────────────────────────
    // Configurações básicas da aba
    // ─────────────────────────────────────────────────────────
    linhaInicial: 6,                    // Primeira linha de dados (cabeçalho até linha 5)
    maxCol: 17,                         // Última coluna relevante (coluna Q)

    // ─────────────────────────────────────────────────────────
    // Mapeamento semântico das colunas - SEQUÊNCIA REAL
    // ─────────────────────────────────────────────────────────
    colunas: {
      ID:                    COLUNAS.PRODUTOS_VINCULADOS.ID,                    // Col A(1): ID
      OPERACAO_ID_FK:        COLUNAS.PRODUTOS_VINCULADOS.OPERACAO_ID_FK,        // Col B(2): OPERAÇÃO ID
      CLIENTE_ID_FK:         COLUNAS.PRODUTOS_VINCULADOS.CLIENTE_ID_FK,         // Col C(3): CLIENTE ID
      CLIENTE_NOME_REF:      COLUNAS.PRODUTOS_VINCULADOS.CLIENTE_NOME_REF,      // Col D(4): CLIENTE
      NUM_OPERACAO:          COLUNAS.PRODUTOS_VINCULADOS.NUM_OPERACAO,          // Col E(5): Nº OPERACAO
      DATA_ENTRADA:          COLUNAS.PRODUTOS_VINCULADOS.DATA_ENTRADA,          // Col F(6): DATA ENTRADA
      PRODUTO_ID_FK:         COLUNAS.PRODUTOS_VINCULADOS.PRODUTO_ID_FK,         // Col G(7): PRODUTO ID
      PRODUTO_NOME_REF:      COLUNAS.PRODUTOS_VINCULADOS.PRODUTO_NOME_REF,      // Col H(8): PRODUTO NOME
      VALOR:                 COLUNAS.PRODUTOS_VINCULADOS.VALOR,                 // Col I(9): VALOR
      ETAPA:                 COLUNAS.PRODUTOS_VINCULADOS.ETAPA,                 // Col J(10): ETAPA
      SITUACAO:              COLUNAS.PRODUTOS_VINCULADOS.SITUACAO,              // Col K(11): SITUAÇÃO
      DETALHE:               COLUNAS.PRODUTOS_VINCULADOS.DETALHE,                // Col L(12): DETALHE
      MODALIDADE_PAGAMENTO:  COLUNAS.PRODUTOS_VINCULADOS.MODALIDADE_PAGAMENTO,  // Col M(13): MOD PAGTO
      DATA_CONTRATACAO:      COLUNAS.PRODUTOS_VINCULADOS.DATA_CONTRATACAO,      // Col N(14): DAT. CONTRATAÇÃO
      DATA_DEBITO:           COLUNAS.PRODUTOS_VINCULADOS.DATA_DEBITO,           // Col O(15): DATA DÉBITO
      VIGENCIA:              COLUNAS.PRODUTOS_VINCULADOS.VIGENCIA,              // Col P(16): VIGÊNCIA PROD.
      TIMESTAMP:             COLUNAS.PRODUTOS_VINCULADOS.TIMESTAMP              // Col Q(17): TIMESTAMP
    },

    // ─────────────────────────────────────────────────────────
    // Handlers executados nos eventos onEdit por coluna
    // ─────────────────────────────────────────────────────────
    handlers: [

      // Handler 1: Geração automática de ID único
      {
         nome: 'numeracao',
        modulo: 'Module_NUMERADOR',
        colunas: [
          COLUNAS.PRODUTOS_VINCULADOS.OPERACAO_ID_FK,  // B
          COLUNAS.PRODUTOS_VINCULADOS.PRODUTO_ID_FK,   // G
          COLUNAS.PRODUTOS_VINCULADOS.VALOR            // I
        ],
        options: {
          ativo: true,
          prefixo: 'PRV',
          colunaDestino: COLUNAS.PRODUTOS_VINCULADOS.ID,
          multiColuna: true,
          colunasMonitoradas: [
            COLUNAS.PRODUTOS_VINCULADOS.OPERACAO_ID_FK,
            COLUNAS.PRODUTOS_VINCULADOS.PRODUTO_ID_FK,
            COLUNAS.PRODUTOS_VINCULADOS.VALOR
          ]
        }
      }, // Fim do Handler 1 - Numeração

      // Handler 2: Relacionamento com OPERACOES (busca dados da operação)
      {
        nome: 'relacionamento_operacoes',
        modulo: 'Module_RELACIONAMENTO',
        colunas: [
          COLUNAS.PRODUTOS_VINCULADOS.OPERACAO_ID_FK,         // Col B(2): ID da operação
          COLUNAS.PRODUTOS_VINCULADOS.NUM_OPERACAO            // Col E(5): Número da operação
        ],
        options: {
          campos: [
            // Busca por ID da operação
            {
              colunaDisparo: COLUNAS.PRODUTOS_VINCULADOS.OPERACAO_ID_FK,
              abaFonte: 'OPERACOES',
              colunaChaveFonte: COLUNAS.OPERACOES.ID,
              colunasDestino: {
                [COLUNAS.PRODUTOS_VINCULADOS.NUM_OPERACAO]: COLUNAS.OPERACOES.NUM_OPERACAO,
                [COLUNAS.PRODUTOS_VINCULADOS.CLIENTE_ID_FK]: COLUNAS.OPERACOES.CLIENTE_ID_FK,
                [COLUNAS.PRODUTOS_VINCULADOS.CLIENTE_NOME_REF]: COLUNAS.OPERACOES.NOME_CLIENTE
              },
              sobrescreverSePreenchido: true,
              sugestaoParcial: false,
              maxSugestoes: 1
            },
            // Busca por número da operação
            {
              colunaDisparo: COLUNAS.PRODUTOS_VINCULADOS.NUM_OPERACAO,
              abaFonte: 'OPERACOES',
              colunaChaveFonte: COLUNAS.OPERACOES.NUM_OPERACAO,
              colunasDestino: {
                [COLUNAS.PRODUTOS_VINCULADOS.OPERACAO_ID_FK]: COLUNAS.OPERACOES.ID,
                [COLUNAS.PRODUTOS_VINCULADOS.CLIENTE_ID_FK]: COLUNAS.OPERACOES.CLIENTE_ID_FK,
                [COLUNAS.PRODUTOS_VINCULADOS.CLIENTE_NOME_REF]: COLUNAS.OPERACOES.NOME_CLIENTE
              },
              sobrescreverSePreenchido: false,
              sugestaoParcial: true,
              maxSugestoes: 5
            }
          ]
        }
      }, // Fim do Handler 2 - Relacionamento Operações

      // Handler 3: Relacionamento com PRODUTOS_CADASTRO (busca dados do produto)
      {
        nome: 'relacionamento_produtos',
        modulo: 'Module_RELACIONAMENTO',
        colunas: [
          COLUNAS.PRODUTOS_VINCULADOS.PRODUTO_ID_FK,          // Col G(7): ID do produto
          COLUNAS.PRODUTOS_VINCULADOS.PRODUTO_NOME_REF        // Col H(8): Nome do produto
        ],
        options: {
          campos: [
            // Busca por ID do produto
            {
              colunaDisparo: COLUNAS.PRODUTOS_VINCULADOS.PRODUTO_ID_FK,
              abaFonte: 'PRODUTOS_CADASTRO',
              colunaChaveFonte: COLUNAS.PRODUTOS_CADASTRO.ID,
              colunasDestino: {
                [COLUNAS.PRODUTOS_VINCULADOS.PRODUTO_NOME_REF]: COLUNAS.PRODUTOS_CADASTRO.NOME
              },
              sobrescreverSePreenchido: true,
              sugestaoParcial: false,
              maxSugestoes: 1,
              filtros: {
                [COLUNAS.PRODUTOS_CADASTRO.ATIVO]: true        // Apenas produtos ativos
              }
            },
            // Busca por nome do produto
            {
              colunaDisparo: COLUNAS.PRODUTOS_VINCULADOS.PRODUTO_NOME_REF,
              abaFonte: 'PRODUTOS_CADASTRO',
              colunaChaveFonte: COLUNAS.PRODUTOS_CADASTRO.NOME,
              colunasDestino: {
                [COLUNAS.PRODUTOS_VINCULADOS.PRODUTO_ID_FK]: COLUNAS.PRODUTOS_CADASTRO.ID
              },
              sobrescreverSePreenchido: false,
              sugestaoParcial: true,
              maxSugestoes: 5,
              filtros: {
                [COLUNAS.PRODUTOS_CADASTRO.ATIVO]: true
              }
            }
          ]
        }
      }, // Fim do Handler 3 - Relacionamento Produtos

      // Handler 4: Validação de campos críticos
      {
        nome: 'validacao',
        modulo: 'Module_VALIDACAO',
        colunas: [
          COLUNAS.PRODUTOS_VINCULADOS.VALOR,                 // Col I(9): Valor do produto
          COLUNAS.PRODUTOS_VINCULADOS.DATA_ENTRADA,
          COLUNAS.PRODUTOS_VINCULADOS.DATA_CONTRATACAO,      // Col N(14): Data de contratação
          COLUNAS.PRODUTOS_VINCULADOS.DATA_DEBITO,           // Col O(15): Data de débito
          COLUNAS.PRODUTOS_VINCULADOS.VIGENCIA               // Col P(16): Vigência em meses
        ],
        options: {
          colunasValidacao: {
            [COLUNAS.PRODUTOS_VINCULADOS.VALOR]: 'numeroPositivo',
            [COLUNAS.PRODUTOS_VINCULADOS.DATA_ENTRADA]: 'data',
            [COLUNAS.PRODUTOS_VINCULADOS.DATA_CONTRATACAO]: 'data',
            [COLUNAS.PRODUTOS_VINCULADOS.DATA_DEBITO]: 'data',
            [COLUNAS.PRODUTOS_VINCULADOS.VIGENCIA]: 'data'
          }
        }
      }, // Fim do Handler 4 - Validação

      // Handler 5: Dropdown hierárquico ETAPA → SITUAÇÃO → DETALHE
      {
        nome: 'dropdown_hierarquico',
        modulo: 'Module_DROPDOWN',
        colunas: [
          COLUNAS.PRODUTOS_VINCULADOS.ETAPA,                 // Col J(10): ETAPA
          COLUNAS.PRODUTOS_VINCULADOS.SITUACAO,              // Col K(11): SITUAÇÃO
          COLUNAS.PRODUTOS_VINCULADOS.DETALHE       // Col L(12): DETALHE
        ],
        options: {
          fonte: {
            nomeAba: 'CONFIG_LISTAS',
            colEtapa: COLUNAS.CONFIG_LISTAS.PROD_ETAPA,            // Col I(9): ETAPA
            colSituacao: COLUNAS.CONFIG_LISTAS.PROD_SITUACAO,      // Col J(10): SITUACAO
            colDetalhe: COLUNAS.CONFIG_LISTAS.PROD_DETAL_SIT,        // Col K(11): DETALHE
            linhaInicial: 3
          },
          colEtapa: COLUNAS.PRODUTOS_VINCULADOS.ETAPA,        // Col J(10)
          colSituacao: COLUNAS.PRODUTOS_VINCULADOS.SITUACAO, // Col K(11)
          colDetalhe: COLUNAS.PRODUTOS_VINCULADOS.DETALHE, // Col L(12)

          // Sistema de coloração hierárquica
          coloracao: {
            ativo: true,
            aplicarSomentePreenchidas: true,
            herancaSituacaoDetalhe: true,
            cores: {
              etapas: {
                'ANÁLISE': { fundo: '#e3f2fd', texto: '#1565c0' },       // Azul claro para análise
                'APROVADO': { fundo: '#e8f5e8', texto: '#2e7d32' },      // Verde claro para aprovado
                'REPROVADO': { fundo: '#ffebee', texto: '#c62828' },     // Vermelho claro para reprovado
                'CONTRATADO': { fundo: '#f3e5f5', texto: '#7b1fa2' }     // Roxo para contratado
              },
              situacoes: {
                'PENDENTE': { fundo: '#fff3e0', texto: '#ef6c00' },      // Laranja para pendente
                'EM_ANDAMENTO': { fundo: '#e0f2f1', texto: '#00695c' },  // Verde escuro para em andamento
                'CONCLUÍDO': { fundo: '#e8f5e8', texto: '#2e7d32' },     // Verde para concluído
                'CANCELADO': { fundo: '#ffebee', texto: '#c62828' },     // Vermelho para cancelado
                'SUSPENSO': { fundo: '#f5f5f5', texto: '#616161' }       // Cinza para suspenso
              },
              detalhes: {
                'DOCUMENTAÇÃO': { fundo: '#f3e5f5', texto: '#7b1fa2' },  // Roxo para documentação
                'ASSINATURA': { fundo: '#e0f2f1', texto: '#00695c' },    // Verde escuro para assinatura
                'REVISÃO': { fundo: '#fff3e0', texto: '#ef6c00' },       // Laranja para revisão
                'VALIDAÇÃO': { fundo: '#e3f2fd', texto: '#1565c0' },     // Azul para validação
                'LIBERADO': { fundo: '#e8f5e8', texto: '#2e7d32' },      // Verde para liberado
                'FINALIZADO': { fundo: '#e8f5e8', texto: '#2e7d32' }     // Verde para finalizado
              }
            }
          }
        }
      }, // Fim do Handler 5 - Dropdown Hierárquico

      // Handler 6: Dropdown MODALIDADE_PAGAMENTO (separado)
      {
        nome: 'dropdown_modalidade',
        modulo: 'Module_DROPDOWN',
        colunas: [ COLUNAS.PRODUTOS_VINCULADOS.MODALIDADE_PAGAMENTO ], // Col M(13): MOD PAGTO
        options: {
          fonte: {
            nomeAba: 'CONFIG_LISTAS',
            colEtapa: COLUNAS.CONFIG_LISTAS.PROD_PAGTO_METODO,  // Col M(13): PROD_PAGTO_METODO
            linhaInicial: 3
          },
          colEtapa: COLUNAS.PRODUTOS_VINCULADOS.MODALIDADE_PAGAMENTO
        }
      }, // Fim do Handler 6 - Dropdown Modalidade

      {
        nome:   'visoes',
        modulo: 'Module_VISOES',
        colunas: [ COLUNAS.PRODUTOS_VINCULADOS.ID ], // âncora estável
        options: {
          visoes: {
            OPERACIONAL: {
              nome:        "⚡ Visão Operacional",
              descricao:   "Campos essenciais do vínculo",
              colunasVisiveis: [
                COLUNAS.PRODUTOS_VINCULADOS.CLIENTE_NOME_REF,     // D
                COLUNAS.PRODUTOS_VINCULADOS.NUM_OPERACAO,         // E
                COLUNAS.PRODUTOS_VINCULADOS.DATA_ENTRADA,         // F
                COLUNAS.PRODUTOS_VINCULADOS.PRODUTO_NOME_REF,     // H
                COLUNAS.PRODUTOS_VINCULADOS.VALOR,                // I
                COLUNAS.PRODUTOS_VINCULADOS.ETAPA,                // J
                COLUNAS.PRODUTOS_VINCULADOS.SITUACAO,             // K
                COLUNAS.PRODUTOS_VINCULADOS.DETALHE,              // L
                COLUNAS.PRODUTOS_VINCULADOS.MODALIDADE_PAGAMENTO, // M
                COLUNAS.PRODUTOS_VINCULADOS.DATA_CONTRATACAO,     // N
                COLUNAS.PRODUTOS_VINCULADOS.DATA_DEBITO,          // O
                COLUNAS.PRODUTOS_VINCULADOS.VIGENCIA              // P
              ]
            },
            COMPLETO: {
              nome:        "📋 Visão Completa",
              descricao:   "Todas as colunas visíveis",
              colunasVisiveis: "TODAS"                            // A → Q
            }
          }
        }
      }
    ]
  },  // Fim da configuração PRODUTOS_VINCULADOS

    // ═══════════════════════════════════════════════════════════
    // CONFIGURAÇÃO DA ABA OPERACOES
    // ═══════════════════════════════════════════════════════════
    OPERACOES: {

      // ─────────────────────────────────────────────────────────
      // Configurações básicas da aba (maior aba do sistema)
      // ─────────────────────────────────────────────────────────
      linhaInicial: 6,                    // Primeira linha de dados (cabeçalho ocupa até linha 5)
      maxCol: 25,                         // Última coluna relevante (coluna Y → índice 25)

      // ─────────────────────────────────────────────────────────
      // Mapeamento semântico de cada coluna (A=1 … Y=25)
      // ─────────────────────────────────────────────────────────
      colunas: {
        ID:                                 COLUNAS.OPERACOES.ID,                          // Col A(1): Identificador único da operação (auto-gerado)
        CLIENTE_ID_FK:                      COLUNAS.OPERACOES.CLIENTE_ID_FK,               // Col B(2): Chave estrangeira para CLIENTES.ID
        CNPJ_CPF:                           COLUNAS.OPERACOES.CNPJ_CPF,                    // Col C(3): Documento do cliente (referência visual)
        NOME_CLIENTE:                   COLUNAS.OPERACOES.NOME_CLIENTE,                // Col D(4): Nome do cliente (referência visual)
        DATA_SOLICITACAO:                   COLUNAS.OPERACOES.DATA_SOLICITACAO,            // Col E(5): Data de solicitação da operação
        PRODUTO_ID_FK:                      COLUNAS.OPERACOES.PRODUTO_ID_FK,               // Col F(6): Chave estrangeira para PRODUTOS_CADASTRO.ID
        PRODUTO_NOME_REF:                   COLUNAS.OPERACOES.PRODUTO_NOME_REF,            // G: operacoes_produto_nome_ref
        VALOR:                              COLUNAS.OPERACOES.VALOR,                       // H: operacoes_valor
        NUM_OPERACAO:                       COLUNAS.OPERACOES.NUM_OPERACAO,                // I: operacoes_num_operacao
        DOCSFLOW_ID:                        COLUNAS.OPERACOES.DOCSFLOW_ID,                 // J: operacoes_docsflow_id
        ETAPA:                              COLUNAS.OPERACOES.ETAPA,                       // K: operacoes_etapa
        SITUACAO:                           COLUNAS.OPERACOES.SITUACAO,                    // L: operacoes_situacao
        SITUACAO_DETALHE:                   COLUNAS.OPERACOES.SITUACAO_DETALHE,            // M: operacoes_situacao_detalhe
        PRODUTOS_VISUAL:                    COLUNAS.OPERACOES.PRODUTOS_VISUAL,             // N: operacoes_produtos_visual
        COMENTARIO:                         COLUNAS.OPERACOES.COMENTARIO,                  // O: operacoes_comentario
        DATA_APROVACAO:                     COLUNAS.OPERACOES.DATA_APROVACAO,              // P: operacoes_data_aprovacao
        TIMESTAMP_OPERACAO:                 COLUNAS.OPERACOES.TIMESTAMP_OPERACAO,          // Q: operacoes_timestamp_operacao
        COMPROV_DATA_SOLICITACAO:           COLUNAS.OPERACOES.COMPROV_DATA_SOLICITACAO,    // R: operacoes_comprovacao_data_solicitacao
        COMPROV_TIPO:                       COLUNAS.OPERACOES.COMPROV_TIPO,                // S: operacoes_comprovacao_tipo
        COMPROV_DATA_FINALIZACAO:           COLUNAS.OPERACOES.COMPROV_DATA_FINALIZACAO,    // T: operacoes_comprovacao_data_finalizacao
        COMPROV_DOCSFLOW_ID:                COLUNAS.OPERACOES.COMPROV_DOCSFLOW_ID,         // U: operacoes_comprovacao_docsflow_id
        COMPROV_SITUACAO:                   COLUNAS.OPERACOES.COMPROV_SITUACAO,            // V: operacoes_comprovacao_situacao
        COMPROV_SITUACAO_DETALHE:           COLUNAS.OPERACOES.COMPROV_DETALHE,             // W: operacoes_comprovacao_detalhe
        COMPROV_COMENTARIO:                 COLUNAS.OPERACOES.COMPROV_COMENTARIO,          // X: operacoes_comprovacao_comentario
        COMPROV_TIMESTAMP:                  COLUNAS.OPERACOES.COMPROV_TIMESTAMP            // Y: operacoes_timestamp_comprovacao
      },

      // ─────────────────────────────────────────────────────────
      // Handlers executados nos eventos onEdit por coluna
      // ─────────────────────────────────────────────────────────
      handlers: [

        // Handler 1: Validação de campos críticos
        {
          nome:   'validacao',                                  // Nome do handler
          modulo: 'Module_VALIDACAO',                          // Módulo de validação
          colunas: [                                           // Colunas que serão validadas
            COLUNAS.OPERACOES.CNPJ_CPF,                        // Documento do cliente
            COLUNAS.OPERACOES.DATA_SOLICITACAO,                // Data de solicitação
            COLUNAS.OPERACOES.NUM_OPERACAO,                    // Número da operação
            COLUNAS.OPERACOES.DOCSFLOW_ID                      // ID do DocsFlow
          ],
          options: {                                           // Configurações de validação
            colunasValidacao: {                                // Mapeamento coluna → tipo de validação
              [COLUNAS.OPERACOES.CNPJ_CPF]:            'cpfOuCnpj',        // Valida formato CPF/CNPJ
              [COLUNAS.OPERACOES.DATA_SOLICITACAO]:    'data',             // Valida formato de data
              [COLUNAS.OPERACOES.NUM_OPERACAO]:        'codigoOperacao',   // Valida código de operação
              [COLUNAS.OPERACOES.DOCSFLOW_ID]:         'codigoDocsflow'    // Valida código DocsFlow
            }
          }
        }, // Fim do Handler 1 - Validação OPERACOES

        // ─────────────────────────────────────────────────────────
        // Handlers restantes da aba OPERACOES continuam no próximo artefato:
        // - Handler 2: relacionamento (clientes e produtos)
        // - Handler 3: numeracao (geração de IDs)
        // - Handler 4: visoes (operacional e completa)
        // - Handler 5: dropdown (etapa → situacao → detalhe)
        // ─────────────────────────────────────────────────────────
// Handler 2: Relacionamento com CLIENTES e PRODUTOS
        {
          nome:   'relacionamento',                             // Nome do handler de relacionamentos
          modulo: 'Module_RELACIONAMENTO',                     // Módulo responsável pelos relacionamentos
          colunas: [                                           // Colunas que disparam este handler
            COLUNAS.OPERACOES.CNPJ_CPF,                        // Aba OPERACOES; Col C(3): Documento do cliente
            COLUNAS.OPERACOES.NOME_CLIENTE,                    // Aba OPERACOES; Col D(4): Nome do cliente
            COLUNAS.OPERACOES.PRODUTO_ID_FK,                   // Aba OPERACOES; Col F(6): ID do produto
            COLUNAS.OPERACOES.PRODUTO_NOME_REF                 // Aba OPERACOES; Col G(7): Nome do produto
          ],
          options: {                                           // Configurações dos relacionamentos
            campos: [                                          // Array de configurações de relacionamento

              // Relacionamento com CLIENTES - por CNPJ/CPF
              {
                colunaDisparo:           COLUNAS.OPERACOES.CNPJ_CPF,          // Aba OPERACOES; Col C(3): Dispara busca por documento
                abaFonte:                'CLIENTES',                          // Aba onde buscar os dados
                colunaChaveFonte:        COLUNAS.CLIENTES.CNPJ_CPF,          // Aba CLIENTES; Col B(2): Chave de busca na fonte
                colunasDestino: {                                            // Mapeamento de colunas a preencher
                  [COLUNAS.OPERACOES.CLIENTE_ID_FK]: COLUNAS.CLIENTES.ID,    // Col B(2) ← Col A(1): ID do cliente
                  [COLUNAS.OPERACOES.NOME_CLIENTE]:  COLUNAS.CLIENTES.NOME,                                [COLUNAS.OPERACOES.NOME_CLIENTE]:  COLUNAS.CLIENTES.NOME
                },
                sobrescreverSePreenchido: false,                              // Sobrescreve campos já preenchidos
                sugestaoParcial:          true,                             // Não permite busca parcial
                maxSugestoes:             5                                  // Máximo de 1 resultado
              },

              // Relacionamento com CLIENTES - por Nome
              {
                colunaDisparo:           COLUNAS.OPERACOES.NOME_CLIENTE,     // Aba OPERACOES; Col D(4): Dispara busca por nome
                abaFonte:                'CLIENTES',                          // Aba onde buscar os dados
                colunaChaveFonte:        COLUNAS.CLIENTES.NOME,              // Aba CLIENTES; Col C(3): Chave de busca na fonte
                colunasDestino: {                                            // Mapeamento de colunas a preencher
                  [COLUNAS.OPERACOES.CLIENTE_ID_FK]: COLUNAS.CLIENTES.ID,    // Col B(2) ← Col A(1): ID do cliente
                  [COLUNAS.OPERACOES.CNPJ_CPF]:      COLUNAS.CLIENTES.CNPJ_CPF // Col C(3) ← Col B(2): Documento do cliente
                },
                sobrescreverSePreenchido: false,                             // Não sobrescreve se já preenchido
                sugestaoParcial:          true,                              // Permite busca parcial
                maxSugestoes:             5                                  // Máximo de 5 sugestões
              },

              // Relacionamento com PRODUTOS_CADASTRO - por ID
              {
                colunaDisparo:           COLUNAS.OPERACOES.PRODUTO_ID_FK,    // Aba OPERACOES; Col F(6): Dispara busca por ID produto
                abaFonte:                'PRODUTOS_CADASTRO',                 // Aba onde buscar os dados
                colunaChaveFonte:        COLUNAS.PRODUTOS_CADASTRO.ID,       // Aba PRODUTOS_CADASTRO; Col A(1): Chave de busca na fonte
                colunasDestino: {                                            // Mapeamento de colunas a preencher
                  [COLUNAS.OPERACOES.PRODUTO_NOME_REF]: COLUNAS.PRODUTOS_CADASTRO.NOME // Col G(7) ← Col B(2): Nome do produto
                },
                sobrescreverSePreenchido: true,                              // Sobrescreve se já preenchido
                sugestaoParcial:          false,                             // Não permite busca parcial
                maxSugestoes:             1                                  // Máximo de 1 resultado
              },

              // Relacionamento com PRODUTOS_CADASTRO - por Nome
              {
                colunaDisparo:           COLUNAS.OPERACOES.PRODUTO_NOME_REF, // Aba OPERACOES; Col G(7): Dispara busca por nome produto
                abaFonte:                'PRODUTOS_CADASTRO',                 // Aba onde buscar os dados
                colunaChaveFonte:        COLUNAS.PRODUTOS_CADASTRO.NOME,     // Aba PRODUTOS_CADASTRO; Col B(2): Chave de busca na fonte
                colunasDestino: {                                            // Mapeamento de colunas a preencher
                  [COLUNAS.OPERACOES.PRODUTO_ID_FK]: COLUNAS.PRODUTOS_CADASTRO.ID // Col F(6) ← Col A(1): ID do produto
                },
                sobrescreverSePreenchido: false,                             // Não sobrescreve se já preenchido
                sugestaoParcial:          true,                              // Permite busca parcial
                maxSugestoes:             5                                  // Máximo de 5 sugestões
              }
            ]
          }
        }, // Fim do Handler 2 - Relacionamento

        // Handler 3: Numeração inteligente de operações
        {
          nome:   'numeracao',                                  // Nome do handler de numeração
          modulo: 'Module_NUMERADOR',                          // Módulo responsável pela numeração
          colunas: [                                           // Colunas que disparam este handler
            COLUNAS.OPERACOES.CLIENTE_ID_FK,                   // Aba OPERACOES; Col B(2): ID do cliente
            COLUNAS.OPERACOES.CNPJ_CPF,                        // Aba OPERACOES; Col C(3): Documento do cliente
            COLUNAS.OPERACOES.DATA_SOLICITACAO                 // Aba OPERACOES; Col E(5): Data de solicitação
          ],
          options: {                                           // Configurações de numeração
            ativo: true,                                       // Handler está ativo
            prefixo:           'OPE',                          // Prefixo do ID gerado (Operação)
            colunaDestino:     COLUNAS.OPERACOES.ID,           // Col A(1): Destino do ID gerado
            multiColuna:       true,                           // Monitora múltiplas colunas
            colunasMonitoradas:[                               // Array de colunas que disparam numeração
              COLUNAS.OPERACOES.CLIENTE_ID_FK,                 // Aba OPERACOES; Col B(2): ID do cliente
              COLUNAS.OPERACOES.CNPJ_CPF,                      // Aba OPERACOES; Col C(3): Documento do cliente
              COLUNAS.OPERACOES.DATA_SOLICITACAO               // Aba OPERACOES; Col E(5): Data de solicitação
            ]
          }
        }, // Fim do Handler 3 - Numeração

        // Handler 4: Visões da aba OPERACOES (UI-only)
        {
          nome:   'visoes',
          modulo: 'Module_VISOES',
          colunas: [ COLUNAS.OPERACOES.ID ], // âncora estável
          options: {
            visoes: {
              OPERACIONAL: {
                nome:        "⚡ Visão Operacional",
                descricao:   "Campos essenciais para operação",
                colunasVisiveis: [
                  COLUNAS.OPERACOES.NOME_CLIENTE,        // D
                  COLUNAS.OPERACOES.PRODUTO_NOME_REF,    // G
                  COLUNAS.OPERACOES.VALOR,               // H
                  COLUNAS.OPERACOES.NUM_OPERACAO,        // I
                  COLUNAS.OPERACOES.DOCSFLOW_ID,         // J
                  COLUNAS.OPERACOES.ETAPA,               // K
                  COLUNAS.OPERACOES.SITUACAO,            // L
                  COLUNAS.OPERACOES.SITUACAO_DETALHE,    // M
                  COLUNAS.OPERACOES.PRODUTOS_VISUAL,     // N
                  COLUNAS.OPERACOES.COMENTARIO,          // O
                  COLUNAS.OPERACOES.DATA_APROVACAO       // P
                ]
              },
              COMPLETO: {
                nome:        "📋 Visão Completa",
                descricao:   "Todas as colunas visíveis",
                colunasVisiveis: "TODAS"
              }
            }
          }
        }, // Fim do Handler 4 - Visões
        {
          nome: 'regras_de_negocio',
          modulo: 'Module_REGRAS_NEGOCIO',
          // O dispatcher usa esta lista para saber QUANDO chamar o módulo.
          // O módulo, internamente, usa `colunasAlvo` de cada regra para decidir SE executa.
          // Devemos listar aqui TODAS as colunas que podem disparar QUALQUER regra de negócio.
          colunas: [
            COLUNAS.OPERACOES.VALOR,           // H - Para a regra de valor alto
            COLUNAS.OPERACOES.COMENTARIO,      // O - Para a regra de valor alto
            COLUNAS.OPERACOES.PRODUTOS_VISUAL, // N - Mantendo gatilhos futuros
            COLUNAS.OPERACOES.SITUACAO         // L - Para regras de mudança de status
          ],
          options: {} // Reservado para configurações futuras
        },

        // Handler 5: Dropdown hierárquico ETAPA → SITUACAO → DETALHE
        {
          nome: 'dropdown',                                   // Nome do handler de dropdown
          modulo: 'Module_DROPDOWN',                         // Módulo responsável pelos dropdowns
          colunas: [                                         // Colunas com dropdown hierárquico
            COLUNAS.OPERACOES.ETAPA,                         // Aba OPERACOES; Col K(11): Etapa atual da operação no workflow
            COLUNAS.OPERACOES.SITUACAO,                      // Aba OPERACOES; Col L(12): Situação principal da operação
            COLUNAS.OPERACOES.SITUACAO_DETALHE               // Aba OPERACOES; Col M(13): Detalhamento da situação
          ],
          options: {                                         // Configurações do dropdown hierárquico

            // Configuração da fonte de dados hierárquicos
            fonte: {                                         // Fonte de dados para os dropdowns
              nomeAba: 'CONFIG_LISTAS',                      // Aba que contém as listas hierárquicas
              colEtapa: COLUNAS.CONFIG_LISTAS.ETAPA,         // Aba CONFIG_LISTAS; Col I(9): Lista de etapas
              colSituacao: COLUNAS.CONFIG_LISTAS.SITUACAO,   // Aba CONFIG_LISTAS; Col J(10): Lista de situações
              colDetalhe: COLUNAS.CONFIG_LISTAS.DETALHE,     // Aba CONFIG_LISTAS; Col K(11): Lista de detalhes
              linhaInicial: 3                                // Primeira linha de dados nas listas
            },

            // Mapeamento das colunas na aba de destino
            colEtapa: COLUNAS.OPERACOES.ETAPA,               // Col K(11): Etapa na aba OPERACOES
            colSituacao: COLUNAS.OPERACOES.SITUACAO,         // Col L(12): Situação na aba OPERACOES
            colDetalhe: COLUNAS.OPERACOES.SITUACAO_DETALHE,  // Col M(13): Detalhe na aba OPERACOES

            // Configuração de coloração automática por tipo
            coloracao: {
              ativo: true,
              aplicarSomentePreenchidas: true,
              herancaSituacaoDetalhe: true,
              cores: {
                etapas: {
                  'INTERNALIZADO': { fundo: '#007AFF', texto: '#FFFFFF' },
                  'ANALISE':       { fundo: '#007AFF', texto: '#FFFFFF' },
                  'CONTRATADO':    { fundo: '#2DA544', texto: '#FFFFFF' },
                  'LIBERACAO':     { fundo: '#2DA544', texto: '#FFFFFF' },
                  'COMPROVACAO':   { fundo: '#2DA544', texto: '#FFFFFF' }
                },
                situacoes: {
                  'EM FILA PARA CONFECCAO':         { fundo: '#007AFF', texto: '#FFFFFF' },
                  'CONFEC. PROPOSTA':               { fundo: '#007AFF', texto: '#FFFFFF' },
                  'ASSINATURA PROPOSTA':            { fundo: '#007AFF', texto: '#FFFFFF' },
                  'ESTRUTURACAO':                   { fundo: '#007AFF', texto: '#FFFFFF' },
                  'DESPACHO DO COMITE COMPETENTE':  { fundo: '#007AFF', texto: '#FFFFFF' },
                  'PRE CONTRATACAO':                { fundo: '#007AFF', texto: '#FFFFFF' },
                  'CONTRATADO':                     { fundo: '#2DA544', texto: '#FFFFFF' },

                  'CONFEC. PROPOSTA - PENDENCIAS':      { fundo: '#F97316', texto: '#FFFFFF' },
                  'ASSINATURA PROPOSTA - PENDENCIAS':   { fundo: '#F97316', texto: '#FFFFFF' },
                  'EM ANALISE - DILIGENCIA':            { fundo: '#F97316', texto: '#FFFFFF' },
                  'ESTRUTURACAO - DILIGENCIA':          { fundo: '#F97316', texto: '#FFFFFF' },
                  'PRE CONTRATACAO -DILIGENCIA':        { fundo: '#F97316', texto: '#FFFFFF' },

                  'AGUARDANDO REUNIAO DO COMITE':   { fundo: '#FDBF12', texto: '#000000' },
                  'AGUARDANDO CONTRATACAO':         { fundo: '#FDBF12', texto: '#000000' },

                  'INDEFERIDO':                     { fundo: '#DD3544', texto: '#FFFFFF' },
                  'RECONSIDERACAO':                 { fundo: '#FDBF12', texto: '#000000' },

                  // teste
                  'CONTRATADO-TESTE1':              { fundo: '#2DA544', texto: '#FFFFFF' },
                  'LIBERACAO-TESTE1':               { fundo: '#2DA544', texto: '#FFFFFF' },
                  'COMPROVACAO-TESTE1':             { fundo: '#2DA544', texto: '#FFFFFF' }
                },
                detalhes: {
                  // aguardando especificos
                  'AGUARD. DEVOLUCAO PRPSTA ASSINADA': { fundo: '#FDBF12', texto: '#000000' },

                  // bloqueios duros
                  'LIMITE VENCIDO':                 { fundo: '#DD3544', texto: '#FFFFFF' },
                  'RESTRITIVOS':                    { fundo: '#DD3544', texto: '#FFFFFF' },
                  'CLIENTE C/ RESTRITIVOS':         { fundo: '#DD3544', texto: '#FFFFFF' },
                  'PROPOSTA INDEFERIDA':            { fundo: '#DD3544', texto: '#FFFFFF' },

                  // falhas documentais/assinatura
                  'FALTA DOCUMENTOS':               { fundo: '#F97316', texto: '#FFFFFF' },
                  'DOCUMENTACAO AUSENTE':           { fundo: '#F97316', texto: '#FFFFFF' },
                  'DOCUMENTO SEM ASSINATURA':       { fundo: '#F97316', texto: '#FFFFFF' },
                  'ASS. DIGITAL INVALIDA':          { fundo: '#F97316', texto: '#FFFFFF' },
                  'ASSINATURA DIG. NAO VALIDA':     { fundo: '#F97316', texto: '#FFFFFF' },
                  'ASSINATURAS AUSENTES':           { fundo: '#F97316', texto: '#FFFFFF' },
                  'BALANCOS+DRE COM ERROS/INCOMPLETOS': { fundo: '#F97316', texto: '#FFFFFF' },
                  'BALANCOS+DRE: ASSINAT. INVALIDAS':   { fundo: '#F97316', texto: '#FFFFFF' },
                  'DOCS DE EMPRESAS COLIGADAS AUSENTES': { fundo: '#F97316', texto: '#FFFFFF' },
                  'DOCUMENTO INCONFORME':           { fundo: '#F97316', texto: '#FFFFFF' },
                  'CERT. INTEIRO TEOR VENCIDA':     { fundo: '#F97316', texto: '#FFFFFF' },
                  'CERTIDAO IPTU VENCIDA':          { fundo: '#F97316', texto: '#FFFFFF' },
                  'CNDS VENCIDAS':                  { fundo: '#F97316', texto: '#FFFFFF' },

                  // finais
                  'PROPOSTA CONTRATADA':            { fundo: '#2DA544', texto: '#FFFFFF' },

                  // reconsideracao
                  'ERRO DE ANALISE':                { fundo: '#FDBF12', texto: '#000000' },
                  'FATO NOVO':                      { fundo: '#FDBF12', texto: '#000000' },

                  // teste
                  'CONTRATADOTESTE2':               { fundo: '#2DA544', texto: '#FFFFFF' },
                  'LIBERACACAO-TESTE2':             { fundo: '#2DA544', texto: '#FFFFFF' },
                  'COMPROVACAO-TESTE2':             { fundo: '#2DA544', texto: '#FFFFFF' }
                }
              }
            }
          }
        } // Fim do Handler 5 - Dropdown (último handler, SEM vírgula)
      ]
    } // Fim da configuração OPERACOES

  },// Fim da seção SHEETS
  
                CALCULADORA: {
                  POLITICAS_GLOBAIS: { arredondamento: { metodo: "bancario", casas: 2 } },
                  PRESETS: {
                    "FNO-ANALISE": {
                      tipo: "FAIXAS_PERC",
                      params: {
                        faixas: [
                          { ate: 15000,   pct: 0.005  },
                          { ate: 200000,  pct: 0.0075 },
                          { ate: 1000000, pct: 0.01   },
                          { ate: "INF",   pct: 0.0125 }
                        ],
                        max: 500000
                      }
                    }
                  },
                  PRODUTOS: {
                    "PROD-001": { preset: "FNO-ANALISE" },
                    "PROD-010": { preset: "FNO-ANALISE" },
                    "PROD-011": { preset: "FNO-ANALISE" },
                    "PROD-012": { preset: "FNO-ANALISE" },
                    "PROD-013": { preset: "FNO-ANALISE" }
                  }
                }
              
}; // Fim da configuração CONFIG

// ═══════════════════════════════════════════════════════════════
// FIM DO ARQUIVO CONFIG.js
// ═══════════════════════════════════════════════════════════════
// ===== INÍCIO BLOCO DOCUMENTOS (MENU_ONLY) =====
CONFIG.DOCUMENTOS = CONFIG.DOCUMENTOS || {};
CONFIG.DOCUMENTOS.documentos_operacoes = {
  modulo: 'Module_DOCUMENTOS',
  ativacao: 'MENU_ONLY',
  lookup: { sheet: 'OPERACOES',  col: 'I', unico: true },
  options: {
    templateDocId: '1ADlkdGRZYpu8tET1gD0Z9E0jxxyg6p-4iDLoaN4FwJg',
    outFolderId: '1sZAOk66t4PfcP-38tl2gv_W2f90DTFEw',
    placeholders: {
  '{{NUM_OPERACAO}}': { aba: 'OPERACOES', col: 'NUM_OPERACAO', required: true },
  '{{DATA_HOJE}}':       { value: 'TODAY', format: 'dd/MM/yyyy' },
  '{{NOME_CLIENTE}}':    { aba: 'OPERACOES', col: 'NOME_CLIENTE', required: true },
  '{{CNPJ_CPF}}':        { aba: 'OPERACOES', col: 'CNPJ_CPF', format: 'doc-br', required: true },
  '{{CONTA_CORRENTE}}':  { aba: 'CLIENTES',  col: 'CONTA_CORRENTE', format: 'mask-000.000000-0', ref: 'CLIENTE_ID_FK' }
},
    output: { urlCol: 'COMENTARIO', namePattern: 'Contrato-${NOME_CLIENTE}-${ID}' },
    fileFormatDefault: 'PDF',
    allowFormats: ['PDF','DOCX','DOC'],
    idempotencyKey: ['NUM_OPERACAO'],
    lock: true,
    overwrite: false,
    keepDocCopy: false
  }
};
// Saneamento: garantir que NÃO há handler de DOCUMENTOS no pipeline onEdit
if (CONFIG.SHEETS?.OPERACOES?.HANDLERS) {
  CONFIG.SHEETS.OPERACOES.HANDLERS =
    CONFIG.SHEETS.OPERACOES.HANDLERS.filter(h => h.modulo !== 'Module_DOCUMENTOS');
}
