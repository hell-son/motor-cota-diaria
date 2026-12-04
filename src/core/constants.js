/**
 * @fileoverview Parâmetros fixos de negócio, sentinelas de fallback e dicionários de
 * mapeamento de colunas do Motor de Prêmio por Cota Diária (Projeto Pandora).
 *
 * Módulo 100% JavaScript puro (agnóstico de UI/React), projetado para auditoria e
 * portabilidade direta para o ERP corporativo pela equipe de TI.
 */

/** Nome oficial do projeto/motor para rastreabilidade em auditorias e pacotes JSON. */
export const MOTOR_PROJETO_NOME = "Projeto Pandora — Motor de Prêmio por Cota Diária";

/** Versão semântica da especificação matemática e de regras de negócio do motor. */
export const MOTOR_VERSION = "2.0.0";

/* ============================================================================
 * PARÂMETROS DA REGRA DE LIDERANÇA (FISCAIS / ENCARREGADOS)
 * ============================================================================
 * Regra oficial:
 *   1. Prêmio base do líder = Média aritmética (R$) do prêmio de produção de
 *      TODA a equipe ativa sob sua gestão (soma dos prêmios / nº de colaboradores).
 *   2. Salvaguarda de turma reduzida: se a equipe tiver menos de LIDERANCA_TIME_MIN
 *      colaboradores (0 < N < 20) e a média ultrapassar LIDERANCA_TETO, o prêmio
 *      final do líder fica limitado a LIDERANCA_TETO (R$ 500,00), independentemente
 *      da operação executada (poda, colheita, etc.).
 * ============================================================================ */

/** Quantidade mínima de colaboradores na equipe para isenção do teto de liderança. */
export const LIDERANCA_TIME_MIN = 20;

/** Valor máximo (teto em R$) pago ao líder quando sua equipe possui menos de 20 colaboradores. */
export const LIDERANCA_TETO = 500;

/* ============================================================================
 * SENTINELAS, UNIDADES E VALORES DE CONTROLE
 * ============================================================================ */

/** Caractere curinga utilizado na chave de regra geral quando o município está em branco (`TAREFA|*`). */
export const REGRA_WILDCARD_MUNICIPIO = "*";

/** Rótulo padrão exibido/armazenado quando uma dimensão opcional (ex.: Polo, Fiscal, CEI) está ausente. */
export const VALOR_AUSENTE = "—";

/** Valor sentinela de filtro que indica ausência de recorte restritivo (todos os registros). */
export const FILTRO_TODOS = "TODOS";

/** Lista de valores textuais interpretados como verdadeiro ("SIM") na coluna `PAGA_PRODUCAO`. */
export const VALORES_AFIRMATIVOS = ["SIM", "S", "TRUE", "1", "X", "YES"];

/** Unidade operacional padrão para tarefas de colheita, corte e carregamento. */
export const UNIDADE_PADRAO = "CACHO";

/** Unidade operacional atribuída a tarefas de poda ou plantio. */
export const UNIDADE_PLANTA = "PLANTA";

/* ============================================================================
 * ESPECIFICAÇÃO DOCUMENTAL DE CHAVES DE AGRUPAMENTO (REFERÊNCIA ERP)
 * ============================================================================ */

/** Composição da chave de consolidação diária de produção antes da aplicação da cota. */
export const CHAVE_CONSOLIDACAO_DIARIA_SPEC =
  "DATA_STR|MATRICULA|COLABORADOR|TAREFA|MUNICIPIO|[EXCECAO_FAZENDA]";

/** Composição da chave de consolidação diária exibida na tabela do Extrato Individual. */
export const CHAVE_EXTRATO_DIARIO_SPEC = "DATA_STR|FAZENDA|TAREFA";

/** Composição da chave de consolidação por tarefa usada no Resumo do Extrato e Relatório de Líder. */
export const CHAVE_RESUMO_TAREFA_SPEC =
  "MATRICULA|COLABORADOR|TAREFA|FISCAL|MUNICIPIO|[EXCECAO_FAZENDA]";

/* ============================================================================
 * DICIONÁRIOS DE MAPEAMENTO DE COLUNAS E CAMPOS OBRIGATÓRIOS
 * ============================================================================ */

/** Aliases reconhecidos automaticamente para a planilha de Produção Diária. */
export const PRODUCAO_ALIASES = {
  DATA: ["DATA", "DATALANCAMENTO", "DATA LANCAMENTO"],
  MATRICULA: ["MATRICULA", "MAT"],
  COLABORADOR: ["COLABORADOR", "NOME", "FUNCIONARIO"],
  TAREFA: ["TAREFA"],
  MUNICIPIO: ["MUNICIPIO"],
  POLO: ["POLO"],
  FAZENDA: ["FAZENDA"],
  FISCAL: ["FISCAL", "LIDER"],
  PRODUCAO: ["PRODUCAO", "QTD", "QUANTIDADE"],
  QUADRA: ["QUADRA"],
  UNIDADE: ["UNIDADE"],
};

/** Colunas mínimas obrigatórias para processar a Produção Diária. */
export const PRODUCAO_REQUIRED = ["DATA", "COLABORADOR", "TAREFA", "PRODUCAO"];

/** Aliases reconhecidos automaticamente para a planilha de Regras de Cota Diária. */
export const REGRAS_ALIASES = {
  TAREFA: ["TAREFA"],
  MUNICIPIO: ["MUNICIPIO"],
  FAZENDA: ["FAZENDA", "FAZ", "PROPRIEDADE", "EXCECAO FAZENDA", "EXCEÇÃO FAZENDA"],
  COTA_DIA: ["COTA DIA", "COTADIA"],
  VALOR_CACHO: ["VALOR CACHO", "VALORCACHO", "VALOR UNITARIO"],
};

/** Colunas mínimas obrigatórias para processar as Regras de Cota Diária. */
export const REGRAS_REQUIRED = ["TAREFA", "COTA_DIA", "VALOR_CACHO"];

/** Aliases reconhecidos automaticamente para a tabela opcional de De-Para de Fiscais. */
export const FISCAL_ALIASES = {
  USUARIO: ["USUARIO", "USER", "LOGIN", "FISCAL"],
  NOME_COMPLETO: ["NOME COMPLETO", "NOME", "FISCAL COMPLETO", "NOME FISCAL"],
};

/** Colunas obrigatórias quando a tabela de De-Para de Fiscais é fornecida. */
export const FISCAL_REQUIRED = ["USUARIO", "NOME_COMPLETO"];

/** Aliases reconhecidos automaticamente para a tabela opcional de Tarefas que Pagam Produção. */
export const TAREFAS_ALIASES = {
  TAREFA: ["TAREFA"],
  PAGA_PRODUCAO: ["PAGA PRODUCAO", "PAGA PRODUÇÃO", "PAGA"],
};

/** Colunas obrigatórias quando a tabela de Tarefas Válidas é fornecida. */
export const TAREFAS_REQUIRED = ["TAREFA"];

/** Aliases reconhecidos automaticamente para o Quadro de Colaboradores / Movimentação (Rescisão). */
export const RESCISAO_ALIASES = {
  COLABORADOR: [
    "COLABORADOR",
    "NOME",
    "NOME COLABORADOR",
    "FUNCIONARIO",
    "NOME COMPLETO",
    "NOME_COMPLETO",
    "TRABALHADOR",
  ],
  MATRICULA: ["MATRICULA", "MAT", "CODIGO", "CADASTRO"],
  ADMISSAO: [
    "ADMISSAO",
    "ADMISSÃO",
    "DATA DE ADMISSAO",
    "DATA DE ADMISSÃO",
    "DATA ADMISSAO",
    "DATA ADMISSÃO",
    "DT ADMISSAO",
    "DT_ADMISSAO",
  ],
  DATA_SAIDA: [
    "RESCISAO",
    "RESCISÃO",
    "DATA DE SAIDA",
    "DATA SAIDA",
    "DATA DE SAÍDA",
    "DATA SAÍDA",
    "SAIDA",
    "DEMISSAO",
    "DATA DEMISSAO",
    "DT RESCISAO",
    "DT_RESCISAO",
  ],
  CEI: ["CEI", "NUMERO CEI", "Nº CEI", "CADASTRO CEI", "CEI/CAEPF", "CAEPF"],
  MUNICIPIO: ["MUNICIPIO", "CIDADE", "CIDADE/MUNICIPIO", "LOCAL", "MUN"],
  POLO: ["POLO", "UNIDADE", "FILIAL", "REGIONAL", "SETOR"],
};

/** Colunas obrigatórias quando o Quadro de Colaboradores / Rescisão é fornecido. */
export const RESCISAO_REQUIRED = ["COLABORADOR"];

/** Aliases reconhecidos automaticamente para a planilha opcional de Retroativos / Férias. */
export const RETROATIVO_ALIASES = {
  COLABORADOR: [
    "COLABORADOR",
    "NOME",
    "NOME COLABORADOR",
    "FUNCIONARIO",
    "NOME COMPLETO",
    "NOME_COMPLETO",
    "TRABALHADOR",
  ],
  VALOR_RETROATIVO: [
    "VALOR RETROATIVO",
    "VALOR",
    "RETROATIVO",
    "VALOR FERIAS",
    "FERIAS",
    "PREMIO RETROATIVO",
    "VALOR_RETROATIVO",
    "VALOR PAGO",
    "TOTAL",
    "VALOR (R$)",
    "VALOR RETROATIVO (R$)",
    "PREMIO",
    "PREMIAÇÃO",
    "PREMIACAO",
  ],
  MES_PAGAMENTO: [
    "MES DE PAGAMENTO",
    "MES PAGAMENTO",
    "MES DE REFERENCIA",
    "MES REFERENCIA",
    "MES",
    "DATA DE PAGAMENTO",
    "DATA PAGAMENTO",
    "REFERENCIA",
    "COMPETENCIA",
    "MES_PAGAMENTO",
    "DATA",
    "PERIODO",
    "MÊS",
    "MÊS DE PAGAMENTO",
    "MÊS DE REFERÊNCIA",
    "COMPETÊNCIA",
    "MES/ANO",
    "MÊS/ANO",
  ],
  MUNICIPIO: ["MUNICIPIO", "CIDADE", "CIDADE/MUNICIPIO", "LOCAL", "MUN"],
  POLO: ["POLO", "UNIDADE", "FILIAL", "REGIONAL", "SETOR"],
  MATRICULA: ["MATRICULA", "MAT", "CODIGO", "CADASTRO"],
};

/** Colunas obrigatórias quando a tabela de Retroativos / Férias é fornecida. */
export const RETROATIVO_REQUIRED = ["COLABORADOR", "VALOR_RETROATIVO", "MES_PAGAMENTO"];
