/**
 * @fileoverview Motor principal de cálculo de Prêmio por Cota Diária (Core Engine).
 *
 * Contém o pipeline sequencial e determinístico de apuração diária:
 *   1. Canonicalização dos apontamentos brutos de produção
 *   2. Filtro de tarefas elegíveis a prêmio de produção
 *   3. Tradução de código de fiscal via tabela De-Para
 *   4. Indexação de regras de cota padrão (Município / Geral) e Exceções por Fazenda
 *   5. Consolidação de múltiplos lançamentos no mesmo dia por colaborador/tarefa
 *   6. Cálculo matemático de excedente diário e prêmio financeiro
 *
 * Módulo 100% JavaScript puro (zero dependências externas ou de UI).
 */

import {
  FISCAL_REQUIRED,
  REGRA_WILDCARD_MUNICIPIO,
  TAREFAS_REQUIRED,
  VALORES_AFIRMATIVOS,
  VALOR_AUSENTE,
} from "./constants.js";
import {
  cleanFazendaName,
  cleanMatricula,
  cleanName,
  fmtDateBR,
  getUnidadeTarefa,
  mappingOk,
  monthKey,
  parseDateValue,
  toNum,
} from "./normalizers.js";

/**
 * Etapa 1: Converte as linhas brutas da planilha de produção em objetos canônicos tipados
 * e descarta registros inválidos (sem data válida, sem colaborador ou sem tarefa).
 *
 * @param {Array<Record<string, unknown>>} rows - Linhas brutas lidas do CSV/XLSX de produção.
 * @param {Record<string, string>} mapProd - Mapeamento de colunas de produção.
 * @returns {Array<Object>} Lista de apontamentos de produção canonicalizados.
 */
export function canonicalizarProducao(rows, mapProd) {
  if (!Array.isArray(rows) || !mapProd) return [];

  return rows
    .map((r) => {
      const date = parseDateValue(r[mapProd.DATA]);
      const rawTarefa = String(r[mapProd.TAREFA] ?? "").trim().toUpperCase();
      const fiscalOrigem = mapProd.FISCAL
        ? String(r[mapProd.FISCAL] ?? "").trim().toUpperCase() || VALOR_AUSENTE
        : VALOR_AUSENTE;

      return {
        DATA: date,
        DATA_STR: fmtDateBR(date),
        MES: monthKey(date),
        MATRICULA: mapProd.MATRICULA ? cleanMatricula(r[mapProd.MATRICULA]) : "",
        COLABORADOR: String(r[mapProd.COLABORADOR] ?? "").trim().toUpperCase(),
        TAREFA: rawTarefa,
        MUNICIPIO: mapProd.MUNICIPIO ? String(r[mapProd.MUNICIPIO] ?? "").trim().toUpperCase() : "",
        POLO: mapProd.POLO ? String(r[mapProd.POLO] ?? "").trim().toUpperCase() || VALOR_AUSENTE : VALOR_AUSENTE,
        FAZENDA: mapProd.FAZENDA ? String(r[mapProd.FAZENDA] ?? "").trim().toUpperCase() : "",
        FISCAL_ORIGEM: fiscalOrigem,
        FISCAL: fiscalOrigem,
        QUADRA: mapProd.QUADRA ? String(r[mapProd.QUADRA] ?? "").trim().toUpperCase() : "",
        UNIDADE: getUnidadeTarefa(rawTarefa, mapProd.UNIDADE ? r[mapProd.UNIDADE] : null),
        PRODUCAO: toNum(r[mapProd.PRODUCAO]),
      };
    })
    .filter((r) => r.DATA && r.COLABORADOR && r.TAREFA);
}

/**
 * Etapa 2: Filtra os apontamentos mantendo apenas tarefas configuradas como elegíveis a
 * pagamento de produção. Caso nenhuma tabela de tarefas válidas seja fornecida, todos os
 * apontamentos seguem adiante.
 *
 * @param {Array<Object>} prodCanon - Lista de apontamentos canonicalizados.
 * @param {Array<Record<string, unknown>>|null|undefined} tarefasRows - Linhas da planilha de tarefas.
 * @param {Record<string, string>|null|undefined} mapTarefas - Mapeamento da planilha de tarefas.
 * @returns {{
 *   prodFiltrado: Array<Object>,
 *   tarefasIgnoradas: number,
 *   tarefasNaoListadas: string[],
 *   tarefasValidasList: string[]
 * }} Resultado filtrado e métricas de auditoria.
 */
export function filtrarTarefasValidas(prodCanon, tarefasRows, mapTarefas) {
  if (!Array.isArray(tarefasRows) || !tarefasRows.length || !mappingOk(mapTarefas, TAREFAS_REQUIRED)) {
    return {
      prodFiltrado: prodCanon,
      tarefasIgnoradas: 0,
      tarefasNaoListadas: [],
      tarefasValidasList: [],
    };
  }

  const validasExact = new Set();
  const validasNorm = new Set();

  tarefasRows.forEach((r) => {
    const tarefa = String(r[mapTarefas.TAREFA] ?? "").trim().toUpperCase();
    if (!tarefa) return;

    let paga = true;
    if (mapTarefas.PAGA_PRODUCAO) {
      const v = String(r[mapTarefas.PAGA_PRODUCAO] ?? "").trim().toUpperCase();
      paga = VALORES_AFIRMATIVOS.includes(v);
    }

    if (paga) {
      validasExact.add(tarefa);
      validasNorm.add(cleanName(tarefa));
    }
  });

  const naoListadasSet = new Set();
  const prodFiltrado = prodCanon.filter((r) => {
    const ok = validasExact.has(r.TAREFA) || validasNorm.has(cleanName(r.TAREFA));
    if (!ok) naoListadasSet.add(r.TAREFA);
    return ok;
  });

  return {
    prodFiltrado,
    tarefasIgnoradas: prodCanon.length - prodFiltrado.length,
    tarefasNaoListadas: [...naoListadasSet].sort(),
    tarefasValidasList: [...validasExact].sort(),
  };
}

/**
 * Etapa 3: Substitui o login/código do coletor (`FISCAL`) pelo nome formal completo do líder,
 * caso a tabela opcional de De-Para de Fiscais esteja carregada.
 *
 * @param {Array<Object>} prodRows - Lista de apontamentos de produção.
 * @param {Array<Record<string, unknown>>|null|undefined} fiscalRows - Linhas da tabela De-Para de Fiscais.
 * @param {Record<string, string>|null|undefined} mapFiscal - Mapeamento da tabela De-Para.
 * @returns {{
 *   prodComFiscal: Array<Object>,
 *   semNomeFiscal: number,
 *   deParaFiscaisList: Array<{ usuario_origem: string, nome_completo: string }>
 * }} Apontamentos enriquecidos, contagem de logins sem correspondência e tabela normalizada.
 */
export function aplicarDeParaFiscal(prodRows, fiscalRows, mapFiscal) {
  if (!Array.isArray(fiscalRows) || !fiscalRows.length || !mappingOk(mapFiscal, FISCAL_REQUIRED)) {
    return {
      prodComFiscal: prodRows,
      semNomeFiscal: 0,
      deParaFiscaisList: [],
    };
  }

  const nomeMap = new Map();
  const nomeNormMap = new Map();

  fiscalRows.forEach((r) => {
    const usuario = String(r[mapFiscal.USUARIO] ?? "").trim().toUpperCase();
    const nome = String(r[mapFiscal.NOME_COMPLETO] ?? "").trim();
    if (usuario) {
      const valorFinal = nome || usuario;
      nomeMap.set(usuario, valorFinal);
      nomeNormMap.set(cleanName(usuario), valorFinal);
    }
  });

  let semNomeFiscal = 0;
  const prodComFiscal = prodRows.map((r) => {
    const nome = nomeMap.get(r.FISCAL) || nomeNormMap.get(cleanName(r.FISCAL));
    if (!nome && r.FISCAL !== VALOR_AUSENTE) semNomeFiscal++;
    return { ...r, FISCAL: nome || r.FISCAL };
  });

  const deParaFiscaisList = [...nomeMap.entries()].map(([usuario_origem, nome_completo]) => ({
    usuario_origem,
    nome_completo,
  }));

  return { prodComFiscal, semNomeFiscal, deParaFiscaisList };
}

/**
 * Etapa 4: Lê a planilha de Regras de Cota Diária separando:
 *   - **Regras Padrão** (linhas onde `FAZENDA` está vazia): indexadas por `TAREFA|MUNICIPIO`
 *     e fallback `TAREFA|*` (além de índice normalizado sem acentos para tolerância geográfica).
 *   - **Exceções de Fazenda** (linhas onde `FAZENDA` está preenchida): avaliadas com prioridade
 *     máxima apenas quando o lançamento pertence àquela fazenda e tarefa.
 *
 * @param {Array<Record<string, unknown>>} regrasRows - Linhas brutas da planilha de regras.
 * @param {Record<string, string>} mapRegras - Mapeamento de colunas das regras.
 * @returns {{
 *   regraMap: Map<string, { cotaDia: number, valorCacho: number, tarefa: string, municipio: string }>,
 *   regraNormMap: Map<string, { cotaDia: number, valorCacho: number, tarefa: string, municipio: string }>,
 *   excecoesFazenda: Array<Object>
 * }} Estruturas indexadas para consulta O(1) e lista de exceções.
 */
export function indexarRegrasCota(regrasRows, mapRegras) {
  const regraMap = new Map();
  const regraNormMap = new Map();
  const excecoesFazenda = [];

  if (!Array.isArray(regrasRows) || !mapRegras) {
    return { regraMap, regraNormMap, excecoesFazenda };
  }

  regrasRows.forEach((r) => {
    const tarefa = String(r[mapRegras.TAREFA] ?? "").trim().toUpperCase();
    if (!tarefa) return;

    const municipio = mapRegras.MUNICIPIO
      ? String(r[mapRegras.MUNICIPIO] ?? "").trim().toUpperCase()
      : "";
    const fazenda = mapRegras.FAZENDA
      ? String(r[mapRegras.FAZENDA] ?? "").trim().toUpperCase()
      : "";

    const cotaDia = toNum(r[mapRegras.COTA_DIA]);
    const rawValor = mapRegras.VALOR_CACHO ? r[mapRegras.VALOR_CACHO] : "";
    const temValorExplicito =
      rawValor !== null && rawValor !== undefined && String(rawValor).trim() !== "";
    const valorCacho = toNum(rawValor);

    if (fazenda) {
      excecoesFazenda.push({
        tarefa,
        tarefaNorm: cleanName(tarefa),
        municipio,
        municipioNorm: cleanName(municipio),
        fazenda,
        fazendaNorm: cleanName(fazenda),
        fazendaCore: cleanFazendaName(fazenda),
        cotaDia,
        valorCacho,
        temValorExplicito,
      });
    } else {
      const key = municipio ? `${tarefa}|${municipio}` : `${tarefa}|${REGRA_WILDCARD_MUNICIPIO}`;
      const normKeyStr = municipio
        ? `${cleanName(tarefa)}|${cleanName(municipio)}`
        : `${cleanName(tarefa)}|${REGRA_WILDCARD_MUNICIPIO}`;
      const entry = { cotaDia, valorCacho, tarefa, municipio };
      regraMap.set(key, entry);
      regraNormMap.set(normKeyStr, entry);
    }
  });

  return { regraMap, regraNormMap, excecoesFazenda };
}

/**
 * Busca a regra padrão (`TAREFA|MUNICIPIO` ou fallback `TAREFA|*`) para um lançamento,
 * tentando correspondência exata primeiro e correspondência sem acentos em seguida.
 *
 * @param {Object} lancamento - Registro de produção contendo `TAREFA` e `MUNICIPIO`.
 * @param {Map<string, Object>} regraMap - Mapa principal de regras padrão.
 * @param {Map<string, Object>} [regraNormMap] - Mapa normalizado sem acentos.
 * @returns {{ cotaDia: number, valorCacho: number }|null} Regra encontrada ou `null`.
 */
export function buscarRegraPadrao(lancamento, regraMap, regraNormMap = null) {
  if (!lancamento || !regraMap) return null;

  const exactMun = regraMap.get(`${lancamento.TAREFA}|${lancamento.MUNICIPIO}`);
  if (exactMun) return exactMun;

  if (regraNormMap && lancamento.MUNICIPIO) {
    const normMun = regraNormMap.get(
      `${cleanName(lancamento.TAREFA)}|${cleanName(lancamento.MUNICIPIO)}`
    );
    if (normMun) return normMun;
  }

  const exactFallback = regraMap.get(`${lancamento.TAREFA}|${REGRA_WILDCARD_MUNICIPIO}`);
  if (exactFallback) return exactFallback;

  if (regraNormMap) {
    const normFallback = regraNormMap.get(
      `${cleanName(lancamento.TAREFA)}|${REGRA_WILDCARD_MUNICIPIO}`
    );
    if (normFallback) return normFallback;
  }

  return null;
}

/**
 * Verifica se um lançamento de campo se enquadra em alguma Exceção Temporária de Fazenda.
 *
 * Critério de match:
 *   1. `TAREFA` deve coincidir (comparação insensível a acentos/caixa).
 *   2. `FAZENDA` do lançamento deve coincidir com a fazenda da exceção (comparando tanto o nome
 *      normalizado quanto o núcleo sem o prefixo `"FAZENDA "`/`"FAZ."` em ambas as direções).
 *   3. Precedência geográfica:
 *      - 1º Busca exceção que especificou `MUNICIPIO` igual ao do lançamento;
 *      - 2º Busca exceção com `MUNICIPIO` em branco (aplicável à fazenda em qualquer município)
 *        ou quando o próprio lançamento não traz município preenchido.
 *
 * @param {Object} lancamento - Apontamento contendo `TAREFA`, `MUNICIPIO` e `FAZENDA`.
 * @param {Array<Object>} excecoesFazenda - Lista de exceções carregadas de `indexarRegrasCota`.
 * @returns {Object|null} Objeto da exceção aplicável ou `null` se seguir a regra geral.
 */
export function encontrarExcecaoFazenda(lancamento, excecoesFazenda) {
  if (!Array.isArray(excecoesFazenda) || !excecoesFazenda.length || !lancamento?.FAZENDA) {
    return null;
  }

  const tarefaRowNorm = cleanName(lancamento.TAREFA);
  const munRowNorm = cleanName(lancamento.MUNICIPIO);
  const fazRowNorm = cleanName(lancamento.FAZENDA);
  const fazRowCore = cleanFazendaName(lancamento.FAZENDA);
  if (!fazRowNorm) return null;

  const fazendaBate = (ex) => {
    if (fazRowNorm === ex.fazendaNorm || fazRowNorm.includes(ex.fazendaNorm)) return true;
    if (ex.fazendaCore && fazRowCore) {
      return (
        fazRowCore === ex.fazendaCore ||
        fazRowCore.includes(ex.fazendaCore) ||
        ex.fazendaCore.includes(fazRowCore)
      );
    }
    return false;
  };

  // 1º Prioridade: Exceção com TAREFA + MUNICÍPIO específico + FAZENDA
  const matchComMunicipio = excecoesFazenda.find(
    (ex) =>
      ex.tarefaNorm === tarefaRowNorm &&
      ex.municipioNorm &&
      munRowNorm &&
      ex.municipioNorm === munRowNorm &&
      fazendaBate(ex)
  );
  if (matchComMunicipio) return matchComMunicipio;

  // 2º Fallback de Exceção: TAREFA + FAZENDA (sem restrição de município ou quando o lançamento não informa município)
  const matchGeralFazenda = excecoesFazenda.find(
    (ex) =>
      ex.tarefaNorm === tarefaRowNorm &&
      (!ex.municipioNorm || !munRowNorm) &&
      fazendaBate(ex)
  );

  return matchGeralFazenda || null;
}

/**
 * Etapa 5: Consolida múltiplos apontamentos do MESMO dia, colaborador, tarefa e município.
 *
 * Regra de negócio: um colaborador pode ter mais de uma pesagem/apontamento no mesmo dia
 * (ex.: manhã e tarde, ou mudança de quadra). A cota diária incide uma única vez sobre a
 * soma da produção do dia naquela tarefa/município.
 * Caso o apontamento pertença a uma fazenda com regra de exceção ativa, a chave inclui o
 * identificador da exceção para jamais misturar produção isenta de cota com produção normal.
 *
 * @param {Array<Object>} prodRows - Apontamentos diários já filtrados e com fiscal resolvido.
 * @param {Array<Object>} [excecoesFazenda=[]] - Lista de exceções por fazenda ativas.
 * @returns {Array<Object>} Lista de apontamentos consolidados por dia.
 */
export function consolidarProducaoDiaria(prodRows, excecoesFazenda = []) {
  const diaMap = new Map();

  prodRows.forEach((r) => {
    const ex = encontrarExcecaoFazenda(r, excecoesFazenda);
    const exKey = ex ? `EX:${ex.fazendaCore || ex.fazendaNorm}` : "";
    const key = [r.DATA_STR, r.MATRICULA, r.COLABORADOR, r.TAREFA, r.MUNICIPIO, exKey].join("|");

    if (!diaMap.has(key)) {
      diaMap.set(key, {
        ...r,
        PRODUCAO: 0,
        LANCAMENTOS: 0,
        _fazendas: new Set(),
        _quadras: new Set(),
        _excecaoFazenda: ex || null,
      });
    }

    const g = diaMap.get(key);
    g.PRODUCAO += r.PRODUCAO;
    g.LANCAMENTOS += 1;
    if (r.FAZENDA) g._fazendas.add(r.FAZENDA);
    if (r.QUADRA) g._quadras.add(r.QUADRA);
  });

  return [...diaMap.values()].map((g) => {
    const { _fazendas, _quadras, ...rest } = g;
    return {
      ...rest,
      FAZENDA: _fazendas.size ? [..._fazendas].join(" / ") : g.FAZENDA,
      QUADRA: _quadras.size ? [..._quadras].join(" / ") : g.QUADRA,
    };
  });
}

/**
 * Etapa 6: Aplica as regras de cota diária sobre os lançamentos consolidados do dia.
 *
 * Fórmulas aplicadas:
 *   - `EXCEDENTE_DIA = Math.max(0, PRODUCAO - COTA_DIA)`
 *   - `PREMIO_COTA_DIA = EXCEDENTE_DIA * VALOR_CACHO`
 *   - `BATEU_COTA`:
 *       - `null` quando não há regra cadastrada (`TEM_REGRA === false`)
 *       - `PRODUCAO >= COTA_DIA` quando `COTA_DIA > 0`
 *       - `PRODUCAO > 0` quando `COTA_DIA === 0` (exceção de cota zerada)
 *   - Herança de Valor Unitário em Exceções: se a linha de exceção de fazenda deixou
 *     `VALOR_CACHO` em branco/zero, herda automaticamente o `valorCacho` da regra padrão
 *     daquela tarefa/município.
 *
 * @param {Array<Object>} prodConsolidado - Lançamentos diários consolidados.
 * @param {Map<string, Object>} regraMap - Mapa de regras padrão.
 * @param {Array<Object>} [excecoesFazenda=[]] - Lista de exceções de fazenda.
 * @param {Map<string, Object>} [regraNormMap=null] - Mapa auxiliar normalizado sem acentos.
 * @returns {{ computed: Array<Object>, semRegra: number }} Linhas calculadas e contagem sem regra.
 */
export function calcularPremioDiario(
  prodConsolidado,
  regraMap,
  excecoesFazenda = [],
  regraNormMap = null
) {
  let semRegra = 0;

  const computed = prodConsolidado.map((r) => {
    const regraPadrao = buscarRegraPadrao(r, regraMap, regraNormMap);
    const ex = r._excecaoFazenda || encontrarExcecaoFazenda(r, excecoesFazenda);
    const temRegra = Boolean(ex || regraPadrao);
    if (!temRegra) semRegra++;

    const cotaDia = ex ? ex.cotaDia : regraPadrao ? regraPadrao.cotaDia : 0;
    const valorCacho = ex
      ? ex.temValorExplicito && ex.valorCacho > 0
        ? ex.valorCacho
        : regraPadrao
          ? regraPadrao.valorCacho
          : ex.valorCacho
      : regraPadrao
        ? regraPadrao.valorCacho
        : 0;

    const excedente = Math.max(0, r.PRODUCAO - cotaDia);
    const premio = excedente * valorCacho;

    const { _excecaoFazenda, ...cleanRow } = r;

    return {
      ...cleanRow,
      COTA_DIA: cotaDia,
      VALOR_CACHO: valorCacho,
      EXCEDENTE_DIA: excedente,
      PREMIO_COTA_DIA: premio,
      BATEU_COTA: temRegra ? (cotaDia > 0 ? r.PRODUCAO >= cotaDia : r.PRODUCAO > 0) : null,
      TEM_REGRA: temRegra,
      EXCECAO_FAZENDA: ex ? ex.fazenda : "",
    };
  });

  return { computed, semRegra };
}

/**
 * Orquestrador completo do pipeline de apuração diária.
 * Executa da canonicalização ao cálculo de prêmios e gera os avisos operacionais e tabelas
 * normalizadas prontas para exibição em tela ou exportação para o ERP.
 *
 * @param {Object} params - Parâmetros de entrada do pipeline.
 * @param {Array<Record<string, unknown>>} params.prodRows - Linhas brutas de produção.
 * @param {Record<string, string>} params.mapProd - Mapeamento de colunas de produção.
 * @param {Array<Record<string, unknown>>} params.regrasRows - Linhas brutas de regras de cota.
 * @param {Record<string, string>} params.mapRegras - Mapeamento de colunas de regras.
 * @param {Array<Record<string, unknown>>} [params.tarefasRows] - Linhas opcionais de tarefas válidas.
 * @param {Record<string, string>} [params.mapTarefas] - Mapeamento opcional de tarefas válidas.
 * @param {Array<Record<string, unknown>>} [params.fiscalRows] - Linhas opcionais de de-para fiscal.
 * @param {Record<string, string>} [params.mapFiscal] - Mapeamento opcional de de-para fiscal.
 * @returns {{
 *   ok: boolean,
 *   error: string|null,
 *   computed: Array<Object>,
 *   warnings: string[],
 *   stats: {
 *     linhasProducaoValidas: number,
 *     linhasAposFiltroTarefas: number,
 *     tarefasIgnoradas: number,
 *     tarefasNaoListadas: string[],
 *     semNomeFiscal: number,
 *     diasConsolidados: number,
 *     semRegra: number,
 *     excecoesFazendaAtivas: number
 *   },
 *   tabelasNormalizadas: {
 *     prodCanon: Array<Object>,
 *     regrasPadraoList: Array<Object>,
 *     excecoesFazendaList: Array<Object>,
 *     deParaFiscaisList: Array<Object>,
 *     tarefasValidasList: string[]
 *   }
 * }} Resultado estruturado completo do processamento.
 */
export function executarPipelineProducao({
  prodRows,
  mapProd,
  regrasRows,
  mapRegras,
  tarefasRows = null,
  mapTarefas = null,
  fiscalRows = null,
  mapFiscal = null,
}) {
  // 1) Canonicaliza produção
  const prodCanon = canonicalizarProducao(prodRows, mapProd);
  if (!prodCanon.length) {
    return {
      ok: false,
      error:
        "Não achei nenhuma linha de produção válida após o mapeamento. Confira as colunas de DATA, COLABORADOR, TAREFA e PRODUÇÃO.",
      computed: [],
      warnings: [],
      stats: {
        linhasProducaoValidas: 0,
        linhasAposFiltroTarefas: 0,
        tarefasIgnoradas: 0,
        tarefasNaoListadas: [],
        semNomeFiscal: 0,
        diasConsolidados: 0,
        semRegra: 0,
        excecoesFazendaAtivas: 0,
      },
      tabelasNormalizadas: {
        prodCanon: [],
        regrasPadraoList: [],
        excecoesFazendaList: [],
        deParaFiscaisList: [],
        tarefasValidasList: [],
      },
    };
  }

  // 2) Filtra tarefas que pagam produção
  const {
    prodFiltrado,
    tarefasIgnoradas,
    tarefasNaoListadas,
    tarefasValidasList,
  } = filtrarTarefasValidas(prodCanon, tarefasRows, mapTarefas);

  // 3) Aplica De-Para de Fiscal
  const {
    prodComFiscal,
    semNomeFiscal,
    deParaFiscaisList,
  } = aplicarDeParaFiscal(prodFiltrado, fiscalRows, mapFiscal);

  // 4) Indexa Regras Padrão e Exceções por Fazenda
  const { regraMap, regraNormMap, excecoesFazenda } = indexarRegrasCota(regrasRows, mapRegras);

  // 5) Consolida lançamentos no dia
  const prodConsolidado = consolidarProducaoDiaria(prodComFiscal, excecoesFazenda);

  // 6) Calcula excedente e prêmio diário
  const { computed, semRegra } = calcularPremioDiario(
    prodConsolidado,
    regraMap,
    excecoesFazenda,
    regraNormMap
  );

  // 7) Monta avisos de auditoria
  const warnings = [];
  if (tarefasIgnoradas > 0) {
    warnings.push(
      `${tarefasIgnoradas} lançamento(s) ignorado(s) por serem de tarefa(s) fora da lista "paga produção" (${tarefasNaoListadas.join(", ")}).`
    );
  }
  if (semNomeFiscal > 0) {
    warnings.push(
      `${semNomeFiscal} lançamento(s) com usuário de fiscal sem correspondência no de-para — mantive o código original.`
    );
  }
  if (semRegra > 0) {
    warnings.push(
      `${semRegra} lançamento(s) consolidado(s) não encontraram regra de cota (tarefa/município sem match) — prêmio ficou zerado para eles.`
    );
  }

  // Serializa regras padrão normalizadas para auditoria/exportação TI
  const regrasPadraoList = [...regraMap.entries()].map(([chave, val]) => ({
    chave,
    tarefa: val.tarefa,
    municipio: val.municipio || REGRA_WILDCARD_MUNICIPIO,
    is_fallback_geral: !val.municipio,
    cota_dia: val.cotaDia,
    valor_unitario_brl: val.valorCacho,
  }));

  const excecoesFazendaList = excecoesFazenda.map((ex) => {
    const padraoRef = buscarRegraPadrao(
      { TAREFA: ex.tarefa, MUNICIPIO: ex.municipio },
      regraMap,
      regraNormMap
    );
    const herdouValorPadrao = !(ex.temValorExplicito && ex.valorCacho > 0) && Boolean(padraoRef);
    const valorEfetivo =
      ex.temValorExplicito && ex.valorCacho > 0
        ? ex.valorCacho
        : padraoRef
          ? padraoRef.valorCacho
          : ex.valorCacho;

    return {
      tarefa: ex.tarefa,
      municipio: ex.municipio || "",
      fazenda: ex.fazenda,
      fazenda_normalizada: ex.fazendaCore || ex.fazendaNorm,
      cota_dia: ex.cotaDia,
      valor_unitario_brl: valorEfetivo,
      herdou_valor_padrao: herdouValorPadrao,
    };
  });

  return {
    ok: true,
    error: null,
    computed,
    warnings,
    stats: {
      linhasProducaoValidas: prodCanon.length,
      linhasAposFiltroTarefas: prodFiltrado.length,
      tarefasIgnoradas,
      tarefasNaoListadas,
      semNomeFiscal,
      diasConsolidados: computed.length,
      semRegra,
      excecoesFazendaAtivas: excecoesFazenda.length,
    },
    tabelasNormalizadas: {
      prodCanon,
      regrasPadraoList,
      excecoesFazendaList,
      deParaFiscaisList,
      tarefasValidasList,
    },
  };
}
