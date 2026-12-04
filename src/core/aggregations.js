/**
 * @fileoverview Cruzamentos cadastrais (Quadro/Rescisão e Retroativos/Férias),
 * recortes de filtro, cálculo de KPIs, agregações de relatórios, regra de Liderança
 * e geração da Síntese de Folha / RH.
 *
 * Módulo 100% JavaScript puro (zero dependências de UI/React).
 */

import {
  FILTRO_TODOS,
  LIDERANCA_TETO,
  LIDERANCA_TIME_MIN,
  RESCISAO_REQUIRED,
  RETROATIVO_REQUIRED,
  VALOR_AUSENTE,
} from "./constants.js";
import {
  cleanMatricula,
  cleanName,
  fmtDateBR,
  getUnidadeTarefa,
  mappingOk,
  monthKey,
  parseDateValue,
  parseMesPagamento,
  toNum,
} from "./normalizers.js";

/**
 * Extrai as listas únicas e ordenadas de dimensões disponíveis nos dados calculados
 * para popular filtros analíticos (Meses, Polos, Municípios, Líderes e Tarefas).
 *
 * @param {Array<Object>|null|undefined} computed - Linhas diárias calculadas pelo motor.
 * @returns {{
 *   meses: string[],
 *   polos: string[],
 *   municipios: string[],
 *   lideres: string[],
 *   tarefas: string[]
 * }} Listas únicas ordenadas alfabeticamente.
 */
export function extrairOpcoesFiltro(computed) {
  if (!Array.isArray(computed) || !computed.length) {
    return { meses: [], polos: [], municipios: [], lideres: [], tarefas: [] };
  }
  const meses = [...new Set(computed.map((r) => r.MES))].sort();
  const polos = [...new Set(computed.map((r) => r.POLO))].sort();
  const municipios = [...new Set(computed.map((r) => r.MUNICIPIO))].filter(Boolean).sort();
  const lideres = [...new Set(computed.map((r) => r.FISCAL))].sort();
  const tarefas = [...new Set(computed.map((r) => r.TAREFA))].sort();
  return { meses, polos, municipios, lideres, tarefas };
}

/**
 * Aplica os filtros dimensionais selecionados sobre as linhas calculadas pelo motor.
 * Qualquer dimensão definida como `"TODOS"` (ou omitida) não restringe os registros.
 *
 * @param {Array<Object>|null|undefined} computed - Lista completa de dias consolidados.
 * @param {Object} [filtros={}] - Objeto de filtros ativos.
 * @param {string} [filtros.mes="TODOS"] - Competência `YYYY-MM` ou `"TODOS"`.
 * @param {string} [filtros.polo="TODOS"] - Nome do polo ou `"TODOS"`.
 * @param {string} [filtros.municipio="TODOS"] - Nome do município ou `"TODOS"`.
 * @param {string} [filtros.lider="TODOS"] - Nome do fiscal/líder ou `"TODOS"`.
 * @param {string} [filtros.tarefa="TODOS"] - Nome da tarefa ou `"TODOS"`.
 * @returns {Array<Object>} Subconjunto de lançamentos que atendem a todos os filtros.
 */
export function filtrarLancamentos(computed, filtros = {}) {
  if (!Array.isArray(computed) || !computed.length) return [];

  const {
    mes = FILTRO_TODOS,
    polo = FILTRO_TODOS,
    municipio = FILTRO_TODOS,
    lider = FILTRO_TODOS,
    tarefa = FILTRO_TODOS,
  } = filtros;

  return computed.filter(
    (r) =>
      (mes === FILTRO_TODOS || r.MES === mes) &&
      (polo === FILTRO_TODOS || r.POLO === polo) &&
      (municipio === FILTRO_TODOS || r.MUNICIPIO === municipio) &&
      (lider === FILTRO_TODOS || r.FISCAL === lider) &&
      (tarefa === FILTRO_TODOS || r.TAREFA === tarefa)
  );
}

/**
 * Calcula os indicadores-chave de desempenho (KPIs) sobre o conjunto de lançamentos filtrados.
 *
 * @param {Array<Object>} filteredRows - Lançamentos diários consolidados após filtro.
 * @returns {{
 *   premioTotal: number,
 *   excedenteTotal: number,
 *   colabs: number,
 *   colabsComPremio: number,
 *   taxa: number
 * }} Objeto contendo prêmio total (R$), excedente físico, contagens de colaboradores e % de dias na cota.
 */
export function calcularKPIs(filteredRows) {
  const rows = Array.isArray(filteredRows) ? filteredRows : [];
  const premioTotal = rows.reduce((s, r) => s + r.PREMIO_COTA_DIA, 0);
  const excedenteTotal = rows.reduce((s, r) => s + r.EXCEDENTE_DIA, 0);
  const colabs = new Set(rows.map((r) => `${r.MATRICULA}|${r.COLABORADOR}`));
  const colabsComPremio = new Set(
    rows
      .filter((r) => r.PREMIO_COTA_DIA > 0)
      .map((r) => `${r.MATRICULA}|${r.COLABORADOR}`)
  );
  const comRegra = rows.filter((r) => r.TEM_REGRA);
  const bateram = comRegra.filter((r) => r.BATEU_COTA).length;
  const taxa = comRegra.length ? (bateram / comRegra.length) * 100 : 0;

  return {
    premioTotal,
    excedenteTotal,
    colabs: colabs.size,
    colabsComPremio: colabsComPremio.size,
    taxa,
  };
}

/**
 * Gera a série temporal diária de prêmios pagos (`DD/MM` -> valor em R$).
 *
 * @param {Array<Object>} filteredRows - Lançamentos filtrados.
 * @returns {Array<{ data: string, premio: number }>} Série ordenada cronologicamente.
 */
export function gerarSerieDiaria(filteredRows) {
  const map = new Map();
  (filteredRows || []).forEach((r) => {
    const k = r.DATA_STR;
    if (!map.has(k)) {
      map.set(k, { data: k, ts: r.DATA ? r.DATA.getTime() : 0, premio: 0 });
    }
    map.get(k).premio += r.PREMIO_COTA_DIA;
  });

  return [...map.values()]
    .sort((a, b) => a.ts - b.ts)
    .map((d) => ({
      data: d.data.slice(0, 5),
      premio: Math.round(d.premio * 100) / 100,
    }));
}

/**
 * Gera o ranking dos líderes/fiscais com maior volume financeiro de prêmio na equipe.
 *
 * @param {Array<Object>} filteredRows - Lançamentos filtrados.
 * @param {number} [limit=8] - Quantidade máxima de líderes no ranking.
 * @returns {Array<{ lider: string, liderCompleto: string, premio: number }>} Ranking decrescente.
 */
export function gerarSerieLider(filteredRows, limit = 8) {
  const map = new Map();
  (filteredRows || []).forEach((r) => {
    map.set(r.FISCAL, (map.get(r.FISCAL) || 0) + r.PREMIO_COTA_DIA);
  });

  return [...map.entries()]
    .map(([lider, premio]) => ({
      lider: lider.length > 16 ? `${lider.slice(0, 15)}…` : lider,
      liderCompleto: lider,
      premio: Math.round(premio * 100) / 100,
    }))
    .sort((a, b) => b.premio - a.premio)
    .slice(0, limit);
}

/**
 * Constrói o perfil histórico de cada colaborador a partir da produção calculada.
 * Usado para inferir Município, Polo, Fiscal e Matrícula quando uma planilha auxiliar
 * (como Retroativos/Férias) traz apenas o nome do trabalhador.
 *
 * @param {Array<Object>|null|undefined} computed - Todos os lançamentos calculados na sessão.
 * @returns {Map<string, {
 *   municipio: string,
 *   polo: string,
 *   fiscal: string,
 *   matricula: string,
 *   mesMap: Map<string, { municipio: string, polo: string, fiscal: string }>
 * }>} Mapa indexado por `cleanName(COLABORADOR)`.
 */
export function construirMapaPerfilColaborador(computed) {
  const map = new Map();
  if (!Array.isArray(computed)) return map;

  computed.forEach((r) => {
    const key = cleanName(r.COLABORADOR);
    if (!key) return;

    if (!map.has(key)) {
      map.set(key, {
        municipio: r.MUNICIPIO || "",
        polo: r.POLO || VALOR_AUSENTE,
        fiscal: r.FISCAL || VALOR_AUSENTE,
        matricula: r.MATRICULA || "",
        mesMap: new Map([
          [
            r.MES,
            {
              municipio: r.MUNICIPIO || "",
              polo: r.POLO || VALOR_AUSENTE,
              fiscal: r.FISCAL || VALOR_AUSENTE,
            },
          ],
        ]),
      });
    } else {
      const p = map.get(key);
      if (r.MUNICIPIO && !p.municipio) p.municipio = r.MUNICIPIO;
      if (r.POLO && r.POLO !== VALOR_AUSENTE && p.polo === VALOR_AUSENTE) p.polo = r.POLO;
      if (r.FISCAL && r.FISCAL !== VALOR_AUSENTE && p.fiscal === VALOR_AUSENTE) p.fiscal = r.FISCAL;
      if (r.MATRICULA && !p.matricula) p.matricula = r.MATRICULA;
      if (!p.mesMap.has(r.MES)) {
        p.mesMap.set(r.MES, {
          municipio: r.MUNICIPIO || "",
          polo: r.POLO || VALOR_AUSENTE,
          fiscal: r.FISCAL || VALOR_AUSENTE,
        });
      }
    }
  });

  return map;
}

/**
 * Indexa o Quadro Oficial de Colaboradores / Movimentação (Admissão, Rescisão, Matrícula e CEI).
 *
 * Regra de negócio: o cruzamento é feito exclusivamente por `cleanName(COLABORADOR)`.
 * Quando encontrado, fornece a Matrícula oficial e o CEI para impressão nos extratos e
 * identifica se houve desligamento (`mesSaida`) no mês apurado.
 *
 * @param {Array<Record<string, unknown>>|null|undefined} rescisaoRows - Linhas brutas do quadro/rescisão.
 * @param {Record<string, string>|null|undefined} mapRescisao - Mapeamento de colunas.
 * @returns {Map<string, {
 *   dataSaida: Date|null,
 *   mesSaida: string|null,
 *   dataAdmissao: Date|null,
 *   mesAdmissao: string|null,
 *   labelOriginal: string,
 *   municipio: string,
 *   polo: string,
 *   matricula: string,
 *   cei: string
 * }>} Mapa indexado por `cleanName(COLABORADOR)`.
 */
export function construirMapaRescisao(rescisaoRows, mapRescisao) {
  const map = new Map();
  if (!Array.isArray(rescisaoRows) || !mappingOk(mapRescisao, RESCISAO_REQUIRED)) return map;

  rescisaoRows.forEach((r) => {
    const rawNome = String(r[mapRescisao.COLABORADOR] ?? "").trim();
    const nome = cleanName(rawNome);
    if (!nome) return;

    const dateSaida = mapRescisao.DATA_SAIDA ? parseDateValue(r[mapRescisao.DATA_SAIDA]) : null;
    const dateAdmissao = mapRescisao.ADMISSAO ? parseDateValue(r[mapRescisao.ADMISSAO]) : null;
    const rawMun = mapRescisao.MUNICIPIO
      ? String(r[mapRescisao.MUNICIPIO] ?? "").trim().toUpperCase()
      : "";
    const rawPolo = mapRescisao.POLO
      ? String(r[mapRescisao.POLO] ?? "").trim().toUpperCase()
      : "";
    const rawMat = mapRescisao.MATRICULA ? cleanMatricula(r[mapRescisao.MATRICULA]) : "";
    const rawCei = mapRescisao.CEI ? String(r[mapRescisao.CEI] ?? "").trim() : "";

    map.set(nome, {
      dataSaida: dateSaida,
      mesSaida: dateSaida ? monthKey(dateSaida) : null,
      dataAdmissao: dateAdmissao,
      mesAdmissao: dateAdmissao ? monthKey(dateAdmissao) : null,
      labelOriginal: rawNome,
      municipio: rawMun,
      polo: rawPolo,
      matricula: rawMat,
      cei: rawCei,
    });
  });

  return map;
}

/**
 * Constrói o mapa aninhado de Retroativos e Férias agrupado por competência de pagamento (`YYYY-MM`)
 * e por colaborador (`cleanName`). Múltiplos lançamentos para o mesmo colaborador na mesma competência
 * têm seus valores somados.
 *
 * @param {Array<Record<string, unknown>>|null|undefined} retroativoRows - Linhas brutas da planilha de retroativos.
 * @param {Record<string, string>|null|undefined} mapRetroativo - Mapeamento de colunas.
 * @returns {Map<string, Map<string, {
 *   valor: number,
 *   labelOriginal: string,
 *   municipio: string,
 *   polo: string,
 *   matricula: string
 * }>>} Mapa `mesPagamento -> Map(cleanName -> dadosRetroativo)`.
 */
export function construirMapaRetroativos(retroativoRows, mapRetroativo) {
  const map = new Map();
  if (!Array.isArray(retroativoRows) || !mappingOk(mapRetroativo, RETROATIVO_REQUIRED)) return map;

  retroativoRows.forEach((r) => {
    const rawNome = String(r[mapRetroativo.COLABORADOR] ?? "").trim();
    const nomeKey = cleanName(rawNome);
    const valor = toNum(r[mapRetroativo.VALOR_RETROATIVO]);
    const mesPag = parseMesPagamento(r[mapRetroativo.MES_PAGAMENTO]);
    if (!nomeKey || !valor || !mesPag) return;

    const rawMun = mapRetroativo.MUNICIPIO
      ? String(r[mapRetroativo.MUNICIPIO] ?? "").trim().toUpperCase()
      : "";
    const rawPolo = mapRetroativo.POLO
      ? String(r[mapRetroativo.POLO] ?? "").trim().toUpperCase()
      : "";
    const rawMat = mapRetroativo.MATRICULA ? cleanMatricula(r[mapRetroativo.MATRICULA]) : "";

    if (!map.has(mesPag)) map.set(mesPag, new Map());
    const m = map.get(mesPag);
    const cur = m.get(nomeKey) || {
      valor: 0,
      labelOriginal: rawNome,
      municipio: rawMun,
      polo: rawPolo,
      matricula: rawMat,
    };

    m.set(nomeKey, {
      valor: cur.valor + valor,
      labelOriginal: rawNome || cur.labelOriginal,
      municipio: rawMun || cur.municipio || "",
      polo: rawPolo || cur.polo || "",
      matricula: rawMat || cur.matricula || "",
    });
  });

  return map;
}

/**
 * Resolve os valores de retroativo/férias aplicáveis ao filtro de mês selecionado (`fMes`),
 * enriquecendo Município, Polo, Fiscal e Matrícula a partir do histórico do colaborador
 * (`colabProfileMap`) quando essas colunas não vieram explícitas na planilha de retroativos.
 *
 * @param {Map<string, Map<string, Object>>} retroativoMap - Mapa retornado por `construirMapaRetroativos`.
 * @param {string} [fMes="TODOS"] - Mês filtrado (`YYYY-MM` ou `"TODOS"`).
 * @param {Map<string, Object>} [colabProfileMap=new Map()] - Mapa de perfis retornado por `construirMapaPerfilColaborador`.
 * @returns {Map<string, {
 *   valor: number,
 *   labelOriginal: string,
 *   municipio: string,
 *   polo: string,
 *   fiscal: string,
 *   matricula: string
 * }>} Mapa consolidado por `cleanName(COLABORADOR)` para o período ativo.
 */
export function resolverRetroativosNoPeriodo(
  retroativoMap,
  fMes = FILTRO_TODOS,
  colabProfileMap = new Map()
) {
  const map = new Map();
  if (!retroativoMap || !retroativoMap.size) return map;

  const resolverInfo = (colab, obj, mesRef) => {
    const profile = colabProfileMap ? colabProfileMap.get(colab) : null;
    const mesInfo =
      profile && mesRef && mesRef !== FILTRO_TODOS ? profile.mesMap.get(mesRef) : null;

    const municipio =
      obj.municipio || (mesInfo ? mesInfo.municipio : "") || (profile ? profile.municipio : "");
    const polo =
      obj.polo ||
      (mesInfo ? mesInfo.polo : "") ||
      (profile ? profile.polo : VALOR_AUSENTE);
    const fiscal =
      (mesInfo ? mesInfo.fiscal : "") || (profile ? profile.fiscal : VALOR_AUSENTE);
    const matricula = obj.matricula || (profile ? profile.matricula : "");

    return {
      valor: obj.valor,
      labelOriginal: obj.labelOriginal,
      municipio,
      polo,
      fiscal,
      matricula,
    };
  };

  if (fMes === FILTRO_TODOS) {
    for (const [mesK, subMap] of retroativoMap.entries()) {
      for (const [colab, obj] of subMap.entries()) {
        const cur = map.get(colab);
        const resolved = resolverInfo(colab, obj, mesK);
        if (cur) {
          map.set(colab, {
            ...cur,
            valor: cur.valor + obj.valor,
            municipio: cur.municipio || resolved.municipio,
            polo: cur.polo && cur.polo !== VALOR_AUSENTE ? cur.polo : resolved.polo,
          });
        } else {
          map.set(colab, resolved);
        }
      }
    }
  } else {
    const subMap = retroativoMap.get(fMes);
    if (subMap) {
      for (const [colab, obj] of subMap.entries()) {
        map.set(colab, resolverInfo(colab, obj, fMes));
      }
    }
  }

  return map;
}

/**
 * Separa os lançamentos filtrados entre colaboradores ativos (`filteredNormal`) e
 * colaboradores em fechamento de rescisão no mês do apontamento (`filteredRescisao`).
 *
 * Regra crítica: um trabalhador só entra em `filteredRescisao` quando `info.mesSaida === r.MES`.
 * Produção de meses anteriores à rescisão permanece no fluxo normal daquele mês histórico.
 *
 * @param {Array<Object>} filteredRows - Lançamentos diários após filtros dimensionais.
 * @param {Map<string, Object>|null|undefined} rescisaoMap - Mapa retornado por `construirMapaRescisao`.
 * @returns {{ filteredNormal: Array<Object>, filteredRescisao: Array<Object> }} Listas segregadas.
 */
export function segregarRescisao(filteredRows, rescisaoMap) {
  const normal = [];
  const rescisao = [];

  (filteredRows || []).forEach((r) => {
    const info = rescisaoMap ? rescisaoMap.get(cleanName(r.COLABORADOR)) : null;
    if (info && info.mesSaida === r.MES) {
      rescisao.push(r);
    } else {
      normal.push(r);
    }
  });

  return { filteredNormal: normal, filteredRescisao: rescisao };
}

/**
 * Consolida os lançamentos diários em um resumo acumulado por colaborador (utilizado tanto
 * para a tabela principal de ativos quanto para a lista de rescisões).
 * Vincula prioritariamente a Matrícula e o CEI vindos do Quadro Oficial (`rescisaoMap`).
 *
 * @param {Array<Object>} rows - Lançamentos diários (ativos ou rescindidos).
 * @param {Map<string, Object>|null|undefined} [rescisaoMap=null] - Mapa do quadro de colaboradores.
 * @returns {Array<Object>} Lista consolidada por colaborador com sub-lista `detalhe` ordenada por data.
 */
export function agruparPorColaborador(rows, rescisaoMap = null) {
  const map = new Map();

  (rows || []).forEach((r) => {
    const cleanColab = cleanName(r.COLABORADOR);
    const info = rescisaoMap ? rescisaoMap.get(cleanColab) : null;
    const mat = info && info.matricula ? info.matricula : r.MATRICULA;
    const cei = info && info.cei ? info.cei : r.CEI || "";
    const key = mat ? `${mat}|${r.COLABORADOR}` : r.COLABORADOR;

    if (!map.has(key)) {
      map.set(key, {
        key,
        matricula: mat,
        cei,
        colaborador: r.COLABORADOR,
        fiscal: r.FISCAL,
        polo: r.POLO,
        tarefas: new Set(),
        dias: 0,
        diasComCota: 0,
        diasBateu: 0,
        producaoTotal: 0,
        excedenteTotal: 0,
        premioTotal: 0,
        detalhe: [],
      });
    }

    const g = map.get(key);
    g.tarefas.add(r.TAREFA);
    g.dias += 1;
    if (r.TEM_REGRA) {
      g.diasComCota += 1;
      if (r.BATEU_COTA) g.diasBateu += 1;
    }
    g.producaoTotal += r.PRODUCAO;
    g.excedenteTotal += r.EXCEDENTE_DIA;
    g.premioTotal += r.PREMIO_COTA_DIA;
    g.detalhe.push({ ...r, MATRICULA: mat, CEI: cei });
  });

  return [...map.values()].map((g) => ({
    ...g,
    tarefas: [...g.tarefas].join(", "),
    atingimento: g.diasComCota ? (g.diasBateu / g.diasComCota) * 100 : 0,
    detalhe: g.detalhe.sort((a, b) => a.DATA - b.DATA),
  }));
}

/**
 * Ordena a lista de resumos de colaboradores conforme coluna e direção escolhidas.
 *
 * @param {Array<Object>} resumoArr - Lista gerada por `agruparPorColaborador`.
 * @param {string} [sortKey="PREMIO_TOTAL"] - Chave de ordenação (`COLABORADOR`, `FISCAL`, `DIAS`, `PRODUCAO_TOTAL`, `EXCEDENTE_TOTAL`, `PREMIO_TOTAL`, `ATINGIMENTO`).
 * @param {"asc"|"desc"} [sortDir="desc"] - Direção da ordenação.
 * @returns {Array<Object>} Nova lista ordenada.
 */
export function ordenarResumoColaboradores(resumoArr, sortKey = "PREMIO_TOTAL", sortDir = "desc") {
  const arr = [...(resumoArr || [])];
  const dir = sortDir === "asc" ? 1 : -1;
  const keyMap = {
    COLABORADOR: (x) => x.colaborador,
    FISCAL: (x) => x.fiscal,
    DIAS: (x) => x.dias,
    PRODUCAO_TOTAL: (x) => x.producaoTotal,
    EXCEDENTE_TOTAL: (x) => x.excedenteTotal,
    PREMIO_TOTAL: (x) => x.premioTotal,
    ATINGIMENTO: (x) => x.atingimento,
  };
  const getter = keyMap[sortKey] || keyMap.PREMIO_TOTAL;

  arr.sort((a, b) => {
    const va = getter(a);
    const vb = getter(b);
    if (typeof va === "string") return va.localeCompare(vb) * dir;
    return (va - vb) * dir;
  });

  return arr;
}

/**
 * Consolida os lançamentos diários de um colaborador pelo critério de exibição do
 * Extrato Individual (`DATA_STR | FAZENDA | TAREFA`), mantendo compatibilidade com o
 * layout histórico do PCP e unificando a lógica entre tela HTML, jsPDF e backend Python.
 *
 * @param {Array<Object>} detalheRows - Lista `g.detalhe` de um colaborador.
 * @returns {Array<Object>} Linhas diárias consolidadas e ordenadas cronologicamente.
 */
export function consolidarDetalheDiarioExtrato(detalheRows) {
  const diarioMap = new Map();

  (detalheRows || []).forEach((d) => {
    const k = `${d.DATA_STR}|${d.FAZENDA || ""}|${d.TAREFA || ""}`;
    if (!diarioMap.has(k)) {
      diarioMap.set(k, {
        ...d,
        FAZENDA: d.FAZENDA || VALOR_AUSENTE,
        UNIDADE: getUnidadeTarefa(d.TAREFA, d.UNIDADE),
        PRODUCAO: 0,
        COTA_DIA: d.COTA_DIA || 0,
        TEM_REGRA: Boolean(d.TEM_REGRA),
        EXCEDENTE_DIA: 0,
        VALOR_CACHO: d.VALOR_CACHO || 0,
        PREMIO_COTA_DIA: 0,
      });
    }
    const item = diarioMap.get(k);
    item.PRODUCAO += d.PRODUCAO || 0;
    item.EXCEDENTE_DIA += d.EXCEDENTE_DIA || 0;
    item.PREMIO_COTA_DIA += d.PREMIO_COTA_DIA || 0;
  });

  return [...diarioMap.values()].sort((a, b) => (a.DATA || 0) - (b.DATA || 0));
}

/**
 * Agrupa os lançamentos no grão `Colaborador + Tarefa + Fiscal + Município` (incluindo
 * separação por `EXCECAO_FAZENDA` quando houver regra especial de fazenda).
 * Este agrupamento alimenta a tabela "Resumo de Premiação" do Extrato Individual e
 * o "Relatório de Produção Fiscal" (Liderança).
 *
 * @param {Array<Object>} rows - Lançamentos diários (normalmente `filteredNormal` ou `filteredRescisao`).
 * @param {Map<string, Object>|null|undefined} [rescisaoMap=null] - Mapa do quadro de colaboradores.
 * @returns {Array<Object>} Resumos consolidados por tarefa/colaborador.
 */
export function agruparPorTarefa(rows, rescisaoMap = null) {
  const map = new Map();

  (rows || []).forEach((r) => {
    const cleanColab = cleanName(r.COLABORADOR);
    const info = rescisaoMap ? rescisaoMap.get(cleanColab) : null;
    const mat = info && info.matricula ? info.matricula : r.MATRICULA;
    const key =
      `${mat}|${r.COLABORADOR}|${r.TAREFA}|${r.FISCAL}|${r.MUNICIPIO}` +
      (r.EXCECAO_FAZENDA ? `|${r.EXCECAO_FAZENDA}` : "");

    if (!map.has(key)) {
      map.set(key, {
        key,
        matricula: mat,
        colaborador: r.COLABORADOR,
        fiscal: r.FISCAL,
        polo: r.POLO,
        tarefa: r.TAREFA,
        municipio: r.MUNICIPIO,
        excecaoFazenda: r.EXCECAO_FAZENDA || "",
        diasSet: new Set(),
        producaoTotal: 0,
        excedenteTotal: 0,
        premioTotal: 0,
        cotaDia: r.COTA_DIA,
        valorCacho: r.VALOR_CACHO,
        temRegra: r.TEM_REGRA,
      });
    }

    const g = map.get(key);
    g.diasSet.add(r.DATA_STR);
    g.producaoTotal += r.PRODUCAO;
    g.excedenteTotal += r.EXCEDENTE_DIA;
    g.premioTotal += r.PREMIO_COTA_DIA;
  });

  return [...map.values()].map((g) => {
    const { diasSet, ...rest } = g;
    return { ...rest, dias: diasSet.size };
  });
}

/**
 * Calcula a apuração de Prêmio de Liderança (Fiscais / Encarregados) a partir do resumo por tarefa
 * dos colaboradores ativos (`resumoPorTarefa` — colaboradores rescindidos no mês não compõem a base).
 *
 * Regras matemáticas:
 *   - `totalPP` = Soma de `premioTotal` de todas as tarefas executadas pelos liderados do fiscal.
 *   - `numColabs` = Quantidade de trabalhadores distintos (`MATRICULA|COLABORADOR`) na equipe.
 *   - `mediaPorColab` = `numColabs > 0 ? totalPP / numColabs : 0`.
 *   - `tetoAplicado` = `true` se `0 < numColabs < LIDERANCA_TIME_MIN (20)` e `mediaPorColab > LIDERANCA_TETO (500)`.
 *   - `premioLideranca` = `tetoAplicado ? LIDERANCA_TETO : mediaPorColab`.
 *
 * @param {Array<Object>} resumoPorTarefa - Saída de `agruparPorTarefa(filteredNormal, rescisaoMap)`.
 * @returns {Array<{
 *   fiscal: string,
 *   polo: string,
 *   linhas: Array<Object>,
 *   totalPP: number,
 *   numColabs: number,
 *   mediaPorColab: number,
 *   premioLideranca: number,
 *   tetoAplicado: boolean
 * }>} Blocos de apuração por líder ordenados alfabeticamente pelo nome do fiscal.
 */
export function calcularPremioLideranca(resumoPorTarefa) {
  const map = new Map();

  (resumoPorTarefa || []).forEach((g) => {
    if (!map.has(g.fiscal)) {
      map.set(g.fiscal, {
        fiscal: g.fiscal,
        polo: g.polo,
        linhas: [],
        totalPP: 0,
        colabs: new Set(),
      });
    }
    const b = map.get(g.fiscal);
    b.linhas.push(g);
    b.totalPP += g.premioTotal;
    b.colabs.add(`${g.matricula}|${g.colaborador}`);
  });

  return [...map.values()]
    .map((b) => {
      const numColabs = b.colabs.size;
      const mediaPorColab = numColabs ? b.totalPP / numColabs : 0;
      const tetoAplicado =
        numColabs > 0 && numColabs < LIDERANCA_TIME_MIN && mediaPorColab > LIDERANCA_TETO;
      const premioLideranca = tetoAplicado ? LIDERANCA_TETO : mediaPorColab;
      const { colabs, ...rest } = b;
      return { ...rest, mediaPorColab, numColabs, premioLideranca, tetoAplicado };
    })
    .sort((a, b) => a.fiscal.localeCompare(b.fiscal));
}

/**
 * Gera as linhas finais da Síntese de Prêmio de Produção (documento de fechamento para o RH),
 * atendendo aos três modos operacionais:
 *   - `"colaboradores"`: Colaboradores ativos (soma Produção + Retroativos/Férias e injeta
 *     trabalhadores que estiveram 100% em férias/sem produção diária no mês, respeitando os filtros).
 *   - `"fiscais"`: Prêmio de liderança calculado para cada fiscal/encarregado.
 *   - `"rescisao"`: Colaboradores desligados na competência (soma Produção + Retroativos de rescisão,
 *     incluindo rescindidos sem produção física no mês, exibindo a Data de Saída).
 *
 * Também aplica eventuais sobrescritas manuais (`sinteseOverrides`) feitas pelo gestor na conferência.
 *
 * @param {Object} params - Parâmetros para montagem da síntese.
 * @param {"colaboradores"|"fiscais"|"rescisao"} params.modo - Modalidade da síntese.
 * @param {Array<Object>} params.resumo - Resumo de colaboradores ativos.
 * @param {Array<Object>} params.resumoRescisao - Resumo de colaboradores em rescisão.
 * @param {Array<Object>} params.resumoPorLider - Apuração de liderança por fiscal.
 * @param {Record<string, number>} [params.sinteseOverrides={}] - Valores editados manualmente `{ [key]: valor }`.
 * @param {Map<string, Object>} [params.rescisaoMap=new Map()] - Mapa do quadro/rescisão.
 * @param {Map<string, Object>} [params.retroativoMesAtual=new Map()] - Retroativos resolvidos no período.
 * @param {Object} [params.filtros={}] - Filtros dimensionais ativos (`mes`, `polo`, `municipio`, `lider`, `tarefa`).
 * @returns {Array<{
 *   key: string,
 *   label: string,
 *   polo: string,
 *   extra: string,
 *   valorProducao: number,
 *   retroativo: number,
 *   valorOriginal: number,
 *   valor: number,
 *   editado: boolean
 * }>} Linhas consolidadas prontas para exibição, impressão ou exportação CSV/JSON.
 */
export function gerarLinhasSintese({
  modo,
  resumo = [],
  resumoRescisao = [],
  resumoPorLider = [],
  sinteseOverrides = {},
  rescisaoMap = new Map(),
  retroativoMesAtual = new Map(),
  filtros = {},
}) {
  const {
    mes: fMes = FILTRO_TODOS,
    polo: fPolo = FILTRO_TODOS,
    municipio: fMunicipio = FILTRO_TODOS,
    lider: fLider = FILTRO_TODOS,
    tarefa: fTarefa = FILTRO_TODOS,
  } = filtros;

  // 1) MODO FISCAIS / LIDERANÇA
  if (modo === "fiscais") {
    return resumoPorLider.map((r) => {
      const key = r.fiscal;
      const original = r.premioLideranca;
      const editado = Object.prototype.hasOwnProperty.call(sinteseOverrides, key);
      return {
        key,
        label: r.fiscal,
        polo: r.polo,
        extra: "",
        valorProducao: original,
        retroativo: 0,
        valorOriginal: original,
        valor: editado ? sinteseOverrides[key] : original,
        editado,
      };
    });
  }

  // 2) MODO RESCISÃO
  if (modo === "rescisao") {
    const processadosRescisao = new Set();
    const linhasRescisao = resumoRescisao.map((r) => {
      const key = r.key;
      const cleanColab = cleanName(r.colaborador);
      processadosRescisao.add(cleanColab);
      const retroObj = retroativoMesAtual ? retroativoMesAtual.get(cleanColab) : null;
      const valorRetro = retroObj ? retroObj.valor : 0;
      const original = r.premioTotal + valorRetro;
      const editado = Object.prototype.hasOwnProperty.call(sinteseOverrides, key);
      const infoRescisao = rescisaoMap ? rescisaoMap.get(cleanColab) : null;

      return {
        key,
        label: r.colaborador,
        polo: r.polo,
        extra: infoRescisao ? fmtDateBR(infoRescisao.dataSaida) : "",
        valorProducao: r.premioTotal,
        retroativo: valorRetro,
        valorOriginal: original,
        valor: editado ? sinteseOverrides[key] : original,
        editado,
      };
    });

    // Rescisões que tiveram apenas retroativo/férias no mês (sem produção diária)
    if (retroativoMesAtual && rescisaoMap) {
      for (const [cleanColab, retroObj] of retroativoMesAtual.entries()) {
        const infoRescisao = rescisaoMap.get(cleanColab);
        if (infoRescisao && !processadosRescisao.has(cleanColab)) {
          if (fMes !== FILTRO_TODOS && infoRescisao.mesSaida !== fMes) continue;

          const mun = infoRescisao.municipio || retroObj.municipio || "";
          const polo =
            infoRescisao.polo ||
            (retroObj.polo !== VALOR_AUSENTE ? retroObj.polo : "") ||
            VALOR_AUSENTE;

          if (fMunicipio !== FILTRO_TODOS && mun && mun !== fMunicipio) continue;
          if (fPolo !== FILTRO_TODOS && polo && polo !== VALOR_AUSENTE && polo !== fPolo) continue;

          const key = `RESCISAO_RETRO|${cleanColab}`;
          const editado = Object.prototype.hasOwnProperty.call(sinteseOverrides, key);
          linhasRescisao.push({
            key,
            label: infoRescisao.labelOriginal || retroObj.labelOriginal || cleanColab,
            polo,
            extra: fmtDateBR(infoRescisao.dataSaida),
            valorProducao: 0,
            retroativo: retroObj.valor,
            valorOriginal: retroObj.valor,
            valor: editado ? sinteseOverrides[key] : retroObj.valor,
            editado,
          });
        }
      }
    }

    return linhasRescisao;
  }

  // 3) MODO COLABORADORES ATIVOS (PADRÃO)
  const processadosClean = new Set();
  const linhasBase = resumo.map((r) => {
    const key = r.key;
    const cleanColab = cleanName(r.colaborador);
    processadosClean.add(cleanColab);
    const retroObj = retroativoMesAtual ? retroativoMesAtual.get(cleanColab) : null;
    const valorRetro = retroObj ? retroObj.valor : 0;
    const original = r.premioTotal + valorRetro;
    const editado = Object.prototype.hasOwnProperty.call(sinteseOverrides, key);

    return {
      key,
      label: r.colaborador,
      polo: r.polo,
      extra: "",
      valorProducao: r.premioTotal,
      retroativo: valorRetro,
      valorOriginal: original,
      valor: editado ? sinteseOverrides[key] : original,
      editado,
    };
  });

  // Colaboradores que possuem retroativo no mês mas NÃO tiveram produção diária no resumo atual
  if (retroativoMesAtual) {
    for (const [cleanColab, retroObj] of retroativoMesAtual.entries()) {
      if (!processadosClean.has(cleanColab)) {
        const infoRescisao = rescisaoMap ? rescisaoMap.get(cleanColab) : null;
        if (infoRescisao && (fMes === FILTRO_TODOS || infoRescisao.mesSaida === fMes)) {
          continue;
        }

        const mun = retroObj.municipio || "";
        const polo = retroObj.polo || VALOR_AUSENTE;
        const fiscal = retroObj.fiscal || VALOR_AUSENTE;

        if (fMunicipio !== FILTRO_TODOS && mun !== fMunicipio) continue;
        if (fPolo !== FILTRO_TODOS && polo !== fPolo) continue;
        if (fLider !== FILTRO_TODOS && fiscal !== fLider) continue;
        if (fTarefa !== FILTRO_TODOS) continue;

        const key = `RETRO|${cleanColab}`;
        const editado = Object.prototype.hasOwnProperty.call(sinteseOverrides, key);
        linhasBase.push({
          key,
          label: retroObj.labelOriginal || cleanColab,
          polo,
          extra: "",
          valorProducao: 0,
          retroativo: retroObj.valor,
          valorOriginal: retroObj.valor,
          valor: editado ? sinteseOverrides[key] : retroObj.valor,
          editado,
        });
      }
    }
  }

  return linhasBase;
}
