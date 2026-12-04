/**
 * @fileoverview Construtor do Pacote de Integração ERP ("Golden Master" JSON) para Handoff de TI.
 *
 * Gera um documento estruturado, autocontido e 100% auditável contendo:
 *   1. `metadados`: versão, timestamp, filtros aplicados e constantes de negócio vigentes;
 *   2. `tabelas_configuracao`: regras de cota padrão, exceções por fazenda, de-para fiscal e tarefas;
 *   3. `entradas_amostra`: massa real estruturada (produção, quadro/rescisão e retroativos);
 *   4. `saidas_esperadas`: gabarito matemático completo (detalhe diário, resumos, liderança e os
 *      três modos simultâneos de síntese RH) para validação de testes unitários e integrados no ERP.
 *
 * Módulo 100% JavaScript puro (sem dependências de React, DOM ou navegador).
 */

import {
  CHAVE_CONSOLIDACAO_DIARIA_SPEC,
  CHAVE_EXTRATO_DIARIO_SPEC,
  FILTRO_TODOS,
  LIDERANCA_TETO,
  LIDERANCA_TIME_MIN,
  MOTOR_PROJETO_NOME,
  MOTOR_VERSION,
  REGRA_WILDCARD_MUNICIPIO,
} from "./constants.js";
import { cleanName, fmtDateBR, fmtDateISO, round2 } from "./normalizers.js";
import { gerarLinhasSintese } from "./aggregations.js";

/**
 * Monta o objeto completo do Pacote de Integração ERP pronto para serialização JSON.
 *
 * @param {Object} params - Contexto completo dos dados carregados e calculados na sessão.
 * @param {Object} [params.filtros] - Filtros ativos (`mes`, `polo`, `municipio`, `lider`, `tarefa`).
 * @param {Object} [params.arquivosOrigem] - Nomes dos arquivos/URLs carregados em cada módulo.
 * @param {Object} [params.mapeamentos] - Mapeamento de colunas aplicado em cada tabela.
 * @param {Object} [params.pipelineStats] - Estatísticas retornadas por `executarPipelineProducao`.
 * @param {string[]} [params.warnings] - Avisos gerados pelo motor de cálculo.
 * @param {Object} [params.tabelasNormalizadas] - Regras, exceções, fiscais, tarefas e `prodCanon` normalizados.
 * @param {Map<string, Object>} [params.rescisaoMap] - Mapa do quadro de colaboradores / rescisão.
 * @param {Map<string, Map<string, Object>>} [params.retroativoMap] - Mapa completo de retroativos por competência.
 * @param {Map<string, Object>} [params.retroativoMesAtual] - Retroativos resolvidos para o mês filtrado.
 * @param {Object} [params.kpis] - Indicadores calculados por `calcularKPIs`.
 * @param {Array<Object>} [params.filtered] - Lançamentos diários consolidados após filtro.
 * @param {Array<Object>} [params.resumo] - Resumo mensal de colaboradores ativos.
 * @param {Array<Object>} [params.resumoRescisao] - Resumo mensal de colaboradores rescindidos no mês.
 * @param {Array<Object>} [params.resumoPorLider] - Apuração de prêmio de liderança por fiscal.
 * @param {Record<string, number>} [params.sinteseOverrides] - Ajustes manuais aplicados na Síntese (modo ativo).
 * @param {string} [params.sinteseModoAtivo] - Aba ativa da síntese no momento da exportação (`colaboradores`|`fiscais`|`rescisao`).
 * @returns {Object} Objeto JSON-safe estruturado conforme contrato de integração ERP.
 */
export function montarPacoteIntegracaoERP({
  filtros = {},
  arquivosOrigem = {},
  mapeamentos = {},
  pipelineStats = {},
  warnings = [],
  tabelasNormalizadas = {},
  rescisaoMap = new Map(),
  retroativoMap = new Map(),
  retroativoMesAtual = new Map(),
  kpis = { premioTotal: 0, excedenteTotal: 0, colabs: 0, colabsComPremio: 0, taxa: 0 },
  filtered = [],
  resumo = [],
  resumoRescisao = [],
  resumoPorLider = [],
  sinteseOverrides = {},
  sinteseModoAtivo = "colaboradores",
}) {
  const {
    mes: fMes = FILTRO_TODOS,
    polo: fPolo = FILTRO_TODOS,
    municipio: fMunicipio = FILTRO_TODOS,
    lider: fLider = FILTRO_TODOS,
    tarefa: fTarefa = FILTRO_TODOS,
  } = filtros;

  const {
    prodCanon = [],
    regrasPadraoList = [],
    excecoesFazendaList = [],
    deParaFiscaisList = [],
    tarefasValidasList = [],
  } = tabelasNormalizadas;

  // Mapa rápido de de-para fiscal para filtrar entradas brutas pelo mesmo critério de líder
  const fiscalLookup = new Map(
    deParaFiscaisList.map((f) => [f.usuario_origem, f.nome_completo])
  );

  // Filtra entradas canônicas de produção para corresponderem exatamente ao recorte filtrado
  const prodEntradaFiltrada = prodCanon
    .filter((r) => {
      const fiscalResolvido = fiscalLookup.get(r.FISCAL_ORIGEM) || r.FISCAL;
      return (
        (fMes === FILTRO_TODOS || r.MES === fMes) &&
        (fPolo === FILTRO_TODOS || r.POLO === fPolo) &&
        (fMunicipio === FILTRO_TODOS || r.MUNICIPIO === fMunicipio) &&
        (fLider === FILTRO_TODOS || fiscalResolvido === fLider) &&
        (fTarefa === FILTRO_TODOS || r.TAREFA === fTarefa)
      );
    })
    .map((r) => ({
      data_iso: fmtDateISO(r.DATA),
      data_br: r.DATA_STR,
      mes: r.MES,
      matricula_origem: r.MATRICULA || "",
      colaborador: r.COLABORADOR,
      colaborador_chave: cleanName(r.COLABORADOR),
      tarefa: r.TAREFA,
      unidade: r.UNIDADE,
      municipio: r.MUNICIPIO || "",
      polo: r.POLO,
      fazenda: r.FAZENDA || "",
      quadra: r.QUADRA || "",
      fiscal_origem: r.FISCAL_ORIGEM || r.FISCAL,
      producao: r.PRODUCAO,
    }));

  // Serializa quadro de colaboradores / rescisão
  const quadroRescisaoList = [];
  if (rescisaoMap && rescisaoMap.size) {
    for (const [chaveNome, info] of rescisaoMap.entries()) {
      quadroRescisaoList.push({
        colaborador_original: info.labelOriginal,
        colaborador_chave: chaveNome,
        matricula_oficial: info.matricula || "",
        cei: info.cei || "",
        data_admissao_iso: fmtDateISO(info.dataAdmissao),
        data_admissao_br: info.dataAdmissao ? fmtDateBR(info.dataAdmissao) : null,
        mes_admissao: info.mesAdmissao || null,
        data_saida_iso: fmtDateISO(info.dataSaida),
        data_saida_br: info.dataSaida ? fmtDateBR(info.dataSaida) : null,
        mes_saida: info.mesSaida || null,
        municipio: info.municipio || "",
        polo: info.polo || "",
      });
    }
  }

  // Serializa retroativos / férias correspondentes à competência filtrada (ou todas se TODOS)
  const retroativosList = [];
  if (retroativoMap && retroativoMap.size) {
    for (const [mesPag, subMap] of retroativoMap.entries()) {
      if (fMes !== FILTRO_TODOS && mesPag !== fMes) continue;
      for (const [chaveNome, obj] of subMap.entries()) {
        retroativosList.push({
          colaborador_original: obj.labelOriginal,
          colaborador_chave: chaveNome,
          mes_pagamento: mesPag,
          valor_retroativo_brl: round2(obj.valor),
          municipio: obj.municipio || "",
          polo: obj.polo || "",
          matricula: obj.matricula || "",
        });
      }
    }
  }

  // Gera gabarito simultâneo das 3 modalidades da Síntese RH
  // Observação: overrides manuais pertencem apenas ao modo ativo no momento da edição
  const overridesColabs = sinteseModoAtivo === "colaboradores" ? sinteseOverrides : {};
  const overridesFiscais = sinteseModoAtivo === "fiscais" ? sinteseOverrides : {};
  const overridesRescisao = sinteseModoAtivo === "rescisao" ? sinteseOverrides : {};

  const sinteseColabs = gerarLinhasSintese({
    modo: "colaboradores",
    resumo,
    resumoRescisao,
    resumoPorLider,
    sinteseOverrides: overridesColabs,
    rescisaoMap,
    retroativoMesAtual,
    filtros,
  });

  const sinteseFiscais = gerarLinhasSintese({
    modo: "fiscais",
    resumo,
    resumoRescisao,
    resumoPorLider,
    sinteseOverrides: overridesFiscais,
    rescisaoMap,
    retroativoMesAtual,
    filtros,
  });

  const sinteseRescisao = gerarLinhasSintese({
    modo: "rescisao",
    resumo,
    resumoRescisao,
    resumoPorLider,
    sinteseOverrides: overridesRescisao,
    rescisaoMap,
    retroativoMesAtual,
    filtros,
  });

  const sumValor = (arr) => round2(arr.reduce((acc, item) => acc + (item.valor || 0), 0));

  return {
    metadados: {
      projeto: MOTOR_PROJETO_NOME,
      versao_motor: MOTOR_VERSION,
      gerado_em_iso: new Date().toISOString(),
      competencia_referencia: fMes,
      filtros_aplicados: {
        mes: fMes,
        polo: fPolo,
        municipio: fMunicipio,
        lider_fiscal: fLider,
        tarefa: fTarefa,
      },
      parametros_negocio: {
        lideranca_time_minimo: LIDERANCA_TIME_MIN,
        lideranca_teto_equipe_pequena_brl: LIDERANCA_TETO,
        regra_fallback_municipio: REGRA_WILDCARD_MUNICIPIO,
        chave_consolidacao_diaria: CHAVE_CONSOLIDACAO_DIARIA_SPEC,
        chave_extrato_diario: CHAVE_EXTRATO_DIARIO_SPEC,
        criterio_elo_cadastral_rescisao_retroativo: "cleanName(COLABORADOR)",
      },
      arquivos_origem: {
        producao: arquivosOrigem.producao || null,
        regras: arquivosOrigem.regras || null,
        de_para_fiscal: arquivosOrigem.fiscal || null,
        tarefas_validas: arquivosOrigem.tarefas || null,
        quadro_rescisao: arquivosOrigem.rescisao || null,
        retroativos_ferias: arquivosOrigem.retroativo || null,
      },
    },

    tabelas_configuracao: {
      mapeamento_colunas_utilizado: {
        producao: mapeamentos.producao || {},
        regras: mapeamentos.regras || {},
        fiscal: mapeamentos.fiscal || {},
        tarefas: mapeamentos.tarefas || {},
        rescisao: mapeamentos.rescisao || {},
        retroativo: mapeamentos.retroativo || {},
      },
      regras_cota_padrao: regrasPadraoList.map((r) => ({
        ...r,
        valor_unitario_brl: round2(r.valor_unitario_brl),
      })),
      excecoes_cota_fazenda: excecoesFazendaList.map((ex) => ({
        ...ex,
        valor_unitario_brl: round2(ex.valor_unitario_brl),
      })),
      de_para_fiscais: deParaFiscaisList,
      tarefas_pagam_producao: tarefasValidasList,
    },

    entradas_amostra: {
      escopo_amostra: "registros_filtrados_no_periodo",
      total_registros_producao_amostra: prodEntradaFiltrada.length,
      producao_canonica_entrada: prodEntradaFiltrada,
      quadro_colaboradores_rescisao: quadroRescisaoList,
      retroativos_ferias: retroativosList,
    },

    saidas_esperadas: {
      estatisticas_pipeline: {
        linhas_producao_validas_sessao: pipelineStats.linhasProducaoValidas || 0,
        linhas_ignoradas_tarefa_nao_paga: pipelineStats.tarefasIgnoradas || 0,
        tarefas_ignoradas_nomes: pipelineStats.tarefasNaoListadas || [],
        lancamentos_sem_de_para_fiscal: pipelineStats.semNomeFiscal || 0,
        dias_consolidados_sem_regra_cota: pipelineStats.semRegra || 0,
        excecoes_fazenda_cadastradas: pipelineStats.excecoesFazendaAtivas || 0,
        avisos: warnings || [],
      },

      kpis_periodo: {
        premio_total_brl: round2(kpis.premioTotal),
        excedente_total_unidades: kpis.excedenteTotal,
        total_colaboradores: kpis.colabs,
        colaboradores_premiados: kpis.colabsComPremio,
        taxa_dias_bateu_cota_pct: round2(kpis.taxa),
      },

      detalhe_diario_consolidado: filtered.map((r) => {
        const infoResc = rescisaoMap ? rescisaoMap.get(cleanName(r.COLABORADOR)) : null;
        const matFinal = infoResc && infoResc.matricula ? infoResc.matricula : r.MATRICULA || "";
        const emRescisaoNoMes = Boolean(infoResc && infoResc.mesSaida === r.MES);

        return {
          data_iso: fmtDateISO(r.DATA),
          data_br: r.DATA_STR,
          mes: r.MES,
          matricula: matFinal,
          colaborador: r.COLABORADOR,
          fiscal: r.FISCAL,
          polo: r.POLO,
          municipio: r.MUNICIPIO || "",
          fazenda: r.FAZENDA || "",
          quadra: r.QUADRA || "",
          tarefa: r.TAREFA,
          unidade: r.UNIDADE,
          lancamentos_somados_no_dia: r.LANCAMENTOS || 1,
          producao_dia: r.PRODUCAO,
          tem_regra: Boolean(r.TEM_REGRA),
          excecao_fazenda_aplicada: r.EXCECAO_FAZENDA || null,
          cota_dia: r.COTA_DIA,
          excedente_dia: r.EXCEDENTE_DIA,
          valor_unitario_brl: round2(r.VALOR_CACHO),
          premio_cota_dia_brl: round2(r.PREMIO_COTA_DIA),
          premio_cota_dia_exato: r.PREMIO_COTA_DIA,
          bateu_cota: r.BATEU_COTA,
          em_rescisao_no_mes: emRescisaoNoMes,
        };
      }),

      resumo_colaboradores_ativos: resumo.map((g) => ({
        matricula: g.matricula || "",
        cei: g.cei || "",
        colaborador: g.colaborador,
        fiscal: g.fiscal,
        polo: g.polo,
        tarefas: g.tarefas,
        dias_trabalhados: g.dias,
        dias_com_regra: g.diasComCota,
        dias_bateu_cota: g.diasBateu,
        atingimento_pct: round2(g.atingimento),
        producao_total: g.producaoTotal,
        excedente_total: g.excedenteTotal,
        premio_producao_total_brl: round2(g.premioTotal),
      })),

      resumo_colaboradores_rescisao: resumoRescisao.map((g) => {
        const infoResc = rescisaoMap ? rescisaoMap.get(cleanName(g.colaborador)) : null;
        return {
          matricula: g.matricula || "",
          cei: g.cei || "",
          colaborador: g.colaborador,
          data_saida_br: infoResc && infoResc.dataSaida ? fmtDateBR(infoResc.dataSaida) : null,
          fiscal: g.fiscal,
          polo: g.polo,
          tarefas: g.tarefas,
          dias_trabalhados: g.dias,
          dias_com_regra: g.diasComCota,
          dias_bateu_cota: g.diasBateu,
          atingimento_pct: round2(g.atingimento),
          producao_total: g.producaoTotal,
          excedente_total: g.excedenteTotal,
          premio_producao_total_brl: round2(g.premioTotal),
        };
      }),

      apuracao_lideranca: resumoPorLider.map((b) => ({
        fiscal: b.fiscal,
        polo: b.polo,
        num_colaboradores_equipe: b.numColabs,
        total_pp_equipe_brl: round2(b.totalPP),
        media_por_colaborador_brl: round2(b.mediaPorColab),
        teto_equipe_pequena_aplicado: b.tetoAplicado,
        premio_lideranca_final_brl: round2(b.premioLideranca),
      })),

      sintese_rh: {
        colaboradores_ativos: {
          total_geral_brl: sumValor(sinteseColabs),
          linhas: sinteseColabs.map((l) => ({
            chave: l.key,
            colaborador: l.label,
            polo: l.polo,
            valor_producao_brl: round2(l.valorProducao),
            valor_retroativo_brl: round2(l.retroativo),
            editado_manualmente: l.editado,
            valor_final_brl: round2(l.valor),
          })),
        },
        fiscais_lideranca: {
          total_geral_brl: sumValor(sinteseFiscais),
          linhas: sinteseFiscais.map((l) => ({
            chave: l.key,
            fiscal: l.label,
            polo: l.polo,
            editado_manualmente: l.editado,
            valor_final_brl: round2(l.valor),
          })),
        },
        rescisao: {
          total_geral_brl: sumValor(sinteseRescisao),
          linhas: sinteseRescisao.map((l) => ({
            chave: l.key,
            colaborador: l.label,
            polo: l.polo,
            data_saida_br: l.extra || null,
            valor_producao_brl: round2(l.valorProducao),
            valor_retroativo_brl: round2(l.retroativo),
            editado_manualmente: l.editado,
            valor_final_brl: round2(l.valor),
          })),
        },
      },
    },
  };
}

/**
 * Gera o nome padronizado do arquivo JSON de integração conforme o mês filtrado.
 *
 * @param {string} [fMes="TODOS"] - Competência selecionada (`YYYY-MM` ou `"TODOS"`).
 * @returns {string} Nome seguro do arquivo (ex.: `"pacote_integracao_erp_2026-11.json"`).
 */
export function gerarNomeArquivoPacoteERP(fMes = FILTRO_TODOS) {
  const tag = !fMes || fMes === FILTRO_TODOS ? "TODOS" : String(fMes).replace(/[^\w\-]/g, "_");
  return `pacote_integracao_erp_${tag}.json`;
}
