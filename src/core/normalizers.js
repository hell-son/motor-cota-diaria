/**
 * @fileoverview Utilitários puros de sanitização textual, conversão numérica,
 * tratamento de datas/competências, inferência de unidades e auto-mapeamento de colunas.
 *
 * Módulo 100% JavaScript puro (sem dependências de UI/DOM), garantindo determinismo
 * entre diferentes sistemas operacionais, fusos horários e formatos de planilha.
 */

import {
  FILTRO_TODOS,
  UNIDADE_PADRAO,
  UNIDADE_PLANTA,
  VALOR_AUSENTE,
} from "./constants.js";

/**
 * Remove acentos e marcas diacríticas de uma string usando decomposição Unicode NFD.
 *
 * @param {unknown} s - Valor de entrada a ser limpo.
 * @returns {string} String sem acentos (ex.: `"Concórdia"` -> `"Concordia"`).
 */
export function stripAccents(s) {
  return String(s ?? "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "");
}

/**
 * Normaliza um identificador de cabeçalho de coluna (sem acentos, sem espaços nas bordas e maiúsculo).
 *
 * @param {unknown} s - Nome bruto da coluna.
 * @returns {string} Chave normalizada para comparação com listas de aliases.
 */
export function normKey(s) {
  return stripAccents(s).trim().toUpperCase();
}

/**
 * Gera a chave canônica de comparação para nomes de colaboradores, municípios e propriedades.
 * Converte para maiúsculas, remove acentuação e colapsa múltiplos espaços internos em um só.
 *
 * Regra crítica de negócio: este é o elo oficial para cruzamento entre Produção de Campo,
 * Quadro de Colaboradores/Rescisão e Retroativos/Férias.
 *
 * @param {unknown} s - Nome bruto do colaborador ou localidade.
 * @returns {string} Nome higienizado (ex.: `"  João   da Silva "` -> `"JOAO DA SILVA"`).
 */
export function cleanName(s) {
  return stripAccents(s).trim().toUpperCase().replace(/\s+/g, " ");
}

/**
 * Normaliza nomes de fazenda removendo prefixos genéricos (`FAZENDA`, `FAZ.`, `FAZ`)
 * além de acentos e espaços duplicados, permitindo que `"PASSARINHO"` na regra de exceção
 * case perfeitamente com `"FAZENDA PASSARINHO"` ou `"FAZ. PASSARINHO"` no apontamento de campo.
 *
 * @param {unknown} s - Nome bruto da fazenda.
 * @returns {string} Núcleo normalizado do nome da fazenda.
 */
export function cleanFazendaName(s) {
  const base = cleanName(s);
  if (!base) return "";
  return base.replace(/^(FAZENDA|FAZ\.?)\s+/i, "").trim();
}

/**
 * Higieniza códigos de matrícula vindos de planilhas Excel/CSV, removendo casas decimais
 * zeradas adicionadas por formatação numérica automática (ex.: `"1045.0"` -> `"1045"`).
 *
 * @param {unknown} v - Matrícula bruta.
 * @returns {string} Matrícula limpa como string.
 */
export function cleanMatricula(v) {
  const s = String(v ?? "").trim();
  return /^\d+\.0+$/.test(s) ? s.split(".")[0] : s;
}

/**
 * Converte valores monetários ou quantidades físicas em `number` nativo.
 * Suporta números já tipados, padrão brasileiro (`"R$ 1.234,56"`) e americano (`"1,234.56"`).
 * Valores vazios, nulos ou inválidos retornam `0`.
 *
 * @param {unknown} v - Valor numérico ou textual bruto.
 * @returns {number} Valor ponto flutuante correspondente, ou `0` se inválido.
 */
export function toNum(v) {
  if (typeof v === "number") return Number.isNaN(v) ? 0 : v;
  if (v === null || v === undefined) return 0;

  // Preserva apenas dígitos, ponto, vírgula e sinal negativo
  const clean = String(v).replace(/[^\d.,\-]/g, "").trim();
  if (!clean) return 0;

  let s = clean;
  if (s.includes(",") && s.includes(".")) {
    if (s.lastIndexOf(",") > s.lastIndexOf(".")) {
      // Padrão brasileiro: 1.234,56
      s = s.replace(/\./g, "").replace(",", ".");
    } else {
      // Padrão americano: 1,234.56
      s = s.replace(/,/g, "");
    }
  } else if (s.includes(",")) {
    s = s.replace(",", ".");
  }

  const n = parseFloat(s);
  return Number.isNaN(n) ? 0 : n;
}

/**
 * Arredonda um valor numérico para exatamente 2 casas decimais evitando ruído IEEE-754.
 * Útil na geração de pacotes de auditoria/JSON para comparação determinística no ERP.
 *
 * @param {number} n - Valor numérico.
 * @returns {number} Número arredondado em 2 casas decimais.
 */
export function round2(n) {
  const val = Number(n) || 0;
  return Math.round((val + Number.EPSILON) * 100) / 100;
}

/**
 * Formata um inteiro positivo com zero à esquerda para 2 dígitos (`01`..`09`).
 *
 * @param {number|string} n - Número do dia ou mês.
 * @returns {string} String com pelo menos 2 caracteres.
 */
export function pad2(n) {
  return String(n).padStart(2, "0");
}

/**
 * Interpreta uma data vinda de CSV, Excel ou objeto `Date` e retorna um `Date` fixado
 * ao meio-dia local (`12:00:00`), prevenindo que conversões de meia-noite UTC em fusos
 * negativos (como `UTC-3` no Brasil) desloquem a data para o dia/mês anterior.
 *
 * Formatos aceitos:
 * - Instância `Date` (lê ano/mês/dia UTC quando originada de parsers como SheetJS)
 * - Número serial do Microsoft Excel (base `1899-12-30`, ex.: `46235`)
 * - Strings `DD/MM/YYYY`, `DD-MM-YYYY`, `DD/MM/YY`
 * - Strings `YYYY-MM-DD`, `YYYY/MM/DD`
 *
 * @param {unknown} raw - Valor bruto da célula de data.
 * @returns {Date|null} Objeto `Date` válido às 12:00:00 ou `null` se inválido/vazio.
 */
export function parseDateValue(raw) {
  if (raw === null || raw === undefined || raw === "") return null;

  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    return new Date(raw.getUTCFullYear(), raw.getUTCMonth(), raw.getUTCDate(), 12, 0, 0);
  }

  if (typeof raw === "number") {
    const excelEpoch = new Date(1899, 11, 30);
    const msPerDay = 86400000;
    const date = new Date(excelEpoch.getTime() + Math.round(raw * msPerDay));
    return new Date(date.getFullYear(), date.getMonth(), date.getDate(), 12, 0, 0);
  }

  if (typeof raw === "string") {
    const s = raw.trim();
    if (!s) return null;

    // DD/MM/YYYY, DD-MM-YYYY ou DD/MM/YY
    let m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})/);
    if (m) {
      let [, d, mo, y] = m;
      if (y.length === 2) y = "20" + y;
      return new Date(Number(y), Number(mo) - 1, Number(d), 12, 0, 0);
    }

    // YYYY-MM-DD ou YYYY/MM/DD
    m = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
    if (m) {
      const [, y, mo, d] = m;
      return new Date(Number(y), Number(mo) - 1, Number(d), 12, 0, 0);
    }

    const d2 = new Date(s);
    if (!Number.isNaN(d2.getTime())) {
      return new Date(d2.getFullYear(), d2.getMonth(), d2.getDate(), 12, 0, 0);
    }
  }

  return null;
}

/**
 * Formata um objeto `Date` no padrão brasileiro `DD/MM/YYYY`.
 *
 * @param {Date|null|undefined} d - Data a ser formatada.
 * @returns {string} Data formatada ou `"—"` se ausente.
 */
export function fmtDateBR(d) {
  return d ? `${pad2(d.getDate())}/${pad2(d.getMonth() + 1)}/${d.getFullYear()}` : VALOR_AUSENTE;
}

/**
 * Formata um objeto `Date` no padrão ISO-8601 de data (`YYYY-MM-DD`) para intercâmbio JSON/ERP.
 *
 * @param {Date|null|undefined} d - Data a ser formatada.
 * @returns {string|null} Data em formato `YYYY-MM-DD` ou `null` se ausente.
 */
export function fmtDateISO(d) {
  return d ? `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}` : null;
}

/**
 * Extrai a chave canônica de competência mensal (`YYYY-MM`) a partir de um objeto `Date`.
 *
 * @param {Date|null|undefined} d - Data de referência.
 * @returns {string} Competência em formato `YYYY-MM` ou `"—"` se ausente.
 */
export function monthKey(d) {
  return d ? `${d.getFullYear()}-${pad2(d.getMonth() + 1)}` : VALOR_AUSENTE;
}

/**
 * Converte uma chave de competência `YYYY-MM` em rótulo curto amigável (`Jan/2026`).
 *
 * @param {string} key - Chave `YYYY-MM`.
 * @returns {string} Rótulo abreviado em português.
 */
export function monthLabel(key) {
  if (!key || key === VALOR_AUSENTE) return "Sem data";
  const parts = key.split("-");
  if (parts.length !== 2) return key;
  const [y, m] = parts;
  const nomes = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"];
  return `${nomes[Number(m) - 1] || m}/${y}`;
}

/**
 * Retorna o nome completo do mês em caixa alta a partir da chave `YYYY-MM` (ex.: `"SETEMBRO"`).
 *
 * @param {string} key - Chave `YYYY-MM` ou `"TODOS"`.
 * @returns {string} Nome do mês em maiúsculas ou string vazia quando aplicável a todos os meses.
 */
export function monthNameUpper(key) {
  if (!key || key === VALOR_AUSENTE || key === FILTRO_TODOS) return "";
  const parts = key.split("-");
  if (parts.length !== 2) return String(key).toUpperCase();
  const nomes = [
    "JANEIRO", "FEVEREIRO", "MARÇO", "ABRIL", "MAIO", "JUNHO",
    "JULHO", "AGOSTO", "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO",
  ];
  return nomes[Number(parts[1]) - 1] || "";
}

/**
 * Converte representações variadas de mês/competência de pagamento na chave canônica `YYYY-MM`.
 *
 * Formatos suportados:
 * 1. Objeto `Date`
 * 2. Número serial do Excel (`30000..70000`) ou inteiro `YYYYMM` (ex.: `202608`)
 * 3. `MM/YYYY` ou `M/YYYY` (ex.: `"08/2026"`, `"8-2026"`)
 * 4. `YYYY-MM` ou `YYYY/MM` (ex.: `"2026-08"`)
 * 5. `MM/YY` (ex.: `"08/26"`)
 * 6. String numérica `YYYYMM` (`"202608"`)
 * 7. Data completa (`"01/08/2026"`, `"2026-08-01"`)
 * 8. Nome ou abreviação do mês em português (`"Ago/2026"`, `"Agosto 2026"`)
 *
 * @param {unknown} raw - Valor bruto da coluna de competência/mês de pagamento.
 * @returns {string|null} Competência padronizada `YYYY-MM` ou `null` se irreconhecível.
 */
export function parseMesPagamento(raw) {
  if (raw === null || raw === undefined || raw === "") return null;

  // 1) Objeto Date
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    const y = raw.getUTCFullYear();
    const mo = pad2(raw.getUTCMonth() + 1);
    return `${y}-${mo}`;
  }

  // 2) Número (serial Excel ou YYYYMM)
  if (typeof raw === "number") {
    if (raw > 30000 && raw < 70000) {
      const d = parseDateValue(raw);
      if (d) return monthKey(d);
    }
    const numStr = String(Math.round(raw));
    if (numStr.length === 6) {
      return `${numStr.slice(0, 4)}-${numStr.slice(4, 6)}`;
    }
  }

  const s = String(raw).trim();
  if (!s) return null;

  // 3) MM/YYYY ou M/YYYY
  let m = s.match(/^(\d{1,2})[\/\-](\d{4})$/);
  if (m) {
    const [, mo, y] = m;
    return `${y}-${pad2(Number(mo))}`;
  }

  // 4) YYYY-MM ou YYYY/MM
  m = s.match(/^(\d{4})[\/\-](\d{1,2})$/);
  if (m) {
    const [, y, mo] = m;
    return `${y}-${pad2(Number(mo))}`;
  }

  // 5) MM/YY ou M/YY
  m = s.match(/^(\d{1,2})[\/\-](\d{2})$/);
  if (m) {
    const [, mo, y] = m;
    return `20${y}-${pad2(Number(mo))}`;
  }

  // 6) YYYYMM
  m = s.match(/^(\d{4})(\d{2})$/);
  if (m) {
    const [, y, mo] = m;
    const moNum = Number(mo);
    if (moNum >= 1 && moNum <= 12) {
      return `${y}-${pad2(moNum)}`;
    }
  }

  // 7) Data completa
  const d = parseDateValue(s);
  if (d) return monthKey(d);

  // 8) Nomes de meses em português
  const monthNames = {
    jan: "01", fev: "02", mar: "03", abr: "04", mai: "05", jun: "06",
    jul: "07", ago: "08", set: "09", out: "10", nov: "11", dez: "12",
  };
  const normS = stripAccents(s).toLowerCase();
  for (const [abbr, num] of Object.entries(monthNames)) {
    if (normS.includes(abbr)) {
      const yMatch = normS.match(/(\d{4}|\d{2})/);
      let year = yMatch ? yMatch[1] : "";
      if (year.length === 2) year = "20" + year;
      if (year) return `${year}-${num}`;
      return `${new Date().getFullYear()}-${num}`;
    }
  }

  return null;
}

/**
 * Formata um número arredondado como inteiro no padrão `pt-BR` (separador de milhar `.`).
 *
 * @param {number} n - Valor numérico.
 * @returns {string} Inteiro formatado (ex.: `"1.250"`).
 */
export function fmtInt(n) {
  return Math.round(n || 0).toLocaleString("pt-BR");
}

/**
 * Formata um valor numérico como moeda Real (`R$ 1.234,56`).
 *
 * @param {number} n - Valor em reais.
 * @returns {string} String monetária em padrão `pt-BR`.
 */
export function fmtBRL(n) {
  return (n || 0).toLocaleString("pt-BR", { style: "currency", currency: "BRL" });
}

/**
 * Formata um número decimal com quantidade fixa de casas no padrão `pt-BR`.
 *
 * @param {number} n - Valor numérico.
 * @param {number} [casas=1] - Número de casas decimais.
 * @returns {string} Decimal formatado.
 */
export function fmtDec(n, casas = 1) {
  return (n || 0).toLocaleString("pt-BR", {
    minimumFractionDigits: casas,
    maximumFractionDigits: casas,
  });
}

/**
 * Infere a unidade física da operação (`PLANTA` vs `CACHO`) a partir da unidade informada
 * ou do nome da tarefa executada.
 *
 * Regra operacional:
 * - Tarefas contendo `PODA` ou `PLANT` são medidas em `PLANTA`.
 * - Tarefas contendo `CFF`, `COLHEITA`, `CORTE`, `CARREGAMENTO` ou `CACH` (e demais casos padrão)
 *   são medidas em `CACHO`, salvo se outra unidade explícita específica vier preenchida.
 *
 * @param {string} tarefa - Descrição da tarefa.
 * @param {unknown} [rawUnidade] - Valor bruto opcional da coluna `UNIDADE`.
 * @returns {string} Unidade padronizada em maiúsculas.
 */
export function getUnidadeTarefa(tarefa, rawUnidade) {
  const u = String(rawUnidade ?? "").trim().toUpperCase();
  if (u && u !== "CACHOS" && u !== UNIDADE_PADRAO && u !== VALOR_AUSENTE) {
    if (u === "CFF" || u.includes("CACH")) return UNIDADE_PADRAO;
    if (u.includes("PLANT") || u.includes("PODA")) return UNIDADE_PLANTA;
    return u;
  }
  const t = String(tarefa ?? "").trim().toUpperCase();
  if (t.includes("PODA") || t.includes("PLANT")) return UNIDADE_PLANTA;
  if (
    t.includes("CFF") ||
    t.includes("COLHEITA") ||
    t.includes("CORTE") ||
    t.includes("CARREGAMENTO") ||
    t.includes("CACH")
  ) {
    return UNIDADE_PADRAO;
  }
  return UNIDADE_PADRAO;
}

/**
 * Sugere automaticamente o mapeamento entre os campos canônicos do sistema e os cabeçalhos
 * reais encontrados em uma planilha CSV/XLSX.
 *
 * @param {string[]} headers - Lista de nomes de colunas presentes no arquivo.
 * @param {Record<string, string[]>} aliasesObj - Dicionário de aliases por campo canônico.
 * @returns {Record<string, string>} Objeto `{ [CAMPO_CANONICO]: nomeColunaOriginalOuVazio }`.
 */
export function guessMapping(headers, aliasesObj) {
  const normHeaders = (headers || []).map((h) => ({ raw: h, n: normKey(h) }));
  const mapping = {};
  Object.entries(aliasesObj).forEach(([field, aliases]) => {
    const aliasN = aliases.map(normKey);
    const found = normHeaders.find((h) => aliasN.includes(h.n));
    mapping[field] = found ? found.raw : "";
  });
  return mapping;
}

/**
 * Verifica se todos os campos obrigatórios de uma fonte de dados estão devidamente mapeados.
 *
 * @param {Record<string, string>|null|undefined} mapping - Mapeamento atual da tabela.
 * @param {string[]} required - Lista de campos canônicos obrigatórios.
 * @returns {boolean} `true` se todos os campos obrigatórios estiverem preenchidos.
 */
export function mappingOk(mapping, required) {
  if (!mapping) return false;
  return required.every((f) => Boolean(mapping[f]));
}
