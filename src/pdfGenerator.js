import { jsPDF } from "jspdf";
import autoTable from "jspdf-autotable";

/* ============================================================
   UTILITÁRIOS E FORMATADORES DE ALTA PERFORMANCE (CACHEADOS)
   ============================================================ */
const stripAccents = (s) => (s ?? "").toString().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
const cleanName = (s) => stripAccents(s).trim().toUpperCase().replace(/\s+/g, " ");
const pad2 = (n) => (n < 10 ? "0" + n : String(n));

const fmtDateBR = (d) => {
  if (!d) return "—";
  if (typeof d === "string") return d;
  return `${pad2(d.getDate())}/${pad2(d.getMonth() + 1)}/${d.getFullYear()}`;
};

// Instâncias cacheadas do Intl para evitar milhares de recriações por segundo
const intlBRL = new Intl.NumberFormat("pt-BR", { style: "currency", currency: "BRL" });
const intlInt = new Intl.NumberFormat("pt-BR", { maximumFractionDigits: 0 });

const fmtBRL = (n) => intlBRL.format(n || 0);
const fmtInt = (n) => intlInt.format(Math.round(n || 0));

const getUnidadeTarefa = (tarefa, rawUnidade) => {
  const u = String(rawUnidade ?? "").trim().toUpperCase();
  if (u && u !== "CACHOS" && u !== "CACHO" && u !== "—") {
    if (u === "CFF" || u.includes("CACH")) return "CACHO";
    if (u.includes("PLANT") || u.includes("PODA")) return "PLANTA";
    return u;
  }
  const t = String(tarefa ?? "").trim().toUpperCase();
  if (t.includes("PODA") || t.includes("PLANT")) return "PLANTA";
  if (t.includes("CFF") || t.includes("COLHEITA") || t.includes("CORTE") || t.includes("CARREGAMENTO") || t.includes("CACH")) return "CACHO";
  return "CACHO";
};

/**
 * Redimensiona e otimiza a logo para ~150 DPI em memória uma única vez.
 * Garante que o arquivo PDF permaneça minúsculo mesmo com centenas de páginas.
 */
async function otimizarLogo(logoDataUrl) {
  if (!logoDataUrl || typeof window === "undefined") return null;
  return new Promise((resolve) => {
    try {
      const img = new Image();
      img.onload = () => {
        try {
          const maxDim = 150;
          let w = img.width || maxDim;
          let h = img.height || maxDim;
          if (w > h) {
            if (w > maxDim) {
              h = Math.round((h * maxDim) / w);
              w = maxDim;
            }
          } else {
            if (h > maxDim) {
              w = Math.round((w * maxDim) / h);
              h = maxDim;
            }
          }
          const canvas = document.createElement("canvas");
          canvas.width = w;
          canvas.height = h;
          const ctx = canvas.getContext("2d");
          ctx.drawImage(img, 0, 0, w, h);
          resolve({
            dataUrl: canvas.toDataURL("image/png"),
            width: w,
            height: h,
          });
        } catch {
          resolve({ dataUrl: logoDataUrl, width: 38, height: 38 });
        }
      };
      img.onerror = () => resolve(null);
      img.src = logoDataUrl;
    } catch {
      resolve(null);
    }
  });
}

/**
 * Desenha a linha de colaborador com estilos combinados (rótulos em negrito e valores em peso normal),
 * exatamente como no fac-símile em tela (HTML):
 * <strong>COLABORADOR:</strong> [Nome] · <strong>MATRÍCULA:</strong> [Mat] · <strong>CEI:</strong> [CEI]
 */
function desenharLinhaColaborador(doc, centerX, y, nome, matricula, cei) {
  const parts = [
    { text: "COLABORADOR: ", bold: true },
    { text: `${nome}   ·   `, bold: false },
    { text: "MATRÍCULA: ", bold: true },
    { text: `${matricula}   ·   `, bold: false },
    { text: "CEI: ", bold: true },
    { text: cei, bold: false },
  ];

  doc.setFontSize(8);
  doc.setTextColor(32, 27, 18);

  // Calcula largura total para centralização perfeita
  let totalW = 0;
  for (let i = 0; i < parts.length; i++) {
    doc.setFont("helvetica", parts[i].bold ? "bold" : "normal");
    totalW += doc.getTextWidth(parts[i].text);
  }

  let curX = centerX - totalW / 2;
  for (let i = 0; i < parts.length; i++) {
    doc.setFont("helvetica", parts[i].bold ? "bold" : "normal");
    doc.text(parts[i].text, curX, y);
    curX += doc.getTextWidth(parts[i].text);
  }
}

/**
 * Gera o arquivo PDF binário de alta performance para os extratos individuais.
 *
 * @param {Object} params
 */
export async function gerarExtratosPDF({
  colaboradores = [],
  resumoPorTarefa = [],
  mesLabel = "",
  config = {},
  rescisaoMap = null,
  filename = "Extratos.pdf",
  onProgress = () => { },
}) {
  if (!colaboradores.length) {
    throw new Error("Nenhum colaborador disponível para geração de extrato.");
  }

  // --- OTIMIZAÇÃO 1: Indexação O(1) do Resumo por Tarefa ---
  const resumoPorColabMap = new Map();
  for (let i = 0; i < resumoPorTarefa.length; i++) {
    const r = resumoPorTarefa[i];
    if (r.matricula) {
      const kMat = `MAT:${String(r.matricula).trim()}`;
      let arr = resumoPorColabMap.get(kMat);
      if (!arr) {
        arr = [];
        resumoPorColabMap.set(kMat, arr);
      }
      arr.push(r);
    }
    if (r.colaborador) {
      const kNome = `NOME:${cleanName(r.colaborador)}`;
      let arr = resumoPorColabMap.get(kNome);
      if (!arr) {
        arr = [];
        resumoPorColabMap.set(kNome, arr);
      }
      arr.push(r);
    }
  }

  // --- OTIMIZAÇÃO 2: Pré-processamento e Caching do Logo ---
  const logoInfo = await otimizarLogo(config.logoDataUrl);

  // Inicializa o documento A4 (210 x 297 mm) em modo retrato com compressão vetorial ativa
  const doc = new jsPDF({
    orientation: "portrait",
    unit: "mm",
    format: "a4",
    compress: true,
  });

  const totalColabs = colaboradores.length;
  let isPrimeiraPagina = true;

  // Dimensões da folha
  const pageW = 210;
  const marginX = 8;
  const centerX = pageW / 2; // 105mm

  for (let idx = 0; idx < totalColabs; idx++) {
    const g = colaboradores[idx];
    const cName = cleanName(g.colaborador);

    // --- OTIMIZAÇÃO 3: Consolidação direta sem clonagem excessiva de memória ---
    const diarioMap = new Map();
    const detalhes = g.detalhe || [];
    for (let dIdx = 0; dIdx < detalhes.length; dIdx++) {
      const d = detalhes[dIdx];
      const k = d.DATA_STR + "|" + (d.FAZENDA || "") + "|" + (d.TAREFA || "");
      let item = diarioMap.get(k);
      if (!item) {
        item = {
          DATA_STR: d.DATA_STR,
          DATA: d.DATA,
          FAZENDA: d.FAZENDA,
          TAREFA: d.TAREFA,
          UNIDADE: d.UNIDADE,
          PRODUCAO: 0,
          COTA_DIA: d.COTA_DIA,
          TEM_REGRA: d.TEM_REGRA,
          EXCEDENTE_DIA: 0,
          VALOR_CACHO: d.VALOR_CACHO,
          PREMIO_COTA_DIA: 0,
        };
        diarioMap.set(k, item);
      }
      item.PRODUCAO += d.PRODUCAO || 0;
      item.EXCEDENTE_DIA += d.EXCEDENTE_DIA || 0;
      item.PREMIO_COTA_DIA += d.PREMIO_COTA_DIA || 0;
    }

    const linhasDiarias = [...diarioMap.values()].sort((a, b) => a.DATA - b.DATA);

    // Busca O(1) do resumo
    const kMat = g.matricula ? `MAT:${String(g.matricula).trim()}` : null;
    const kNome = `NOME:${cName}`;
    const resumoTarefas = (kMat && resumoPorColabMap.get(kMat)) || resumoPorColabMap.get(kNome) || [];

    let totalGeral = 0;
    for (let rIdx = 0; rIdx < resumoTarefas.length; rIdx++) {
      totalGeral += resumoTarefas[rIdx].premioTotal || 0;
    }

    // Dados de Matrícula, CEI e Rescisão
    const infoRescisao = rescisaoMap ? rescisaoMap.get(cName) : null;
    const matExibida = infoRescisao?.matricula || g.matricula || "—";
    const ceiExibido = infoRescisao?.cei || g.cei || "—";
    const isRescisaoNoMes =
      infoRescisao?.dataSaida && detalhes.some((d) => d.MES === infoRescisao.mesSaida);
    const demExibida = isRescisaoNoMes ? fmtDateBR(infoRescisao.dataSaida) : null;

    // Emite as 2 vias: 1ª Via Empregador e 2ª Via Colaborador
    const vias = ["1ª VIA: EMPREGADOR", "2ª VIA: COLABORADOR"];

    for (let vIdx = 0; vIdx < vias.length; vIdx++) {
      const viaLabel = vias[vIdx];

      if (!isPrimeiraPagina) {
        doc.addPage();
      } else {
        isPrimeiraPagina = false;
      }

      // --- 1. CABEÇALHO DO EXTRATO ---
      if (logoInfo?.dataUrl) {
        try {
          doc.addImage(logoInfo.dataUrl, "PNG", marginX, 6.5, 12, 12, "LOGO_EMPRESA", "FAST");
        } catch {
          doc.setFillColor(165, 67, 58);
          doc.circle(marginX + 6, 12.5, 6, "F");
          doc.setFont("helvetica", "bold");
          doc.setFontSize(8);
          doc.setTextColor(255, 255, 255);
          doc.text("RT", marginX + 6, 13.5, { align: "center" });
        }
      } else {
        const iniciais = (config.empresa || "RT").replace(/[^A-ZÇÃÕÁÉÍÓÚ]/gi, "").slice(0, 2).toUpperCase() || "RT";
        doc.setFillColor(165, 67, 58);
        doc.circle(marginX + 6, 12.5, 6, "F");
        doc.setFont("helvetica", "bold");
        doc.setFontSize(8);
        doc.setTextColor(255, 255, 255);
        doc.text(iniciais, marginX + 6, 13.5, { align: "center" });
      }

      // Textos de Identificação da Empresa
      doc.setFont("helvetica", "bold");
      doc.setFontSize(11);
      doc.setTextColor(32, 27, 18);
      doc.text(config.empresa || "EMPRESA AGRÍCOLA", centerX, 9.5, { align: "center" });

      doc.setFont("helvetica", "normal");
      doc.setFontSize(8);
      doc.setTextColor(74, 64, 48);
      doc.text(config.local || "POLO", centerX, 13.5, { align: "center" });

      doc.setFontSize(7);
      doc.text("PCP - PLANEJAMENTO E CONTROLE DE PRODUÇÃO", centerX, 17, { align: "center" });

      // Linha horizontal divisória escura
      doc.setDrawColor(32, 27, 18);
      doc.setLineWidth(0.38);
      doc.line(marginX, 20.5, pageW - marginX, 20.5);

      // Título oficial em Title Case
      doc.setFont("helvetica", "bold");
      doc.setFontSize(11.5);
      doc.setTextColor(32, 27, 18);
      doc.text("Extrato de Produção Individual", centerX, 25, { align: "center" });

      // Subtítulo de Referência
      doc.setFont("helvetica", "normal");
      doc.setFontSize(8);
      doc.setTextColor(74, 64, 48);
      doc.text(`REFERÊNCIA: ${mesLabel}`, centerX, 29, { align: "center" });

      // Rótulo da Via (Destaque em Vinho #A5433A)
      doc.setFont("helvetica", "bold");
      doc.setFontSize(8.5);
      doc.setTextColor(165, 67, 58);
      doc.text(viaLabel, centerX, 33, { align: "center" });

      // Linha de identificação do colaborador (com rótulos em negrito)
      desenharLinhaColaborador(doc, centerX, 37.5, g.colaborador, matExibida, ceiExibido);

      let startYTable1 = 40.5;

      if (demExibida) {
        doc.setFont("helvetica", "bold");
        doc.setFontSize(8);
        doc.setTextColor(165, 67, 58);
        doc.text(`FECHAMENTO DE RESCISÃO — DATA DE SAÍDA: ${demExibida}`, centerX, 41.5, { align: "center" });
        startYTable1 = 44.5;
      }

      // --- 2. TABELA 1: LANÇAMENTOS DIÁRIOS (GRID COMPLETO) ---
      const table1Body = new Array(linhasDiarias.length);
      for (let lIdx = 0; lIdx < linhasDiarias.length; lIdx++) {
        const d = linhasDiarias[lIdx];
        table1Body[lIdx] = [
          d.DATA_STR,
          d.FAZENDA || "—",
          d.TAREFA,
          getUnidadeTarefa(d.TAREFA, d.UNIDADE),
          fmtInt(d.PRODUCAO),
          d.TEM_REGRA ? fmtInt(d.COTA_DIA) : "—",
          fmtInt(d.EXCEDENTE_DIA),
          fmtBRL(d.VALOR_CACHO),
          fmtBRL(d.PREMIO_COTA_DIA),
        ];
      }

      autoTable(doc, {
        startY: startYTable1,
        margin: { left: marginX, right: marginX },
        head: [["Data", "Fazenda", "Tarefa", "Unidade", "Produção", "Cota dia", "Excedente", "Valor unitario", "Prêmio"]],
        body: table1Body,
        theme: "grid",
        tableLineColor: [201, 191, 168],
        tableLineWidth: 0.18,
        styles: {
          font: "helvetica",
          fontSize: 6.8,
          cellPadding: { top: 1.0, bottom: 1.0, left: 1.2, right: 1.2 },
          textColor: [32, 27, 18],
          lineColor: [221, 212, 190],
          lineWidth: 0.14,
        },
        headStyles: {
          fillColor: [237, 230, 216],
          textColor: [32, 27, 18],
          fontStyle: "bold",
          fontSize: 6.8,
          halign: "left",
          lineColor: [201, 191, 168],
          lineWidth: 0.2,
        },
        columnStyles: {
          0: { cellWidth: 15, halign: "left" },
          1: { cellWidth: 48, halign: "left" }, // Fazenda ampla com 48mm
          2: { cellWidth: 30, halign: "left" }, // Tarefa com 30mm
          3: { cellWidth: 14, halign: "left" },
          4: { cellWidth: 16, halign: "right" },
          5: { cellWidth: 16, halign: "right" },
          6: { cellWidth: 16, halign: "right" },
          7: { cellWidth: 19, halign: "right" },
          8: { cellWidth: 20, halign: "right" },
        },
      });

      // --- 3. TABELA 2: RESUMO DE PREMIAÇÃO ---
      const endTable1Y = doc.lastAutoTable.finalY || startYTable1 + 30;

      doc.setFont("helvetica", "bold");
      doc.setFontSize(8.5);
      doc.setTextColor(32, 27, 18);
      doc.text("RESUMO DE PREMIAÇÃO", centerX, endTable1Y + 5, { align: "center" });

      const table2Body = new Array(resumoTarefas.length);
      for (let tIdx = 0; tIdx < resumoTarefas.length; tIdx++) {
        const r = resumoTarefas[tIdx];
        table2Body[tIdx] = [
          `${r.tarefa}${r.municipio && r.municipio !== "—" ? ` (${r.municipio})` : ""}`,
          fmtInt(r.producaoTotal),
          fmtInt(r.excedenteTotal),
          fmtBRL(r.premioTotal),
        ];
      }

      autoTable(doc, {
        startY: endTable1Y + 6.5,
        margin: { left: marginX, right: marginX },
        head: [["Tarefa", "Produção", "Excedente", "Prêmio"]],
        body: table2Body,
        theme: "grid",
        tableLineColor: [201, 191, 168],
        tableLineWidth: 0.18,
        styles: {
          font: "helvetica",
          fontSize: 6.8,
          cellPadding: { top: 1.0, bottom: 1.0, left: 1.2, right: 1.2 },
          textColor: [32, 27, 18],
          lineColor: [221, 212, 190],
          lineWidth: 0.14,
        },
        headStyles: {
          fillColor: [237, 230, 216],
          textColor: [32, 27, 18],
          fontStyle: "bold",
          fontSize: 6.8,
          halign: "left",
          lineColor: [201, 191, 168],
          lineWidth: 0.2,
        },
        columnStyles: {
          0: { halign: "left" },
          1: { cellWidth: 28, halign: "right" },
          2: { cellWidth: 28, halign: "right" },
          3: { cellWidth: 32, halign: "right" },
        },
      });

      const endTable2Y = doc.lastAutoTable.finalY || endTable1Y + 20;

      // --- 4. TOTAL GERAL (ALINHADO À DIREITA) ---
      doc.setFont("helvetica", "bold");
      doc.setFontSize(9);
      doc.setTextColor(32, 27, 18);
      doc.text(`TOTAL GERAL: ${fmtBRL(totalGeral)}`, pageW - marginX, endTable2Y + 4.5, { align: "right" });

      // --- 5. LINHA DE ASSINATURA ---
      const signY = endTable2Y + 14;

      if (signY + 8 < 290) {
        doc.setDrawColor(32, 27, 18);
        doc.setLineWidth(0.28);
        doc.line(centerX - 35, signY, centerX + 35, signY);

        doc.setFont("helvetica", "normal");
        doc.setFontSize(7.5);
        doc.setTextColor(74, 64, 48);
        doc.text("Assinatura Colaborador", centerX, signY + 3.8, { align: "center" });
      } else {
        doc.addPage();
        doc.setDrawColor(32, 27, 18);
        doc.setLineWidth(0.28);
        doc.line(centerX - 35, 30, centerX + 35, 30);
        doc.setFont("helvetica", "normal");
        doc.setFontSize(7.5);
        doc.setTextColor(74, 64, 48);
        doc.text("Assinatura Colaborador", centerX, 33.8, { align: "center" });
      }
    }

    // Notifica o progresso a cada colaborador
    const current = idx + 1;
    const percent = Math.round((current / totalColabs) * 100);
    onProgress({ current, total: totalColabs, percent, status: `Gerando ${current} de ${totalColabs}...` });

    // --- OTIMIZAÇÃO 4: Yield suave a cada 2 colaboradores para manter 60 FPS na UI ---
    if (idx % 2 === 0 || idx === totalColabs - 1) {
      await new Promise((resolve) => setTimeout(resolve, 0));
    }
  }

  // Notifica transição para compactação final
  onProgress({ current: totalColabs, total: totalColabs, percent: 100, status: "Finalizando e salvando PDF..." });
  await new Promise((resolve) => setTimeout(resolve, 10));

  // --- OTIMIZAÇÃO 5: Download nativo via Blob direto (mais rápido e sem travar a thread) ---
  if (typeof window !== "undefined" && typeof document !== "undefined") {
    const blob = doc.output("blob");
    const blobUrl = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = blobUrl;
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    setTimeout(() => URL.revokeObjectURL(blobUrl), 10000);
  } else {
    doc.save(filename);
  }

  return true;
}
