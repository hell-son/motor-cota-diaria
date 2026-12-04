import React, { useState, useMemo, useCallback, useRef, useEffect } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import {
  AreaChart, Area, BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip,
  ResponsiveContainer,
} from "recharts";
import {
  UploadCloud, FileSpreadsheet, Calculator, Download, ChevronDown,
  ChevronRight, CheckCircle2, AlertTriangle, Filter, X, Sprout, Sparkles, RefreshCw,
  Pencil, RotateCcw,
} from "lucide-react";
import { gerarExtratosPDF } from "./pdfGenerator.js";

/* ============================================================
   ESTILO — "Ficha de Pesagem" (ledger de balança/campo)
   ============================================================ */
const STYLE = `
.pcd-app {
  --bg: #1B1611;
  --bg-panel: #221C15;
  --bg-panel-2: #2A2219;
  --bg-inset: #16120D;
  --border: #3C3225;
  --border-soft: #2E2619;
  --text: #EDE3D2;
  --text-dim: #A9977E;
  --text-faint: #6E6150;
  --accent: #C2531F;
  --accent-soft: #C2531F26;
  --green: #7C9A5E;
  --green-soft: #7C9A5E22;
  --amber: #D6A13B;
  --amber-soft: #D6A13B22;
  --red: #A5433A;
  --red-soft: #A5433A22;
  --font-display: 'Space Grotesk', system-ui, sans-serif;
  --font-body: 'Inter', system-ui, sans-serif;
  --font-mono: 'IBM Plex Mono', 'Courier New', monospace;

  background: var(--bg);
  color: var(--text);
  font-family: var(--font-body);
  min-height: 100%;
  padding: 28px 20px 60px;
  box-sizing: border-box;
  background-image:
    radial-gradient(circle at 15% 0%, #C2531F0d, transparent 45%),
    radial-gradient(circle at 85% 10%, #7C9A5E0a, transparent 40%);
}
.pcd-app * { box-sizing: border-box; }

.pcd-shell { max-width: 1180px; margin: 0 auto; }

/* ---- Header / Ticket stub ---- */
.pcd-header {
  border: 1px solid var(--border);
  background: var(--bg-panel);
  border-radius: 10px;
  padding: 20px 24px;
  position: relative;
  overflow: hidden;
  margin-bottom: 18px;
}
.pcd-header::before {
  content: "";
  position: absolute; inset: 0;
  background-image: repeating-linear-gradient(135deg, #ffffff05 0 2px, transparent 2px 14px);
  pointer-events: none;
}
.pcd-eyebrow {
  font-family: var(--font-mono);
  font-size: 11px;
  letter-spacing: 0.14em;
  color: var(--accent);
  display: flex; align-items: center; gap: 8px;
  margin-bottom: 6px;
}
.pcd-eyebrow .dash { flex: 0 0 24px; height: 1px; background: var(--accent); opacity: 0.5; }
.pcd-title {
  font-family: var(--font-display);
  font-size: 26px;
  font-weight: 600;
  letter-spacing: -0.01em;
  margin: 0 0 4px;
}
.pcd-subtitle { color: var(--text-dim); font-size: 13.5px; max-width: 640px; line-height: 1.5; margin: 0; }

/* ---- Panels ---- */
.pcd-panel {
  border: 1px solid var(--border);
  background: var(--bg-panel);
  border-radius: 10px;
  padding: 18px 20px;
  margin-bottom: 16px;
}
.pcd-panel-title {
  font-family: var(--font-display);
  font-size: 13px;
  font-weight: 600;
  text-transform: uppercase;
  letter-spacing: 0.06em;
  color: var(--text-dim);
  display: flex; align-items: center; gap: 8px;
  margin: 0 0 14px;
}

/* ---- Upload dropzones ---- */
.pcd-upload-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 14px; }
@media (max-width: 760px) { .pcd-upload-grid { grid-template-columns: 1fr; } }
.pcd-dropzone {
  border: 1.5px dashed var(--border);
  border-radius: 8px;
  padding: 18px;
  background: var(--bg-inset);
  cursor: pointer;
  transition: border-color .15s ease, background .15s ease;
  display: flex; gap: 12px; align-items: flex-start;
}
.pcd-dropzone:hover { border-color: var(--accent); background: var(--accent-soft); }
.pcd-dropzone.filled { border-style: solid; border-color: var(--green); }
.pcd-dropzone-icon {
  width: 34px; height: 34px; border-radius: 7px;
  background: var(--bg-panel-2); display: flex; align-items: center; justify-content: center;
  color: var(--accent); flex-shrink: 0;
}
.pcd-dropzone.filled .pcd-dropzone-icon { color: var(--green); }
.pcd-dropzone-label { font-weight: 600; font-size: 13.5px; margin-bottom: 2px; }
.pcd-dropzone-hint { font-size: 12px; color: var(--text-faint); line-height: 1.4; }
.pcd-dropzone-file { font-family: var(--font-mono); font-size: 11.5px; color: var(--green); margin-top: 4px; word-break: break-all; }

/* ---- Mapping ---- */
.pcd-map-toggle {
  display: flex; align-items: center; gap: 6px; cursor: pointer;
  font-size: 12px; color: var(--text-dim); margin-top: 14px; user-select: none;
}
.pcd-map-toggle:hover { color: var(--text); }
.pcd-map-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(200px,1fr)); gap: 10px; margin-top: 12px; }
.pcd-map-field { display: flex; flex-direction: column; gap: 4px; }
.pcd-map-field label { font-size: 11px; color: var(--text-faint); display: flex; align-items: center; gap: 5px; }
.pcd-map-field label .req { color: var(--accent); }
.pcd-select, select.pcd-select {
  background: var(--bg-inset); border: 1px solid var(--border); color: var(--text);
  border-radius: 6px; padding: 7px 8px; font-size: 12.5px; font-family: var(--font-mono);
  width: 100%;
}
.pcd-select:focus { outline: none; border-color: var(--accent); }

/* ---- Buttons ---- */
.pcd-btn {
  font-family: var(--font-body);
  font-weight: 600; font-size: 13px;
  border-radius: 7px; padding: 10px 18px;
  border: 1px solid var(--border);
  background: var(--bg-panel-2); color: var(--text);
  cursor: pointer; display: inline-flex; align-items: center; gap: 8px;
  transition: all .15s ease;
}
.pcd-btn:hover { border-color: var(--text-dim); }
.pcd-btn.primary { background: var(--accent); border-color: var(--accent); color: #fff; }
.pcd-btn.primary:hover { filter: brightness(1.08); }
.pcd-btn.primary:disabled { background: var(--bg-panel-2); border-color: var(--border); color: var(--text-faint); cursor: not-allowed; }
.pcd-btn.ghost { background: transparent; }
.pcd-btn.small { padding: 6px 12px; font-size: 12px; }
.pcd-actions-row { display: flex; align-items: center; gap: 10px; flex-wrap: wrap; margin-top: 16px; }

/* ---- Empty state ---- */
.pcd-empty {
  text-align: center; padding: 50px 20px; color: var(--text-faint);
}
.pcd-empty svg { opacity: 0.35; margin-bottom: 10px; }
.pcd-empty .t { font-family: var(--font-display); font-size: 16px; color: var(--text-dim); margin-bottom: 4px; }
.pcd-empty .s { font-size: 13px; max-width: 420px; margin: 0 auto; line-height: 1.5; }

/* ---- KPI strip ---- */
.pcd-kpi-strip { display: grid; grid-template-columns: repeat(4, 1fr); gap: 1px; background: var(--border); border: 1px solid var(--border); border-radius: 10px; overflow: hidden; margin-bottom: 16px; }
@media (max-width: 760px) { .pcd-kpi-strip { grid-template-columns: repeat(2, 1fr); } }
.pcd-kpi { background: var(--bg-panel); padding: 16px 18px; position: relative; }
.pcd-kpi-label { font-size: 10.5px; letter-spacing: 0.08em; text-transform: uppercase; color: var(--text-faint); margin-bottom: 8px; }
.pcd-kpi-value { font-family: var(--font-mono); font-size: 22px; font-weight: 600; color: var(--text); }
.pcd-kpi-value.accent { color: var(--accent); }
.pcd-kpi-value.green { color: var(--green); }
.pcd-kpi-sub { font-size: 11px; color: var(--text-faint); margin-top: 4px; }

/* ---- Filters ---- */
.pcd-filters { display: flex; align-items: center; gap: 10px; flex-wrap: wrap; }
.pcd-filters .spacer { flex: 1; }
.pcd-filter-field { display: flex; flex-direction: column; gap: 3px; }
.pcd-filter-field label { font-size: 10px; color: var(--text-faint); text-transform: uppercase; letter-spacing: .05em; }

/* ---- Charts ---- */
.pcd-charts-grid { display: grid; grid-template-columns: 1.3fr 1fr; gap: 14px; }
@media (max-width: 860px) { .pcd-charts-grid { grid-template-columns: 1fr; } }
.pcd-chart-box { height: 210px; }

/* ---- Table ---- */
.pcd-table-wrap { overflow-x: auto; border: 1px solid var(--border-soft); border-radius: 8px; }
table.pcd-table { width: 100%; border-collapse: collapse; font-size: 12.5px; }
table.pcd-table th {
  text-align: left; font-size: 10.5px; text-transform: uppercase; letter-spacing: 0.05em;
  color: var(--text-faint); background: var(--bg-inset); padding: 10px 12px;
  border-bottom: 1px solid var(--border-soft); cursor: pointer; white-space: nowrap;
  position: sticky; top: 0;
}
table.pcd-table th:hover { color: var(--text-dim); }
table.pcd-table td { padding: 9px 12px; border-bottom: 1px solid var(--border-soft); vertical-align: middle; }
table.pcd-table tr.row-main:hover { background: #ffffff05; cursor: pointer; }
.pcd-num { font-family: var(--font-mono); text-align: right; white-space: nowrap; }
.pcd-mono { font-family: var(--font-mono); }
.pcd-premio { color: var(--accent); font-weight: 600; }
.pcd-tag { display: inline-flex; align-items: center; gap: 4px; font-size: 10.5px; padding: 2px 7px; border-radius: 20px; font-family: var(--font-mono); }
.pcd-tag.ok { background: var(--green-soft); color: var(--green); }
.pcd-tag.low { background: var(--red-soft); color: var(--red); }

/* Gauge bar */
.pcd-gauge-wrap { display: flex; align-items: center; gap: 8px; }
.pcd-gauge { width: 60px; height: 6px; border-radius: 4px; background: var(--bg-inset); overflow: hidden; flex-shrink: 0; }
.pcd-gauge-fill { height: 100%; background: var(--green); }
.pcd-gauge-fill.partial { background: var(--amber); }

/* Detail (daily) sub-table */
.pcd-detail-row td { background: var(--bg-inset); padding: 0; }
.pcd-detail-inner { padding: 10px 16px 16px 40px; }
table.pcd-detail { width: 100%; border-collapse: collapse; font-size: 11.5px; }
table.pcd-detail th { text-align: left; color: var(--text-faint); font-weight: 500; padding: 5px 8px; border-bottom: 1px solid var(--border-soft); text-transform: uppercase; font-size: 10px; letter-spacing: .04em; }
table.pcd-detail td { padding: 5px 8px; border-bottom: 1px dashed var(--border-soft); }

.pcd-warn-box {
  display: flex; gap: 10px; align-items: flex-start;
  background: var(--amber-soft); border: 1px solid #D6A13B44; color: var(--amber);
  border-radius: 8px; padding: 12px 14px; font-size: 12.5px; margin-top: 12px; line-height: 1.5;
}
.pcd-warn-box svg { flex-shrink: 0; margin-top: 1px; }

.pcd-footer { text-align: center; color: var(--text-faint); font-size: 11px; margin-top: 30px; font-family: var(--font-mono); }
@keyframes pcdspin { to { transform: rotate(360deg); } }
.pcd-spin { animation: pcdspin 0.8s linear infinite; display: inline-block; }

/* ---- Painel de relatórios ---- */
.pcd-report-tabs { display: flex; gap: 8px; margin-bottom: 4px; }
.pcd-report-tab {
  font-family: var(--font-body); font-weight: 600; font-size: 12.5px;
  padding: 8px 14px; border-radius: 7px; border: 1px solid var(--border);
  background: var(--bg-panel-2); color: var(--text-dim); cursor: pointer;
}
.pcd-report-tab.active { background: var(--accent-soft); border-color: var(--accent); color: var(--accent); }
.pcd-report-config { display: grid; grid-template-columns: repeat(auto-fit, minmax(180px,1fr)); gap: 10px; margin: 14px 0; }
.pcd-report-config input.pcd-select { font-family: var(--font-body); }
.pcd-report-config .pcd-map-field label { text-transform: none; letter-spacing: 0; }

/* ---- Papel (fac-símile de impressão) ---- */
.pcd-paper-scroll { max-height: 640px; overflow-y: auto; border-radius: 8px; border: 1px solid var(--border-soft); background: var(--bg-inset); padding: 18px; }
.paper-page {
  background: #FBF9F3; color: #201B12; font-family: var(--font-body);
  width: 100%; max-width: 780px; margin: 0 auto 22px; padding: 0.2in;
  border-radius: 3px; box-shadow: 0 2px 14px #00000055;
  page-break-after: always;
}
.paper-page:last-child { margin-bottom: 0; }
.paper-badge { width: 36px; height: 36px; border-radius: 50%; background: #A5433A; color: #fff; display: flex; align-items: center; justify-content: center; font-family: var(--font-display); font-weight: 700; font-size: 13px; float: left; margin-right: 10px; }
.paper-badge-img { width: 38px; height: 38px; float: left; margin-right: 10px; background-size: contain; background-position: center; background-repeat: no-repeat; background-image: var(--paper-logo, none); }
.paper-headtext { overflow: hidden; text-align: center; }
.paper-empresa { font-weight: 700; font-size: 12px; letter-spacing: .02em; }
.paper-local, .paper-pcp { font-size: 10px; color: #4A4030; }
.paper-hr { border: none; border-top: 1.5px solid #201B12; margin: 6px 0 6px; clear: both; }
.paper-title { text-align: center; font-family: var(--font-display); font-weight: 700; font-size: 13px; margin: 3px 0 1px; text-transform: uppercase; letter-spacing: .02em; }
.paper-title-sm { font-weight: 700; font-size: 11px; margin: 8px 0 4px; text-transform: uppercase; text-align: center; letter-spacing: .03em; }
.paper-sub { text-align: center; font-size: 10px; color: #4A4030; margin-bottom: 1px; }
.paper-meta { font-size: 10px; color: #4A4030; margin: 2px 0 6px; line-height: 1.4; }
.paper-via { text-align: center; font-size: 10px; font-weight: 700; letter-spacing: .05em; color: #A5433A; margin: 3px 0; }
.paper-colab { text-align: center; font-size: 11px; font-weight: 600; margin-bottom: 6px; }
table.paper-table { width: 100%; border-collapse: collapse; font-size: 10.8px; margin-bottom: 4px; }
table.paper-table th { background: #EDE6D8; border: 1px solid #C9BFA8; padding: 2.5px 5px; text-align: left; font-size: 8px; text-transform: uppercase; }
table.paper-table td { border: 1px solid #DDD4BE; padding: 1.5px 5px; font-size: 8pt; line-height: 1.25; }
table.paper-table td.num, table.paper-table th.num { text-align: right; font-family: var(--font-mono); }
.paper-total { display: flex; justify-content: flex-end; gap: 22px; font-size: 11px; font-weight: 700; margin-top: 5px; font-family: var(--font-mono); }
.paper-table-sintese th { background: #A9D6B8; color: #1B1611; text-align: left; }
.paper-table-sintese th.num { text-align: right; }
.paper-table-sintese tr.sintese-total-row td { background: #A9D6B8; color: #1B1611; font-weight: 700; border-color: #7DBB93; }
.pcd-sintese-input {
  width: 92px; text-align: right; font-family: var(--font-mono); font-size: inherit;
  border: 1px solid #C9BFA8; border-radius: 3px; padding: 1px 5px; background: #fff; color: #1B1611;
}
.pcd-sintese-input:focus { outline: none; border-color: #A5433A; }
.paper-sign { margin-top: 18px; text-align: center; font-size: 10.5px; }
.paper-sign .line { border-top: 1px solid #201B12; width: 260px; margin: 0 auto 4px; }
.paper-footdate { text-align: center; font-size: 10px; color: #8A7F68; margin-top: 18px; }

@media print {
  body * { visibility: hidden; }
  #pcd-print-area, #pcd-print-area * { visibility: visible; }
  #pcd-print-area { position: absolute; left: 0; top: 0; width: 100%; }
  .paper-page { box-shadow: none; margin: 0; max-width: 100%; }
  .pcd-paper-scroll { max-height: none; overflow: visible; border: none; padding: 0; background: none; }
  .pcd-no-print { display: none !important; }
}
`;

/* ============================================================
   UTILITÁRIOS
   ============================================================ */
// Logo padrão (RT - Agrícola) embutida em base64, editável via upload no painel de relatórios
const LOGO_RT_DEFAULT = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAASwAAAEhCAYAAADF452rAAD1yklEQVR42uxdd5hURfY9t17oNJlhyEkBSYIIKmtCTBgxMhIMiAomzPm3u8ju6uqas6hgQAyggigKoiIGBAQRQUWQLGmGyR3fe1X390eH6Rl6hgbB2PV98wHN9Kv36lWduvfWuecSMi3TGmkaCA4rkffKlbkHynDnnzT7gBLYLXXHaWVCdDCA1qTprasEFUghCcoBmAECQAKAjjylRXTlbHGk2ioFb/CD17pJlHZU7vVOhH76gd3rxOhngwBDZYY80xpplBmCTEtuBgSsFdI8ZdWN7b+JbOtaY9k9DdKPrRSRljqjQAFNpFsjsAIUA4zon/WnVRy0AER/iQAhop8JglAE3ZZhR6FCaaKyiY3lxLQwx+39sbO79cr3z/rPBoM0x8lAWKZlACvTkicAQeAfM54qnFazoEtQOUeWCXuAX1mdWRftHREDHEYtOCneeeYQxX6h/tW57u8w12KYoOhnVDsTPUqDtOWafKF/lw3XJzbpC4YW9V71vxOuKWPwTj1kWgawMm03GzMTEfEf7cU/vOq9nBe+eaP7Ntse6OdQf4vVoRENXmgCYAXIGFDFgYcAMAHJj8r1ZhIBUElYRfVAjREDraT/JAKUqgU0XYtdh2E6FNRILPDAnNeNzdmjOx/7w4X9LqjOAFcGsDLtr+DyCR13zHui7azNi45bK/3nhNg5MihUrtI1QKpaS4oYqc2ZVJZUXc8v5b8Tf6/vLiZdLm511bfKNAE4CjmKKnXWPm9q5r01ps3RH191+PCNf7SNItMygJVp6VmB2jEzbz7w56rScwKwziqToc62SzOicSjG797Xojh4ERBy7Hwja00T1qcdYLR486LB//2mmEhm3nIGsDLtD94ECKdNv77318Ed55c5wbMdA+1t4pi7x3+sGZBwMwkQgEsBXoc2NhOet9uaTV+ePfjBrzIWVwawMu0PCVTA8W/f1nFlYMslQRkYUiG4vdRQe7LXmGv3uzYV6/1bI+gK0BRtbEtZ09pkt5z4yRn3fKsy4fkMYGXaH6NdMuuBgm8qVw7ealVetZ3kgdKIAZVCNEbEDa3+P8h0Za5rcsUsLk0BhqOtbQ/3i4cWHDDhpdP/vjkzGzKAlWm/Y/ev2+QR/atV4LbtsI+L6GT84vhUqkB68vTZYw8sBjbJX0+mRjBSnzTu6poEeCWjgM0vPZ6C+1ed++R0IsqQuTKAlWm/p3bg5NvyK5xNYyIUurJKRzMLewhUTElAkWTJxP9NMe6UiIGVoqSZxKndtzqAJwARs/aUqqVAEEf7jt/3L5mZDJAgaDZVtxLel3q42twzs/jujLWVAaxM+z20g167uFeFFby/WjjHVwhOcpn20KJKzAxKMNOhEUxoEGG7xga2uhVVulisE8zrpaQSh3gHC1VtMwccQEIpcum6qSvO0VjL1YiLdKGKwhp1qgI3F6zyBURz6dFdCgw4sUM+hb1zGBADPY0EmjviKzdy/rnmwgmzMrMlA1iZ9hs1ZqamL194saDgv8p0biVlUnyH9nxGaAxAExAOId9SlUrDqgj0uW7Qd50jvNqKWKsXj5leFndD4wx0bmSCRcns0d/tPb6PEQrt1yKYr3cogdNZY3GQRnyCKa2ikEvLDeqAlKoWwHbH9dyJuEowNMCj9LDbFn+/ou0Bj4wbMM7JzJ4MYGXar9gGPTcye4Xuv2ObLm8J6RDsJLHHU7lnu5oFMTfPF1FoTvoWS9E8xcbCJpZ4/6zNG9f+a9w8h/fhJDx3ymBzXXV25zLdOoFhHVlGOMYmuyBsCiS4Ynvi3sYZ+gQICTSzMLGrp+COj4dN2J6ZRRnAyrRf4YV1e+v/9t9Ss/rBamENkhqlj02cFNSOv3khYDIjxxYlBhmLcoQ5s8gsnH3sd/dvGDfutwlWjxo/3liU9XX7oAyc6JfWqRY5hwQMFIZE3OKq57smx792ZT0KgSaO8Xlns8PoL4r/+32G/JABrEzbR02AcNb0m/p+6N/4RJUhD42m0vBuvu7o72tE8NnMGvSf8lif2UTLe+Xprgd907fvaPv39Mxjp6wwPwo/2ns7gkP8yjqlnOyOtk6iFrfiShBpHjIQQJqGXEss7Z/f9ep3T/vXfJnhbGUAK9P2btNAOPXdvw/4vOLHRyoN50Ald/M0Le4tCkKBJGgOvhfsfqWXr/CN2cWP/PhHGIMR79zbaZV//ekbIuXDq0Wkt1/XiJmx+8eh0UMEn6WtPCW3+zVvnTFujszI2GQAK9P2EliRwBkzxg6cV7nioTJNdY1yq7gBSZeGzLPoq/ZG6OeWUnvJiRgvbbzylR//aIxwAuHC9x9sv7L8u/N+cCouCZjcSRJFU43SfpZaSZsCx1g5qPDA6yad/M/ZGdDKAFam/WKw0jD07X+ePrtyxf2luuwcXZNcN6C8q6YL5FiozCXXG930oqc+GPLw1/wnmLgnvHFDlxXBbaMrKDwkolNzxSo9zEpWthGEZo6xckDegddNHfTP2Q5nQCsDWJm2h26gwKB3x566pGL5oz/rcj+lGnuN9TSqGIBGEApwO1jYVSu4f/H5z84gIuvPNEbMTEe/ev2AH63NN1Zozkm2TiKRL0npBeJBBJ+j/3Bq015XvXnS3+dmYloZwMq03WwChHNm/vPYReXfPbXRUJ2jtIWG+EhJSp7xRSoIPlv5ffA8f3HTox+89+Qr1v+Zx+v2Tyc0nb5x3tVbOHRFla6aQqrddJkFfI6+bEBul5EzB437OgNZGcDKtN14KUfN+MchS6t+mOg3uAfHpWA4dhqWysVJOt4nneCxxOoO0v3vvthv6osXjwv/FcaNp7B2grhl4MLwxrtrDNkr/VPUGLBpAoWWseDwnI4jZpz5nx8zMzEDWJmWRjv6rWu7LglumRzQVG+oJMa32IXFEGOouyJi4d/M/Gs/G/bcwn0RSObBg7WVm7/1+ozmzWwOd1A11c2FkIVwyOtYwmSbhcYsyUVSy4YNhyuV7ioV2UWbUVW1vkyp6r5Lvw7uXLxib1imwMnv3N7jq7If76nW1KlhnbDLIUhQughkCDQNiff3s7LPX3DZhPLMbMwAVqY10o578aomS8WOtytMeQQ7EjtJCqeiMsTiNUIxsmyeVGC2/Mf685/csDfva/vg/lmVG0p6i4jWSwcOYeV0ZYda6g5n62AXBFyCCSRjEu2xwwHWAAWWQiFiCxF2dFSQRpugmSuF5iyWufpy0eagbzu8+OJetQIHP3Jx02W54X9t1MKjwxpRQrWC0LiFCoKhGG0c46E1I16/mTJKphnA+qu1tItUTJmitaqe/NiWLOMKVg25M7RTvqBGBLdkmcW+Ry4v3H/cuFPGVe+N+17aq1devlf1URHnTLJxtLBVO11SrjvmoioApLg2E4gan2QMQInaEjkRHZC6ViZ1XgcNn5JLvKOc0NL9l6yt2hv3/803s32nLH/5HxXKf1PIEBrS5WwRkAXhmI7v+vILX3o8M4MzgJVpKVrnSUOu2ybs+6rB+q5lVigmowJk23AK2T1uSo8b7u3bt+8vYqozM606uEcXt3LOU7Y43ZSqlwekkcNQzGAJMNWKVcWzYojTn23xb1PsJBM6AZLgaMqxdLGM3ZghC4qmdpgzbyV+oeQxz52rH7xhwm1bKDS2xGCd080M0ARMW/P3ZHPg4gtfnp+ZnRnAyrSk1vuFkUev0arfq9aVD5IbF69LrHgg2yHZgj1/Xz3i1Xv4F3CIeMoUbe2Dd/WhoHWRYalzshjNhGTYCuBkEUANILmz8ZfORKpT3CuRy0jR6l5OtM6qYRAkgICG7bag6dLtmrT//Q8vpAED9lhhgZnpwJcu/EeJ8I8t1UikC1qaJlAQEUtaelqfsaz4oYyeVgawMg0Ajn3n+lYrKza9sVWT/RI5vI0RQ2OWiSnZbifd41Zd+Mrde1x8QdPw07G9e2hb/KN0m8/zEYqUBFgpsCKQ4GjFeQYgayWKEzZWLPdacHqAlTjMRFwrkMCCQKQARQkCv4ilEQU1rrAN4w3VLOfZ/T6cv3hPn3Ps3Ln6lI3P/WetHrw5QiR2eXoYEzLUhUBzy/XCPy68ftRo6mtnZmsGsP7q8S1tvxeLH9pmyjEhTnPVawS3w3ZbkfXvH43T76bi4t0PDBNh6/DhRaHvl11kWPZob5D3J2IoyXFMqlOkphZx6hp5uwhfNfoYlDwLOcU1CRAczfsLuLBZZrlejHRqM+GAV2au3ZOxfn7uXPddG5+7b4MWuNIWJBKnh41YsQSCKTncXi+8atWwZydm+FkZwPpLty6TLj1rsyx7ocaknAaD7PFCC7H/NxVkV5H30De9Jv4f9dgD5joJbDjukCNR6v8/PeSc6HVYKGbsUR7xrzRJhSBInRAiWmwXGv9Z/MW37+5JLcJR40flvmyUTghmaefAko2vgDiCCkIzW1t1fE63syafOe77zKz97ZrIDMFv106bMbZtpVNxc8CknIaBguv8oQlCM+V59YVu19y1J2C17qL+7vVHHnSVtqny5eyQc5LbYiHBUCCw9ju1QgE4saPIbEf1dVdGJvTt1/eOVSedlLO713pm9DNVXXM6/N0X0ZZCFzHXexdNAmXC6fxJYM0t761a5crM3Axg/RVdQX1jzYaryjTVT9Up+LAzVgGIEpsEwWPp84/ydRrbu3fvyt3tc32fPi3UN9sfNEv8D/hsbqekip74qWjgOxGj+j02BbBiWBJwh9DEVeEfq2/f8NSPpx653+5eaum5D6483NPxOq+tr4XWuNscfxGOACpk8Kw7v32yOOOWZADrL9eOeeuG4zepwAhHi/ETVMPeIACQRnA52urD8g+46dVzx+12DGfdmcd3ZRl+1hvmK1wWXLaKUhRA0UI2rPasyg4B0AEYRHARwSSCKaJ/j/9bB0FDvZjV7oA7AQyOFuwRDEUMV4Q1r5+H6T9XTFwz5PSeu4l9mDv4nk8P0pv8W7dVKC69k2JXqVNuLKgjZ1lwy80D3/v3/pkZnAGsv0z777uT81cFt15VoauiXcbZCYBG8DgcOZC9938y6K4vdwtXiLD5rNMOxoZtz7hD8lQzrKBiZE/iqLtDMsqnotipZDyUlcBQQWCNwCJ6cqcLgmEIkCEQ8VA45KINAR1LAhp9XGnQuzs8YnqlgXdqCLP9LvoiaOC7kEnbIm4hhSGg6wRNI4hYyTCOFUJV0TuoY1yq2H0KBmADpKL3DGLotoIvqPqLH9c/s+WiM/vszrA4LHF/u/Nf70A5EzUZQ0NO+omPfX0sE3b3reVrRzJzZu38Bi1j3f7aOwQJHPf6mNGfhTc+HNbJDdUY5yr6gQ6gA2U/d1eLEdcXDxjg3x2w2nTmaf3sDesf89ZE+uo2J6S0mFOvx1QzhIhAgkACCBFCER1rhU5LmfSFUnd+dNw5JXTwYWXlQLUeiYRqfvyRAcBVVGQUdmye5Q7LXPvbpfkorW6uC607YB+iBeSBGnM7N4QJCSihYgILBJJcp44qGhgajlEfHAiEco3F1LHd6PZT3v16d97HBVNubTs9uOaVGjeOqE2WboAJywRoQFNb29TWbDZ0yZDHv8jM6Axg/alb/1ljOy7Z8cP0gOZ053SSfwUh26IVFxb2OeeJU+9YtTuvdmPxqYfI1euf9vidg3VbplWjNPn/CYAuCCGN4Ljop5Ap3hOG8YHWqvnX63r2Kx3w7387ULtJVtU0rDj7bNMbCLSQ1dt7a9WhE3SpTjbD3MGtAVIy2OGEdScacRMpVpSCQVCmQMCnL3A6Fl3SeerH38fihLtMiSIAA6Zee/JXkc3P1xA3iyI5N7pcNEFoHtZfvfTA4ZeO6zsomJnVGcD6UzZmFp0mXfjvtVrgjrSkiQXB5VDgaHfbyz8c/PDLvBtBpq1nndAjtGbLBF9AHaqxhFKASKMatAKgAdCJYBmEiMBXoWx6UeW0nH7AvHmbIfduLjDpGlb97fA2HNxxmi+kLjQc7ueSgBMDLaoXy0uMpYiVIGSAmEAAbJdA2EuzRdv8ke1mzN+yG+9F6zX5knErUHmHEqCE1ZsSJaN/9UpRc5BZNGT+kCffy8zsTAzrT9mGT7+9d7XyX8B1grzU4LbhZqApG2/d0XfQG7sDVhuOO3I/a+2mJ3xBeaimJFgyBHF9hkRiBnBSvIYEAYZA0MAqv0lXbc6hkzstXvnEAR9/vNfBCgDYkej02WebOi/54amygzqeUu3RL642xRJpimiMK3lrTapoRiomD4YowjIxDEvCDPBAa33FXaX33pudvudM8rjc/Z4qcMRCjXblKEcjfGGTszdEykZPWTE3KzOzMxbWn8+6WsWuDl8Ne2IzRS6xG9vBgahLQoSWFq3v5G51+rwhj65It58V/foVZFeVj89xcK6yGDL2lhtKnWFBiQwgFoSgS9RYbmOCK5/ub/vxst8kf27Fif0K3KU1VxpheZWb0VyPyKjRo8Vc1thhQcp4mwAihpBWk+x/tfviq7uJKO0cxF4vjTpznSp9odqk3AatrKS+NIlIB1FwwdrhE6eqjKxyxsL6M7XuCy4dsJWtYrvRDbxW5tgl4bTQ8x79dDfAai6z7g77x7giOJstTkpvaSQOxAwCw9Y11LjFt3aWdlGnr5fd8FuBFQD0+GBBecel3/1HZnnOC3qMzyOGACEmxCcbtkgZBKUI7ghrZnn1DRuOPviM3en3m26jZrbUvNMMol3v7QxIQ7gqnZrLJkybmJeZ4RnA+tO0sTNmeNdS9VW2SdnRaHIDqBXjGhgA8hxzUeec1pN2Z99u36/3iZ6IdY1LQUgkWSNIHboiRF1AyyUQyjVmyv2bD+v41Yppv1TSZW+1/b5a+il1bH5hOEt/NWzGqlALJPhjO0EJMUgDpMbwRigXOwJj1590ZLd0HQnq29cuQpMn3bZWmiCNcr3NJLkpRrVmH/lI6IuTMwspA1h/mjYt+ObJjpAnqLg2e4MQErWICi0EivSsh14dNG5Hun2sO++M9ro/NNYrUSCJE5CY4FM1gI9BA07Yo0/UOrUf1emdud/93sau/dQ565yi/Gttl3g2rAlbMFCf6FlLfYjyNYgJNjF8Fg7E1rJ/rBo+LO0UnnnnP7K4pfBOcMk0MtGZYRnC84Ndefl/Fr7VJDPTM4D1x7eu3nskZ7Xtv9IxhAtKoVaeM0VTgIcJeWS+eXXXy99O2xUcO1aX368a443woba1MziJWJesIUrSJEAQISxExMoynuRO3W5o99qMLb/XMew86/PS3C6tbg17tWdDGtmkdj6C4JjFwzLK2ifJEA7DDMhztB9WXACR3lQnIu6T1+rpIqX/IOpYWQ1YaQ5DafKI99bNPk/LLKcMYP2RGwF4oWzRqRFS/eGkccKmAWRzaUDkPDJ6N5RD237y9jGuiLoETmxZqVTuUtQCIS1qgYRcJMO5xtOyS5t/7D91alVdw4F/d4cxBVM/rAofkPOPSJb2WkSPxrSi1iPFSKSU7FUncMbDZOjB8I2r+/Tpnm5fr55214Zsck/wORxlwCcfT9Z/w8xwNKEttyuuG/Di1W0zsz4DWH/YdvWkMTk7ZHCMMoSWziGSV9PQRLgnb7rgmbTZ2mtuHZWrl0TuyLaRq2LWG6ewBqJSxgySBMsQCGVpL6JJ87GdJ8+qTmVl/B7Hs8fUBeVGp+a3W17tA+kSMRCO0jWoAQ/OIYUsiQ66XXPr3P799XT6YQAhI39yrqTlQhMNW8UxtUGWClW67PSZKL0ss6AygPWHba/J7WdGDOoHJw02uEYQNrZkRbQndgctxHufjHQreYzipEy8+ouXY9YbEaADES/e87Roeuv+H35Y9Ucb07ZTP94sOrW5IWDgOxGXV6aGTVxWBLCCGUBxO3/5qen2s37Yo9vdUnsqS8UGs9GDw/hfIpf1evGCrpmZnwGsP1wb9NzIbIf4Kif1GfnOL4IEch1zwveXvfxTun18f+QhnYWNa10RkBSxhSNSLK7omoXGhIBG6/w57ptbvTtvxx91bNu9Ofs7ctEtloFqYgIladzXB2riqF6811EuLRS5ZV3/XnnpWlmHegpftx1eBp0azhDg2EGKVIi4RLMShMeIDL0xA1h/tPatGTpLCqcvnAay9+KB3FjxU3dIriwM6ePTvf6UwYM1oyZ4vQnRTjJHVQxU9E+KXVslOTICBJvYsbPxnx6ff/OHV83ssOSH90JZ5v1SA5MWRatUXiHF8jUlM3SH+jl++/x0+3hl+FMVHmiPUD0aBZKVWQm1m4RUsOEMO+LViw7PrIAMYP1h2hnTrs0DW1cFtHixA254dwZBtxV31ryPfXvFS2mTNQ/9+cf+ZkQO1SUn6lXEFxPHIlmCaqkNugCCOr0pC+XkX2MMfo3AfaTXfg9HTJqtM0FpYBIpXLa4sjQDhg2hWeqKkoF9WqTbx5lW+zfdjvgUpl637E+qp1MMvyFyN0vrzoueH+vOrIQMYP0h2kJ/xXkBUgdLrrcb7xT/iObt+RQtPql5v9fTjV19c/75PuV3rvcq5FKK0l7xS0uKRrV0EGp03hppkfvfzrN+ivwaY/BrBO67TpxRY7dpemfA5BIjblIitSUUZfUruILoFii3L0q3j+cvva/GNPMfEg4H6+wADbQgFDZzuP+HYu3gzErIANbvvnWbclNz5uDoCp302tIrDURsBSAcdtrA9/R9J1xTlm4fWZtWDTLC6ng4Cko2HF8RzBAAQiZx2GM8csAnXy37s433fh9+sdDyiMcjQqRWhYlZQ3EhQDcYZDkXbT2jf/t0Y1mV542fWRThaQnC6k4s+GQri+BobAZE+Joer9zeLLMiMoD1u20Egscuv8gP2dtJ7O4NmVgMaIQcGwvPaXvkDJlm8uyWMRc3FZXBKzyOcoM55QlZIrzCAGkCEQ99hqLc58F/wgRdZgSzfc+FdfqCNJFkYtZ63QRAi1taSsEVkl2C2/0jQWmm7BDZ3bwtHs0K8/bodxoTFmNIBsLk9DVpx2hBmQB8BrB+p+2ISaO6rbErRwfMpCKoDQZrCUZE2S217Gf/M+DyHWmuHISXfT9UD9r9SGOwImiSU7uEgiB0QshAtSzMe7jjnAUlf1qr9vOvt6J13uNBDUESgBJxVv/OFCpWgOkw9Org+RuHDjow3T4+GvzY4jxhTq5VN2wkHxRAWCOstMtHHzDl6t6ZlZEBrN/hRs+0Xg9fWmmiA1QDFXCS5zgRcpQ+/8Z2R72XrnW18vjjO/D2qhEeBwbLaEGGhkpziVhAP+LRZmgXDHwff2b5E2ao445+X2ZpHwuI2Ilpw7EmBmA6soOzfstIZk6LTEpEqpOn7cRm0viJKCmS31BTDEvnlnao4orFixcbmRWSAazfVRvw9k2HlsrAYAg0EmSvBSuXo8JdXXkTLj360tJ0AdEoKx1iKu4pFENRlH+U+jCOICBQbYhNslnekx0uHhf+s4///rf/r0oV5EwMuLhGR8y6SgHmJABFgCkBURUYvGXEeYel28fnxQ9818ooHG9KOA3mJiZSeQgOgJ85dNbtG6ccn1khGcD63bQZi2d41wZKLreEag3ZyK4bt7I0QiHr885qd8LMdJVE1596QhcRsYZ7JTRFDFIckx9P5RIyIjqzKvC+vHTWF4v+IiYusoad9aF0mR+wFgNz1cA7iHE9PRHZylq1dtTmsWO96XRhs8QVbY+Y1BzGp9RoabAYY1UxLIMLv6vecP3QGfcXZlZKBrB+80YAHt88/9jNTmBQNMbeSJ5I7E/N4mAzV9OJNx1eXJ6mdSVQUXaeGXG6Jhd9YJFUL0Ekh8cIEUOsoE7tXtqTcu5/1Nb0sttquFX+80EdFZqgRFnB+CvhuGKpZLBiGA5DL6s63fnsw+PS7WPU34Ztb27kP6tbMtjgaWHSFFBglGjO0T8EfhqcYcBnAOs3b9fPHV/4bc2G66RJBWg0ZTBqXhlCwEOej0YX9JqdblTpp3NP6ko14WKPFEKhNnwiEqVlCIoo6gYRISxgqZysiR1emr7yL/UymOE/5dh5Ebf5Loiga7GK1hwdG44x4ikRZmJ4HZGvyqsu2zh2bEFaXQAYlnPEe/lm7sw6YvgN7VEMODpc6+3yS/7x/oPtMysmA1i/oXVF+Gj74nMqED46Vr6lkRJR0dF2WaK8uTSfGX3C6Kr01iBr2vaS4VqEuygRLdUl6lO7Ym4ICYANQjjHNR8HdHgttU/05249rh7nD3s9z1Xq+N5hVEtBEFr0XQkFQOfEkCkAQiroYes4+fncM6FpafVx7SkXVB/v3v/xHElbIHbxzqPICD/ZvadXfj8iU4A1A1i/WTt/xn/brrYqL43owqitUNoIvClGoe57a/XfJs5Jt48N553Uy6gIDctWTKSihTzjro6KlZlHrDKyxkBIIMgdWj3X4aU3tv1V38t319/8RUnb3NPKOhWeWV1g3lHj0pY5RpSoy07txCcADgBfBF5UlI9ed+5paVtAk3P/Pr8p+15O5Bk2JvJHgKMLscWqvOTgN64/OOMYZgDrN/A+mH7wfz/cIrs31K7r/UEAHkdsPCSn9dPUmdJKj5kydrBplW0bBpMLg4aqCLup2nYL1l0CLhBcRDCYogRsirqGVq57XsHRh838U5JE02zFxcWy35xF67rO+XJupyXf/Vcc3ufcQI7xFiAguLYafcxbhATDVWkfwmvXpa9MOoCc7rltJ3qUvqo2lsUNWlhQjEqDW28LlVyhmM3MCtpTrybT9qgd/cqY3t8522eUG07rOhWcuW78Iv53nQmdOPe/358/8f/SzbNbPGqU4dm2vAcFK1yOhO1yhKYk+fQQinRHdYfOPfUa1cUgtM9m4ao0EPZ3Khp2wIxPp2XeUN22fvjAFli2YVpeUB3m1DvJZRB0AVR7xHp5QNsz95v2wbJ0F0+PV0dcu9Kpvs/WYDQIWFxr0hk2VfU2mhUvHvrUByrzWna76Zkh2APravFio+kP94+pMGTrncrNUz3gAkC6gDeMlT4Hz+1OUnDfZ56xASxNbbERoBifnXpkfpG/qk+wQh4T8mkeO8f1QeYN7Zyi3H7y7K2r+3T9bziCqaaEkQwWRIBDgC/C7as2bL2cma8lImuX8wDA8MJTXnji5zcGbdGdY2VCGiLF3cTKWDsmcjdGdlzz1g+ff3lm1yNrMq8qY2Ht8wHr9Mqlx66VZW85eqzgZkOzOTa6bgnZlr23rLpo8oO/7jL9E8cyiPCPf/5T//D7L1qSph/ql3ZLW7LbY8GdTcabc9+ZvVMFoBVX9s/K/XTbwpwa1a2+YD7HCnMETKripp5z233+zYdpbyyTLhu0TpW9Xm6wu3FPPOaHSjjdXc1H/lD85KSMlZWJYe3T9sX8+Z4yp+Jqx9RyIbELsIoeq7dhc17XnI4Td3dBMjONBcRYQDAz6bq+6y3/zzxZhcC9z92bffT5J59w8JnH/Xvask8XVkSc+RWB8GtK0SMuyfcKQV7lDm9I9f3vn7gqpEks2ykhOcZhY8HIsTgX5eGb1owanJvufV3QpMdsk93viJRyr/GdJGZmMQMm6Ssj22857qWxRZkVlbGw9im695x8yeDlquxlqQkzoVnSgKkjiJAvEWgu8od+N3zCO2m5m8x0zd13dP36m28PkeQcHXbsQsFMXt2sMUj/qToSXFjUpKCkvatozfinx1eovwB1gYhwy4N3t/9q6cLTyqurBzvMh5MQumRAxIpuuIjW+3T9zs+6HTYJ48apBgaXtnQ9YEJOGBeHk0yhxAGfQFwjXgZy3Fe0X7ri2XQPL3q+cu1hJZGf3y5zqWY272IjI0BoQuVHjNsrLnz9f5ky9xnA2iftxCnXF3wa2fxRWJcHJTPOG5qcpqahwNantgrlDF8y+pldlu06YNDh2S1yCm8ur665VBK1AAEUO85i5sSPSVSlmL/Kzsr+xrCsmcPOPnvF6OGjd/wZx/zJN58smjzlnaGBUOQSB3wgE0Exx074CCYYhhBf+HJybpr34rQFjV1r8eLxRvOLHpiZE8AJFnNCPKO+m6GD4Pfgu1DTnJM7fbZ4U7r32nHC8Ls3uUK3RwRHOSeNhSs1AW9ErTvC0+q4OcWPr8usroxLuNfbwvDWiyLpgFVsZHMtVZ6tFzyQDlgBQJtWrY5m4kFZWd4aDfgZUpVCyShQJbmKDpDLmnZ8ZcB/U7llzXjurTfeOOPy4deddvVFXf4sxMSxU6aYx116zhnPTZ72enUw9KBNODDK8o+BFaJgZRLNcHvcF+4KrAAg9+aHO2uKD7bBdcQz6sOKwwyPpO5GwD96d+7ZIz1PFjj4Kcrs5YZtAgbgMIIu0eGrUOnlGashY2Ht9dZ/0vDWS1ToU39CPqaRCDcTNJ2QFRb31Ix44/Z0Tf57xt+Ta+TnZm0u3SE+/eITI0/zFVSHw6c4ln1ORHJ3FhTNhiOqGycDQEpBCLHGY5pv5eRmv/LBs1OW/V7rC+6qnX3dFfv9vHndNaFw+GJFIoepFmDiVpGbBHSoWdKdfcnSNKtWrzu804js7fQ8ORz15ht5hYIEQi4utZroJ3aY//036d677/nB1wQ86hFIVZfiUh+wor4ufArlvUXBiZ8Pf25JZpX9SoDFzPRHXRzptlYTz/5XuVv7R4hlDCw4LhSe2twPq3VHcdGxsy8ev/6X9n3M+aedU1ntf9oiKqREQi9BMMdPyxOxHoChg9Z5XOaLec2aTJj12OSf/yhjrGka/nb+KSf5y/132gKHRXUnOF6rIzmoBZ2wJpt54Pzpc9eke/11/Q9rr+2ofD83yF1sxVAUzRBIOacFoEFDebb2cmW/I0bGKCa73tjmPpS3/OcFc8oNp28UtKjhOCczNF2DO2K8cYrnrCFTi4tlBpJ+BZfwzw5WR04a000jNTJMMqk6TYqJmFS5xiM8T37wC8GKQLh87I09AmHrEotRkLReQTE3USTtPCom3WsDHfyh8D9Lt5ROHnDB2ac0KIXyO2p9TjvNe9Sw0/+vosr/kqXRYQoEiZ0zXqIKouzkeX3/3h2wAoAO8xaut1zaQxENkuKvTzS0jRMcYmiWOiN/zfKB6fbx2YDrKwsp637DUlbjPJOoIq2UCh5YJ6+03x+QgaNMDOuXx1LGjhU/qx037zBFK46fCiYnOXNdiRHSNORZ4pvDc9tN+qUofvqVQ49euvL7iUHLPhlEIhkQ64iXxl9m/B6YoYQQYcc5uryy4oV+xaf8Z9DIIS1/r2N8xlUjDtSM0AullZXjGNQ0LkdBSYs9rrHAgqArLDn/6NOm7klfO7pmvRY06CONCKQ1kP7JUdtOKAWv5Gwqr7lhw5FH5qdzfQXg/pwz3smR9C5pDRUgqWtllZvwVTiB68bOzZQGy8SwfmE76KVLTljDVW/WGDI7dS0JqjOSBkSkjcodve6CCS/+EsA6rPikU2zLesJibq9Qd6NO56Ula2MRM1xEC7Jyc55AljF93pNT/b8Ly/WKYfmypmKYDNrXhZTq6HD9u699Xo5x2kCEguzcKz9/6a2n9rTfVSccdWLWuu1T3Aq5UmfASmEsx5LMhRAIGZBOvueaDl9+82S6fZzw8qij58nSGZZBuY1SI2Lubr6D0AFGkxELhj03JbPqMoC1R+36KQ94ZoYXv7ZGjwyS4AaL3yRGUtfQNETvlgx8dAi1aBHY034POeu4kxzgBVtxMxWb7IRGCrU0dFsxsIozrDVwxCBabmSbNy2YNGvebzm2N9z/f20++2rJxEgocqwjSESpChR7Rk65LxATNAI8una/7RJfe7N8VblMJS7Du276E5PKkSZ1lldMMTdceOdTeZXOSIsYJFMAloiCPRMgFKEyR1uGni0H7T/pw41p9cFsFL449Kkyr3MJbNnw6oudImiC0NIx553WoddZTx11e0Vm9WVcwt1un0dWnL4DkeNVsiW1cwAv+iMEtIisbu8uevyXgNWJ55/Vy1FqvK24GSuuEzLb/d2IYy5PlL9lM7lsEn3tgP3gwFFntfgtx3bJN8svsiLW8ZYgwQmw4lrhA6r9QdJnCoygI2+SYfmKVVY9c0dZ5RubS7fdefjIc/pQmnBOPYotzvY9VmNio8GU0muLa+WzYihiGEHZU9tQfXHaag5E9gGU87Q3jO3QqGH/MdYkA35EDv9664YhmZWXAazdbrfNeazJeg5dWWPAy4oblg6JbZGCgBZkTl903hVz97TP/v37u0sDlfdLobXlWEE9StjBFF3UVHu0z7synePhNsSJ3AxHStgSB+/Y4X948K2jcn+Lsf3bmcedVllTc72dDKqxG2Vwkpcde+baCBZUzDXUpAxJ5ufA6sKKau2m+RPfXMy7wRhv/8miZWG3/nSIIEnVPUsBxaoOSY7q80lGls1EO6pHrD6i98Hp9vHFheOXtID3ea9T/+VwXf8m9rICGhk/hyuuPXTK1R0yKzADWLs1KJ9WrBlWQZEj7F2tAQYgCO4IStu4i8YT9bD2tF+jU85BbrfZym3QBpdBJWSISk2gQgcqdMWVulI1hoJfcCyLkaL0hnRbnAJhQyEiZfHatevvv3Ls2KxfM/4w9KqRf/OzesgiKogy91P9XhyeGJwEzQSCIQguovkuTZyy9M2PLvvqrbmf/jRrVmS374WI847o96KVpS8WsVNUpmjPdSoRccLFgzuC9mYwcvmKsWPNdPsY0uqI50ybVkCIWoH5BqrfWmCU6HbnTU71iIz+ewaw0rd03vq//Zda20c5GulR6eNGdLsFwaPATbXs1+4uPDvtCjUf3j6k2ec3j8xO/iy/lftrs0XB0bltsg7l3KzeXrdxoM+gAzXWeuTqZrfc7KyBLh0vk4Ygxcp87Y5QX7wCmYjJA0ci9qWLvl/437Hjx3t/jXG95l9/P2D19p8flEQdo5VlqAEieG1gkChuWRIM4ohL1x9v2qrgzIVvfvTJL72fpk8+v0Xm+Z4LGhQRMTJu9LY45b5kkILwW2dnL/z4mHT7uOf4K9Z0NLOfc9lSRk3dBiKRsY3HFkQBGRp62vTbumVWYgawdtmYWWyKbBsRoXCPWnp1w7rdRIRsqa08peiQpwYMGOCk08fW++7zNfu57Bxes6pp8udTx0215j346o45D0wrWTpxxpZFk2f9vGDqx5u/eefjLb68nHx/JHxRUKJYMrKZOVZ4Ir2dONmNjLIzou5VKBK58oOPpt855pFHXPtyXK8ce1Pzz75dcF/AcfqpJPeLdrLBKM7drzVviGASNrZu0fzar16fdd2sx6aW7qWXjSZ/6/tmxKV/KOPpNCK1zDUToCTDK9FEbqsYteORR3LS6UKywmFN+0zNZ2OBiFtZKTuIEZGlgp9kp5XBrSPSLfKaAay/cDvj7X/02mFVDlPxiZvQ0k2JVjBt5bQ2CiY+M3DMD+n24f989pGuDduHm1XVu5yQo++4vlX/oaffurVsxzu2VKMVUUGchyWYU9YlbDCmFYeE+JokBhOJYDhy7cJ5717Tv3//fbJAHpgyxbNoxTd3RKQ6nWL8qnhaDCfAiep6YbEKQBqrgJvVG/kFuefNeur18bSXy5bl3fNUBed6nw64UBbVmeEG6+AyAeQARjByYvXs905CmpvFkyeO2dLaaDLRcDgC0UiFnVj2hBJAqaw+b9i7dx6cWZEZwGrMujJ+qtkwwq+r/XaqgkP1TJUoTwC5Sl9yWH7P12WaMi9bZ7/kM7aVXGSWRHrnSF+DwdXn5z7vHnDhOUMXrvjmrRJ/9T020X4StcH/VEH3tALxScjFsZ3dEjAjtnUbWucMYea9GjwhAmbNnloccpyRkuMV5AmqsRhNDMyIgCyP56tjjzh4xLznpi3YV1I67gsu/ZhyfW9LgxOxrFQmKiuCIobHoWyxZcvILc891zRd6/bgrI4zmihjvpFswaVExug7rtK47aKa9SM4o/+eAayG2pGvXX3EFgSKndiEpYZWUyz24rLYaubKn/j0SVdvSnf1hh588Xi9KnJybpg9ZkXVsG/uu8+XEtg2+n2RcKiraei5zKpKRJOb6zCnkzFUNWAMMkWVTuI/ya5hdEOPxsIsoRVUBcPjzrpm5NF7c0zPHnNJz5KyHX9nIXyNVZaJs0Mo7oIjmicZtqz2y1ZvvumCv1/7fyPGXnvDlf8b23xvv/dWo0cHuUXRs5ZLW6+JKAO+/m0yAGixuJpiGGHrmOCECedQmlbWM4Nu2tHaaPKsz4I/YWU1krmjiLBN+s+9+L27+2fC7xnA2qk9PndK1lprx9VBA83jVXBSpWzE4w0CBMMRX/RQWW+le5y++emnC7GtZJTH4jwAcIedc7JnT7lwbApJmDsuGlP2xeszx/U75PAT2+TmnZLn9f5dk/JVg3kTBNW1llAbv1axz5MBqsGdP8FvirppFsv9ft608a4zrr2o/d4Y0/vuu8+3sWTTWIuoo6oHSvV/6t5X7EMFhJnbby3bcefXy5fd+eOPqw/OyzX2yfr96q2RX9k+z5SIRizkzi+fBCBUlM+mAHhsdpmV5ZeuG35a2hSEe3te+U6u8L6nxSgrjeyKsTL3aDq7ZtXlj82dkpVZoRnAqmOpPLPtwxNLNftkS6HhYr5xcpMgeC3UtNOynnh1+IM70u0l9PrLp2kRawAYcBhwSfhcm6vHDTnykDGLx483drY6SD5627iNH7z89vzPX3/vrlyv+z5dcLkAgynmVhEAIUAkalErjdqeqZBLAQgzH1FeWn7z3gj4Tvv646HBiDMoas1xWjT9OmdoWjTXzi3o84KcrPPPPL7/FXeP/vvWfTEHiqlYunOzn4+Y4kdKRfRUUboDMYFEFFCMiOotV20eijTd6AE9evg7e1qO9zkorVPmvoFv24pRatcMfLn0oxMyqzQDWIl215zHmqyNVFzh6OSNWlfUKLVcMFCoeWc8e8zo99LtY9XwM1tr20svz7LYo+KXlwxfhJt6d9TcljNtUqddxNdEVlb2wVm+rM25Hu8HeR7XR9ku/ZMm2b4vNEMsc1itgK3WC2ZJukC8WCE1ilNxdIu6IMQMRwDlAf9Fh55x/HlEe27MnH3jyHY14cgtkqCDowCb6nyA0QARlgBDqvW5Ls+1Bx3U99zPJ818/dZLb92nVWZazfl0pTL154MaKaJUQMpgwdFYFgMuB0ILBEasP+OMrun28d92gz/zCt90UtywgmDtS4c0yPdduHz0bZ89mZ9ZqZlcQmggtH3l/JHrnZpnWCetjsBU/W2fAWgCTSxs72O2O/uDoQ/OT68TDWt7drvFHbTucdkquhpibocggDVS5dliTOdvVj7ZCGARAFfS3dEHy5bRib164ZJbLhErlm+hdq0Ki8oR7FNWXtmHGWfZzO0ZpINSaEo1MiWICCbLH1sUNTt11jOvr9mTce079MQHQ5a63pGqIaZAg7ORQXAB3zXLbzJ6zoQpX/ya82HDkEEt5ffrpuUEIoeyjLrLggCWtFOOI2mA0gSqctz377/4m1uJKK1TgYFvXnfwwsDP71Ya3AKSk6gzqeKlDJeE3U3Pv2TZ0Ocn/dX13//ygHXH+w+2GL/9s5nlburNTr3YQn3wYsCtEdo5nqdWnv/yVenqgK0686T9XavWv58bVp2c2LE5EQESADE0EqjwiK/DB7Q9rdu02Vv3xksdeOnw1qXlW58KK5wm49ZBmt+O0g4EcjT92cdvu+uqvn372rvT/2HnHd815KjPLKYmyaealOZMFArSR/S47vVMBinDq7vssHKCeY7aMvOVmRX7ekX8dETvi107Qk97wtKMf8jE2AmONECA4De1LbJV3mkdPvpyaXpuDaHdy0Mf3aZFxoQalduO1TnUBZpY4svb2xw/6KYBf07t/oxLmObDv1S+7LJyA71Z1hOZ4np/BwM6QbfEdqE1fSJdsGJm0jdtvtTroJOMWTqkAXFtLQYglYLPUgebGzc9svHEbgW/FKwOPuvYg3dUbf+7dPhvidtvtPxUXS5U9NSR4Zf2iKvu+8fxu3sPFsRVUogmSCr0QNRAdynihURMEfBFwWBwVjAYeXdHTdX7Nf7gh5vC4a8OKj7+68OKTxj3t6Endtknk4IBu3ObN6RXzGdNS0QIUoKtIigN8ErVUpZUXMVTpmjpdKHAaKPlPuWyxbYEKY4biehJhYAmD5uw6bPB2l/cxvhLP32PyaO6rOaKTyK6atagBndclZIBLwu0Yve4ny545c507ZWf+h/S17W95r0sSzV1VDQAllAmULEdVMTKpeuEMi995i8yLzpozre7VUll5M0js5eu//kIKeVIyXyiRiLXUQoqVgpLJZ6LdjEhuBZghICmeGHXFk2On5qmhtYhQwZ2t2x7XoTRpF44JgZGqZdl3X8zCKI2CZoAjaNxNkMImNKJSCHelYbrsuX7yOJad/hBp4jq8FRvUHnjhE6qV+JeIRqAFwIIEAWsHG1Qx6+//zjdPjq8OPzOCi08tlI0lFyfVElaF/DY+GF4kx4nPnfKuJ//qmtW/HUfnLDBqbgq4uIoWAE7W1hJK0oDoUDRt+29zZ9MF6wWj+pjiB3+G7It1VTKGMNbAlCMRE3D2BsgZkACBGEG87xV6T7H4LGDzb5DTxry5doN71iO874NGqyAXEvJWKEFhhSUcPbqQ9ZO9ILav8SkVeiwDaVVI9Ld/pjpQoZowvXtBEIdY6J+oJ2RrNwak+xjwFCsXKDtuW5zSY6mPam76AozO/tYC/nDlr8ys3JfzY/2PQ6dY2v0HukCShFYxYutxsquabViVlIychV8RsS5YePgfp50+yiymjyV4/ByPaUZUXsgEq0WrWC5qOvsynWj/spWxl/22bu8MKzPahH6WOqUA9XAkXvcFyBAV1DtLc9lP42cnHYF57Xdu5zojajphoSH65e0F4CKmRAiptFumcKpKjIGd/l8xfR0rj/i/25o882Py+6OOGoohNCg4tYJ6jDZKZ7Ym3jjnECRXU4AQTCkWp1vqKPnTZ23rbFfPfGGEW3KN22e63fk/g1duFFeWMwFMkAwdFFmCPGZ5jY/MmHMzmuat+2d+5+vYf71gs6r+3Y/3F3tzMmW8MpYYJwVA3rs3clYXCtWzEK6yAlnY3DbJaump9tH2+eHXLbZtJ6WiHHxGgv2CQJJbUcH8h2+dvgLqzMW1l+kjZ07Vy9B5CY2tZwkX2lnLI8vbk0gR9H83llFr6bbx8bB/Tya4JvdijypTnai8rtRC0gxoGuEsJtmOi1UWlSJM2+6cP/lK5e/4pA4X4A0diRDSotYhRkcZsUhKBUBs4oz2jkGjADtGj3i9oNiQIhOATZ2WaMvsKP07LAjO8TV2BuyplJEaRIKqSbD8RDeaJGff8YpA4cMXfDCO49/+sJbq2fcN/FXBSsAePnUcxf488w7K13GV9WGKAsLKNYFBBOESsqCjOG/24KuwnT9DyMPz063j8N8Ba9mOVgEXexs5e8U/GLA4MJtdvi6vZ1ClbGwfset/SsjB5U6Fa+HNXLLxKrhBkFLKLIKpau45KJX3k63jzV9e51vBsLPexylK0kQsj51utbk10kgaHJ1RY52WvdFP3y2S8BlFnNGnP5gqDp0kiN4U4smTXaQwqqaGv/3jh0pkQkwEGZhQe5BgVD4kJpgqKcCd3IQ5Vspojq7VYNUIIq6ki7Cz27TfezCV2em3NmPv3VUbvmatTMCzEeDFSil0HEjM5ABE2AX0USruvTab+d8G/i9zJeFF53S3L16UycPfH+jYPWRRoQP1B2njceBRhytRB1H3ZApHKfAParDwmXPpz0fJw0p3iwir9hEWoNqDolpQ/DaXNUB+cevuGji4r/a2v3LyVcMmn5v9uKqr28MGOTGrvSkmEGGhsKwNudk1Wn2i2n2sWXwSU2DKzdd7bGgK6Z61V/i6p8ACUJYA8K62BFwi+e63TR2PoqLd3n97lOn6mXde0+1qkKPLSmdu3H2+I+UpmlSpTgiJ6LZryulTbpqaJeS0orBEdsa5RBaJB6ddr2VqSjAtVbKvhjAHal+3QgE+yhwH2aGYIoSUdOBrNgpHARAElXCdH10/bV/zx7xweDg7pSPY2aa+tn7hYGyKl9YV4ZgSwsrXWikEUlbGS5TaqwczW1EirKyak7pd0p12lbQi+9tA7ANRJ8tvuyyx30lq7uKbWWHWwHnBLJVH4/FLT2SIcFwO9D9AeuKNacf9t7+7yzcns71jyxqNfO1kvXzYOJYOI1TuVgBmilyHTt4zdi5Y0eOGzDO+Sut37+chdVl8oWX/sz+8X7BYpfriQhZDpcdk9XxnHfPvi/tog3rD+5+E/mde3wOa4oA4UTlVDRBcDSCIzlsmWKzk+1ZGmJrodWy1RLZu/3CvuOeCe7Tl02EQ84bODJkRZ6xmbSUMyAFiEXdV4IHvMrIMgYufHH2+vrXPvaK8x7ZVlJ6jcPpTSxO0S8BjlujSlM3N7pM8fRxL/SdMI7G7bSCv/nmG9+j057NrakI7meR03ftls1FBFHgMvRORKKQiHwADCbSiYjALAG2CAhLxX4l5ZawlGt9LiPUvmWrHZqj/7C2bOuPRx52UPD+K+6sJCIrjcHE5zednt1srXOg2Lj1RM22T9aDdk+vgjsgiO0C7bb9Fnz3v3QXYdHk808v4eCbTDAS4oZoIDVAEJrbVN3W23LwosGPfZABrD9pu2jK2OazQt/PLHHJg1lyGiNDKJKuR7ef/8oN6eowbT6xf5fQlpJ38kKqo2AGCYLDjLBOftulrYoYWKAKmy4I5LgXecfetrnHgcf601ENFUJgkVxklKzOEds3byYAaNYqxCd3OllqmuYo1fjOPIVZe2TISWeElbop6Mh+KnXthUZdQ7cC5+Vl3/bp82/XWYhjn3yy6N1PZ0yvtu2/aQ3oSTUYcUkOYsXoIx6iivycnPH3X/nWP/v2JZuIMPx/N/j06sjBP27aeLDGONySds+qYLiJICpUmiAwQzInrkcNPk/M8tMENAZIKqWYq3RBVTluzw5ALLWsyPL9WzRblS3Mr5578LlqImrcitF1/HD96JbasiUDtG1Vxa6IOk6aokTt3/TUDtM/TUsnbf78+Z4r1j39/AoROE8mn1qnCn4SwSRCa+mZdUx2z+KJZ+7blKUMYP0GTYBwwMsjblmlKu6WejxW0EjTCF6LNxzi2++0T895YEU6vgkPHqxtWLfy3qwq+0aSDL+JbZbQlqpCz+KA7v7Maetbuf752VuK0wC/68deX1ASrOm+avvWQhm0vdleT1fD0NsIIbKZoUVzddhWQJVtq22RUGh1UDk1ZBAbjHCWz2vt36a5XL+jEjU7yk2h6WcEQuHhSlCuo+ou6rQAK2Zl5Rj6V0cdffxpD1x5c0n8/06/6aIjNm/c8q7fkXlxGebkwticZkqQCY5ke7zPdO16wDMT7rj/p9NHjxbl1vY+QuEoR9knBCKRLg64eTQhofYQQdVi3c6zm6NoyImSZ1FLUyZN/mjqEEEhKoioA9CZyzTdWN8ky7ckUBOc3a1Fy2+ef/j5tbt6isX3jMp1vffV0WbEuoTzPcudw4L/7jHueyudhTj47duPmFm1clrAoKaJlJ2UL4dAguGWwtpP5Fz23fDnX8oA1p+kMTMRER87/cZuq6o2vbXFcA5QvGvrikhwW+n69/rhk+9MN5ay7qQj+okNZW8ToEJe1zPhXP3tmj7Hrj7ygQdqohK43NA9ioEjzunsD/lbmIZ5QmU42B2MIl3T9g8olc+OFKCkgvOUFH+KGxXMionYFIKJlEVMtqbrDkuHHMCA4mwrZlNxw0rADQJYvKy7izlSmJ976dwJb78cp1AcfcGgy7b5a55kTeikAEWcGkAasd5MhvSZ5n/POP2kx9+dMaulIjotZFsDABwYUaqQRe2pP8fq6BBihwcxuefkmFl9Eb5kKXWmKA+ulv4RKz4R+5uKURgEEaAYHoKlkfjJEFiUn5U13ZvlWzTt4clbG3MX19xyS27lxs+62YU53/V7bFZ1mnNVL3x52ANlWuSaBE8v1WDFiKyaAFpKfWFfb9dB084ZV5IBrD9Jm8Ks3TFp+EMlIjymGmnInOgCLhs/nmi2P/md4gfSYpz/cPPIbP3rbx+VlYGcgCvrv30WLV0Mp2FP4sRLBhfAsTtUB/ynOYyDwOhrSVkkiUzWomoA0Xp9SOQ1JlsqyaT1RMgjycOKkerrivoxx8ib1KhIQEMeW9Q1JWTp+gcHH9DurGfGPRNkZnHyFUOeXldSclly1ZmoxlaagCUALxAUungPDpo5Sh3kELIlRZGZY8BBRAmeGXOUxEnx/+d6/VESGbW+0RVD7NpQESessUTOJVF0/GPXEQToDGhgyyW0H3Rd+6DQ7X69b6tey8aNayTwTbRbhUIGT7v1wBk1q96JGKIddnLzqfaUInZ6k+so2VbPv2nFsBce5r9AYvRfArAGTL3h8OWhjW+XGaqQZSOAFSNTasyyj6vZtYsGP/1EulbcohEn9qKyigMq+vd/d+DND6Q8kh88uH/WVsN7jC3lUcpRAx0lO0qQzxEEpThlnJV/wRvbF9OXieACKg7q0rl40l1PfbiY2fjnVcNfX7N921lqNydUMphqAFNysCiNRc5161SkPRY7DXOjX+aUIKQDcDEqDF370JB4ydwWmTVv3rzdPrGLewDJ1naHycP/tV5E/i9hlSe5tjvlXQpCO0tbfmRezzNePuMf6/7sa/lPTxxd9d57rrXW1surdC7ciW2ewpQQgtDG0T8b3PKEqWmjPhEH2x++4tB3F7+eDFYEoP/gEzseNPjYc3uedez41Ur7NhAKvxFw1C1+5l4hkC8CQMXuKx4zTqdQ6q8FVskVmDlmjUhw/oaft5wyd+5cvQ/gAErtFpDWkxtjAA5AdnyBpltYg1PxLOsmcacaC057BLneJzGNMQZsBvyEfL/iwdVQb5W2ND/oMfyks8buZiGP+uEGIlIHZO03ybDFamhJiN4AoZSZsVHIHktDm0b8Fcik9Gd/uKPeuvbk+YFNrzg68hAHrFT8o9hxcROp/AcYrUZ8OeTJN/fUxCYQzr3pwuZrNmy9OaScIUKIlkoBzCruq0RdJo45ODEgSJkoQ78+QKWxymAS/dS9TetjNRLix583zaiRqmcqoOE0LB9CajWfPZm13Jhrthvf4hQwmMpSi98zawI6GAbRR7mgu76YPHteuvpYO1sRhL6vX37T11bJfx1d6bHKHQ1QHSiaPmVje1e92RnfDntyYcbC+oO2l799N39DqORKpVPjYJV48QIa3LPHdrls1p6C1fyN8z3HDT9t6Or1P88Ns7oBTC2lo0DMcIHgYvh1VusNYIsGYkqsAtql7AqAtFNe9sR6Sn9/ZjiO0xaGdtrardsvC9hOT2be6TrpXI8aA5o0pGgaHYeGROPrfSuWll7np6Fxr3up2OECAaQkHMWwgOMqHeedQ4af/ORJY87bn/bAJlBgjGo18JUCNhbUSlY05CYzIBVsA83W2qWjn5/7vPvPvKa1P+uDEQihE1sO+SZcOkYKNlJtTHVHQiDXRkVHo/D2e0+4dOUexCK0rXZV76nTZvy3vNp/vRTCm+P1bPdp4geN6AMi+WZBUcHbOR7XC4WeJv+zIkHDYnWEQm2JngY5nDEVhb1u8O/h9WJBaa2yurq1rZwjLUb2Ttfag2tTPN8xje/zri+27wYiBpzRYhmc0MAgjuqd2STMMFTfcDh8Yte/9dpxyH49Vn7//fe7ta+8M/G1msOGHGuXWFUn2RoZjd8mxcRJua3fCS1ZO2Xhmj/ruv7TpuYUz/pXmxkly8Y4pvBAqp01rupZWy4m+Bz9rYIKfd6e9Pfhh1OztpZs7u3xeFZ7Xb6RfpbLO7RvE/HlmcH+V/+3Ms69EiRw1CVnDa2R8iImQcS1u3zdnZygEyClAhTbAMIgcgjwMZHZqLH4S9y99DxCMAOW4l57JSGZ6jlilB5AJSdNp04HZSQ72pxS8Gxng04iWhUpuV8iTtSaqKV6ROkUcYoIxe5DxFz/gEIXu7LyGX+Wq8cDs6Y8dONJxeW7symcXtT73bWbSj+OiMhpjqRGcl6jwc+ISU2+CpVe/tbSuQvP6j2gMhPD+qOgMAm0e+XCmzZw9T0OoO0qiEsAmjj6+l5ZbYs/OueBr/bVfW3cyJ5L/jP0sp9Ltt/JQuQnjujjIOAoGLoWMYTY7kj1o65TafOcvC0Qxo9KWT+WV1Xu5yj1zxDEfhyXWt4HgFQf5JIIoHWMPrWHEyhBfwDqcqfqA1EjFlOcGF/3Hjj2OSXtSVzH6t4V+CUR7mPvJX4gkpppm2BFxL4UHy9FsfsjAimlmuVkTzjn9OI7bho0fLckjo+fctWghaGtk2oM5DSeGB29P93hyN+yOo3+/Oz/vfhnJDn8KWNYF73/n46bnOoRjtYIoz1pdZBi1VLzvvLh2fcv2Vf3NHjslVkj/nnO7T+XltzFmshPnvA687YCn29e66aF9xfmZ5938tH9zznpsBPPWTrlw+EfTJx28+F9es+Vmn5wBLgyrNAuoQ5AtbIxewusUsW0kv5OwC5Cgbtwo6LrihORI6SIP+0KrOrvtInrxeNVAlHtKKLEZ3HrJ1VskikmzCcIQhCkiLmmu6jElQBWEdNkjH3gxNxEFdcbIyFKq2tGvjNz6k27W8nZ7e75YTPhet+1K+ZcLJtdmsK1wL/u6uNeuaplxiX8AzRmFh1fGXGRRdwdTjq2JSFbGSvbedo/n+6pzty5c/XSJ5/k4qlT08ov3MjsOW/oyeMqQ5FrlS40jQFSvC3H6/nG0Iw5++/XdlGXNj2X3XLJJUEikp9gOgDg1OsvbFVdUX3xWx/NGRqy7S6saYKFiJblilmNu8Mo35uuYjzVJW4t7WTFUoP7Q8OV2qmhXBROuVzjWvUSBBOAi7BOSS4BkSfMyq1YuYioUNc0n0xyEDnFpIHizVDKBsEtQAYRCljXRNLBbmqMIMALVLtMfR5BOIZpGhqRJxSJ5FTYkRyWKlsIKiRNM3fUBK45/+6bviaiKem60u8OGh0c8Ma1T4aDW47eYnAL1RA1J0blZ8WApg4u5dBwjcR9ktWfan3/6VzC4vfGHTK7dNlbVSZaQ8YzYXdmY8ZZ0xqT2l/Lu3n10IkPprvwV551wrHKX5Pbbc6CaWkAqH7sJYNvK6ks/7dUHHIZ+jemTjNbFBV9ePnQq384tV+/ak7xnSMvOu30QMi6JSydw5gERZnZDLJlWOjC7zWNcpa8STJvCUk5iATlol7icYKlvtt5fXtv9nBDJkojQfHawqu1cZt4LCoulhen8XMstuQmwEvipaKCvFu3lNZIA0IrLMrOaZrfpOfK9ev2s5U6xGZ5REiqFqQJSFWbPkQAZ0FMaJ7d5GGP1+X2ebKyK8MVnTbu2HFUSKljpaOaka7pDAURV7dOZFkThJJb+7bvcOqRfQ5efdXgq2h95XrtsSkv6LPmf6J3bb5/C5/bdeDaku1tyquqe7dt1vzHR6/45786d+4c2Z1NuOfki+9ayVW32iIxKKjNy6rvNwm4LLX6zCa9z3j9tH/+kAGs32mbsmKKOXrZW89Xas4wlrJhWz62ak2DkBsylhxfcMBJrw4al1ZsgefP96y9YtRrEJTbZOCpZ+Xdc0+jRRBOvOisk3b4q/7u0s3luXn573Tv1XnxQ1f+q6Sh+nL9rxzcMVzpvz0Qjgx1NM2jlIQJlCvmhbnZOT80cbkX/VxRuvycgScHTjz8VP+hXbsGegw5caGtuCeUSs6PjQFzrWmyN8CK4zpXjfiEu8eFSh1RioMWx3IFQYBFBL+LYDDgszieUpdYtyahsiAr+44Fz894qr56BTP7rrnzjnbfbPxuULk/cHKEcLjSSI8CIMOnuDLfnXXt55PefUnFrBJmdl94541tt+zYfMyWivJjWMkjLFBbxKzLeA8aQTbzeUd/8dw7Exobu61bt/o+W/2ZF9tQXlxcLHdn3M989ab9v4isf2+HmzuzVDvvSvUxiwidpO+JlV1fup76kp0BrN/hg/R4deRxa1TVjCApLxQlZbymyHchgiHJ7qDnjVw1bMLL6fbzU9+eZ3uqrZcVlC5bFPyv3Sdf/puIGtwt/33/v9vAhD72urHrWPEuqwP2GD7wVJbqXSfirPN5zBUuYXzYff/9Pz2w435rr7/w+mqAkZy8TUToXXz8oyGlxlBsd2URVcGUAEiqWHYH7xWwwu4EytOwphoibcazBpkAvyvKLi/LFTB0YpNBpAjeKgmvxTFyfDRZOYu40peVNe4/z05/fEAKWRgiwtMvP1049fO5h5VXlQ+pdpwjhRDtJQEe0Mb2Rc2HvPvIpC/rLn6BRV8tMp6Y/WKnZavWnFodiVwiBR1AHK8GTTAdfmPGv288v3PnUyL7ao4fOPmim9eQ/39BJKVEgBskQetK87fjnNPXXjDhE84A1u+rvffeI66zSz+fFvbwybDlLiLDBGhAbkR7/+G2p5x98YCLw+n0sXjw8bkF3//8bp7FRzpgBDUtjGzfi3Zz12Mdbzj+R9oL6o9HXnxSU1vy3zq1bP39pP8+t1bXNCV3oXV10U1XNocLB4WkFGu3/KyHlRK2Y6u8ggKnpryylS7liTbhdEex65fMikYBidNM6kuZ7pIassCApQObmwhAAtIrcKBwL2zuzr5rSdV2XfnJ2zrEQyJKnaiEMKMZQgQXwZ+XkzN6/nPTXmksHYuZ6YIbLt3/p/Itl5aFwjdJXddymd4eN/TqYYMGDUoppiiIcME/r2m/fO2qy4O2fXlYIJcUYBLKWucVHfrRU6+s3VdzvOdLNxbViI3vb9TUwVI1RhmObR+6hqIwz8xpevQ5P51ybSQDWL+j1vz54nNKDPsVFeMoJfRXKHXyqs+B1V7lnfTdiIlz0+1j3cFdrvTW8GOaw4IZgE5wQAi5xBaQWCILvRM6zl04Y3ekfffVSz1q9NmdwmFrqAxGzogo2U0S3JLiJ2e1r54Rzd1TvDPNALsK6O8mODUMUPVAIaY5LwVQkisQ9EXBiwShSGLjaUX7Hzfhjid/AoBVq95zjbj7mZMqIv5LHaUGKk0zdABeFsuPOLjvGY/ffNcuE4Ife+vFJi/NmPpieTh0qmAE9mva7MwPHn/1w8asYV3TcNzVxQM3lJQ86JDoJlmhicu8bvEL7z+yL99tzxdHnLdGq3k5IFjfZc4lEdxgq7VjDPvpwilv/hnW+Z+C1nDCSzf6/MK+RenCRPy4PB6hrY/LDMAQIBhTus2s+TRtsOrfrbkWUNeaNouY9gvIVtBthdyQ07Io5Jyu11SPfP+ak83fciyY2Tz6kjPvqS6vWhYJRsaFWB2sNDJduqjwkvjBw2qm6cjxbqmecNvqCbeDl3wSc7zgEpGuRZUSrHZOGEon5SXeS5zm5GhApU+gJF9gY1MtAVag6AlYpSHazi9df4VO0bvt3PmUyPwXpr9d3PmIszyGdpIPmOxWXGZDHvjjhnVn1reoUj3KmLMvKsvx8DU54A9NU/MFrcgJu8JiR0rMfuTV2T5o53iZvzZ1HTWW3X/s2LH79OTdWRuY5nHwrtDFLvaJqNVracLcyM4dfcbfmpsBrN9JWys2Xx42tUPjBVG5MdtDEEybKr3Kdd/UNGkJACBrxCiPIzqr+hLAgqEUw4GCWaP6dlxtd/uNh8Mpym/5mmEaV7hMbaCLuZch9J56vquvu1XekUunfDRo+ZtzL1/2xkdXDzy07/+6d+w8QRriqxBgqHrQkxKkKKn82V7RlagleDkaUJKnobRQQ42PoJKXfqx2ZEQprGU5ssfN55yQfJVx48Y537485+NvX5lzvjBwlMs0xpUEKrFixQozKX7V4I1+9NTMtR0P6HhJgcdzV3UksEYqlVba2pJXP1iZm59zvcmqWinutGzH2t0Hht1II/p+3FQrS+IezUJNg99LyjtUUkG6xcGbXJvHZFzC30Hr9ero9pvsinkVutO2DrclZfyKoBOhrcx+YN0FL9yU7jJbfUiv7ro/MisnrForVddOYFEbMtAEoTJLn+B7+M7rmg0o9v+exql///5ZwULRTvf6DnaUGlAZCbXVGJ0gqJVDQuNYpeV0BKb2rr/LdYL5frdAaZ6A0pKPN1GXim4KFETU6oNcuefPu+/NRb8112ju3Ln6bc/fO9FSfGDHnJyTpz45dVtDYaUEJT7WVpx7WIFeYp+NIu9HXaZ+ti7dRdv0+SGPlbvtq514Ser6Lyjp9QkBFNj65tbeggHfnDv+D12A9Q9OHCX4nZrLg0K2jRL8khXdUvy6RnCF1apDXM0eTzcyymPHijXT3rzSq9Aa9U7HEvOCKZrCoQBPWJ5f83//XQyip8G/7dnM/PnzPXdPeqJHeSRwSklV1RHQ6VAOBXNtISB0DUrFThKZIWJyw9SwkPg+2ucoQU9gELJDCkxAab5WS8OIx9woxtOwFSoM0WmFXT3lqNuK7zuvd//p1wwds9mWv03FqwEDBjgXj734TsfS2wjTqkz1Oz+ee8pB5sYNZ4omhespJNaqLOhcVn0Afqg4U3foeLsmMg7Av9KDeKAL5z66wik9tdygDpANkHZjE1QpIKjLVpFA5RXMfONvHWP9y1pYA167uteKyPaZpYZsFSXFcKNlqwwQd3Y8N6y86NWHJdLblTce068/tlW9kWXJQpU0MRL4GJdZUNHN0xZsB5q6L+u4YPmLv80LJdw/5ZmCOfM+6b+1srTYsZxjbaIilcRXAiMKUCAI4hgRsrHk2vpDuufTpn4UKSFxnPh3dEh3ZBGqckTiS9FAPOpIzBAILqlkU9KWt89r+tYB3mbvPHvzfd8R/f54R2vPHHiG+/u1rxqSdZsoqJQgnZXPJNIUEWq8Yp2nS/szmk99f3k619Mg0OGFIdevM8IPSGJKqUaSXA1ECORGsP1QX+sz5gx+5A+rmfWHjWExs77JrrqywpCtokQjbjjhCwBpAlkOfXVyk16vpQtWW2+80efUBMa4bVkoaeeBixZmiEkba9HCDiGvNkvt33Parw1SYx4Z47rxvtu7nX7DiKtemf7GlLXbt0wK2nKIRVSk4jEgJJRqogRQSk6g5gSjfFc/uwNOu9Lbql8sgmO4mR9gFJUrFJUpNN8h0apUovkOBc2urbLMzAhrpG0SfNCiym3/mrJl+YxuN5/x+Hn/u+LEKXPm5P5+dmOCZhhuUmCdheF2KNcnVY6poCnJIEfBFeEOoQ0lY3jK2LQObSQUTsnv/orPEYugabUDx1TXMI5vQIphm2i2Llhy7UnvPeL6o677P6yF1W/yZcevc3a8vl1HwU67Soqgpuaw7KYXXLJi2IS0s9jXHNv/XP3n7c/7HJXFCokyUXUWmBZNnNUkEDKo0t/UM6zLF9+8/2uOxdGXnHVCOBS8wm/Z3aWgzjLJuuSYyZI655D3idW0LyZndG9g1LgJpQVaNMZVX72ABAQz8iTK27qzPu1U2HLyxUed/MHuVHneV+2nw3rf6q0I3G06LGKIs9McDbqoQrZrPqzDB/NmpTs+PV4cMewnUT0hpMFdp5RSA19wOeTv42l+/vzBT76dsbB+pfb43Mez1qvANaU6FdQeUlGjPLpmmnfOsDZ9ZqSdL3ha/0Iu2zHKIzkrUQgg1WJVBCEZwiA4OZ7p3ldnfPJrjcMJl59V1PfCU+8ora5+vlw6Z9kadVZ1Uotr1aAUUhEPdt9qSmVB/SJLuRErTFHtDxMgBcFrAU0rFAoqJAoqJbL8Cu4ww7QZhhNl9ZdrKFhu1Zw59+dVz9361oSJZ911yQnM/JvN9XUPjc2jcORot4JQDZKZGR5GvqqovKL8nnvSOmlkAOfvf+Q77WDO1AR2fdqoAEunrJ/CVVfcOmd8bgawfiWT8Mnty8/YweHjFaVRsksQPBYqDs1u9+gdR11ZkV4nBFe5/1zTkkdrMkqqbCiALgCQRqgRvAXtWj7btm3b0K8CVteef1hZpX9KIBT6jy0oGsNTDJXQgaGYsB03pLb8i8FlX10j/n8NleXzhRl5QUZ+kFFUzWhRrtCiTKHFDon8ahUrlEHYoXHuD47/nA9LNr/W6+YzHrnwf2P2/w1CF6Te+fAcV1j2j7vlqQ41FQiQCkZN+Liqt984O12qw61HXlrT3d3qcZfFpYlDp4akJWKly8o5ePTH5UvPpD+gg/WHA6x/zr6vqNSuvMzR4UmEoijJNahnbRERCjVz+rTT7/o4XetqXfGg9qgOXZYdUi5OqnfH9Vd+rBvJDJXneXXdGzMX/Rpj0P/a89qXlGx/2A/u7wCEWEBaUa3IXKJuAWi3mVLJOlgUDdNF47b8y0Eq8V54F3ruaFCTC0pErS4Zs77iB4i6AnICCj6/SqCdA6BG54LVKnL1RyXrph1+++DzeQr/atLgU6dOFU5VZW+3wz6lCKRRAwsxOs98FnzsD12+5txT26bbxxvn3v9FIbne2MmXTvYQE9wshqOTZ61VceltHz7TLANY+9S6InxWufbsEEf+1mgELi5NIgimxdsPcneY0FiCcr3vErb+PNywZM84r4s4abevl3eqERB20ypq2vz5VMm2e7M9MGWKp/fNp12wPVQ13Zayn1TREzZGagVoYPeqL0d/kpjnDFgaUOUGqr2EKi9BCcbuHIrvdCpYPyaMqKpnPDuhToHYNItZcJILSQAKA4ysGk5COEaIGZvZPnB9qPqZXgsG3XfS7Rc3/TXmbHFxsdQKmr4a1sXPmoaGT2E5GtdiKBghp7fYsm04ifSWJxHZHbL3m6jZvAUihRBZivELsHXonB3LzhF/MCvrDwVYj30xqd134fLRfkOYieS3XUBcc/K9PqP93WlbPmsuOvdAqghe6JGs71R3l7HTJhYWUNIwn287Y9b3+9INPuSGMzuPX/jihLJQ5Fk75PSKxBDzl1TMSQ0qlNCcKssS2NxUQ0kTDSWFGip91KCbtjsuX5y6wDGQYYhY9ea6g0yNSLCnLKgT0zfWGCj0KzQrl/AFVR1LY7tgzw4VuX5tZPuUIfde1ffXWK5ffzB3gZ1tTrYBwKZdrkSvYoMrghdvHDasV7p9fHLGXUubCvdLhqpnVdUftFh4I2yQudbeMequLye2zwDWPooFPLhu1uUVut0zmqZBDdMYBGAIQosIVnsi/Gy6ekArmE2xZtMlbkt1hrNrKCCdYPnMRfqJA17eV2Q8QQJ9xl5wdpkKvF0KOTQYgAsRlTBFaA8KmKZysxL9MRA2CNsKBCrzCFKPzRLJyAkyBFMKLlX6cS2FaHYAi+Q4FSc8eVvU6tMlKlypnYEqFWIlHygQAI/FKKpSyK9UiNq+DMnAFkH4Wahjvtq+bsrBN515xr4GrWIi6RTkPxfQsFzoFC/utpMlxAJgSWAFeBzVyVr29ehVY8akRUEgItnTbDahwNGW66C6h4X1whhxq7NGtw98cc2nl2kkMoC1t9vJb9x40HYODrNEGqPLgMdmJ5e8E1de+vKKdPvw9D/iMK28+jzDboAzVA8YgyZFZGHuc23ue/znfeICPvCA54AxJ9zyY9X2F9YZWhdUOsj1y1o2OiXoVWmD1K4suWoPYWsTQsiThAAgeAOMnBAnqD57GoCPhxsdAdS4azedONzXuAVKcgUsPQqeIvaldA8O4recOFkkQm4EKKhWoCS+R1AprCHZYZMdmNj75jOuZN63ca1Ocz79iVo2HR8WsBp6DlK1ahmmzTDD8jxt2aKj0+3jw+KHf+psFjwjbOXUQfYGYgQ2Qazm6mF93ri2Vwaw9qZ1tYLNZZFtlwY0tAUn27ypZ6wuBApYW3x2+xPTZptvHj/ea1ZVXJ4TVs0UqwYSUiiROyiJ4LjNT41eXabtixScR957pOkDWz5+eIOGu2o0yvbUSBT4OVFMIT4RCQ27Y8lAko4QTIWXUJofz+Or/aJwGE2CKq5KvFuW3E73E/vRZVSYrzJLJE1CQk5YIWIQtjbRsCNLwKG6T6CSDhXq/6SKeREYTIwsi1FYpaA5dV2jEl0UfGeHHuj+f4Nv4XW874qQMsM6sPOUiEv/XIm4zDOBtSQrkWt/l5VCjuQCvbrm8tJ7781OpwsFRm9v16nZML/USCSZnA1MBKmgdG6/PbT9YmbWM4C1t6yrtbf8bQcHB9eyHxuhMwiC11HhVkaTZ+/uf8HWNKOWsF6fdKIelqcxxbZ10ZB5QCAIhF2iCvmeJ9s+NKF8bz/vfW883u6/H33wzBbIUUEBnWyFPL8CNWBOpWPlJBeXBjhBgo27ZQE3oTxPq5PMHR/jKFA1Xsg1XWuLk1zPnDCjIlugzBe/NkNXQJPq6IZRnUvYUiBQ4RWIGAw79v4lNRBLS/DKki2tWqDzRhjNKhWMcNL7VYyIRu7VoeqxBz197m3MGz37ah53fvz5UlWY9UTQEFUUoyCQirmCKagOkgEj6Ays+ejdU9L1/R8947rtXVz5z7kdDoOo8VSrWEbPJhU+74QZt/bNANbeiV15f6zYfLltiqZ14kqNkESzyfXFUTnt0k6P+fnRu5pQSdlot005kgElCanq50RP0Bi2TnBc+kyt1xGz9/bz/vvV+9s8uHDW09vgnBnLP4HLAdwWQ4na2M7uumPJ9ASAkgCIITWgyid2Mlx1m5Fdw2heLmHaXGfcky2mdN3NeFpQ/Ptum6FZjKpcgQofJbwXr83I8StAAY5JqMwlbCnQsa2JjoBLxOr9pRK4SU3gUFSbYG3IaFzL5+c6x/22INf3Vs1t3e648XpmNvbNZAbMg9q+r1zaO44Zu6dGOCcSDDfDJ7aVjd720ENpUxC6Nzn47SZsfl67uhtmvkMylEnNl1ZvGrm7JcgygJXi5vZ748pTNxrW6XDSIIkS4LI4ICPa0/ecdnt6JFFNg/3OO4MMWw6QiFZgoQY8TgIgBCHk0bahdaun2z700F4liY6aPLbw0SWfPL5VOSdFzYPoTRg2J17UnjqfUgB+kxAwCY5WGzdKVNMRdS1XYiC/hlFUrWDKJIASjcT1Gotb1fsCg2AowG1HT/GqsgXKvZTwYLLDHHXfYhcoYFq2v64tghsOCGlTK4hrw/BMUYKmpoDCGoWmFQp6hBPmjC3ItSZUfcdht549UtC+CcW3fWhqCPs1fzKkic0QMZBWDUxtAbDDMEPOkeHXXzo3XSvrmRNGV3n03PE+i4JiV3r6FA2E1qjIOWe/ddORlAGsPW/XTnmgYHO4/GqpwVdnwjcwqm4Q2rLnvYH7dXw33T42XTyoNW2uvNJjw8VJ5FNu4P3aOoE95utL3p01f28+65hHxrg+X/rVv6vYGRSrqpBYrYYVr1azZ9OJED35qyoQKCkUqDGTJF3i6Ky4jrnCGqHSRwi6qG6MJY04Vv0DvDoB8SQOAgPwRGrfaVW2QHmWAAPQFcETjgOogEvR8ot6HXtBO12/3iWwSdSpHt24q1prHcej+1GirccGiqoU3MFYGEAxHA2+NeHAv/rddO6gfcVRaj/tyIUiyzU5okXL3DcIRJIgGXBLGFwduPzHU47dL90+euremS3IPctIWbE62UyOjoc0qWB+eOvVw2e/5MsA1h7e2DR76bm2Zh0JWe9cm+stjVjaQRObtrfLbv3giwPGhdNbyQRn6Y/n+yKqLzsMkjFtKOZ6BT9j6S6CENT19VpB/jPFRHKvPSsRFmzfdnG5bY904mAVezShGB4Z+ywN6lnCVQTXumyCUCB5ZQfFH/oA6FzLYo8ClwBrSRObAGEzfGGGprhO7JapLiilsqQUxQLhtHM+ICMpr5EAt8NI6DkRUJ1FKPcJgBkeO1YEEAwIajm894mlSx5///Fcn+dp5SH4dULUgoilIVH6qT/RqzJ0BvIDCiJmwSvFKDOoaL0MPDD0wSsP3hdzm2icQqv8ZyIufRWJhrch4ihJVylGTph7mFu2XbQTMbSBNrX4oVBrs+mD2Y6KpeykSNGgWuULCQU/R075snTWaRnA2oN26Zv/abHDDl7JQoiGT+FqJ7obgBuu1+acfW/aWj8/HXdoJz0oLzUUJ6ty7FyQOPZRRBNQLu2F9rPn7lWSaP87hrYrD9VcX6oLM1HCK/aHsBmGRMKlaWjx7fz3uAVCEFL5c4T7Ho/heUaoKEjEZV2YGFUewDaojrnishh5gWj8jFNYT/F/1TcQ6qZcNxYYp6gelwLcdt0OarIJFT4BQ9a6fqZAzrf+DV4AaNalwwTK0ZdWF2iIiFrw2RN7SMWtuQjqcJS2CNXxvU3r7hs89sqsfTG/203/ZA15tWcDmmASDR+mxDdOTQFG0L5o5VH9uqTbx9zzHvoym9xvGvVzDFNNJAUEdLi2sX31RdPG5mUAazdv6sPgdxcFTeqFxkpcJY6cCEW2trmZyHkqbQInEfSy6tFZFu8vkxLbqE4R+6RFKAQiBi03CrKe3Zs0hrFzp2RVWP4bK1l2lmpn5UiPFZ2s9cmeuySAxpCEWVot8/L/++XImyY7yglCRa8Xh5Zqt0BV9s7iMyFP9IQurMcSvOt6hQlClYrRLBRFuVUUA/jo56m0tOrpRTBgyjpoBwCoyiaUeykqwxL9Q2iRKN/inese3Z6vee4igXBZjoATSxdKPw2JoGI/ceDWnCSEoChoBeAcuza85RbaJ/EshmXmvBjRsUhookE2f/wvjmL4JNq5KqsuB6WdsqPawvNEgcVb4/Gy2thVii84CiFNHTE3sHowZQAr/dbn1as6l7B9jUqU9m08cOglDQT9ufkXPP1j2tbVET36aEE5AjKaPrhTrdWYWxPDNkiNJbx4uN2H87fsNbCa9lDeO3NeuX+THbmiRoidrHY9AuQGVcI1SHdJxsmZioBsob9+xgGHP0QDBjiChJukgorxycp8AhW5IsoFSiGlZHkELEPUlZyKexSx65NiOASUZguU5AhIQfVO7BovVkFAlNDJ2ImPFPYSWI/u/gJQUtZKvn5935vTCiSmO94o0dTR6gbimWinnwRIpbgJr6XgDqro6XCMo+UQYasVvuaw287ovy/meefPPy8VHuMBh5WVirWq6leqcxi65Zz/U99eaVMQPr1w4gqbjUla8lJvZDkpHVSqImOOnjyqcKeVxkwZwErRNto7rg+70SIa29iF1oBGgE0bfB7z6bT3tsHQqMa+NsuhJjIxM+rHDwDSo8ClCwFbo/lV+a1f31vPOH7xeGPGwk/u+CkYvKxMQLeQYtEqRshFKM8SqPQSwkZ68yXOPzId9XPn1h0evfHGG0MAoDTyEAhMjJJcgapcAaWhFpmTEryFArJqFFw2s6KdY1jxX5UCKM0RCPkIETdFLbLdNUC5noWVIuSiCCGPz+MkWw+ddN9TpiX9dqxwRcCkBguJcaNuIUNjoIlfoWmlQnZNlB+lmBEgzi2PWHecf9/5+yQY7TRtNSNianP1JFLyTuHa2oNMZEWoiWaHr5vbP716DAygE+OpHJu3JeJfjdVfdRTCBg5cLqsvSGGxcQaw6u86E4cfEiJnqCNVGjQGgscB51r07x+KX9yWbh/rNnQ/zhXhwUopKIqWGkeKJHeW0WBu2ISl8rT7D5ozJ7C3guzvvL9wSFk4dEVNnOidHLuK/dVxEcryBMrzBMoKBLblaQjEyrbXz8Sus/cRQYDRMi9/0hv/G7+09te0bKlF2eVBj0i9kgnQHaBZmUTTagVNMXFSwLzWJYzeR42LEPHU+tPh2Kmi2A2s2imFO8V9KSZ/keOykj87v6bwS6Hpy0EE2xAoyxWoclODyhWN2qSxEmamBHIinGDE1zAjpOwBX2+vGbxP5vusWRHlwQN+F0U0igpCQlCdQ5E64yAUjKA6u0N117StvkUXv74+Qt6nXKRxnc2hAWRnApSyx5zx6hVtMi5hI23wlLFmUHdusnTO3WWSHADSBXJtNffOpl1eTRf6fxh5eDaCuDVLwc0ci/XIFAEQAZDGMAQh4hLv1LTtPmtvPeeFj1534JcVW/+5RRNZzLTrZRWX5XZFY0v1v5IcS40dmCJXaMv79Tx8IiWdZho62iuDUOOjBgUJwYDUgYpsLcrX4p2D5vEgt6To/YBq0SxsEpwkdzrZxU4VhwNFT18bd1cISqmaptnZdQDr6uees5spfJPwUfUoNaLSK6LFLVL6nw38JI8lA1khlVi8WzTNiEj7grGTHsnZF/O+7WnN5loumio0DTBjoTRKvVpZEnwSHnZw89bzT/Cluylc7Ov6hDuCH0gXu1YmlQo1LnRYYJXd+HsT+ftdAdZ6uflEG9agcDo1IgTBbXOoyMh/aPSgccF0+zBW22ebtuzvOAqsxehHKY6KiQGNCQEdlSGP+VCPqVOtvfGMM2bM8H5TsuW6SpYdnTipkXcx25JuT4q47lPdxGHBtYaCppRsmlf40v/G3PxTYjN44HpPtW33seLZxI24BUxA2EOoccVVS+saPfFTQFsjWDrVoWHYOiA12hmYkoBrJ/c1VT5dvXuSgN28V66sG1MBAERqBbGiM7raRwgZlJCx2VXmdKooW8J74ijjvArq0E9Wfn74vpj3NG6e43hdj1XrtEMoNLyZqKirr1jBcNSxgTU7Tk+3jyfOvqOsrXD/z3RiidENBj+jf5HMCAke2eu1yw/JAFaKdvycW3NLrerryzRyp2XIa4RCJWbdUzB4TtqB9svPKtIqg1d4LKWxiumxU9SSSvXuJBEsQ0w+4L9n7pWySATC/UvfGPhdVcV5kqhWaDDdGI8CQiZha75AjSu6KMtyBcpyNYSMKHApAkwhfszP9s5QSQlqZdvWdw05Vs9I/IK0q3hSQ0J9tR9KLUowrQ+utpa+JLOiqEjgrp5fJ+HZsTJs1IupgEhoCWSKA54AAi7aIxnn+AmopScTZhkVxFnbI5FhU6ZM2SeqDvvd0HmJJTDJ0QhCxBAzBdGNWEEpwOPA0MLWlRuuGJafbh9XNz9yeratfQatIQSv6/v7dZVdYlVet3jxeCMDWPXa6pKSYdvI7u8wNzKYSEzMXEurKhKFj516yinpKYkSgZZuvEALO33ix+mCo8REcmr1mZiiARgBQshFa5webZ+iAeP2ipLow1Oea7q6quxKxxC+2pgV78ZKit6f5RbYkSOiwe4sgYAX8Hujr9IgAY/p+vJ113M/JS/sUjvUN0hUGC/53lg4J261GbETM5FcDDpJb92JkU27ScYptoQ3HsfSKY4biAsCEmpP7pK7UnFwaCzgxAydVOeHv3i3oA7YKQUHXJnw4xjIV3DaOxzSXBSjWXDMAGQknw+KpHFPVjmN5ymGzLqaUhJAhbSOf2bVzH1icVDxVKn16PBsWNBqEXdxuYGtggFYCmbIPkwtXzMk3ZSdy08YXdVRz37MY3E4Ib1Rh5vFiUwAgKFYwQ/r9Kt+/PoEygBWUkznnTta+VVwdNgUWsODH7NGmKEBaM3ulxcPf/KztHXaTz6qK6oCl3oUdOYUvkDC1YkCZkQDyzzP8x1f3TtKohoJzPjuk9MrlX00K7XnVSFihCM2CGwwOknjteaszbDM2JG9lKp1UfM1GBcNIxERDr5x0LAyJW8viyeWcTrACFRkCZTmEMrdIsbpik5wWzDKfAJ+L6GD6cYlDuPUmjDOjVgQACI6xcJaFCvYGrVWNa5bOVsRRVOdxK7RulzZnT9Zteiw5HQZBsOBKq81P4BszZhTZPhuKQLWSRdBQsSAlmqL3xLgCEqSVuY6JQGYAFeEIZJqIAKMMqgWVTXVZ+2rCjztX5u5UjX1vBgRqU1g4piYYQxnTAcm/IFL1w49uV26e964A4d84FPmrJ25XCnkdBmoNjh7k6y8ZtDz1+ZlAAvRE7Pv/FsvCMA6sLbkNje400IjZDtiTZ8mBzxDaWqoT5kyRcPmipEeRx2QMsAex8PYgtIJiHi1b632HV7dW0e5j816oei7mrIRIY3MXYLGLvAqlqqCfNDX5+/f42ppy5dYFwgbgMaQYcfZGP/9E/51UZsS5dy23dTa825ac7YLCPoI1XmEzfkCLi/5m2d5X2uf430y10trbZNwgFLIdRwQMw6yHLRVDNuFaE4gRQmkgqJWWlQWhuucMoYM7Bq8FRDUNXObjJy5Zu7H7jqGhsSO+EzOZ6raz539xFcPvP14gSfr2iasVuvxNCEGNCLkKt6WxbxCVyoiiKDAEKhNuo6rWuSHFJpUM1zh2tiaIqBKOqcUP3jVfvtiLRARi/06vxYxtRWa2vWOJmyG4bd68oqfh6ZrZZ180MBAnpn/lGlxdZ3YXiN2Qg1bA5Ya5YP/tIC1OwSz4bPHdV1r11wY1mOQ3yBpJuqqkcNcSDkvvXjyHcvT7eOQVyYcKixniDuRS5LaE4qXng8SO+zxPXvAa9PX7p1BJjz/5eyTy5XTb+/MbMDFjPZG1ut3jLmnrJvXt06XqiqUJTjbZ0zNLsr9LP6rVeHASZXK7pKKRb8rt7BOVSIXQWYbc8ecWTz6y8dnXDswYn8wImKjV2UVIpYFJQgeyTgvFEEhGDU+gTJvNCeQY3LWCbdQ1G7hjhbjQHDj98MMlNrhE0fMmdgjGbBCGsohCCYRmmmu2UP7DZvLYCy+9613ClzuMdnMm7REtR0CA8t6tu54XpHP97USSCQR1bgJpdmEgBG7TxGlOOQGVMLSEiBssSNdNpaVnrKvTs/aTX5jDXI8E0KkJDW6aUWf3y2ha4594fqBA7qlFTMEsLrfLZ+2Mgpeq5Me0Ig7XmMKM+CErjhj2tj2f0rAStcq4cVsLC/feFklyS61DLlGrCshkK/0b4/KPzBtDXWeO9ettpRe5o6o1tLmuMRUysszABKAZWqfcdfubzaaFrQb7cUFM3N+riq70NKF8UvTejjGW1COqskytPkA0F3P2yTBG1lDoEmbpk9Mve3RjQAwacF7OUHHOiMiaPf6TcE6z3NYFcE184JTLqgmIqdLxJZHhyy0sxyo2DRyCGgfkbg4GMGxtoOjNIUcnSATLiDXqTUt44qbnN6D1xhak401ZQOTJVNaKK5o6eDbDkq82Kmo/V2jBw1KnBgveGLmbJ+uv2wwJ+KTBK56855nv7cjkfXxuFxYB/xZBMdNqMwRCJgxi0pE05g8VvQXHTD8utBLw4Fzz33k6n1TdUdKUKf937C82peiXuC9TiX6RNk0hmmpLlxRPiJdmWfq0CE8oGmXp922vjZxHNrQCS0DUAphXfb8KfjziN+yIO1v7hIeve3Ov62zq4eyFq2tV2vqJA0g10ZDXYodH2svvnjajWvTRE6se+z+/kZN8FRD1hLxUob0tShpPmiKamrfanyHl17atreec/z0CUdXKPW3WlT8ZdaVIIKXxIZ+bfssB4BH7564ow1paws0rVSHlhibJ96e1HtLONLPqp2MnCpk0ZhbCAAGA4ag0hzoH8UsaF0RfJF4LcQ49ZNjoGVLnBMI45RwZGUH4EOGsqK/FrO0YqejkgBLo7TdYyZGtVCnjPnnNYl4yvndzl729yNOP+vp02++/J1bHv12p7Um5EyTUUrxwwLdKFOsUODOnq2IrSo3ocodm3Ax0ma1h6LqEhw98XT0xE4BMGO7dPqUlJQcs6/WRdtJb2x2cjwT/TqFKPkkNilNJ6FlRoBbKdL9kcFrzz45bXWJCcffuKyjnvWK1rAaV50WFNAqVfWFR7w6+uC/JGBNmT/f80PVT6OrDNm8QWRPsn9JaPAFtQXZfterKs0Zvu6aa/KwYesoM6KKFKnGJX5j6gEqy5ztGzPi/b2V4MzM+sZIzTmOITyop8TwS6ysXKF9fc+oW6sBQBca+3T92wLD/Pa47j2r4m65YvtkP6kmUFx7ZLcHAEmCkOtgfm4ONgLAkiVLTI3hBcclbGgnt0OBWGp4aMCpo85rapjfR7ljcVnm6N+k2M0K0swIQfVcr3YcGP9o3OjRwSvPvXLtgAEDUkoKGdU1XyshNoAIWQyYLr0aAIqPPW4BZ2kb/TkCQo/mRCZOSHWCEtGTwvJsgYgrSRcHgNLJWy3Dpz0w5YF9I6fMDLPfMW87HtfHceTkBgqwsorOWzOs2mPDtkt41XvpVtlR3T1tJ5kO/ZBAgYaqUHF0fWzVZIe1VuXlJ733iOsvB1gPbZ1ybESFTm2U0S4SkXl4I6rm4Oymj31/dZopOETgRZ+ebtQEBxoqnuBMDZpYmmKEfGIHWjZ9pvCUC6r31nOe9Z/R7aqBgY7iXwxUCQAhgsPik7hbrFiBhLbAVnLBDYNvCAPAbS/c0257JHhCnHrQQN+7viMGshkwScybOi5Knq2p2WRqRJ6EUVwP3IkAybCUrm25sbi4nC3nfSKqKwCTKmcwjYVsmVrWVxU7+qX7tQVTF4R8kNsNAJAKmlTrAcDr8fptgQowYMW0tEgxmiv2+xjSbxCCbgLMqEWbyChnIARge8TqP2/Dqg77zMp6+OFybt/imYBOVRpTaillBkhnMBgGM/Rg+OzN1z9wVLp9vHHOv1c1EdnPw9nFsXXM9VREKBXOudXVPx73lwKsSavey9kY2DIqaFAuGpO6Svq/XOGa83/dB7+Xbh/br7iwuQiFRnlt9kUtgagNzSliWARAmQKOy5weufzGz/ZaLA/AD1Vbjq8BWuwViy0Wv/JYsuykNh2XJ398cucBS1rlFLxDRExE+GTV0n4VcHrI+lVT0g+9J9DHLWUwV4nv4h+ZVo0JokbTQjQiFGTlaADQtrBgnsuWoUS1mGSDj3ZvRB1m6IL6qt042CFGwAZDCgQMpeYCgAxVWQLkj90soBG8jK2tpf6mDgqHzajLmi/Z39RRX4tEvmEUtErZab1+6+ZB+0zBgBnV5w7/SOaas6HFeKQixWGEjL5fCcDjoKm1afOo7YMHp6XhJVnh7OZHvtxBZH2qNcZ+59pYljAp9ydrxxULVi3I+UsAlgBh4jczTquBdYJUaWzyRMi2UNFRy3l6QI8B/rQ60TQElqwoNkPqb0pFeUCCYwRGqkuAjK+ZCPCzKMof3zldImoa7fUpgzW/co5jXdtdmEg0DwEmUR3rShe8qmxDxU/Jv/ffy67bPnvspO8AQCml2ywH1ABmo1UO0myKqEbTnER/WabPJErwRHe+epSTqFsk3ABwYs+BX5su1zItiT4Q0ggRYzfGg2rzHxncGkDaZalcWZ6IqWkQQsw+oU14DQAUGDm2Q7HKMgBMAB1M3/T92+w/zWEllUFQJkFAVPRQnkt9zEt1rTZfhzWh+aV1bfG9Y/ZZ6spBF14YEE2Kng3oKBeNxD6jSscMzVHQQzjJv2H1SenSHB47/rLt+4u8x4SNmpTfqdevrRhBOMeP+OrZYvFXAKyR7/239Qqn/NpqQ/M0qvsRG6RsEJooc/q8FkPmptvHhtNP2F/UBC9zW9BI1KbrJltuCZktQQgYgiNu7cW2781bsjef9ZklaFWl1BFKqgbicw2vVh1Ac2Zuo2h1S4l1GtUulhaaa/G7j71cmTK4BaD47mvyfwrW9IzmePzyIL8EBY/Jy9lSO2ktlyYoO3lk66uOCiLNYHYBwDUjR5a1zc7/llmBCKj0CezIF6jJovRjesz1OUNpoTBFtfBdXoktBYbxr3Hj5jkA4HLpihkyfr0cBxUHF7R4bXPFhtUA2RoBXgayTcP58NG3l3Wy5D99jvTHO3cY8BNleV0u775cL6V3Fc+zvO43I7HDCd7ZeoSQsXJhYGRLla3VRK7efNmQwnSN9jkHXv5uERnvapRcQptSb7LM8JvkXu9UXzP4/V+f5vCrApZGAnMqlp9fKtShiOuUU8O2qCCBnAi2KtYepwED0iKJMrNwVm+4yGvJ7goNXF/E53+UE2R79RUiN2tCKm23X9JWhCu7RwzRsjFlhASDP2Y9xZ89C+C2nuwXcjmnuLnb+1CWYgtEyJIsDYhPpWpYUr5l04JWRFTE4EZrzqZtYRkm485uifH//tOZHuXIPI7VrhApxB8oahEZUYNXUzX+mi9ZKSUpqgZRyMrKUyzTRtOEIgSjipBffMfItHLoWCkyDGNZYW7OFYvGz1wW/7xC1WgE0uPpXg7zunXbt67eUVZR4QWFVUzs1GfbW4qLi+nx4aM/aqK5P06ufEEMf48WbQL7cs307TvadrfyPm0ZtBHJiQq0896nGGDJ8EacI8LLfyxOW5m0Rw+rrVH0uMemMkoqEtLgvJEKYbc68P2y1Rf92qJ+vypgnT39lo4lHLokQYaixiUDcqXiPJH1woaLX16abh+rjz+klynlhYYD4rh0TAqgoNiiChsk4fNMaP/5V+v2PkBrx9n1zY8UbiERUAj9+44Kpa7YtmmwqMh2e5766pGp3wzs8rephZrxpSYEXEybzz7oqO938VLdBLjwy73BGGIxuhd/n7jjLRs35RHLXBKJeOzOmBxlmGsxFxWBiLVeETk6EZrbYknP7MJ/5ULbtrsxLAAICHSZH9h6VppAx126N73v00emzqiz5gwYgtgLABoYrV3u5Z/mvrW92jCtbKXKREzFQxLWTZk6VR11xJBQtss9zVTgKEIDzMxBO7jP103Ld75cKn3aK0GDEpxblSLERIiCrEmkm9XBy9ZePKRdun3MH/LogtaU94KpeNehi5gFFlLhEUOm3drlTwlYzEwLqzeMDGvoCEfV6nc0wGnQBCNPGj+09HR8Nl2S6IopU0zX9sCVXlu0U6gtGprqqUmL/mm79YXu3MJX9na5+bFjxwqAD0us6IZiA0KgwFKrO5FrjKF4IwmCAKFIN1Y0z+v4IwCMu/iWbQc0bT7LlAoMWv7TTxt/bvSlSquawYG9RcbWHcuY2hq50YsLFOTldmUmt0qKb9TfzKMbtZP4tEXrFtmChCCl0Duv+fSjDuj3osWo3L0Th+gfUhNULdTAuf37pxXHemb0M3b9z6wa06NFIw7Ic1BVlJXzphhHqptNjhSoUFG3FjpoEQEsWeGUdt0WZDHWJu2pwmBjn68hImJZYE5wTFqpdJF8YLmTlUUAHAm4IrIXfffjxelaQESkunkKnyyQ+vdEtGs1D0fCMdB+Xs3G0b8mmfRX6YgAHDP9ul4lMjKiVqKdd7Koakc+6voU6p7xc4r/sS7Nt4qsJ+87yojI80gpqES2O6cYcwJLQkhQmF36Ey1nzSrd2888K7yyrQDaNkzbiD6zSynV0u27f8ED0z5WHDUHNSJEHPurl6+5s6Y20J39WTOmzZ1z8r559V9PNEq72LZt488OsB17XDyBak0/QWBwbqXtP4ji+X/V1QdrgqKaDJx6M2alEKwOMQDomgZ/VdXfFFiHYunSzJIdm1aFHKhg2qCaUGRggBUMhR53HWDssWxxSIRcCpRlACgy3XOOOuSQeQwg35dvCaGVQRDYkdUmzM/j3zmqTcG6LKUW65RQSjQjTL+K9EqnOd/8xF73hLBOKnFyFFMmFfUOP5gYuiIyK2ouW3Nsn7SJnm+de8/aQs31ZK4dizdwQ1Ojtkp3tbDOP2bqtYf/qQBLMes/+XdcG3ZRi4ZctDo3RQA52tJ8s/3L6fYx95//dFOZ/yqfQrZS3HhqmmIoXUPIIz72Zqu398Uz+53K9sSqecM3Eg3+CIX1h+a3/JgBgkKEARQqcIHHty7Zsnz9+ocW9e3Q5dYOBc0+4F34eQUFBS5iMvfIHYxtJiSAbEftyAqrVSZTdq6Q/3pg1LHDX77n6k4s7X71K8nUNyKZGRHLzgIRHnjmwabVVuRIqWnI080fWrVv/0mhr9A2QdYegaoCSEPLqhxzz4mbZLo05nyvjZLWOflPjTvl2moAmPLglIgQVOrWBAoVvffVA28n2POnnXp9pJUvfwU5Mgaf7P184zL3r+SigFs2neQI+po0AsVUGymFB0cgSMnIUtRSLw2NWTx+VNqgWuBrMtlgc7FGlF5SuklNvg5vu/6kR8a4/jSA1eaVC4/bjsiQBt2ueJ5BbOfySk0WKe8jHxSPK0+7j1kzTzGD8mTpcO1JbAPdaQzYmvILj/lQiznf7pOgaUCJTjt0zWwMGQiMFprrh+duf2IjAJCmlTMRmJWdpRlV9Ux2e9r1j06efN3Dn+9KdcHry22tQzXbIzeX42NE6Gx4pw3MbTakmXBNKpRK1yPhB3f8sPQpAN0Vc+OXZ4aQfOF/zj/ywU8/f+eZUjt8eJbiYKvC5o8/PPrvq6od6GAh0pHCTnmTzGYo7OTt6fv5cuMqM49oc88mhbd+8PfnP0l2jUKWtc1jqe+6Zje5O1liOqoWYq6QTGEIoIJh/liyXcev1DpOm1PCWeLRkA4pOCb3k0Itl2MnqtJhmJY8p+CFxcem28e8sx6pbKLl3+uNINKo1FN8PKRCUDiDvsvfceKfArBOGz/KW8nhmx0T7mjJ313os+oasi3Mun2/i99It481ffrkGlU1N3gYbpnErWoo5kwaQZo0Zb8b7pi7L56ZAOQLvVd9j7SeTQJWjCzD/M5tmBYAJl0sISIoUERoxk5gLZUCEe0yI7vaUa0FUdM9jsvFtKOU2wzMuOuVpc+N+M+Vx+536DkWidkC8jiddu0GKQYTcXdTOaO9xH1ydPOLLs1bXjfrvudfUqwQcTnZQqc9pgQQQwhNz91jF6uwxYZD2u4/8tN/THqx/ph2bdlx2mGt9x/60X9eXV7XoGD4A2VrsgnV4Kg0jcPar3pK5ipyv+kYNEdLKoSb6v1BEKRgeBVlUXX45hVXDk67IOzLwYPf9Sm8DU00ulTjCozSFHo5WTf1f3zfFJ39VQFrldt/ugN1DJyYfCU14BLGdgXhqIBJ3vsvbiA3LOVDiOAwk/E3qTi5+jZUitiKDkLI4NKwR3uUiovlvnhmZiaHZYf6/i7Xf+kMROzwj7YTZQy4hDFNOapGAUFIZ/UevVAifLp21f4BQb49DrrHjF1TRm25gw46KFB8492bux155I2kGfNFmqflIGxUPs//nXXa2QMfvfT6wbP+99KzRBQCAIetpgLYY8UDAoiJzD39/rjhN+2YfMMTX6c60Jlz+/hl79/4xPJUrnevgv39OSRK43dhE+u/JmC1endJ0FHiPr/ggIFYTcdUL1DFZb4ZLts5xrvgu6Hp9tF39Gg7WzcfNG1V3SCZNPkfjoRDOHJLVtXpf2jAOn7OPbk2W9crfReyF7HTPNII2Ta9ud53atrpMRtPPbYVW7jGZbNQyQsOsTN1ABzT51aCAB1wPOL5AxZ9t2xfPXe34mKjRsk2EkiqJkwJvpWIfe4WAgcdcPDWeDL3N/e/820r0/W/Qt38bNSPzh5pcUmlXETy4Mgv4l/FCFZcl+x18si7y3S3+XM6QoAaAcLl/na/44968uyzr/ph4BEDS5IBYFXp5l5VSu4xYCkiJrVv6uQ1dtERx58QhKaVxc5MyCBI/Mpt/+++m8cGvSY4lp+ZZPFEcyJj+Z0KYIvhtqHB5us39T+0ddqGxgWvLnJJejWh/17nUGznjZc1CIvD1/Wftm+VSfcpYJVvX3lZqeYcYinUZSqnMmE1QIuo8s5G1kNpWz7MZJeWjXZFOCpQpzVAYYiJyLkA+DWsCTTNfXpfPnfzFuH8ADjbiluUDBjMbEpWgmvTbHJBkZ65heHkhfKvY899qF+HTjcUT526Rwvhikl35gZs60D6hez2WKyvzj0sWbJEc6ywTvVp7Q1cRNNS71Njpz2Uty1YPcxPMBrwl9O5RRYGIr82WHRvf6jfYSoFAzmMYCuXN/Rr3wMRyUBh3qMBobbEC3PXkWSv926UYrgt7moHw1fsBs2B21p5j5BNJXUCwg28b4sZFbrqW1Kz/cI/JGD1n3J9x584eJ1fE2KX1WEIgK7DS+bzi4a/kLbls+HYI7uJiD3C5TCgASmJ6rG4GTEjohNklvF4lzmL1u3TQc3JLiKmxOkRCUJzh5b3NryXN2d8RbGy9EpKy5J2HY7QhQMvDLxw1YOb9rTvmu07um11Im1/QfgKQPS43Kk3O+69915ybCeLUsUzUg6EFFlZ5VTfT/zim8XnlkrrCCf2P1lCQGPi3UItYmWwrPq1waJ58+YhRzkVIIIJ7GhfkFeJ36B1+WLRt9KrP8uCautGNLJ/GFJBDzsjVp/c/6B0+/jhsok/HKj5HneTqA0MU8NBy6BGolLaV/d+eWS7PxRgTZkyRfvRLrvGT06r2pJSjawgnZAfVqt66EVPpUsSnTJliuaUV1zlDco2YAUoilbNTbkVMzSdEHDRQnVs/9f29WRySCtgjdzxR84BodDt+mrR/dOfzWG8JqSKZQ2RhIDaW/0SgLDh7qI0yt0Tf1AAaK8QaOaokFcICBZ1TKRDXZUGQHlpZ9OkmF7XTr57v7X+qqsqBLk0AlpIWd5RibEFUn2f6sSrQZcQgFKq5tcGCkGkIlL5SQDEWLvx5/KNvwVggRlVpnditYlvhEbJJQUbwHeGNyxbmttLr+G5Y/X0xphxUNOeE5ta8lvo1Kg1HY1LMipM0akSwasY+0ZDep8A1kNy7mFVMjBUibiF08hoEuC2lNqPsp9YNPSJNen20fvx+4/WI2qwrhiJSEsKs4IZEJIQ0Cms8rMf6/DAU9v29VzSdZWlq7i7Q1COlE19viUMQCOxMEtxZcz3l1msyb24mPDl5rVtLU3T9iR+pQShTIn1+xnZ/2gjxQyvENuS4055rZu1AHNh2tZb/ZxvZm3WsgWXr2XnIAXAa3OotRLXLHvovX8ZhrZ7wM3CNjXvrx4/YgBCE8orGR2z82cveXJGGX6j1mPp0o2qKO/RkM4WxYc71dE4RfXgyGYYQT5r/X/fOz7dPiYff9Pmpux7wmtLibhqbKpRif1fWChslvb5vV8b3fMPAVgzFs/wbnP8YyydC3eOW9VXbSNACHiV/uWQDgNec9I0NlZcOTjLqApenR1RhewwBEfJoJSijls0+4XguLQ58th+7+ztFJyU/nzQMmOVDkGCkS20igqHPwUAt8j7MU/QUpMEpGAVYbXXbshRyiWdcMs9DrYz4AjV5rDuvZf++ND7Z3Rv3vVZmVSM1XCJlkQo4DReExEAAen3FyTupvje0d222ZEhQgBeBe7gyZ6w6NHZr102qo9hKZWdtlVIBKFUScHWUvu3AIpmmtA6sPZ9hyYdpihW+M2aUsjtd8xblkufw6YA6ailvdfHE8VQxPAqlUs7QtesuXVUWpQQCcbp7Y56yyfFfGi7qpAbzUKwDG6xxQmO5ims/a4BiwDcs+WLk8sQOU3+f3vfHR5Hdb39nntnZotWXZZ7xTZgTDPGBgMBgsF0AsEmhBZIgARCS4OEX+L4SyWEEEpooUMgsYEAAQKhmGqKbcDGYIN7L+pty8zce74/Zna1knalkSwbAzrPI2RW0pRbzj31fTt9Kc7cPWxruz9H7rj6kPO2BV2s0c82HS9t9+icFlWOF4xL1Lv9Cu8YO+uWxp2xjhqT9Qb84CaBUEjy/d2LB68BgIV/ebS6rCD2aJFmmzWRkr2nsKqrqy0DVNrj9CAzElIUvb5h9QEg4JYrZrUZr3hNTX9BVBQEopo95mg3O3a1saZqakTr2F5G+INRkcJrLzvyjJlEpD4tHTLY0Ah3x4lgUGO0ZODnorDCsJaWhKIzH/3RdavwOUvZddc1oCB2a1yizmDKGypmv1FduwA1O4fTgmWnBO0y+M2R368ulcV3hW1lo3OvMMO8HVeJb0wxr568SyusH71wfeXKxjWXNZpuLBD0MRFCrnixkkufCYrTvuLiiyvltqYLI44uzGUspa1W7d9GGwLJAuNJ67gpc3fWIopIC2l1VcLgCJmvPvzTGzIV9ececuqcIUb4kX4CSspwryks8mS7TjUG0FC3bZLSOtx+ZOPNdUMNKUUwxULQrNWoUZvTMM40uLzf/CmVQ6afOOHAaZ/8/vE/XHjsjFoASJEcLYCiwAQdRNAC9UNCO7+kAAC+PnnkQ2/8fvYTDMYuIdOOf9UJh+bYRMjppFBrCyCDUeBylGobL6z61U8GBY1lnV964LNlMF6mfHWy6Q3nAaghaeqB8dTWi2bPmxfZJRWWIIG36j49o0nbU3zO4fwHvdcKj3AK20YXDr35tfNvqg9qXel35n1TJFKHkUKn6MrkPRRaTNqgC4v+PuzHN+609LM0LGZ4p53U3BCzxOvZP7/i+HMaKytLflUUKrjH4WSv4ZNwVRUz2O6mluvgtlezs/+MX59bmf3p3LnaMEnsw+C8qEAZNNfMHLDT1DTQ500lnnPNXW8+fu29L/9hxrVV2QeU6zrjXUnRXPTs+U5zl0XVwRtgfx764cYZNyaCdBzsLBk5a1bS2Hvc35MhWi0k5XQJ08Cz2q8LlE2Jg5qf+d8ZCFgF/PMTL6kbbZXeXpjSDTmTI+2CaC6A5anGU36+4s5pu6TC+tkrN4/eZDdekDDIzIeSkK1NTM0YLgseW7Dnja8GvcfqGSePsGz7/CgjlK94MQN7TIBjEnNZwb8aXp83f6eGFoRoBLNjgdAPtLbKdRe3/53//eT+9ZdMu+w3k/fba2Vv3beioMDVTM1BEzQFzKpU89oCjWS2pkloPZCE3Df7d199dKJF4DFBc5oMgDWnqqr26lQFzZw704grdXhdV+5JtvVFhBR467d6WKv2ZZRhDz76gVsS/kcK0MReWUo6nsVZrR9EDLhAgQuDk/Z31n3zhNFB7/HDYd95abCIPWPmIl9tX/LAjIRFJXWI//DABy4t36UUFjPLJ2s+Pn+9cPbtsgrax4AKu2LNiMiQe2g82QHvIWjDhrNDKTUBroYW6PSYlwbBNuhTMWLIAxOJdmqswwyFP2FCnVfIKhYs+9NTObHozz/yyOTxY3sPQx5Dh6Y0VLCGcQJKIVoOrxw689ABw2cWajRmTk5TRj9pqtsve/1ZqriQNQ/pLO7B2SCyzFCM5PTp0ztVcW+/sW6vRlZTVFfrRrTuCgEgDK7iPj2VHQ5QGDriITssF5NBrYd3hgvS/z3fCiLWCKfUeLVh09lB8axmTJmS2K14xN/JwZZWKysPzDUDrBl1Qh1SLRpPEb1U5dArCuvIp34ycWV82/mc6cjkTovMpGIugfXw86f97sOg91hz+in7oqHlvDCTVAxA5R8AwYANdt3igvuH/uPJJTt78VR+Ym/uJ411BQzYrBYGrS3bfrecdIvSdYHrmYQQbIW3PH/1XTccWjns2piiWgMeGeq2VGryJ0vfLEz/ajQU3p0JZQwdOHKjtU6RENxZGGFrS+25jQKVOoOt1Rl5pLeuDEfpoQpr+hRWW9lt9lOf2UWRu+NASvrxLM4DdawBRBQE1bactfa0k/YLqk/+c9L/mzfCLHhMKkZecMqsA4YNCtdw8sKfzP3rkF1CYTF/FlrauPl72qKBmUB7O+XbbpWiyOYPS1Py3qBxgM+eey7EGzd+N5zQoxV5CLUEzqXU06cNkmFzgTmg3z92lrLIljlz5iiDaXG5BsqN6JqddV8GMLikpNnQOtAvk6CINrmYiNRzP7/rjsMqB10b06hiEFjw5NtffX5AxsLi5BhBKOgWhLfmeGdlJMf+7nuTa5zUtxp9VhCirkMJIILWqI1IerdPRXVU6C0DyufYUTmPfZaozqZLMSPq8mjevPk8ns+BMLOIyJkcHX5vsSvW+huxk5gAA4rRQu7EpzZ/fIYg8fkqLAHCYU/ecWgzEqep9vUouZpvCYg6nBptld/+0UX/CIgkCtBvfzlF1LZMN9KAkxL5alAhNNBisO0OHXDP0Cdf2JDlUu5UGJCCgoLHisicbZYXrtxZ9yQAk0sGNViO1l2emARsVUqu2by5wl+I7nM/v+fu/Yv7nz6OrJuheemClUtGpi/jJJ1BliGpO3VsrkZexI2rZt8Q2VS96UcN4EHpFc6dZglbkziVJD6Z/9fnV/VpqI6y379f3EYD+98dN5AQAIgpv04hQCoGapunr/3+gYHpyh485TeLhpuxR8xOLeJ0BoahDGFUOfUXnvPf3+zxuSqsS5/7a9GnzZsuazGprEMZQ44mTBICZWy+/k3rwNlBU8Kbf/TjAtmYvCSmUEkugxRAbqtPnlaTOk2qIgFdGHrVnDTyiezNtbMtrXd++9jcD//yzBlvXfvwZzvTwiKhm0Gw8/OOt25+BiMqxZ7MXoEfEbmvznrw9c9ueOaKS0btefKBg/d9LxP6UGpE2msL2lgttcqrsN5fsvD0bdo+sSUddzRkKzNOvvXvW+gpl98whHD61FNuKTx4/DM6Zr2chlDmPEqFPEAHxDQG6mTLhavPOy8QeioR6eGi3z0FrljaVoNQexMrHRtAs6V2/+/WT36YXms7XWERCP+tm39SI6dO6DQdza1uWjTJiX5UeMs1My4O1rRKhMTbr5wYsd0ThVY5zdsM65LX/4yEIZp0UeHfhs26p/bzXDSaNZTWYN65HqnjolkjX7q/bXpHA9Akx/35f38OZ/+GoxVmXXVT/U1XzaoHgDvvvChCJg1PK6ugr6RcylmycdlDM4fUJZou2yooKggoU7qp0uHnQ9wJ7RczWAhYrrJHlBTPU9wXwconFbNuadQDo7e1hESjJM5vtLLXY0guw7T1qbz0w68FvceTZ/55ZYEO3VnuaLd1SeWfExuMRkp++4hHLj2YPg+Fdfpz1/Rbp+2f2CFhtLKS5ok7CEJYAwWu8Z/+dRv/F/Qey666sMKqS/wwohFW3LkrRAAcQ8ApkE/HKwY//1VdrErpBnAe2BXy+c79WJAShFXNDaNfnbd0ZGfXDK/eFjEI/bXm4EX0BEgDbscQpsCy1aunr3TsAwsEYZDC0t1tPjUWsm6FIWRXrmwBY+2+oYqP+9RS5zJi6L4vuVHxtDJFp4rEq3ZgFNooNptTP/zwxz8OTOwxsXjiAyVszgsHSfJoRspC6ae65tJnP3sutFMVlgThtdq1ZzuGuw87Oj/WVbomSgPFirYOsEr+8vwVzwdL4wsB662F3zYcPUVpnXPMKSu0oaVAS0hslhHrr+PnzLG/qgtVu1SjiRId5oOAKHPjcMUbDRIZSBJFPCAOe0rn1zRN7XAxdQYv0n4jaIB1RzzMqx64rnJrU8M3K0CbRrH11zHF5Se+fdtLL29OpUak8plvWR8NNMOL7/m/v63vU0ldnBd33eXomHVzE8QWFqJzNxuAgoaV0sfE3n3lpKCT/NSpV9UXUeHNpsPJtrQ9+dYEowbOyb9d8O9pO1Vhnfjfy0c0IXkJEwUoryCYYAwwQvd/dO7fA2d2lu+772irtumyMEPkS3q1WqEExyCwJR4c/vYHC77KC7WxpbZOMBIdFp0QGMjirX3LBn1zsO2+H/JgT1FPZG1LNB4xr5MWinj1FpMIRQzuVu+4lKqDhbVq60qYwJ9Hxcq/vviG/1z18qxHVhGAGOOgvFF33yIkzXCZ3jSF1H0qqWvZ7Y1F8zmCRx1TZA737FBTGvhP+LGskEYoVNVy+WeXfScwEmz/un2fKWXreSM7A9gJZpZjiegSp+EXU2dfVLxTFJYEML962w+SBkZD6awHzL2STQIGKLmKuOT27vReSTt5SQw02uHOx4AJEAbBDtEKp1/BnfiKhzbWNmyx+wkkKAeMrYZe/uzM+94dIazvlipe6bGfMmpdNfnGN/41LG9cTHMpgJjuBsgRg1mQ6GBh/fund2xbeP1TT8797T8+TVd0nXnNt0sFeHJX2rBIc9O+lSPedblPXwWbBIboX3BnyuR1ZPrY3AJgai0mzRSUMqA0I6RxsPXOB2cGpbl//oorUv0i5Tf0S6HWq//rLHFCgKPRYukDFyabvk07Q2H1e+CciY2cujDoSUsQgLJu/+Ds29YGjl0dvN+BYUedqxz2II47iV0JATgWQYWMv+1oJNEvgvzgoJOdEBk13N5NJ6DFMD5RAF6/6bkPh5cO+GlMow5CoEHZg5ucpkPyzmEEY0mQFEA3+pOJzVg4UOvMZ27TCaYQI71Mc75CRAKYl04dOHxNnyYKLqNeWPCpMsS9WnpNyR5GXe4x1gQYGhBNiR+uOmjfwKih78+47c0oy3siWa1TeX0iYiiwaETy8iGPXDBohyqsw2fONGxyftYSFqWB+OQMAZnCB3UtpfcFvcfcuXONSGPyyphGuSaAFOeP6UvAYEKK+N14GA/0LU/g8rMvV9FQpLG9tVKgtDpw8JhP07bw27964Kndrchvih2VSJhGaEld9eR8tWpC0xjDp/7qrPKg/fo3TMvt6pemXHdBYYN2L6gV6BQFUzKjwir48KKzr9rSN8vdEyca+ntC4DMpPcZz5I3DEzQDMQdjZFPi0sCGHIAibfyNbayGpLwKMbORtYY25R4pp+W7O1Rhrdt97ZGC7JPICYbgJl3tlMjC65su+1tgVMZhv7hsGjn8DcePs7NADkQBfxFrQsKgZCpqXL/Pmx/V9S1NAIAC68Y2A0YEoXlzhUpsybKA9LmDjrhtpCH/WOTqhMHu3k+//HRlzkXCeihIZLoLgpnyxK7T9amWamg8o5nVoYnOSmOIQLZ2h5sFb8hOWn36JLfsOe+DTSoqb7UFseEX0+Xk6/SZdsAM2PjO8sP2Dkxz/8H3HllbyPK2NCdip9qNveQKa+d7hz94yegdorDum3tf2HXiVzQaCHfZTeZhASPmyBfvLD4oMBX8yulTi9Gsfxx1OKoVQ2gGlDeAmtsFDQmQkmCHxHPVZ17wXN+yzIibAte13/A2aO3GqrrN2R9fccUVqRt/ePWfJvcb8uMSK7JpTeOWXESY5DgYRMTItHsEXVxG58W6Z996zegGO37FFiIzU6+WJ9tcacjVh+054R3dV3/VI4mXDHwkaeIdKdLUYJTHCGJozQgR+lEjX7ngzjsD09zvHh39QMyh+ZlYVk6X0PvOzEhYGPaJrrqUdoTCumXD6ydXk3OU3Sk9OWVKoc2Ubh5DkRtPOfni4HhPG6rPshx9WDZ/CrHPs5a2tgBoEEgQWkyuVaUlN0358Y8TfUvSE1MabrNWVZngJ3ntSkNMa9mr1z/RoWD3yJFHJl/+5X23HzRu/CWuW7qp/c9vuOqYUpI0XOvOG9pzKBkmiLym+HPPPRdauvmzn2/Tajwjy4rO0c4lAITIePXX5/xobd8M90zGvfxyjR0Rf41LSnpUg3k2ss/BIG0Nabunltx924lB7zFvxh+q9tLR60xXJXNen9oqrTgxbNbn7v/QeQf1qsK6Yu6NJRs5cUlSinCnmRz/IckUKCBrzvy9rngt6Hm4cvrUYdTkfD+i2MgFdkEAtPIi8MK3rpywfGTk6/Pe6luOWf6gVlCuqmn13QisNCIKi/Phjyutcce5s7b9eMaMDoo/op1+RBiUBoDrRt0oa9J5IiWE2z58bMbmlpYzGuHRoJUrnShVqGvtQaOMdRh2uXFi5aCnaCfDBH3ZpOGkGc84UfmcYXTeX+hDxCKW4phMuj/acM5RgfCsNIA5oy9+LuaKZyBEl4tFM5AKUdlq5fxw+uzZgVp2jAALD/O2LZ9ey/bBnFmKefLbTIBBkAnePCDJt9LEicEWGBFoU8O5Icfdi13O7RkQIIQGM0ESodHkNfGi6F1EtF0gbiunTi1O1W8YWhAiti0LdlkZmkIIb6upt9ym7FfreGRQgIbq9N+1H2glmQwAcAG3EDDLSlXSsJxqw0o1hAVvK4nwNivqKhTXPzLrhhpCsF5IBhBmFY8QOF2MFQYSxWWl7/fEnUo0u8WG4lIvHQ50pyMz3wr81u3Xjnlv5fs/q7aoQLhAmaPf2t0o+N0WN3FBnaDToXUbjPAhMvTGH6de/eYc3NXRKL/0G+WpmsbBppbaBmCYUtckm40azVFWbZ9WpefLaDt/jgugMeHNBQDDAWCiQ5m+dNu9vQmYhQZgmjD8a7puwMExADJ8IG0hSTkOoclByu+ksS0tmmMxrB06MLFGKDajxVCFMXaVYqGw9qFf/K3bbD0TZ82Kr5h68G3NG2qnRh0Uqfw2h2dMKw0zoSbbKxrPAnBzkHsMmzIlccij3/3bu3btNNekwkzbXp7gZ5I0LKROeNF+5hAAr2+3wjr9mZ8MeKN2/SWuwVbGZqc8POgESAaGsHnv0ov/+UFQ72HtlCl7qdqa80IuhKcL8+8KQYAtmLms6O97vjZ/CbaH4lgIiKZtPyhowRVoZtdkG1bVVkTAVonLbSIwHhVrLg3dlcLPvcWZ2UOiYwJqGNiU0gxSjiZnc3kotbLMcpv6hcwPSqzEgF+cUD/ePnaDJGOhIcXrsVDo49dmzWnOd88IO00Wy1RCijCIUEy07sw9J69/Cw9138U0jD2Edsw0NHLQXkKvTa1j9JWZzUN+dcYVzUqNN1xePsQw7j1lz8l33XzR/6vtd/kx15L0quTTwHOFCi17DRx6/+iJu+XsP00tWHGN1cLnAnBMxSAClxFEMRAC/Gu1P4EzhZNMgAAJgB0FnYVLnmu2O8wlA1QHkBRIb0wOnpUA+xTankHJpFI+tAIDJEAby0H3Dm1KrRZgmUrBcrYSMRLlyjoDQI/oxZIXXfWG9btfP0Ip/j4x58IoyFhLAkBIs+m2xC9a992znxt2z8MrgtzjzW/d/VbkwRmPuZLPh626IGAl2BZK+jn2D+pnz3wHM2bZPVZYBOD9+m1nO8LZu+0rcWuJbPamFoSKJH9yXL/d7w2a/ea5M421P3r80pjDo1np/IU+7D2tUEAqIueL/fd7ENuJwDD3sMPCsmbLiWUpDHCVl0rgJIHAeXXyDpOkd96xBAZsdDBhPeO0MOHT/iG8ODyGOYNiWGHqM0pSrh1JOu/v9pNpD0+oKHp4zjVzOmzkA0bu2bJ19fIEgDARkCS96Pn/3VfVs5iY2J8FMjXCXSqrVsuIRA5c2Cvv/3UBlLuggunkA4oHzH9h1gNbbsRzmHTVMfsuIuzJqlUrFoEw2Aw9/f39T/nvv3Fbh1stPXlKobGyelpxnCpdMCgrM8M+RkG+pUR5LP1u08Cl2u6MHh2f7KONkMctyZphMLBkrMBHUaCJGWAXEAIxW312ePm4j9/r4TIbP2OGvfSgA27TdtPUwqQYDfa8Fm9MtO+wt324cIuzV3z+B5fMnj39pzNmdA1LTUTOfo9ffvvK+JZjmg09mNOZR8rtSKYgkCL7hFEtKw5bBbzc4xjWoc9fO7RaJ8+pMUhyLtuxHaaz5WgeIIvvvuuk3wTGKlp73WuHy4Qz3fTrGPIrYoJ0gKRBKbcs9veht9yzYXt1xAjE9zCSenebNVx4CUkNhgLgetDXO/1LKUC4GqQZMqGx96o4rnqjCg+9uhHHV7egyiJrtUUHrQ+LW+fWNz8/YdY3D2v/XgOKB8W1EEkfO59HhwsXPXvXwh6RXbBj79bdzdcao+hogd50/qz6eb9/4v6P//r8f56b9cCW9Or/zDROdA1ZBuWtKykJpQqrhhUU/nnatGktOU/bpvjeRhIjFftzBo9HT4Gh/fnMM86c83Pmns9b5/fr/Itar5F5Bgm81T/sKSvNmQ0fIfn6g9f8ebsYr/d874OPdEnRnbYBlwCwZK8nXlBH7E1ihAAYjvvtifduPjToPT447aaFu4nYPzIWLuUv/2bW2GaJQi3d72L2TKvHCmtbzcbTbLh7oUsESwKRQDGL+dMqdp+jArZOfHbTzCLeVvf9aIorNNoyruR4LUAKxCPy1fKDJz7eG+aPrI5PjJCo2NWYDNIuPzPgmAQHhFGbbdz06lZcuaURJmvYmlFj0UE1zU1z9vnJcd/M/nvbtZuYOQ4iGK5uItd9tyejdfdPLyh0HT2kJ5YDgYlEMNDEw2dOH2Da7nlKebErQzAG2Lppt1jJ71/8f4++n3fx1iYnR4SIuYJB4G4kMEG72JR75Uv+5AsG6soNLCkMtWFND7usBxjmXHd7Szu0hpywzyN2SL4nBIE0ebS/mnJay64Gojb3p6rmH1TdfV1hsPchfXC/sfdXuPSpEF2Z5gSwxjZWxw5JrDq4RwrrpKd+3r/OaZ7hWMhNe562q/3v0tF2hWvc86fjrwls+YTmzj/WbI5PI+ZMvVp24K99ADduUh0VxW4v+eMd210kyswkyT1KMoN3ueXbuojJ7/B2JKEgofCjt2pw/rYWb0BcjU0h2b/W0Lee9pcfTM2cjxr1WqMJRCg3rBVXTTujR7j2pmgYDUkDmbl7W9wzkoRK2GaQeahPJq9ISjEGrAEiDFBQ5Wb4ZmXs8UC+zCYzKMR8rOFqQBM0YRdUQ92Ya9+QggAkGGvKLSwMGVkZJwK7evOQaFGvNPcPv+2+TbowcmuTRc0EnzkdnCMQ6ZUTCQWYLfHjm5547big97jt6KuXjTJKHzQcrfKnJTnD6JMIoTRB7vkXdVL7JfLYS1jevHFas3D3d3UnsQpujV1F2Xi32Cx9MujLrDj71EqsWnNhxKXC7BIfznMrVwrYhQXPRv7vhy/1hnX1wWH7VyiXD1bM2FU1lsdC44d6NcMBIdKk8JP51ZjSYoOJ4GjGFlMMWFS14fqzbr50JAAk6zY3KHBLGEBUq3lnHnVmjwK0TfW1A6F1SY9GmyGSiVSXCuu4P5w/sdq2v9sMhiRChYZbHI3dPW3PQ697bdasvDm3jw89YKhUeoKbXjjd6BnaJeeaWlFzlUn4uCKEOiFbCQUJ6C/k4ud+/uDK3lpcW0ft8awj5XPKyJ+DZl+ZKABRhwpp/ervbTp/eiA0ByLiieV7zi5X5sckKH/4IONZaRAnj3g99No+3VJYf/ngiZI4qzMShojkNeXSfosAIg47Q7T50Nvn3hGYbl6s3XhquMU9rH3fUZqZyPvyViMJQsrEZho24J6B085t6Y35KosnJ4dsDNK6e6l6RenF5Z3qmgAtCIoIWnqnUXpoNDJ1eJn6lvS/A7ouEJohtN+UqhmuAPrXOrh8eT0K/KQHa8ZWtvdbsGXtJcxMnyZSqQpBdtTRbr+C2OtE5PZkjFytRhAjnMl+BX1oyrCtdaqwZi+ZbW2uq7+yQaAfiDDA1Q1DpfG7Q4ZPuvr6713daZymINlyiEyhFMozTUh90SvgvaSxUIBtCbxSFoHOrv5ngDxonV6LYBz0j3808qjBd6ak2CykyI3oqz3rC8zQimEk9WHO8tWnBs3O33ncz1ZUWkWzDTcrrsSURSqSpUw0o15gGBOdlLevNdd6m7Pq1a9t1YlDucuVCUAIGK58t1gWBW7BWX3RjBFmddN3Q0BI59C86UJcb9EzUgagywoeG/Hzk3utSFSxODxMZGqiwJURGq1MJETpnizPkBbMmShKJqJCWQo4OzbVQ98lPb+KCYesasGkpmSmkbVZEjZDfev0v1067gg8YEfBTeXS/Gj/4RPf7qHLLMLS3E8I6pHh4iXcRKcB1Jv+9di0Kid+WkozD2O5YHz5wIt+Pvm839x18TUNXRgHxLb4mqW9ZBDnCSN8sSwu9lwvMLaWmlhRYGVtbkJYcaJfUdlbvQ2tU3/iH95wS0L/TAnmdkn/juVTzIi5Ooy65u+u+sGZw4PtM4WRJbvNKWdzaasLxWgL0NV6Q9cg2gr7mxMe+t5ugRTWW/PmRT5K1HwrFUJRl1XtRDActvuHih98J6B1xcyExSu+ZSk1wXXz9I8xMhFIIkIqJFcmSyruoYkX90ql85Lp42KGwqEZjHLNARWGBxxPjHS4BYIZUnnAdtJlkPaQBQQY0n8Ng736NJE5UHoeN2MAygAKWxRO3hAHCc9cBwCh1KCNjQ1Hz5oFbTI2jSnrN/vmC6/e2JP73P+dIyzXtsd0OzCUnSUkxPL92n1z54ah6dsGaNl4M/rLnx556ukv/OrB2TNmzOjSglg6dY8ygj7M1dRKikE5HuQLFNMihkewAsLSyhA+M2SG+p0MAanwyRHFoz7t7ftOvHiiY/Xvf2cqbHxMwrPy0iUW7YdVwytvsRx1gPj4s+lBmaj+ffzPV1SYJf8Oq+xakzwBIM2ol+64LW7jsYEU1hUbHt49yS1fay25yhMb8FVvsbY+nGKM/U/Qw6zqwnPHyPqWc0wXko0sGu32SQPhYV3FTcEqbD0y9pkXFvfWJBnrQqOMpDtes0cLGpTHI235ad/lSRYKNJdJNFdIJMokakpN1MQMVRuVdmNYpuosmawNiWR9SCQbTaGUKWBJgkmEnlaQpUuFNIAJ9UmU+K6Q0IwGU4itTbWTZt55UbSkpOTv++2x9wM9ZgsqKChxXD24p5ueGSAp86JKvr/hVas0Gr3jsilTT/vwT0/+7ocnfi9wn2BBsnhP4WJ0myZ8yuMBfEEknSV3LeCj8jDsdMbFy/RiVCS64PpLf711R9x7yDMvfqr6ld7fYpBqr0fSoQ1CKypNSJGk2uZz1l38rVEBY1l6X6vfvwtc2pRxZzTyQtyQFEJAnzL8vvNKOuzd9tbPkAdmTCOLBkJ3MfcCCLushpmxhx+c8bMtwRYx05qJE74ddfU47WcHcjocmfgYwTFpidu/8P7epOkyVPJIqURMQQPdiGExvNSvZEZ9hcRfDqrAyogFUzOYCBUt+Oz4TfZvYnXxeqlcSEUsSHHYBUkXZjlzkUPYQznuEWaKDwy7MHQnh02+h1B+vGPIJhtljkadKcHk1bOEzMiofoMPLnrz4vPffwOzezxGZnFsT5lorAhqfeYcZ6IiIsrJHHTruf+vkZlfe6YH13Wclq8XOghJ341KN8fnOfs6eocZBNbWQwCBG5/yU2ZxVgyWAl4p3dRPTBDMaC6U+F9Z2Nf43m+4SjO58i1DyB3j5GoNOXrEI05N/TfR5BwslIeOktGZ2WNI8NAckrx3YvGnMyDlH6C6DqsVDB/+UfknG56rR/OFCh2LzrNPOmZGvUEHDNXJSQD+l1dhXfDf31c4RCfbkgTS6UFqG/jLnvUQyyV7F+75xAcBx2XNt7+9O8UTZ1uOVyjnxX5yK0MioIXIVSHjnt2fe6vXSDN59my5+ve/PlwiK1ArgisMFp7rt7YshPvLYohnVidhLynee/juNx5WqhPP1TCw4qQjK/XqjT+hJvdyQ3stJJRGggxQSS7BYA2EXMZApbDSkhmlYBCV1MWbItu7spuaGkcJcKyn1pUgAqQs0vpfkqijm9dT+rN1N1wVSf3jxYMgoR2f+Y0FoMhDRG1/+HiWi2/R+j9k6dccMbMBJujAGF8dDzDTSw5pQa1lAN70EDNBCo/9uI3HTFn+lq8ZWAMkCZ8Uh9xtkLAUpPbLSUJM60b3Hzp/8Q6Ehh5x1z82rzjsoDuTTt2EcBwhEl7YglTr3kjHx1kCYQ2ymxJnbT77xEcHPvDUmq6uf9fEi539Zl/2j0i85bTmEMozGrH9gvc1ftISpXU2jps7d+YrRx7Zmi02sn9vecvafWrh7o1c/VftrmsqYDCiTzx00o83BlvETKsm7ndmkc27aT+GQ51wGRIT3Ij1IQ3u90+833sHy7J7bhgacrCfcHXG1O1WBowZbAAf9QsjTt7p5I2NgFbGPNZdJORcF6P//eK2TT8///rk/96fXFSX+BprtOGd7HLLpDNxAghx2/khgomceBfdk1RzyzBDwMw0u/fIfaXCOXM+lmgNs223yMYiMgqjd8XN5jmsoZUGO0pQAyjaIoTVvkk9nVMTvvqSBWFikmzYLSUDW5wLQgkMV8w9diBNm/HYpBK8PCgCSzGgJFuu1kPr7bcmVdnPaMXK0JqhAUuDldYQ0iNi0wIQJiCMEGzXBUstV8eiqQmNIlkVJaHChTBDEtrVG2846aQ1T1z+lx3qlhaPqXyiqbH53Ag5X/eCsujYAS4ASEClNMK2GJf4dNWpEOLGrovLgV/gsLcvpifeANvfyJsV8YPyCgwmPfXm2sgAABs6KCzNTIUPnHOKGxGFcFWOYyrbjiVUaFklBT0TdCmv++aJI4148hzD9dooshtpOzBSaSAZIpdi8s7d/vNKr/rtoXq1j2GrYQBDE0F0BzPFL6BzogIvlYc9d9IHbCpK8dZJg4d+sDTg5h74+3urN8ybsoBr418jpswQB/FK0jkJreCxTbTpWqWUQXq7FMTq1feF//enh/e0k8nt6C1nAIj2a4HozfkbPGtWHMCT2xfhJqycPH5v08WlXi9/z5SyYKC5xMBjg2N4oSjtxoHKHRa7lxT/c+Zj/7l9ux7Ti+iAwRj529nY0dLv3qeb1k7Z/6a47R4cTlKEVUelwtpTYooAUzElGu3vfPbNYx4eO+f5LntVZ8yYYe//8HlP2K79jRaZxxLK8I4xGqDGLGv44BAA/+oQdP/hi38ayJSYkp9UrPX6AgTl6pd/GTp+UVDryl255tyoi5HK75GnPOExgtf9bofku6FR4x/t9WyMSh0dVZBMXjaPuhGfJeW5Y5uKTCwvtDKLXAIol/KjknWNy7qVGBJeYWimTALBFScxkAgLbJJtcYcU6wbpmMntGaPFT31QrEG7ebwP3F1dkPkHax1ev2SexC4owpWHmS5XatnzLnfBjHUlJpbErNZ+Pw0YoJqYEX5ve58xTXK6M6szqsaL/6ZM8QKk8DRyrm4d7R3SmgErxePlqvUnB7ZIuf/cchYfSxL5XSy/L82xRGizUMccPvNwo43CIgD/3rxonBY0AZ2Vtqczg67WA7SaEyQFDQAbpx04JJSwzzPsdlhXWZWu6QQpC0LShOIi66aBDz/c0puT8dllZxWR7U6S2fx6HHy9MnnKaVn/EFYZMvOZdjXvFit77/ZbH6kP+ixrfn1lEVqS+wjqHE4n57mhvb/ZXGGiyhSZMRVEaIG7bvqBJ9RvzzitW/J+sZOID9QgiO5WNWSNq5tKRTbXtYhdTVnN/dWvDGpOHG7BQyiggOPuKRDKrFcSwJKBYdSmLTQGQkSoYLHs4GnjFuELKBPvWuiwlLfGLYoLhTagjdmROMHeYRZhCKPZOWfpdT8N1GP43jl/2mCx+Xwh6y7zGpo1ksRTKidMHdpGYTEAQ9kHJaWm/IETT9saRChWYlWDMWhe0EFQWxu/GdU0QknOaQUyecB/WgCWFLAter0xonsdp12uXrOPUDQK7WIW3dmTrkmYXx6BkzWLURZJTjnzHBWwTIwIcuHi42Vdy+TueKRpC0b7NV1LS0JISu8hmIEiBa40wh+NHDlyuyys0gH9xzK4kKhNvLgnwfcwN6V2OYU16M03h5ng/Ul5bjV3I0tMxFD+4e0YhDfKI0hkpQZDmmFI+cr/O3KWiy+o1B9ovQ5XvWSSaLM/MvZFutaBAa0Ylo2DQ48/d3BgKwuRp1MOkpSvDy/9XTNSQo99q+HT8W0U1mU33RSqEvprkJTftEj/UwikIF5ce/5tgWJLK6cfUGykcJYk35TM7TJ6cD9EiEvtOlG6eb8XF/eqdQUi6M3JyZRU5T3NtQgGWqISr5SEWk8CAZSyWDmxdMTSoOWnq6cdtj+v2PzTsItCFgzuho3FvgvqhARe6x+G8ueGBMEA1Q0rKn9z+8cqtAcxRYm52xZWm2cViLAZ2eUUllmzaW+DMcr1S2eCxOkofbByOiwCbKq08EnM8mO8XgCrVHMCTK9+kRuFJt610FFReUeC2EmHsNvEj9qFtwsYltGkzgxaqus0FHzYT8sPqavFxQBMIVxOHdNGYW0cvGWkS9gjb9Y0XYxBAqGUtmMUeTGwI7XSOUy4tL9jM9jMXeEtCCDBMIhgW/RK1fDiF3p7EnjatJCB1NciBOppUEAwY0VFCGsjZqYpUIJg2Xr+tKfeXteVwtz49NPRlScdfaJYvfX2ghTvl4aQIXSzAVsDqystvFYWycyCAFBsWu/2Nwdsdzd/Y83WIVIKoZmwPUgmAhSqiLi7VgWnELBccXjUJcmmN5ZBcoSZ9iu/elgy49OKMJZZRtr0IgiCy7R2JBcvxhdc5JjiV1Mhes30FXpHtzBrORLDcNQx6w6dODKQSrjilsYEGa+E8xWscVtbqQ584FkPXVYE+FnChanNo2DQ4PwEiMjUjkQgtpU7ideWB7QmWLszQiCpJcBObuhZr46MkBDsqCLzzilz3ul1FpzVhdYIY407HsxeT2APtBZJ4LVBYdSZ0vOVCDBsdicWFi/Br6825o7rFy5cv1mGbSXLwlpu/tNfTLVibbjUKC8xDNo39Yurj7YYR0dcVEAzON2PKAiBGR4YkCbj32OLsFmKTB1PuUJiREHRA7f/cFbzdsWv5s2OPH3PLcMFdbJCAz0mA4DlGtHIrrQR3zzxoEJ3ec0hKg2CwBy868CvD4QCUiGBhQPDSKQHyd98zPzek9c9VPNFV1jD5ryTWDlx/APxlH2EpbwC53xlsy4DJolBzY2JaQBuD7CEMZSNl1fbqaviFkWQq2OBW91CSTy62pSjAbxvCACNTss4J0oCDpCXeE4zYAi4gt5678I5tUFeeu2xE3bTG+JHwNX+/fNQZGsgJIGWKL3eMvXw/+Gtj3t/BupqJxnMg8jteR+fA4FJtSnc+Gk1pK8oDBt69801J5X95/IDTWEYUmuLBFnNRKHiVCpKmkost7YslOIiQ1IIGpku/Oym0pwlKeQpM85YUQypgMVDonhgQMzrgWSvYa9Sms8ee8DRz7zcA9z2bFm+6tNKYcgR7DjbCbtDANhU0iwBsHFX2Yj9q+J7Wy7vzj6mUVCor3TTOWmvR7QhKjCvyCeR8oPuhiZAiC8NR2ZD2HjBks7isKYJWnIGHz8XGRJBwNT6lLkzD//7kbNe6zJ+R050IUdTWyDUyEyVHueIZWmGY8ny91Lb9gDwvqGYKfbwmV8DO60nRYfaCP8zKZAU8s2gMaBUvXNENKUHa/gknHmUliRCithOxmL3jZ91W3NvD/xcnmtgwpUHhZjD3BmVdlcngwYOWtKMQ7Mh7QVZStARXuw7mTGUuO3G9T5T7VLU3LkVQ5maK4bWnuvcUG7ghv3LsUlKkNZgKVDi8MpwyJj1016A3vnsnTdKXNfpb8Aj1ewSLLKzc1SQYYWswl1pE4aaEgeHQcXKt6yoO/oXXgsWuRorBoawyjLaeCARR2/b3ShZsOlLorAmvLWoavWEPefoJjUBiiCIoXMV2TJArgIJOWH4S9V7AegyQ/r+xXc1FD54+lxIMRJu50QVHvmRO5GAR8TEuy6OJOCMzulAtgs0WUk3OcTWgdArmWcKw6GpYTddOpF/1UsAqbC5KHb4If/bEQM/9JhflMF1DhTp7vdutOK0C2JBC0LKEEiRQNIgpKQ3oClmJAUhRYADr0DYAeDAw+jWPbmlbxIrAFIATphw64RS/Kcw7KcKBfq53DikpOwXC2f9e0lvjJVtYyAUF6U7EbYLjZchpaTYrrIB586daQjmrxtO68GhqZv4ZMQQAlhUHsEmQ7SSSHn/fj/UWLkBXxZhhi4uey4pebPQfs9jHhePwZCCK9wWOSXgcYaExtuBjgwGXKJJv5o5U4jmqBgK0kWe1dEJZY0kKOJNlQnzk2Du4Dv9kUpNZN+6oE6KI7UAtCkfH3T9bVU7YtylVTROptRuWvnRaYUeNfMTExR5JrEUvomsAa0ITASh/Iyf8Fmq01/blWkjmAyQCfztwDL8dUCR5woKQkhx84iC4qvfvvrhOb2SlSJCSVlsHDOHuRfQWYggJcnorrL/Blz55BB2aKLKorciDtj87v+O1EBzscT88lC6YdCzgm2NgYJefeGWW1L4EkmifOAyG2KeIXxWFuTBryNCKMkUkjiSZ08PVCw8LEkfm0nVBNEFWiwzmuEM+Hf/lRWChb2nZCrLtGLnRRglsAhVv3PJw4Fwr6RMTTAcDIDmTL9erhpNCUKcsAXDB77UoSWol0Q31B8SApew9ppeuYf9JgzOUAlmejfhtfeQn20Saf4+7nozcADP0NIaTSUSfzi0H/4wohjKR2C1FG/cO1Z28XvXPnpnbyFZEBGUphFCeDj+23VRT+FJEdp1FFaEE4dZmvv5hdp+xq97hwdroKrQxIICK3sRgJgTVqjgZcaXS8Y/9pitTXouyT4ncJ5wSnpMdcqe8NkdNQMCjWc9PnGBzV6ZAPIXcXuZ9NKWsDFarCEe6VpmJGNhUf4V2C+lPwxaVJPauG28ARTIrMuSb2oxtWJYgwBt0PtVlSOW7ogB3/zCCwWyOT4xpElkWg26sao4A4Ochiz2OxbSgXDfpxfgnMoq/dUeKln7MMssW++h/K5/JQiCAZOBD0YV4AdHDMSfBxdDkYAgYDAbzx1ZUH7ywmsffaQ3YXf0L38pmqu3DJRSZs6v7bOySMDFLpElZIC0Kw6PaKJ0u1Fg6yprLKRgLB4cxlYpWw8ZIVCmseQ3R5y9Al82YYZd2W++klgvkadmzeeRJWYYSQwI6Yb9glx6zTVzGkpZrG+tm6DcdGAMQBrFdQbtKVSqsZjTbO/UZQhnSSDrmdkwRGhc2NbEee5PPgpnkgAuL3lj4j33xnfEeDf/v/8bIWx333QZAunu9e2RT7sk2uFmZRRwQG+izWFOnjVGgr1Kcn8zGMQwNCANxtLhYfxyaiW+dfBAvFYUQT9HqzEO5g1z6dzvDpx2xgv/94/3dS93mT3br6USjEGc1Ym9fXdgweDQrrDvNh0+tlwQHeLqblAzdzCHGa5BmF8aQYtfGiMIMJlRYoTmfuOIbzTgSygFpf1XuAY+FPkQ+v29wQRIEwVuXcv4wCFaBx+0gojl75PTFmQ9xfsblhAjE+l8pUZ+xSUIDcJdGSRDuH7awUWsUqNzuRXZ9NgEwDWoUaVa3obaAZ0MBEgpDzBSepBXpNnq8naLtSqDXYQetfRQR1cpU6JA5MUHbYOwtdDE0kERzB5UgMVlYdQAKcli7XCH3gppc44dibzx2aw5zbOwYzLnMlowSAg5AKwyJx71tPnWW4SCldolFFaiKbaP5cbH6h5mERiAdICqwSYWFnuN75mor6sTw4rK3xC9aO3uSjLsiScSayfv/25ya8PJOYNTwquvJOFhtCWs8DieO9egI4/sdFNrALaQH4NVKyYd5Rl9pSGZhhpEfsFoZ7CLBMTY4MFWQTwIqLTrbCkkJzSE8zwktb4nhIF1xqTJG7FgSa8P9Ox/TZf0uyWHmQIhF/CC4sIHJQuipDK+BIP8cg/yrSPuPrMoNHzAQgE0FkpsLTZQXWRiUXEI80ss1EStbeul3CJcWm46/OEwqPejCH047/qnd0qmfMvSJaVa69LsjgnuKZiBt6SIWewSCkuwMzWkINDD9yEv4Iq1JRY+ChmZw4sFodTlTQWS3v9SaisAUBqplLOAiOIF4GiH99Tss0URDKUhQmK3j5++rQhAbVeHQErqjZSuNaTOfzsEDDeiEAPjvq/q+Sa5OxIp5dTsHymtDaKwVOOA8rBbX5grgO/TPyFt5yjINbEjJlXhtnt6fZwPWDhqsOEs2dd0GE46/6yDOTrkDwcTsGlgCNuKDBQnNWK1GiUpByGboUSrVRq0+NB3+fHxkAiu3L8f1pOA4wfvBybx5vSiMZcc+uHm6hlz5ux0QurG6i3l0ByDFCDSPi9i96zJDrHMeIv1uYdhzjsvvHr+/IMNzdulgCGBNwdEkMjU1nkLOSaNd5/62T1VdPW9X1KNxTDH7bFeLPhwEzRGt++I53Syjj2MOcQTQ/Dex7GuFBYAjLHDzesRt1sMWJ2CwmkgRGKQSJlyOHSbqHhHV8aLtDcIuyVQUacsjQ0xlA7lw2tnH5NcSYJt8trSGRc37ohhpnlz9xBKjeF0+4Xm3K1BedanJm+R/mX/cpwxeQBOOWQgzvv6IL5nQr+mqjKrnoUIHufJCvBqBUxZ1oxfL61FLM0ooTSaTZz8RtOqn/7aK03bqUJCIhQtGAnA8HC1qTVW18P9TQSkGhs+d4W1cdMnewgD44XbcxuIGIgXSCwoCWXtV0ZIaV0eKX5FCuHgSyyhI6ZUKzLW5gxKp8lwMoF3XRK2ygKRrY4NldUqzdu67LJnhkNisGgyREFbS4g7/osImrh5Y111sMB4hEp1O7z4tr6Rt0kVazaKo1tpB/j+zCyQcg8yFUp6jM6ggepSE+/GLNQwYRMJLCwx6R9DipbU7D7gynhErk1TeWXChQFNLXaBExY34Fer6lHg/00zsbFeuFfKUS2X7uwFqZVrmlZkRBsbezsLsQgEYQjz895sTr17kJXQFdpk6B62G0lmrK0w8WHUi195SLMChuItB5RUfqCZv8z6CgNH7VPnkt6QC7Ihm3sTDEgmU1jhwUGuOyBUkiDi5q7XG6NRolxA2egSX4MBBSQNDgc6RVRjdSEIOSk+0kFmr4mUXaOif8124PDmlWXfPaUA8cTBpu55pksq4OPyMDaHWznioq5GiRVdeMjsuQ80lkVuTljC7YytJe+QCkC7wJmL6nFmTRwwPDaeRkGyDu7PDr3uvKN25oJcuPA/pqvcyt6aijT/otL8uVpYzExauUdY0NCaeq6DJfBJvzA2S4l03wYBKBHyk5AuXoEvudCRR7oQqorz4d9z6zdmNnS8tizIdeNJJBWJeNc6gABSJJAhTaDOLQKGbVbrQApLN8UjTK1opm3eK4spRAtSbko17YgBLkR0tOWqcT09+IgBZQGL+odQnxX4IKW1Zeu3WGtsHlb2cEvMeB2yFZmTGYHcRAJBM8Fq0bhkcS32SrpwiWBrja2GHFDdUP2rb/318v47a0H+54HfGomGunIhResBtp1GA3uu5udaOLr6hBOGUYvaP+Pi9mBBEANuWOC1ighaA3sM1owiM/zWzZf/uunLrrAgCKK8ot7hQEwpklriBcGMghIb4FSgxaTcgAQBnrmnKmIUKBBsCDKEIEKOivtWzC0GMWuDKNnrnOJEcJZ+up9wMbinpjox0ByWeKN/NJPaJABFZGyBaSwAgGkPv7hNDyi7KynRLIjAplcIGjSoRYLhgDBqYxKXrWyA6esJhzVqtHvoqsYt35di5+Df7VE0spgYZW207nYqKwYgSUSY+XMD8XM3b5hokBoifHajoG+miTLFvcRAdYmBD2JWGyKWQs1No0or3qQvaTlDuyAnjOLyFvL4J/LPu892phiBLGvXqNcefCd3bbL7zfi5wle5bGuRihQFpW9j1tx5AQ95LTJKql7XVwv0fFMknINDRLKnPoBkxtpBFlaask0dhqXlwqsHHro+E67bd/z/nJLQ6+k6rcBRas6sezhEOHFpI45uSAKSYACoMoSoTjSf9427rtx/Z6xHq6T/ABBKuFdjMQwminz88Rzjc3IHhWFYh4RSfiq+Ww2Sfp2V9BjIF/cLYXXI9EMDXqrbYLHsmD3GL8NXQhhgpYOwkvhYn4FGOpSKdqvQT7RBzOr8FrKuuSpQ9kqDHTDldHaJyKdVAkgwEaTV27TiFV+7qgIpd7JgRk9JpiSAD8sj2JhmpWGgRAH9TXPe8VdckTFhh193R50qKXw0GUJCcHDkUMoQGTA0gGhc4fKP61DIPma4ZmyDHrl0zWcX3rlgwQ4PXIciVjmAWG8fHkIg3PjJ+s+FOWf9jGkllEhOkQSvFrYbrUbCe3aQy1CCsLBfBImsHSkVY2ysZOHlx12++Suhr5SGu3WTqYmC7CgmUKBK8BoZl2AKdqCRgIA00aWt7FF7hZORYGaeKC2Pgzhn5wj5VM9MABRJdu1YL+srOKJ5X+nqkfA51HriDiZjAgvLQn6vp8/Oy4ibSr7W7hhHZOIBL9iWtUCAgrfrcFZDOBEUESauj+PUrXGwb9TFBVDnOKffO/fGQ3Y0znCiqaWQSIR71YsAQJLC9anGzyVT6DbZe4ukMyaDe9UVKkD2/kwTLQBoiRGeK/V4ByUxJAhCsy1A86QQCl8R0clEsUEkuIs5B0Oz4kAVBYWy2SIRQK8wAGFAhNnQmaKZ1lt23F3gsGvlvjBzW7NCFsQaiSi3r5su3NSAlsK0t2wpC8Ia2534laxLTYoSFSr0DCNFasa2qIG302QT8LDbSyBWUSM+av/7g667tYoLCx5NCHZEQHBAnd4/2rsfAMgU44Ll9ShzvYp6rRn1BvVrbmy66Fdz7wvvyMW4dfmHhWDu/XsIYWkR/ny4CTdvnWzCd3N9+J/AFjd5BGAGM1b0D2F9xKtuVyAoYhQKuXFc2ZAFX/ZyhjZDYqPMCKDziaBQVhqor9IxwyFiLujKYAIxSAtHxJSqRhavWs6AKwMGixinjGjuB2xrV4i4Xc2UbdtwW8tCe/8wABK226uZsJU/u7DY1HqK4XK3YGS0ALTwqMYggc8GhVAlpNf0DA8VNcJ46fXbHutYPKsZSSf5XydsLCUpWi3I1kM6p8tJymsAJ/aasl0ijN+Uwgk1cWg/7ZgAYYudmvbuwlcP2ZGL0XFEkSF7Hj3OPu7a8E4yWbo5udMV1tbZs2MC4SlRR4s261oHfR+GIAYJwtvlYTQI4RczeBZWlMTC35521bqvirL68PrrC6QSA3IxXzH55SLC01YOwbEQ2RIodmonImZaYXFnpjqhVPMWoZRen7Gu8gaMGVKKch0zigO9XWPzRgci2Uob1rZ6Pl1FbroM05ZDNz79dK+lvs2X3xlK0PsrjQxGVTA3sLUxWhMwrzKKRkEZ8lSptbIUvZ4vQrjne4vX6JjxbEpmKWZ0t8maIBIa565sRCyNicwaDZLKNjQ1nsk7wgLyLWRhGf22C2gwW0dlTTaBTU7YO11hxW+9dah0EvtxD18q/Ve2RZhfGQVrjyjFJELY1Xrf4v7vDBw4sOWrorDK160rNRiDc3kQxAyWrUTLriFa0NAQqP/1Ta4uUYasyGaWz2vxMm8RtsaG1iKiPH+ggWRIxNZZXBQoHsINdWzp2kzpa9toXGuYnwFp0kix6N3esbJIgGPhQ4w491PC4zsMyo7DaSwrDTQWG1hSZEFrDy/VlYQCxVvKFd7rLCil+5c9kQoZW4ioRy0tTIAShH3WJ3BivRfiNUBwBbDNTh13+f3X7reD1qMlDaNyezOE1M7SYiLYjmut37Bop1N9iZCYZKT0gB6/E3nN8pvKDLxVYCHd+K4AxFjUREuK38VXSOKvv1yhhR6q89jg7HoJJxIMadJWd5ARqI1vnU4UJ0LSx+PrJCsiCI7GeqHI3RBkZ6VYoc5JBbKwrMnjWmBZmzrtVfETalq7w5L/ebpXFNbcX/3SoKqGQyNCEBQyzamBTQTpQeCuK7ewsMBs87dhxqK5Nz7bKfuL/v4+Hykh5yqDWl3v7mwyeF3vZooxY1UTImm8LAbqSA96ZeOqU5h5R1grpjRE2fboq2zAyMxBqRkkRaFbWDnUkIaPPMs7XHkxs3C3bTtIEIV6ejfWgKGADwZEUW16meI0Nn95KLzsov2OW/qV0VZEkDI8Uiru16nXJvyKqlB4Q2LCAYGszzDQD1r5CqEzmkHAhlonbEGbu3YJPQuiVGF0kIcY8dcnm0iJlVpSRysvaxczM8wElwkjvB/k9u/DYZ+8Nchw+EB2OcP40h1R7BV+ftI/hIas7K30fOjnu9rPY4+/JYUIHrclEoJaSxcC60w/+eEK4ICNCUxstpFWTw4B21oaTrn07l+P7O31+Oyzt5vadotlHrco/wfZyhaw/fcVWVaraYUGfqrdPxwz87yzL/ztlQNvf+Khfjt6fy0/+7RB0uEDTMU9r9IgwA0TXiiPIFvHWkxwtXp36qSpdV8VfcVakyH0AaYLS+fut0M6ouKaEq6tVuz16791qbAEgBiwe5rztLO5kCBEgS1imCioDinR+e72lUzYEPsEqcQkIqVhL0sK4vbxjUxXt///YSJS8fihS/7v/7a758xcuXlPEEardIEgB+cgJAKEZrgW4Y3yKGwQLHjMNCFbN+0RLng70DMMGzDXjhiL2BAeEQV1D2eY/Mbw4gaF0ze3QFJrbK2W1dhldWumSerdwvG3Hr/LsF27WAmvLCPlY2y7lOXCUzY8DqPaFGiSAgYYBoAthsDykAmA0CQFGkyvclAoN7Qk0XjouzXrr19UveIX76xbtIcUnmqcPXv2DoltGcvWjZOsxtB2FJUZzKgtMPBRRSgrIEmIat0ypnjgu0SkvyoKa/nZxxWiMTHJTK/nDqEMPwtLBJtYkeksC1L9zwAS4H2gs+sXKWeshGytIsrcJEyXVmqlmtrwUec8WQlNlt7DZR1o+9GgsiVM3JL9fvnKHMy4MzH0yfvDtvskgD6ywIbsDnVTdvxIamBrhYllUROsGbZvJZkay0YlywORXQ+b879aF/RUyiRNKh1H64474x09ioGj1jZjtOP6Y8dgQ8qVTXWnXfHwLyt6NYDVb0CoUYjiOlMCgrDJlLCJUCcFmiVlXD0XQNzw0v0LQxaqTIHNpoFqgzA7EsIyKfBSxMJzUQsrDInVYRMLLBJL3GSoRtKAteScu2bLmmOPm3nBgWdf//3K/257dyIz926NlhBAyDzYslG8PdUyQgMfV4aw3DQyJy0BiApzTWVZ6ftfpfiV2lAz1tS8j9ZALkgD1q2MtCSo0S0tC4TGeeGdF5lNBu/W6uHl2SkSgOKGaBKrhELhZ65GXZeMA5pRr1XFIbeeOTDIwySdyCLHoK1aiC4uyzAUduM1ayZtD2rDghMPiIomfUjacuvu+edhzDOWlYew2DJasQyZMETI9+6+7u+B8bqtmPG0I7CFhN8B3h3iO/++ioCB1Q5OrI4DwsvMa2bU2qmDFmxYNWl7A0HMTNNnTh9w54Kno/M4/J2F0dDQT6TERlNgnRSoMQTeDZuoJ4FtpsA6U2KrKbHaNLA6ZOAdQ+BNy8C90RDuiYaxzBB4yzTwtGXgdSnxSMjCreEw7pcSdb6d3cAca3BTM7Y2bfu/ZRvXn7lp8+ZTAYTP+NNlu/34wR8X9Mbmqv3pT4t1U8NBpp/47bHCAvD2oKgHruiDW5LW6B8u+PDnh12w8SujraREqCF5SIiov5vHohHUyiBlS9rgNqtAVICvJBuGCdLlGYAxzpP1I4ICNbgJWiWmJvfabAqjvtUlzMMaoTVMIQbXFlqBAOb3uKh0K6LWB60WTO7VowmIMoyQ0qd+9uyzPYbTLa91x1qsx7lZzDVpRRQ06G6HBRb3C/uL1ENUkEozkflSd6Ihw9/4YKkOy1fYEN5sduNvCa3AgSLJOHpDC8pZZ2rkmg0RrUsmT9fbH3wX9TYOvffRO6792In/6CVLhp+yDNwfDeEdU+K5sImXDBMfWQY+sEw8FrHwUMTCP0Mm7o2EUA3CfGlgAxHW+A3aTlay2SafVDZtYTKQIIhlbO+2VCVOrCb18zXJhrMOuOa0q1dvXXXN5o3x/tNnTrcIhLlz5/a497Dug/m7W7beC7LnlD/EQFNM4t3iUJuYq8nQynXe2n3s7qmvir5actNNMYP1iaYLkEE5y9jYR19lAmDJd/d6++1A8T2zEONNKfr7lDv5LSwCTBjb/jzklG3Gfd+/xOl3//RFm0zaN1OGQDl2EQNuSJib3MRYAF0yNNOMOWrlpPGvOSadbiq/lTTX3mVAE0PG3SP4T7/cD0CP0sVcn5pksijTSrdhpwmqsAhAc0Ti9fJwK7aPIBSn9PrDygYt7g7iPBHxyoP2mh0XOCNmw9Ttkg3pDdyBo1F5zbaGap2CvTYnMbklhediET8mx9iaaj7qsvt/MQZAtxpvD7rqmLJQUbFVGSlNfP+mn1XWOfZRa5T73RoBM53+j/uNvRt8jvoXTS+752Stg9aUILc91Dr4th1/lGIgRSSawf0BF9GUfU0FRAPqtoRN8L8PvnZ65OZ5/1p02U03LT9s4EB3xowZwVtfhADV1OwvHB6c5lTrACdDXXNFmorxSWkY62JmKyqjAIpZbp7Qf8iCxfjqVLeHH3tgsmx2J7nMgN+BkWvQJBjNhnAdoV8JEr8iAKsNNS5pCYmUm2cRtf52BWPRmTPOUMJlhQat3gvCUKy0giHk14KGskVZ4VspKWpkOvCc6x4EuBoIu6gI1cVn9DjtHRXHqoiAU0BwYwJOgUAyKhEvyPEVlWiJet/Tn7mFBpaUhbFVGXaJqzkGoJgIMWG9PSlZ2W0SiBaj9E0VwifafxanQMCNEpJRgeZI6/0TUYlEgUQiJtESM5AIG0gUSDRHJZoKDLBDOKZaoT8TijWjxGUwMOztNUunUkAXeuZDNxUxM5lcELKb4mdsqao64MNNn11RC+fgaoKZ0xL3/9/10STazNv27td0I6VmxAXJ9YSytXb87Fo7+bv6lqZfrq/aPJJ4S8mMM87oVp/e6sPOCWvhHkphIVIhaDsEnYoQxyOE5rBAY1igMeR9b+rwJdES9tdEscTCcsupd2EXO1pXgFDChAKIJXsVDv3kq6KsmFmYVU0zopqK8hocAEgS2PvajJJoIIPjVzNZCDK+DqUDHUSNihZqMAwGUGYULnfsJmUTybyrkdOa1D3oGzd+pxhXob6r+4woHLJ4tVX3IRxxFLvaA+7LZcCx1+clbH3mikP3uxfAx90dXNukP9SY/DdJnkGTYqakj9LsekHr1tv6Ct01vEJAxaCwI2lDsXDH6pA9pd8QY1ljtUzW1dHowgGrLpj1/5LdfZ593nyzbsXBe5xdL6k/a6nTt00xU1J5z5X2e5T0no0YBANwvCpFTroASaYYKzku6bhWSZkeUFKBZiWlIY3173e94ghEvHbbmuETfnrCvkbEKrST+qwEJ9xGpQ+sEcLItqDzzvuOtCjYyzJtA9AksMcAV1eVhoVROmj/Opx+uuTZs3VQvKkRlXHnszXGDfGYey9roZmIiZlamEnBIMcPwhhGR6MrxZIkABUCEGKqkiI1OSG5325jpSWVkXSB4lhsw0/P/elXprp9xcH77Ge5/E1mnSFwyZV5JWbAlHANfnv3lxesCnLtf1acOcBUzn7QXeNgmUk3sX/xyGVvpPfMQUUjl/+74cNVCGEMnBxWEPuRNcVg1v1WFuspQNfkeDRnjlqx97jZWuqjqBOsUiavYLLAFQNVU+oyZvyAupmT3uPtj+dv9wwtzPwnIx9sx+VGv71sCYDt5y97s8e6AIf97lv7fLjps6ObWV8sUomB9YxYowSSXmVnW2VFO0I3dXFRv2yDAcQZqAeKYqnk+P+9cu+aY8dWNgoSKwPfyWMa+rB3n/+/+CrK3JmHG8bj2y4vdKnca/3thDVdA65mBpn/DDxXUXW4JF3S5XqTAuzyqiIdWplOhmB26v/WRRBalTdTmBV0qQvJ8FYdPzqo3xYpwvMJ4g2Gl/LMX5eqAdgakZQ+Z/WUvQ9Dn2y3CCKO1zcfWqPVb9eAx6xgxKqIkdTctg2LesnVy2+ide4eZlnwDVKEUsAJ4aLikRVGtOlrM38Q65vJnS9Dn952eNRWZ2iVBeaSB1DMIIJNWBoe6b4eLEYxU7RAHdkYEkaQNVeB8GfPTP/d5ozCMmdI1V+ar5JC7hQ8t56UmjVcwhGDb/huIJD5QW99sl5ZeBqSWrV0HneTwQg7iFLcmbnk8HF9C3U77Zrj/3j+6dsc+2cbicNeW0mOXCfvWI8vuHb1HkaDkSQ9tlEnD9rYUrVfZVFI9c3mzpXPjp1URI7+VdhGOFM067uDzB6BCkvyCqMFQUmCW4DHhjy5rCbI9cfv/mm/OsLhrub851ta5yhGyDBfN8kLqwgAUNAQZuhN4epETn4w0Xoh1gzH0HsXx5ITA24cdoR5X7OBBsrj5xG3IjgozQi38JGRpPHDHcGm81WRvz3zj9JldbUXbTLEcN0dMPPPS7tmSnEYdYJKNbuHaEs2zv7RX+y+2dzJc7Gh8YqITYepHCS6BH+j+jB+AkA8xJvjheLhwDa3axwKqUbnq7lq/c6IKjQXo+Bt1y+oEGll9tOyI5bHtFiUs0WnXeDVMUk2WfhG0AesPzC0yDXo6XyInJxWWv5XyGWSLfaPVhy131F9K6hn0ujUDknY9iidgW3mL8yGUYrhsH7PLCpZSkR9FtZOlNWT9znWYr7CcjWpPNiiTAxKhz8lwY6aj4w7ckagWCMziwYndYpjCpHbm8s6XE0B1rzgwn6TV7QxxAHge0eduW24Wfi2EWBdpwjQbH/94Md+PDzIQ068a6HDpebdcZPrOutFlPDMTQVGLMn9xJbEH5ZOO3L3vmXUfalubIoJQuEOz/L1VpjLr/IXJNCfxOIR5ZV3vnTNXQ19M7nzZPmB++6lmu0/RJMoZ86NNZKJZylAMiFuYn2ytOJ+mjUrUG/JlH9dMS5l4espkb9INO12kaNRbsbmXXn0+TUdFJYg4nJZ9JKwdUsHtzBrQQGeP1tv6jHxeMO0oIMx8us3z3MiYg6b7a5HbZljMy01DiOcwoFWfe11ay+9YFDfcurmSblljQOtE6ag1vq3Xc3DzloDQgiUKHZHkPHC3hWDf/jstQ8u65vFnSerLvj2cCTU9VGH9xNKQyPT7pFTn0AQXAm4YeO+ca+8GTgT3pysPqER7mCoTg5Sv83HctE4VsRe0ln19SJbJ3173FELK2AuaYPvnlPRMuISYptuOePkuy8oDLQ2Zx3puoUFd8YNWictn7+PADZa41jZt9GCYSmFcF3yFPXe+7+tvypYkL9P/JNs5O4fj4oV/Wy4wrPlStQKv/tBCAFI4TUJp5vAsr9ED7/yXUOSdz8pQIaA8DPF5FecEwNCgwcoWrZPpPDqw4eOPOepa+9+g79C1eSftyz96QWDePEnfypIOcdZKa8NTGjP7cs3DVICLRH6EJUV90EF89q//vfv9q/WiVMdQ3Ru9JOnEItgvP/98acs4lwK0/cvaeQ/zvvNWtFyLachejVy9zIQIWRTS2nKOm/LxY8+HtR/XT1p32tj9clfCwWhwZ4xp9oOTDpBkE6lJkPkOCWRe61DJv3f4L/cVd23xIIbMH+e/feyt9bOH7+0etv+hYa5X0MiPnKtkyoXQhRKRgTEpu+Ne+WqBPZBbzWBtMdvTNqHOxbMJOARXVOao45Bmog1M7THoQkXgNIaLgiOBlLQsCOS1eBwtCVqhBoMcNxh3eBqXdWcSq0+etyEhXdc9LulzH2KamfKxovOGZb4cPGfQnXJ6RFHi3QYCXkMciZAGkCSKZWqLP3ByHffuw8BiVfG3Put87YaqTsaDQp3HqogGERcweGZVWc9+huVZWF1eKapT1x96KvNnz3pmlQO1epP5npykoR+cePZPRP6W6/9cE4gSNS13zp5EJYtf6ioSX1d+YNDblvzyitHJrDyD2wGEmFSdln4Xzx+7M93u2vOur6l1j0xhICjlPXnh/5sLt60vDwUKyqLIhRzoUMklAEYYKFJAoCCVkwqZBquo1ytWCmtNJmGKZiEZNKSGEIStOsCJIVicjUrdqUwXNt1XNiuk2Jy4Kgkkk4ynqxKfOrWu789/DI+6aSTtBdYgAagBFGfmvocZMXBE8dzY+KPYeWeEEl6LczphLJAbueKCNAmoTksHnK+d/QPx15xS2OQex3096vKVsn1j1VF+Ehm7RtCeZJBglDo0qZjCnc/5fFv/H4B8llYAHDdm08W/mbtP//VLJ3jMvi8nUjIlS2D7ci5qy586Ilgxz5h7dcPmSrXbHuwQGOgIgZUx5BZm7iLAkgCtiHREjVfRMi6Zsw7C9/vW3J90ic9EEFYPmnisaKx+XdRBxNM7bOvZ8WVOI+CMIjQGBGLed+9vj38n48HbqHb495vnbfJsO9oNBD2aP3SMbIczcUGYagTeXTdWQ99l4gSbR69/YV/fug3msaGimcbrraBLvSVBlIWFzQZ9nem33pJsEJPZgx76Y1XVGXBTSkTDjR1ZC9Iq3fto/4zQSvAchWK6p2jzcb4oysOm/Cd2dOnW32rr0/6JLisnHpA8fL997nWamp6oCSpJliO67Xc+coqZw+8vzclCC0mGt0i+fvh/3oisLI69J7L+jVR6vwmi8IZsom0udbBoGGEXU6WmwX/Ee2UVU6FpQEcG9rvxRK2Pmyl6cqleJBp2Uka7tc3lrgnBI6tEGl90bl3JszQvyBawb/SL5AOxhL72FY+xhVcQGqFaEKNDVUl7jhw+ccPLj5w/MQvymLZGQQMfdInecJCWLb/3keJmuQToZbkb6IJrvR6g31Dx1dV7fklmQiaCGQCCUkqWRL569p3bn0cAZ14AmELb/pmteSDWXObzHCHB/S1Y0QZ8w8rnPRSrjvkBAe/7uRLN44Nl/zTtLXOD6rlW0aakbBQsNatv/R3L/01MPvNyPOvqk/GxC/jMfGGa8iMFswHKJz9GEIzogk3VNyiz+jfYD+/Zu897ll28F4H8uzpcpdeMz3nKe2TPunZITlzplg2ca8DN4zd/cGy5tSTRU3q6wUJTcQ6WB5WAESEFAm0hOihoiOO+fORdKQb9P573XfuHpslXeVawsqt5DKMNAABRY62R4fLHvzb8d+rQlCFpVjj2H6Tn6lgc1mXahuA62hsNdWUv6957/vdsSL2fHfRGntoxVUtIblEWSIDrsb5LLrs/yVAOQqmg/LSOF9QWOPMXfvbjx9Zfci+p35y1FHlEKJvtfbJVzRGJfDB4fuWfHLAHies+fe/HojVOy/HUjhHKsQUFJgoMMGwZMA1CPGoeMaIiZ/3u/76pqCPsWDBArNaNV6asPTYLisf/FKGAjIXntL/kGfzqdNOn3r8w9+ZuZYbf9UkWeQDeGt9M0LEkesPMHab/ua3/9gt1ND1pxx1hLNy610FSXeMVCo/nTi1DQZ63ZAeNbN0AVMQmgm2a9JSDsnnUwWRt8whgz9yKlObx9z8X5ukZGjdt6D75Evk6hFgGFjyjW9YESQG8KYte3FL8xQriWmmq/cuYAq7iqEFA4JA6QQd/AKULnSIG5JoidArbln0orFzF67szqONuPNbJ1eFU/e3mFQKzV0WLoddOOMjA65cOOP22zrlw8knP3n5zt0e3Pz6UzUivpfKZslsD4zDrRoylqCn90tWfufNS26v686grzzx6KNp3abbClrc0cLVadJN79KitQK+Q/bC94fTsNACgBQEFoQU65QyaL1TIJbDDH2iEvozl/RmZaLJtdBS8LVD7XA45iSVUJarGCHAVl7gzgLgSEVQBmUDzbN02fZ/DgCspPf/UjIrxSQlsfJWAks3M0hstNKNcJI1GSax6zAbLiMJsOE1RVkIe4jKhuNdw3GYHe9nbPqf2d7/a9Nmtm3v35aZub5OmdyMZkQtk2Mhi5tTNulUkuuSFgNA/0pDxZvrlNsU5abUp3oNgP5FkQ5rZDSAFTmmq3nLOsbHwKhIhHEAAByApk8/zbv6P2tuprGxWM6fv+p/P6KT5fFqFz/fXnk169+bm5tp4KhRtFfWZ7GmJho9BlixHIj0T1AoXklWaSkZ8TgBgFGUIpksJFlQQDIVpcZIkkoAtIhmYZAUwgmRsBySFBNkuUSOSWS6JCgqUq5LIpwUwjWlsEkIQ0mySMS3bhXxDz4WQqaEFFIqV0lJZAhoAwxLOrDYhilcWU4Fxiiyk3sbCbWHqTE0BBERyiPh1WmXJb1HsqCEdHasKssg8LcybEMiHhUvW/0KfzD0pXeXd2dMD374kuGLnS2PtURoIpTOzyqchqwhQpky551bMen0vx73o83oicISEDhw9sU/+ii55bq4QYanJVspfXIpHovh9EtZMzde8M8/olvsC4RV0w4/HBu23VJg672l0pkEK2u0IZYIbBkDEET+JDEUE1IhghbczAY1k80pAjlMpFixP2etLq1urd1uo5u5LV2fD9lOaSx+AvtWd7aOpax/c+ZNmMiDryMgDeyo4YUGIUDsLSqdfnvvGTkLFKa1hCkzQtpfjoIp3U+ehpJl7atZAinNYAJrEFj4HOTZlrsWTEITk/AeWJFgVwrWDIZBIJeZDQIcRqeAi+kXyWEwk2ANAe8pROvA51jWHa7Z4bd0Ox9AwIsY51jx5FFAstRMlqv9oDOl48TeqLbiG5LHwUPsIf37+zyTLQKBPXY+UIY0kvywpQAJj3iOSTBBACwYIOFhXBMzJAQkA4IkS9IkGBDQWoBIwkvQSQAGBEwCLA0KmQpkOux3MHjP6/oQMF3GttC23iq9B1l43ALJkEAigqecktCVe762aE234mafcajfGzOurw67l2XoA5k7paEPO0jtE6q8ZP4Zd9zbVRF8p3LJM7cO+Fftm0/UGPbBHSmcc11RwHB17QQ94PT537l9bvd0DOGzow7a36qqu6GwhY8k1n5VA4EUoych64xh6Nd1Cd06SEK17uSuzOPtttw7/F93iey7MWk59jy1+0Nqd8DljRW2s2YVUY4kD7f117s1P5zTy9lRI5/9yN5TM4SnML3ThjyiBdbdOm5b22zTCpFzj2neS5LHlMDaW5tpDyP7bxhtraPsm2fuJ9A9jDNqBWMhCQhBSBjkJqKhe8lu+tVuS1Zv7a6RMOT+c7+3yWy+yQWimYB6XvYPAglCP9d65cwhk75505FX1W/v2seBs7931qJk3d22wWHkw1ai1l0ihECZK947uHj/s/5zyi9WdHeJLZ+411CZwq9DSefsKMNS2sPh6lGOjbLgazKTQz4hpKc4mL0mlC9baKOzvEU+5h7qVPGTr+tbNxKlj+kvcGjQs5m4NewggJygNp0MDuU1DgM+A1FGeWrtH7A69zxQKxF15t/c7hikoHuDMx4ZIAgJSVWpytCNTRf/5Ob9zj232/j1+94+45A1EfsfDRE5HI7OWoz5guiEsBJ1e0b6n/v+9L890xuHNWbOvS/8940vPrSVUqerTqeEWneBKVGUEM9MSvHZL108p9swIR++8GBB4cwbzrca7SujNu8GV6MnfWbcNmuaQYaAAEgTtPT8r5zQP7uiDgtofeyIXpc2rrFs3VBMre5Tb7xPT5+9u/dnf72Sb5WkYzzUm+MXlGoui62cqHNl1eEwzjZyqQsS4RzhZ0kE1wCaw+Y7zrCBvx377IvP9aQE55jZV41eEF/zz/qwOECrrGp2zsM5SIDBAgN09Ob1Zz/4oyDYZ4Hn+JjHf7jvkqYt/90U5oFwA6xO8thwhsT5+lEb9vnFa7Nmud2ebCGw+pwzD5KLP/yx2eKeFHE5pJhbK/ulZ0KTP8ukGX1N/n3SJ7lNboa3Z0AMVgTJDEMSGk3RYBvG/cY+Y28e/s8nV/Ukk37Q7KvKliQ3/6sl5ExlV3ceo0lvbylQZhtLTqjc46QHjpsVKE4WuNBy1ez3tg6YcSBSbmqqK4hyRDhyBtNc4gPdUHW8/tlP3gZmdfMIZNy06KMN51787RethprPUsrpzxqDw9KLjXMba5NARH0Kq0/6JJ8B4W8WAcAkQlKS01JoveT2L75m1Mzz7iy55sbqHpmWN1wVSYpNt7SE1Wmq04xg1udEiCjYwzly1Yun3/xWd2JkAc1n4PvGPrdFlHwRhghmoGmGYwgrHtb/b8Cd3/5BT2Op+8+6qX743PcedI+felq80Ly03jLeTRpQpt/Xw0Qg0aep+qRPutrEBhOSQuiGsPFOfET5xXTRiWfu9so7z9DxV6R6cskD7rwoOrJ47R8tmTyHtO7chslyR0kKFCp596nDLni8Ozu32zpk79kX7f1pqvq/tonBUMHyp0ISKlNoMW3rJ+sv+ucd22vabrzqqgpn4dxjuTZ5rmWrIwo1mewyXD990qe6+qRPWmNbhl+XmDChUlHxphuJ3O8edMQze/z1r9XbU0g95IarIiha9ds6A1fELSkzqZjOLCwAMASkjY8GU3jaunP+sbnb79TdPxj64JlnVUn7/oRgo0vwrnRzpUEoTqG53JE/P3vDuNtmBcSA7kwWXHRitOyDtRNlyp4esjGVFO9hKi/1QZrRJjOd1u5foIxWzwsfdv33wpf03T53t88vnob0PA8lGIqwMhGRc52wnF146H7zBt7w8HazV0+986Lij6jmD7bpXFQXkrJNfQR3kmkQApajq4ZT8TdXnHP/G9wD/dP9BcdMQx4667ptRvInjk5T4XTCzJJWFEQIu5ysTBq//2bxkD/fOOPGRG/N1cqTxvfHVkxkB8dJRx0sXRoKgYpYUvkVnfBqr7RnhRFzm7qWnb178pbKZM319pDdUH5rPJg2QdYz7AgNmy4MY27NjiF/xUzg+ovuv2LmchSkXqqLZ+McQRbi3tt8mbIFv2KZKR279VpvkiGCw6JGh3g9C/GeNui/up+cv/uzizb2ltU2+rFrRjXE193SJJPHJ5G7li73uiAYJN3iFK6sPX/O37gX1nVgmb1gQfHVn9xw3xbLOTWhVLAtwQxIgYjNapAy7t9DjJn53Hd+v7G3XbjVM88L0+L141T1tj3RKMfA0ntIxx2ubepnODoiQSENmF4VMjzIX2/XULsErF+CnlU7Se0QzroxjpxVv6mzuCEy6B7EgAHAYX8ve3XwOe/TlkS7IwxaTlRr6qAvOmhQ6mSBZJdHt9e6ouudzuyhx8pMGQnvEtwY6bpGTQRX+I3BlHsAMnq2valI1O71ufXaWZs6Y4S06VYA+2UEbb78+lAGpyt6iAmsCdDMUBrsuBalEKJ6aKxnNj/hkFhqDS5buq0yumTiXc/Ee3usJj5wwf4fy+ZbE6aeAlenWzK6Ph0EENXEA6jgr1Obr7j6rosnOtiZCgsApj56xZ5LnC3/2mq5e3M+dNL29f9+ak8KQpFtvDIZpT95/rw7Pug9s5jaFtEQsODCA8zBcceqWsSWOais2AxFK0BcbBgUURIhIhhkkCBNQhMJ6SNOsGC/TUZkkYXk8IFZEKX/xq9fIWYCsVBEnP4ZWJAEoAQTiJigBVh4RfiCCULCiTeR3rKVAINIKBI+4plmJvh0cAIAsSAI9rYKM/nPmGnDF9LD0G+zz4hE+u/Zq/H3yoy1bygwE9qnpIVo/cy/jk6f7xqA9lerRus2b3eJdOWJgN9p4CqvAUn4h4HIiynkva/ueM1ceySQp+8NXptfZeW/hQC0kF4aLd1xJbJuJoSnq4x21/MraQV5BfNMxIK0Z8ez1iBiIlZgaCbW0GAm0oK19r6T4soByooVuIpZs2JFQjiuq1wBKK3gMrNmsCIWDjlsKxct3Ow0qFRjQ7+BjXbdcGWPvXVFakcFcKfPni2XNj1x8irD/k0iTHuxy52326DVgoYADA2M5Oi/Lh/7nUsvm3x0TY+393b7sk9cfeiH8dV3Vxvu7nmD8O2DFgqA9DIFJSm9rMA1/rzfutJHn5l1Vxx90id9skvJjx+fWflUfNVl69B8hWuKQq24g1HQWXiApERxkt8eh/Jz5n3nrpXb8yzbDXi35l/z1k05+4SVNcn6Q1MSJa2l5egIX9j+eGRG0hIVLaSPjRfaA0cdO2nltmcXVfVl+fqkTz5/YWZ6Zc/mr82Nr7h5m0ieZxsUYs0deEVzNgOllZUgxJSxeHh44PcXnnXbx9v7TL0SPjCExElP/exb8xpW/GWb1AO9l+JuXF1ASCCaEh+Pl8U3Oi3isYUX97H+9kmffF7yu5ce6f/gpucvXYXE+a7FQ1jpzvm/coRmSBAqXOOTfaOjL375tN+92RuGSK/FO5lZnPjUz858tWHlH+MhDGGXO216zPkoAjAdbUe1+VKRbd61R3jgSy+ee0NL3/Lpkz7ZOXLWczcVvbPl3eNqpXNJi1RfcySB071wuYyQfJlhQyDsWh9Nio6+9I1Tf9trxLi9mqBhZpo655IZS1LV11eZaqgOCtnC7Sh/DIFIkpsqlPm/EJv3jzQr5/Yprj7pkx0nRz/444L17rZpNYbz3RZyjrANRF2lW/ckd4GFhyzbREqUa7l4v8jI779y2h/f7s0QT69nlA2SOPHJq055s3HtTdWmGh6oGj4rm+BhwHg1JQVMEAqNxa58o9QofGBS5biX7zn2x7V9y6tP+qR35OoX7yx+ctsHU5u48fwG7RzeYukYNKOVjivLU8oYFnmUFQERECxlLhwbGfb9BdOvX9Db8egdUgIjQNh/zuVHLE9tuaPJ4t3ZdrJul/XCQUqehQdEWWwjUYDQglIRfkKEi1/8aPrNH2v04bP3SZ/0ZNPv8Y/vjAFoar2bmNFM9qQWE1HNQdFOcoV6CAYDQ5U5u3+k/Np3Zty2Ykc9+w4blL0fv3x8VfOG6xtMHBvPlGlxWwjLoMF5IphEEC4jwsbGQsbrMVc8V++q1zeVTt9IM2aovqXYJ32Sf0fufvcZg5Qhp9icON4l/fU6omFJizw4aOZudCpkWRzsMTUbTFxsm3/91e5X/PqKgw5q3JF6ZYfKKfedV/KGbP5dvYlLvCpM3YmW7kQy/PXas7qIUJDSDKZNBWy85Qhj/gjHeL0s1O/j/53757jIAjvvkz75KlpRX7vvvHCdUqPjITk1aTdOSAkcWisxXJhCOPDdvvQ2zAeylzeE430TkmC5uoo4+vt46JRbdrThsFO6Iphny4GP/Pt7rkr9ssaiwax1a6yqW71q6Ua7tn8kBKFIERKuagoJozbEWJyEfj8pwqt3U9hsu7SpVHFNQ7KsduUVt6Tau69daMkdPz676LU+n9H4YiqH3vob6vS32jb0p386+YbpEbe0oCKlWio3RszhjTo1PKp4ApOYEiFVpqQsaTAApdljOsneQn7HQXYcqutF4PU0FEgDpbb74VARvuKdsx95nXfRse6xHPbPSyesVdXXbdLO110DItMtRQF3S3bbjUBHkPI0yDVJn7FWwko62mWuAdCoiZtB0hZGVPdPurVa2bVMSIQgHMVwQXDAHu+Ff0mNQPnYdsacAAikwcSgrPZhxQzpA9h6NDvad3e1ZmKvP9zrwUj/hcfNQhrwP093lUnvb1gzEfnPKYg1WKeZdwDS2rP1vWYQiNbfY2a4mskUKoM9rVk7ghhMTOn2FU0M/zOlHQ0JaJLa449yM20uCoBkYkUyB+eNYgJr9lqJoJTQ6XaW7C4XF/CuxzuBIZuY0vNjsPK3rAFWSrY5CZkEhGbJPhuOgoTJJFwSkAC0JAgSUmnBhseMIxSkj4YrJXsMOEKwgIIUBhFrSOGxCkgQJGlIISCJYRCRwcwGCTaJ2SASBhMbBCGJ2bBZWYJExLXCpVuFLgCnQEqHBahIgEu0aZS4BgDlt04xIy/jcibz1z5Uk2//+aNEhLDDyQpt3K1ClX9Y/+2/bdqVD4ftkgue/Gnhm8nqH1S5TZc1CzXESRNlUdbItO8H7GIAu3xDkUXWlY9XsU/65ItqymW3S/N2wIS3707Jbg8mr07SYqC/a84vo+ifx4aOe3zOTo4d0+c17ofMvvyAKrv2ym1InlpvcAErbjdofVqkT/pkp0t7Q8D3bCIAogpVRbLg0VHFo256+cRZq74o7nevydzVc8PXvP/YN1Ylay9s0alDEgaFOHNC9CmsPumTna6sMtZVmkJIoMDmRH9pPTcm1v/W737jr2/MCMBu86VUWGn57vM3lC2q//SUtW7DeY3aPtgxhaXTWYw+6ZM+2elaQZIAbE4VCOOtImXeHZdlz9aec0vjLvBou45c9vpN/V7fvHhajdN8fgOcic0GFTFnKS5G120Bfbi7fbJr6oCd6zNk3zDXvsn1mfRQFwodTpbAfDsqCu6JwXhh4Vl3Ve9K47jLTey5c28sSTbWHLqoZfU3VqjkMdKgoSlKZz3au4t+bVafwuqTPmmrrDgHNXQWNHVrZt3rJjFdbCqU4ZfKbPVsyBzx4pKz/ljHu+Cr7bouNbM16cmfjtsS33pCC+yj6pV9AKQo0um0LWfPTg/quvqkT75SZl1WplwQSAGm1s1hMj4MuXhleLjkmfmT7/qIRlJyV36lXV4ECHcu+W/ZDYse3zvJyWNqRfKQZs0HaqGiJIU3Jwp+5W5f3KtL97lPvlrrQACQwqMBUAy4nCwgscjSeGOgYb506YjTP7jskNO3qS9AousLtaSF/8i3z3244paq18YknPgBLXC+VqvtMUxyjBMSBWDV1ndP86RxH419n3zJJU09QJTl7gGU1NpgLI9qsVKQ+QaAN48Q/Vc+dc5Nm/UXbFN8oc9gAwIOKzrtf7/ut7qxdvRyt2ZoxHH3sKTYp1o7Y1ziqGCOgbkAQsbYklAZhId2vj3nIdDI9SF3MYLZ1k2vrQcOfr0g96cu/Ycv67LpZauVg/9dh7+ntvPUBlI8B9R4tkuX/RkJSMUgWyU0oQnEjaXKqGHIRbbQ7zOL5aeU7bXywvnuxq/PmuX26rLsU1h55pyZfCqkTl9GgCCFxHdu/5v5jnqjNBaRgxpY968z5eAmUqUtukUSEDNBRcQoECRCgjlEjAgJEWKCAZCURJJAgohk+saCIYhIgEGU6b+i9HmWpoYhaCEgQMQgAsv0MJMg0j4niyAQsc/0xRAkiOCx6xAIxAzy2zfg95Ck7+sz3EAQeX/D5DUiMUOAIZj8yxOEQ4SE8BqEmrPJppg7bjjmrJ+155rM+s7c1oLtoFS5kw0dxNLl/J/3iMyOgm+D9sohW9MQtf08PevZnxNlfAEQgUAo04SQ8lqkBJECtEsgl5hdIlIEUprYUcwOa04q1g4LTiqXU4p0ijXbmtlhsK0JNgMJzTrhgltYoBkylIpxOFGZwnpb8aayuFg3ZuBxtf+e8S2loL9UjsX/B5wVxC7Rmo+qAAAAAElFTkSuQmCC";

const stripAccents = (s) => String(s ?? "").normalize("NFD").replace(/[\u0300-\u036f]/g, "");
const normKey = (s) => stripAccents(s).trim().toUpperCase();
const cleanName = (s) => stripAccents(s).trim().toUpperCase().replace(/\s+/g, " ");

/* ============================================================
   REGRA DE NEGÓCIO — Prêmio de Liderança
   Prêmio do líder = média (R$) da produção de TODA a equipe (todas as
   tarefas juntas). Equipe com menos de LIDERANCA_TIME_MIN pessoas tem o
   prêmio limitado a LIDERANCA_TETO, independente da atividade.
   ============================================================ */
const LIDERANCA_TIME_MIN = 20;
const LIDERANCA_TETO = 500;

const PRODUCAO_ALIASES = {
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
const PRODUCAO_REQUIRED = ["DATA", "COLABORADOR", "TAREFA", "PRODUCAO"];

const REGRAS_ALIASES = {
  TAREFA: ["TAREFA"],
  MUNICIPIO: ["MUNICIPIO"],
  FAZENDA: ["FAZENDA", "FAZ", "PROPRIEDADE", "EXCECAO FAZENDA", "EXCEÇÃO FAZENDA"],
  COTA_DIA: ["COTA DIA", "COTADIA"],
  VALOR_CACHO: ["VALOR CACHO", "VALORCACHO", "VALOR UNITARIO"],
};
const REGRAS_REQUIRED = ["TAREFA", "COTA_DIA", "VALOR_CACHO"];

const FISCAL_ALIASES = {
  USUARIO: ["USUARIO", "USER", "LOGIN", "FISCAL"],
  NOME_COMPLETO: ["NOME COMPLETO", "NOME", "FISCAL COMPLETO", "NOME FISCAL"],
};
const FISCAL_REQUIRED = ["USUARIO", "NOME_COMPLETO"];

const TAREFAS_ALIASES = {
  TAREFA: ["TAREFA"],
  PAGA_PRODUCAO: ["PAGA PRODUCAO", "PAGA PRODUÇÃO", "PAGA"],
};
const TAREFAS_REQUIRED = ["TAREFA"];

const RESCISAO_ALIASES = {
  COLABORADOR: ["COLABORADOR", "NOME", "NOME COLABORADOR", "FUNCIONARIO", "NOME COMPLETO", "NOME_COMPLETO", "TRABALHADOR"],
  MATRICULA: ["MATRICULA", "MAT", "CODIGO", "CADASTRO"],
  ADMISSAO: ["ADMISSAO", "ADMISSÃO", "DATA DE ADMISSAO", "DATA DE ADMISSÃO", "DATA ADMISSAO", "DATA ADMISSÃO", "DT ADMISSAO", "DT_ADMISSAO"],
  DATA_SAIDA: ["RESCISAO", "RESCISÃO", "DATA DE SAIDA", "DATA SAIDA", "DATA DE SAÍDA", "DATA SAÍDA", "SAIDA", "DEMISSAO", "DATA DEMISSAO", "DT RESCISAO", "DT_RESCISAO"],
  CEI: ["CEI", "NUMERO CEI", "Nº CEI", "CADASTRO CEI", "CEI/CAEPF", "CAEPF"],
  MUNICIPIO: ["MUNICIPIO", "CIDADE", "CIDADE/MUNICIPIO", "LOCAL", "MUN"],
  POLO: ["POLO", "UNIDADE", "FILIAL", "REGIONAL", "SETOR"],
};
const RESCISAO_REQUIRED = ["COLABORADOR"];

const RETROATIVO_ALIASES = {
  COLABORADOR: ["COLABORADOR", "NOME", "NOME COLABORADOR", "FUNCIONARIO", "NOME COMPLETO", "NOME_COMPLETO", "TRABALHADOR"],
  VALOR_RETROATIVO: [
    "VALOR RETROATIVO", "VALOR", "RETROATIVO", "VALOR FERIAS", "FERIAS", "PREMIO RETROATIVO",
    "VALOR_RETROATIVO", "VALOR PAGO", "TOTAL", "VALOR (R$)", "VALOR RETROATIVO (R$)", "PREMIO", "PREMIAÇÃO", "PREMIACAO"
  ],
  MES_PAGAMENTO: [
    "MES DE PAGAMENTO", "MES PAGAMENTO", "MES DE REFERENCIA", "MES REFERENCIA", "MES", "DATA DE PAGAMENTO",
    "DATA PAGAMENTO", "REFERENCIA", "COMPETENCIA", "MES_PAGAMENTO", "DATA", "PERIODO", "MÊS", "MÊS DE PAGAMENTO",
    "MÊS DE REFERÊNCIA", "COMPETÊNCIA", "MES/ANO", "MÊS/ANO"
  ],
  MUNICIPIO: ["MUNICIPIO", "CIDADE", "CIDADE/MUNICIPIO", "LOCAL", "MUN"],
  POLO: ["POLO", "UNIDADE", "FILIAL", "REGIONAL", "SETOR"],
  MATRICULA: ["MATRICULA", "MAT", "CODIGO", "CADASTRO"],
};
const RETROATIVO_REQUIRED = ["COLABORADOR", "VALOR_RETROATIVO", "MES_PAGAMENTO"];

function guessMapping(headers, aliasesObj) {
  const normHeaders = headers.map((h) => ({ raw: h, n: normKey(h) }));
  const mapping = {};
  Object.entries(aliasesObj).forEach(([field, aliases]) => {
    const aliasN = aliases.map(normKey);
    const found = normHeaders.find((h) => aliasN.includes(h.n));
    mapping[field] = found ? found.raw : "";
  });
  return mapping;
}

const cleanMatricula = (v) => {
  const s = String(v ?? "").trim();
  return /^\d+\.0+$/.test(s) ? s.split(".")[0] : s;
};

function parseDateValue(raw) {
  if (raw === null || raw === undefined || raw === "") return null;
  if (raw instanceof Date && !isNaN(raw)) {
    // Quando vem do XLSX com cellDates: true, é gerado em UTC midnight.
    // Usar os métodos UTC e fixar meio-dia evita que em fusos como UTC-3 a data caia no dia/mês anterior.
    return new Date(raw.getUTCFullYear(), raw.getUTCMonth(), raw.getUTCDate(), 12, 0, 0);
  }
  if (typeof raw === "number") {
    // Data serial do Excel (ex: 46235)
    const excelEpoch = new Date(1899, 11, 30);
    const msPerDay = 86400000;
    const date = new Date(excelEpoch.getTime() + Math.round(raw * msPerDay));
    return new Date(date.getFullYear(), date.getMonth(), date.getDate(), 12, 0, 0);
  }
  if (typeof raw === "string") {
    const s = raw.trim();
    // DD/MM/YYYY ou DD-MM-YYYY ou DD/MM/YY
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
    if (!isNaN(d2)) {
      return new Date(d2.getFullYear(), d2.getMonth(), d2.getDate(), 12, 0, 0);
    }
  }
  return null;
}
const pad2 = (n) => String(n).padStart(2, "0");
const fmtDateBR = (d) => (d ? `${pad2(d.getDate())}/${pad2(d.getMonth() + 1)}/${d.getFullYear()}` : "—");
const monthKey = (d) => (d ? `${d.getFullYear()}-${pad2(d.getMonth() + 1)}` : "—");
const monthLabel = (key) => {
  if (!key || key === "—") return "Sem data";
  const parts = key.split("-");
  if (parts.length !== 2) return key;
  const [y, m] = parts;
  const nomes = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"];
  return `${nomes[Number(m) - 1] || m}/${y}`;
};
const monthNameUpper = (key) => {
  if (!key || key === "—" || key === "TODOS") return "";
  const parts = key.split("-");
  if (parts.length !== 2) return String(key).toUpperCase();
  const nomes = ["JANEIRO", "FEVEREIRO", "MARÇO", "ABRIL", "MAIO", "JUNHO", "JULHO", "AGOSTO", "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO"];
  return nomes[Number(parts[1]) - 1] || "";
};
function parseMesPagamento(raw) {
  if (raw === null || raw === undefined || raw === "") return null;

  // 1) Se for objeto Date (ex: célula de data do Excel)
  if (raw instanceof Date && !isNaN(raw)) {
    const y = raw.getUTCFullYear();
    const mo = pad2(raw.getUTCMonth() + 1);
    return `${y}-${mo}`;
  }

  // 2) Se for número (serial do Excel como 46235 ou ano-mês numérico como 202608)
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

  // 3) Formato MM/YYYY ou M/YYYY (ex: 08/2026, 8/2026, 08-2026)
  let m = s.match(/^(\d{1,2})[\/\-](\d{4})$/);
  if (m) {
    let [, mo, y] = m;
    return `${y}-${pad2(Number(mo))}`;
  }

  // 4) Formato YYYY-MM ou YYYY/MM (ex: 2026-08, 2026/08)
  m = s.match(/^(\d{4})[\/\-](\d{1,2})$/);
  if (m) {
    let [, y, mo] = m;
    return `${y}-${pad2(Number(mo))}`;
  }

  // 5) Formato MM/YY ou M/YY (ex: 08/26, 8/26)
  m = s.match(/^(\d{1,2})[\/\-](\d{2})$/);
  if (m) {
    let [, mo, y] = m;
    return `20${y}-${pad2(Number(mo))}`;
  }

  // 6) Formato YYYYMM (ex: 202608)
  m = s.match(/^(\d{4})(\d{2})$/);
  if (m) {
    let [, y, mo] = m;
    const moNum = Number(mo);
    if (moNum >= 1 && moNum <= 12) {
      return `${y}-${pad2(moNum)}`;
    }
  }

  // 7) Data completa (ex: 01/08/2026 ou 2026-08-01)
  const d = parseDateValue(s);
  if (d) return monthKey(d);

  // 8) Nomes de meses (ex: Ago/2026, Agosto 2026, 2026-Ago, etc)
  const monthNames = {
    jan: "01", fev: "02", mar: "03", abr: "04", mai: "05", jun: "06",
    jul: "07", ago: "08", set: "09", out: "10", nov: "11", dez: "12"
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
const toNum = (v) => {
  if (typeof v === "number") return isNaN(v) ? 0 : v;
  if (v === null || v === undefined) return 0;
  // Limpa caracteres de moeda (R$, $, espaços), preservando dígitos, ponto, vírgula e sinal de menos
  const clean = String(v).replace(/[^\d.,\-]/g, "").trim();
  if (!clean) return 0;
  let s = clean;
  if (s.includes(",") && s.includes(".")) {
    if (s.lastIndexOf(",") > s.lastIndexOf(".")) {
      // Formato brasileiro: 1.234,56
      s = s.replace(/\./g, "").replace(",", ".");
    } else {
      // Formato americano: 1,234.56
      s = s.replace(/,/g, "");
    }
  } else if (s.includes(",")) {
    s = s.replace(",", ".");
  }
  const n = parseFloat(s);
  return isNaN(n) ? 0 : n;
};
const fmtInt = (n) => Math.round(n).toLocaleString("pt-BR");
const fmtBRL = (n) => n.toLocaleString("pt-BR", { style: "currency", currency: "BRL" });
const fmtDec = (n, casas = 1) => n.toLocaleString("pt-BR", { minimumFractionDigits: casas, maximumFractionDigits: casas });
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

/* ============================================================
   IMPRESSÃO — janela dedicada (não depende do layout/tema do app)
   ============================================================ */
const PRINT_PAPER_CSS = `
  * { box-sizing: border-box; }
  html, body { margin: 0; padding: 0; background: #fff; }
  body {
    font-family: 'Inter', system-ui, sans-serif;
    color: #201B12;
  }
  .paper-page { width: 100%; max-width: 100%; margin: 0; padding: 0.15in 0.2in; page-break-after: always; break-after: page; break-inside: avoid; }
  .paper-page:last-child { page-break-after: auto; break-after: auto; }
  .paper-badge {
    width: 36px; height: 36px; border-radius: 50%; background: #A5433A; color: #fff;
    display: flex; align-items: center; justify-content: center;
    font-family: 'Space Grotesk', system-ui, sans-serif; font-weight: 700; font-size: 13px;
    float: left; margin-right: 10px;
  }
  .paper-badge-img { width: 38px; height: 38px; float: left; margin-right: 10px; background-size: contain; background-position: center; background-repeat: no-repeat; background-image: var(--paper-logo, none); }
  .paper-headtext { overflow: hidden; text-align: center; }
  .paper-empresa { font-weight: 700; font-size: 12px; letter-spacing: .02em; }
  .paper-local, .paper-pcp { font-size: 10px; color: #4A4030; }
  .paper-hr { border: none; border-top: 1.5px solid #201B12; margin: 6px 0 6px; clear: both; }
  .paper-title { text-align: center; font-family: 'Space Grotesk', system-ui, sans-serif; font-weight: 700; font-size: 13px; margin: 3px 0 1px; text-transform: uppercase; letter-spacing: .02em; }
  .paper-title-sm { font-weight: 700; font-size: 11px; margin: 6px 0 3px; text-transform: uppercase; text-align: center; letter-spacing: .03em; }
  .paper-sub { text-align: center; font-size: 10px; color: #4A4030; margin-bottom: 1px; }
  .paper-meta { font-size: 10px; color: #4A4030; margin: 2px 0 6px; line-height: 1.4; }
  .paper-via { text-align: center; font-size: 10px; font-weight: 700; letter-spacing: .05em; color: #A5433A; margin: 2px 0; }
  .paper-colab { text-align: center; font-size: 10.5px; font-weight: 600; margin-bottom: 4px; }
  table.paper-table { width: 100%; border-collapse: collapse; font-size: 10.8px; margin-bottom: 4px; }
  table.paper-table tr { break-inside: avoid; }
  table.paper-table th { background: #EDE6D8; border: 1px solid #C9BFA8; padding: 2px 4px; text-align: left; font-size: 8px; text-transform: uppercase; }
  table.paper-table td { border: 1px solid #DDD4BE; padding: 1.2px 4px; font-size: 8pt; line-height: 1.2; }
  table.paper-table td.num, table.paper-table th.num { text-align: right; font-family: 'IBM Plex Mono', monospace; }
  .paper-total { display: flex; justify-content: flex-end; gap: 22px; font-size: 11px; font-weight: 700; margin-top: 4px; font-family: 'IBM Plex Mono', monospace; }
  .paper-table-sintese th { background: #A9D6B8; color: #1B1611; text-align: left; }
  .paper-table-sintese th.num { text-align: right; }
  .paper-table-sintese tr.sintese-total-row td { background: #A9D6B8; color: #1B1611; font-weight: 700; border-color: #7DBB93; }
  .paper-sign { margin-top: 14px; text-align: center; font-size: 10px; }
  .paper-sign .line { border-top: 1px solid #201B12; width: 260px; margin: 0 auto 3px; }
  .paper-footdate { text-align: center; font-size: 9.5px; color: #8A7F68; margin-top: 12px; }
`;

function imprimirRelatorio(orientacao, logoUrl, docTitle) {
  const area = document.getElementById("pcd-print-area");
  if (!area || !area.innerHTML.trim()) {
    alert("Não há relatório gerado pra imprimir ainda.");
    return;
  }
  const win = window.open("", "_blank", "width=960,height=1000");
  if (!win) {
    alert("O navegador bloqueou a janela de impressão. Libera pop-ups pra esse site e tenta de novo.");
    return;
  }
  const logoCss = logoUrl
    ? `:root { --paper-logo: url("${logoUrl}"); }`
    : `:root { --paper-logo: none; }`;
  const tituloPagina = docTitle || "Relatório — Motor de Cota Diária";
  win.document.open();
  win.document.write(`<!doctype html>
<html lang="pt-BR">
<head>
  <meta charset="utf-8" />
  <title>${tituloPagina}</title>
  <link rel="preconnect" href="https://fonts.googleapis.com" />
  <link href="https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@600;700&family=Inter:wght@400;500;600&family=IBM+Plex+Mono:wght@400;500;600&display=swap" rel="stylesheet" />
  <style>
    @page { size: ${orientacao}; margin: 8mm; }
    ${logoCss}
    ${PRINT_PAPER_CSS}
  </style>
</head>
<body>${area.innerHTML}</body>
</html>`);
  win.document.close();
  const disparar = () => { win.focus(); win.print(); };
  if (win.document.readyState === "complete") setTimeout(disparar, 600);
  else win.onload = () => setTimeout(disparar, 600);
}

/* ============================================================
   CACHE LOCAL — só pra configurações (regras / de-para fiscal / tarefas)
   Produção diária NUNCA é cacheada de propósito (é a que muda toda vez).
   ============================================================ */
const CACHE_PREFIX = "motorCotaDiaria:v1:";

function saveToCache(kind, payload) {
  const record = { ...payload, savedAt: Date.now() };
  try {
    localStorage.setItem(CACHE_PREFIX + kind, JSON.stringify(record));
  } catch (e) {
    // localStorage indisponível (aba anônima, espaço cheio etc) — segue sem cache
  }
  return record;
}
function loadFromCache(kind) {
  try {
    const raw = localStorage.getItem(CACHE_PREFIX + kind);
    return raw ? JSON.parse(raw) : null;
  } catch (e) {
    return null;
  }
}
function clearFromCache(kind) {
  try { localStorage.removeItem(CACHE_PREFIX + kind); } catch (e) { /* ignora */ }
}
function fmtCacheTime(ts) {
  if (!ts) return "";
  return new Date(ts).toLocaleString("pt-BR", { day: "2-digit", month: "2-digit", hour: "2-digit", minute: "2-digit" });
}

function downloadCSV(rows, filename) {
  if (!rows.length) return;
  const headers = Object.keys(rows[0]);
  const escape = (v) => {
    const s = String(v ?? "");
    return /[",;\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
  };
  const lines = [headers.join(";"), ...rows.map((r) => headers.map((h) => escape(r[h])).join(";"))];
  const blob = new Blob(["\uFEFF" + lines.join("\n")], { type: "text/csv;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url; a.download = filename; a.click();
  URL.revokeObjectURL(url);
}

/* ============================================================
   PARSE DE ARQUIVO (CSV / XLSX)
   ============================================================ */
function parseFile(file) {
  return new Promise((resolve, reject) => {
    const ext = file.name.split(".").pop().toLowerCase();
    if (ext === "csv") {
      Papa.parse(file, {
        header: true, skipEmptyLines: true, dynamicTyping: false,
        complete: (res) => resolve({ rows: res.data, headers: res.meta.fields || [] }),
        error: reject,
      });
    } else {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const wb = XLSX.read(e.target.result, { type: "binary", cellDates: true });
          const ws = wb.Sheets[wb.SheetNames[0]];
          const rows = XLSX.utils.sheet_to_json(ws, { defval: "", raw: true });
          const headers = rows.length ? Object.keys(rows[0]) : [];
          resolve({ rows, headers });
        } catch (err) { reject(err); }
      };
      reader.onerror = reject;
      reader.readAsBinaryString(file);
    }
  });
}

/* ============================================================
   COMPONENTES DE PAPEL (relatórios impressos)
   ============================================================ */
function PaperHeader({ config, subtitulo }) {
  const iniciais = (config.empresa || "RT").replace(/[^A-ZÇÃÕÁÉÍÓÚ]/gi, "").slice(0, 2).toUpperCase() || "RT";
  return (
    <>
      {config.logoDataUrl
        ? <div className="paper-badge-img" />
        : <div className="paper-badge">{iniciais}</div>}
      <div className="paper-headtext">
        <div className="paper-empresa">{config.empresa}</div>
        <div className="paper-local">{config.local}</div>
        <div className="paper-pcp">PCP - PLANEJAMENTO E CONTROLE DE PRODUÇÃO</div>
      </div>
      <hr className="paper-hr" />
      {subtitulo && <div className="paper-title">{subtitulo}</div>}
    </>
  );
}

function RelatorioLider({ blocos, mesLabel, config }) {
  if (!blocos.length) {
    return <div className="paper-page"><PaperHeader config={config} /><p style={{ textAlign: "center", color: "#8A7F68" }}>Nenhum dado para os filtros selecionados.</p></div>;
  }
  return (
    <>
      {blocos.map((b) => (
        <div className="paper-page" key={b.fiscal}>
          <PaperHeader config={config} subtitulo="Relatório de Produção Fiscal" />
          <div className="paper-meta">
            POLO: {b.polo} — LÍDER: {b.fiscal}<br />
            EMISSÃO: {fmtDateBR(new Date())} | REFERÊNCIA: {mesLabel}
          </div>
          <table className="paper-table">
            <thead>
              <tr>
                <th>ID</th><th>Tarefa</th><th>Colaborador</th>
                <th className="num">Dias</th><th className="num">Produção</th>
                <th className="num">Cota dia</th><th className="num">Excedente</th>
                <th className="num">Valor unitario</th><th className="num">Prêmio de Produção</th>
              </tr>
            </thead>
            <tbody>
              {b.linhas.map((r, i) => (
                <tr key={r.key}>
                  <td>{i + 1}</td>
                  <td>{r.tarefa}{r.municipio && r.municipio !== "—" ? ` (${r.municipio})` : ""}</td>
                  <td>{r.colaborador}</td>
                  <td className="num">{r.dias}</td>
                  <td className="num">{fmtInt(r.producaoTotal)}</td>
                  <td className="num">{r.temRegra ? fmtInt(r.cotaDia) : "—"}</td>
                  <td className="num">{fmtInt(r.excedenteTotal)}</td>
                  <td className="num">{fmtBRL(r.valorCacho)}</td>
                  <td className="num">{fmtBRL(r.premioTotal)}</td>
                </tr>
              ))}
            </tbody>
          </table>
          <div className="paper-total" style={{ flexDirection: "column", alignItems: "flex-end", gap: 4 }}>
            <span>TOTAL PP DA EQUIPE: {fmtBRL(b.totalPP)} · {b.numColabs} colaborador(es)</span>
            <span style={{ color: "#A5433A" }}>
              PRÊMIO DE LIDERANÇA: {fmtBRL(b.premioLideranca)}
              {b.tetoAplicado ? ` (teto aplicado — equipe com ${b.numColabs} < ${LIDERANCA_TIME_MIN})` : ""}
            </span>
          </div>
          <div className="paper-sign">
            <div className="line" />
            {b.fiscal}
          </div>
          {config.responsavelNome && (
            <div className="paper-footdate">{config.responsavelNome} — {config.responsavelCargo}</div>
          )}
        </div>
      ))}
    </>
  );
}

function ExtratoIndividual({ colaboradores, resumoPorTarefa, mesLabel, config, rescisaoMap, emptyMsg }) {
  if (!colaboradores.length) {
    return <div className="paper-page"><PaperHeader config={config} /><p style={{ textAlign: "center", color: "#8A7F68", padding: "40px 20px" }}>{emptyMsg || "Nenhum dado para os filtros selecionados."}</p></div>;
  }
  return (
    <>
      {colaboradores.map((g) => {
        // consolida lançamentos diários por DATA + FAZENDA + TAREFA (mesmo critério do VBA)
        const diarioMap = new Map();
        g.detalhe.forEach((d) => {
          const k = d.DATA_STR + "|" + d.FAZENDA + "|" + d.TAREFA;
          if (!diarioMap.has(k)) {
            diarioMap.set(k, {
              ...d,
              PRODUCAO: 0,
              EXCEDENTE_DIA: 0,
              PREMIO_COTA_DIA: 0,
            });
          }
          const item = diarioMap.get(k);
          item.PRODUCAO += d.PRODUCAO;
          item.EXCEDENTE_DIA += d.EXCEDENTE_DIA;
          item.PREMIO_COTA_DIA += d.PREMIO_COTA_DIA;
        });
        const linhasDiarias = [...diarioMap.values()].sort((a, b) => a.DATA - b.DATA);
        const resumoTarefas = resumoPorTarefa.filter(
          (r) => (g.matricula && r.matricula === g.matricula) || r.colaborador === g.colaborador
        );
        const totalGeral = resumoTarefas.reduce((s, r) => s + r.premioTotal, 0);
        const infoRescisao = rescisaoMap ? rescisaoMap.get(cleanName(g.colaborador)) : null;
        const matExibida = infoRescisao?.matricula || g.matricula || "—";
        const ceiExibido = infoRescisao?.cei || g.cei || "—";
        const isRescisaoNoMes = infoRescisao?.dataSaida && g.detalhe?.some((d) => d.MES === infoRescisao.mesSaida);
        const demExibida = isRescisaoNoMes ? fmtDateBR(infoRescisao.dataSaida) : null;

        const Via = ({ label }) => (
          <div className="paper-page" key={label}>
            <PaperHeader config={config} />
            <div className="paper-title" style={{ fontSize: 13.5 }}>Extrato de Produção Individual</div>
            <div className="paper-sub">REFERÊNCIA: {mesLabel}</div>
            <div className="paper-via">{label}</div>
            <div className="paper-colab" style={{ margin: "3px 0 6px", fontSize: 10.5, lineHeight: 1.3 }}>
              <strong>COLABORADOR:</strong> {g.colaborador} &nbsp;·&nbsp; <strong>MATRÍCULA:</strong> {matExibida} &nbsp;·&nbsp; <strong>CEI:</strong> {ceiExibido}
            </div>
            {demExibida && (
              <div style={{ textAlign: "center", fontSize: 10.5, fontWeight: 700, color: "#A5433A", marginBottom: 6 }}>
                FECHAMENTO DE RESCISÃO — DATA DE SAÍDA: {demExibida}
              </div>
            )}

            <table className="paper-table">
              <thead>
                <tr>
                  <th>Data</th>
                  <th>Fazenda</th>
                  <th>Tarefa</th>
                  <th>Unidade</th>
                  <th className="num">Produção</th>
                  <th className="num">Cota dia</th>
                  <th className="num">Excedente</th>
                  <th className="num">Valor unitario</th>
                  <th className="num">Prêmio</th>
                </tr>
              </thead>
              <tbody>
                {linhasDiarias.map((d, i) => (
                  <tr key={i}>
                    <td>{d.DATA_STR}</td>
                    <td>{d.FAZENDA || "—"}</td>
                    <td>{d.TAREFA}</td>
                    <td>{getUnidadeTarefa(d.TAREFA, d.UNIDADE)}</td>
                    <td className="num">{fmtInt(d.PRODUCAO)}</td>
                    <td className="num">{d.TEM_REGRA ? fmtInt(d.COTA_DIA) : "—"}</td>
                    <td className="num">{fmtInt(d.EXCEDENTE_DIA)}</td>
                    <td className="num">{fmtBRL(d.VALOR_CACHO)}</td>
                    <td className="num">{fmtBRL(d.PREMIO_COTA_DIA)}</td>
                  </tr>
                ))}
              </tbody>
            </table>

            <div className="paper-title-sm">Resumo de Premiação</div>
            <table className="paper-table">
              <thead>
                <tr>
                  <th>Tarefa</th>
                  <th className="num">Produção</th>
                  <th className="num">Excedente</th>
                  <th className="num">Prêmio</th>
                </tr>
              </thead>
              <tbody>
                {resumoTarefas.map((r) => (
                  <tr key={r.key}>
                    <td>{r.tarefa}{r.municipio && r.municipio !== "—" ? ` (${r.municipio})` : ""}</td>
                    <td className="num">{fmtInt(r.producaoTotal)}</td>
                    <td className="num">{fmtInt(r.excedenteTotal)}</td>
                    <td className="num">{fmtBRL(r.premioTotal)}</td>
                  </tr>
                ))}
              </tbody>
            </table>

            <div className="paper-total"><span>TOTAL GERAL: {fmtBRL(totalGeral)}</span></div>
            <div className="paper-sign">
              <div className="line" />
              Assinatura Colaborador
            </div>
          </div>
        );

        return (
          <React.Fragment key={g.key}>
            <Via label="1ª VIA: EMPREGADOR" />
            <Via label="2ª VIA: COLABORADOR" />
          </React.Fragment>
        );
      })}
    </>
  );
}

/* ============================================================
   SÍNTESE DE PRÊMIO — documento final de conferência/assinatura
   ============================================================ */
function SinteseRelatorio({ modo, linhas, mesLabel, config, rotulo, editMode, onEditValue, onRestoreValue }) {
  const total = linhas.reduce((s, r) => s + r.valor, 0);
  const colExtra = modo === "fiscais" ? "polo" : modo === "rescisao" ? "extra" : null;
  const extraHeader = modo === "fiscais" ? "Polo" : modo === "rescisao" ? "Data de Saída" : null;

  if (!linhas.length) {
    return (
      <div className="paper-page">
        <PaperHeader config={config} subtitulo={`Síntese Prêmio Produção ${mesLabel}`} />
        <p style={{ textAlign: "center", color: "#8A7F68" }}>Nenhum dado para os filtros selecionados.</p>
      </div>
    );
  }

  return (
    <div className="paper-page">
      <PaperHeader config={config} subtitulo={`Síntese Prêmio Produção ${mesLabel}`} />
      {rotulo && <div className="paper-sub" style={{ fontWeight: 700, marginBottom: 12 }}>{rotulo}</div>}

      <table className="paper-table paper-table-sintese">
        <thead>
          <tr>
            {colExtra && <th>{extraHeader}</th>}
            <th>{modo === "fiscais" ? "Fiscais" : "Colaborador"}</th>
            <th className="num">Prêmio de Produção</th>
          </tr>
        </thead>
        <tbody>
          {linhas.map((r) => (
            <tr key={r.key}>
              {colExtra && <td>{r[colExtra]}</td>}
              <td>
                {r.label}
                {r.retroativo > 0 && (
                  <span
                    className="pcd-no-print"
                    title={`Inclui ${fmtBRL(r.retroativo)} de retroativo/férias`}
                    style={{ color: "#7C9A5E", fontSize: 10, marginLeft: 6, fontWeight: 500 }}
                  >
                    (+retro)
                  </span>
                )}
                {r.editado && (
                  <span
                    title="Valor editado manualmente — clique pra restaurar o original"
                    style={{ color: "#A5433A", marginLeft: 5, cursor: editMode ? "pointer" : "default", fontSize: 11 }}
                    onClick={() => editMode && onRestoreValue(r.key)}
                  >
                    ✎
                  </span>
                )}
              </td>
              <td className="num">
                {editMode ? (
                  <input
                    type="text"
                    className="pcd-sintese-input"
                    defaultValue={r.valor.toFixed(2).replace(".", ",")}
                    onBlur={(e) => onEditValue(r.key, e.target.value)}
                  />
                ) : (
                  fmtBRL(r.valor)
                )}
              </td>
            </tr>
          ))}
          <tr className="sintese-total-row">
            <td colSpan={colExtra ? 2 : 1}>TOTAL</td>
            <td className="num">{fmtBRL(total)}</td>
          </tr>
        </tbody>
      </table>

      <div className="paper-sign" style={{ marginTop: 56 }}>
        <div className="line" />
        {config.responsavelNome || "assinatura"}
        {config.responsavelCargo && <div style={{ fontSize: 11, color: "#4A4030", marginTop: 2 }}>{config.responsavelCargo}</div>}
      </div>
    </div>
  );
}

/* ============================================================
   COMPONENTE PRINCIPAL
   ============================================================ */
export default function MotorCotaDiaria() {
  // --- dados brutos ---
  const [prodRaw, setProdRaw] = useState(null); // { rows, headers, fileName }
  const [regrasRaw, setRegrasRaw] = useState(null);
  const [mapProd, setMapProd] = useState({});
  const [mapRegras, setMapRegras] = useState({});
  const [showMapProd, setShowMapProd] = useState(false);
  const [showMapRegras, setShowMapRegras] = useState(false);
  const [urlRegras, setUrlRegras] = useState("");

  // --- configurações opcionais (de-para fiscal / tarefas que pagam produção) ---
  const [showConfig, setShowConfig] = useState(false);
  const [fiscalRaw, setFiscalRaw] = useState(null);
  const [mapFiscal, setMapFiscal] = useState({});
  const [showMapFiscal, setShowMapFiscal] = useState(false);
  const [urlFiscal, setUrlFiscal] = useState("");

  const [tarefasRaw, setTarefasRaw] = useState(null);
  const [mapTarefas, setMapTarefas] = useState({});
  const [showMapTarefas, setShowMapTarefas] = useState(false);
  const [urlTarefas, setUrlTarefas] = useState("");

  const [rescisaoRaw, setRescisaoRaw] = useState(null);
  const [mapRescisao, setMapRescisao] = useState({});
  const [showMapRescisao, setShowMapRescisao] = useState(false);
  const [urlRescisao, setUrlRescisao] = useState("");

  const [retroativoRaw, setRetroativoRaw] = useState(null);
  const [mapRetroativo, setMapRetroativo] = useState({});
  const [showMapRetroativo, setShowMapRetroativo] = useState(false);
  const [urlRetroativo, setUrlRetroativo] = useState("");

  const [urlLoading, setUrlLoading] = useState(null); // 'regras' | 'fiscal' | 'tarefas' | 'rescisao' | 'retroativo' | null
  const [cacheInfo, setCacheInfo] = useState({ regras: null, fiscal: null, tarefas: null, rescisao: null, retroativo: null });

  // --- resultado calculado ---
  const [computed, setComputed] = useState(null); // array de linhas canônicas + campos calculados
  const [computeError, setComputeError] = useState(null);
  const [computeWarnings, setComputeWarnings] = useState([]);

  // --- filtros ---
  const [fMes, setFMes] = useState("TODOS");
  const [fPolo, setFPolo] = useState("TODOS");
  const [fMunicipio, setFMunicipio] = useState("TODOS");
  const [fLider, setFLider] = useState("TODOS");
  const [fTarefa, setFTarefa] = useState("TODOS");

  // --- tabela ---
  const [sortKey, setSortKey] = useState("PREMIO_TOTAL");
  const [sortDir, setSortDir] = useState("desc");
  const [expanded, setExpanded] = useState(() => new Set());

  // --- relatórios (líder / extrato individual) ---
  const [reportTab, setReportTab] = useState(null); // null | 'lider' | 'extrato' | 'sintese'
  const [reportLiderSel, setReportLiderSel] = useState("TODOS");
  const [reportColabSel, setReportColabSel] = useState("TODOS");
  const [sinteseModo, setSinteseModo] = useState("colaboradores"); // 'colaboradores' | 'fiscais'
  const [sinteseRotulo, setSinteseRotulo] = useState("");
  const [sinteseOverrides, setSinteseOverrides] = useState({}); // { [key]: valorEditado }
  const [sinteseEditMode, setSinteseEditMode] = useState(false);
  const [reportConfig, setReportConfig] = useState({
    empresa: "RT - AGRÍCOLA",
    local: "CONCÓRDIA DO PARÁ - 2026",
    responsavelNome: "",
    responsavelCargo: "Coordenador Agrícola",
    logoDataUrl: LOGO_RT_DEFAULT,
  });
  const inputLogoRef = useRef(null);

  const inputProdRef = useRef(null);
  const inputRegrasRef = useRef(null);
  const inputFiscalRef = useRef(null);
  const inputTarefasRef = useRef(null);
  const inputRescisaoRef = useRef(null);
  const inputRetroativoRef = useRef(null);

  const CONFIG_KIND = {
    prod: { aliases: PRODUCAO_ALIASES, setRaw: setProdRaw, setMap: setMapProd, setShow: setShowMapProd },
    regras: { aliases: REGRAS_ALIASES, setRaw: setRegrasRaw, setMap: setMapRegras, setShow: setShowMapRegras },
    fiscal: { aliases: FISCAL_ALIASES, setRaw: setFiscalRaw, setMap: setMapFiscal, setShow: setShowMapFiscal },
    tarefas: { aliases: TAREFAS_ALIASES, setRaw: setTarefasRaw, setMap: setMapTarefas, setShow: setShowMapTarefas },
    rescisao: { aliases: RESCISAO_ALIASES, setRaw: setRescisaoRaw, setMap: setMapRescisao, setShow: setShowMapRescisao },
    retroativo: { aliases: RETROATIVO_ALIASES, setRaw: setRetroativoRaw, setMap: setMapRetroativo, setShow: setShowMapRetroativo },
  };
  const CACHEAVEIS = ["regras", "fiscal", "tarefas", "rescisao", "retroativo"]; // produção nunca é cacheada de propósito

  const aplicarDadosCarregados = useCallback((kind, rows, headers, fileName, sourceUrl) => {
    const cfg = CONFIG_KIND[kind];
    cfg.setRaw({ rows, headers, fileName });
    cfg.setMap(guessMapping(headers, cfg.aliases));
    cfg.setShow(true);
    setComputed(null);
    setComputeError(null);
    setComputeWarnings([]);
    if (CACHEAVEIS.includes(kind)) {
      const record = saveToCache(kind, { rows, headers, fileName, mapping: guessMapping(headers, cfg.aliases), sourceUrl: sourceUrl || null });
      setCacheInfo((prev) => ({ ...prev, [kind]: { savedAt: record.savedAt, fileName } }));
    }
  }, []);

  // carrega o cache assim que o app abre (só regras / fiscal / tarefas / rescisao / retroativo)
  useEffect(() => {
    CACHEAVEIS.forEach((kind) => {
      const cached = loadFromCache(kind);
      if (!cached) return;
      const cfg = CONFIG_KIND[kind];
      cfg.setRaw({ rows: cached.rows, headers: cached.headers, fileName: cached.fileName });
      const guessed = guessMapping(cached.headers || [], cfg.aliases);
      const savedMapping = Object.fromEntries(Object.entries(cached.mapping || {}).filter(([, v]) => v));
      cfg.setMap({ ...guessed, ...savedMapping });
      setCacheInfo((prev) => ({ ...prev, [kind]: { savedAt: cached.savedAt, fileName: cached.fileName } }));
      if (kind === "regras" && cached.sourceUrl) setUrlRegras(cached.sourceUrl);
      if (kind === "fiscal" && cached.sourceUrl) setUrlFiscal(cached.sourceUrl);
      if (kind === "tarefas" && cached.sourceUrl) setUrlTarefas(cached.sourceUrl);
      if (kind === "rescisao" && cached.sourceUrl) setUrlRescisao(cached.sourceUrl);
      if (kind === "retroativo" && cached.sourceUrl) setUrlRetroativo(cached.sourceUrl);
    });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // qualquer ajuste manual no mapeamento também atualiza o cache (regras/fiscal/tarefas/rescisão/retroativo)
  useEffect(() => {
    if (!regrasRaw) return;
    const record = saveToCache("regras", { rows: regrasRaw.rows, headers: regrasRaw.headers, fileName: regrasRaw.fileName, mapping: mapRegras, sourceUrl: urlRegras || null });
    setCacheInfo((prev) => ({ ...prev, regras: { savedAt: record.savedAt, fileName: regrasRaw.fileName } }));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [mapRegras]);

  useEffect(() => {
    if (!fiscalRaw) return;
    const record = saveToCache("fiscal", { rows: fiscalRaw.rows, headers: fiscalRaw.headers, fileName: fiscalRaw.fileName, mapping: mapFiscal, sourceUrl: urlFiscal || null });
    setCacheInfo((prev) => ({ ...prev, fiscal: { savedAt: record.savedAt, fileName: fiscalRaw.fileName } }));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [mapFiscal]);

  useEffect(() => {
    if (!tarefasRaw) return;
    const record = saveToCache("tarefas", { rows: tarefasRaw.rows, headers: tarefasRaw.headers, fileName: tarefasRaw.fileName, mapping: mapTarefas, sourceUrl: urlTarefas || null });
    setCacheInfo((prev) => ({ ...prev, tarefas: { savedAt: record.savedAt, fileName: tarefasRaw.fileName } }));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [mapTarefas]);

  useEffect(() => {
    if (!rescisaoRaw) return;
    const record = saveToCache("rescisao", { rows: rescisaoRaw.rows, headers: rescisaoRaw.headers, fileName: rescisaoRaw.fileName, mapping: mapRescisao, sourceUrl: urlRescisao || null });
    setCacheInfo((prev) => ({ ...prev, rescisao: { savedAt: record.savedAt, fileName: rescisaoRaw.fileName } }));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [mapRescisao]);

  useEffect(() => {
    if (!retroativoRaw) return;
    const record = saveToCache("retroativo", { rows: retroativoRaw.rows, headers: retroativoRaw.headers, fileName: retroativoRaw.fileName, mapping: mapRetroativo, sourceUrl: urlRetroativo || null });
    setCacheInfo((prev) => ({ ...prev, retroativo: { savedAt: record.savedAt, fileName: retroativoRaw.fileName } }));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [mapRetroativo]);

  const esquecerCache = (kind) => {
    clearFromCache(kind);
    const cfg = CONFIG_KIND[kind];
    cfg.setRaw(null);
    cfg.setMap({});
    setCacheInfo((prev) => ({ ...prev, [kind]: null }));
  };

  const handleUpload = useCallback(async (file, kind) => {
    try {
      const { rows, headers } = await parseFile(file);
      aplicarDadosCarregados(kind, rows, headers, file.name);
    } catch (err) {
      setComputeError("Não consegui ler o arquivo. Confira se é um .csv ou .xlsx válido.");
    }
  }, [aplicarDadosCarregados]);

  const handleLoadUrl = useCallback(async (url, kind) => {
    if (!url.trim()) return;
    setUrlLoading(kind);
    try {
      const res = await fetch(url.trim());
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const text = await res.text();
      const parsed = Papa.parse(text, { header: true, skipEmptyLines: true });
      if (!parsed.data.length) throw new Error("planilha vazia ou formato inesperado");
      aplicarDadosCarregados(kind, parsed.data, parsed.meta.fields || [], "URL do Google Sheets", url.trim());
    } catch (err) {
      setComputeError(
        `Não consegui carregar a URL (${{ regras: "regras de cota", fiscal: "de-para fiscal", tarefas: "tarefas", rescisao: "lista de rescisão", retroativo: "retroativos/férias" }[kind] || kind}). ` +
        `Pode ser bloqueio de CORS do Google — publique a planilha como CSV (Arquivo > Compartilhar > Publicar na web > CSV) ` +
        `e, se ainda não funcionar, exporta e sobe o arquivo manualmente. Detalhe técnico: ${err.message}`
      );
    } finally {
      setUrlLoading(null);
    }
  }, [aplicarDadosCarregados]);

  const mappingOk = (mapping, required) => required.every((f) => mapping[f]);

  const loadDemo = () => {
    const tarefas = ["CFF SACHO", "CFF FOICE"];
    const nomes = [
      ["001", "JOÃO PEREIRA", "MARCOS (LÍDER)"],
      ["002", "MARIA SOUZA", "MARCOS (LÍDER)"],
      ["003", "PEDRO LIMA", "MARCOS (LÍDER)"],
      ["004", "ANA COSTA", "IVETE (LÍDER)"],
      ["005", "CARLOS DIAS", "IVETE (LÍDER)"],
    ];
    const polos = { "MARCOS (LÍDER)": "POLO NORTE", "IVETE (LÍDER)": "POLO SUL" };
    const municipios = { "MARCOS (LÍDER)": "ABAETETUBA", "IVETE (LÍDER)": "MOJU" };
    const demoRows = [];
    for (let d = 1; d <= 20; d++) {
      const date = new Date(2026, 5, d);
      nomes.forEach(([mat, nome, lider]) => {
        const tarefa = tarefas[Math.floor(Math.random() * tarefas.length)];
        const base = 60 + Math.random() * 90;
        demoRows.push({
          DATA: fmtDateBR(date), MATRICULA: mat, COLABORADOR: nome, TAREFA: tarefa,
          MUNICIPIO: municipios[lider], POLO: polos[lider], FAZENDA: "FAZENDA " + polos[lider],
          FISCAL: lider, PRODUCAO: Math.round(base),
        });
      });
    }
    const headersP = Object.keys(demoRows[0]);
    setProdRaw({ rows: demoRows, headers: headersP, fileName: "exemplo_producao.csv" });
    setMapProd(guessMapping(headersP, PRODUCAO_ALIASES));

    const demoRegras = [
      { TAREFA: "CFF SACHO", MUNICIPIO: "ABAETETUBA", "COTA DIA": 90, "VALOR CACHO": 0.45 },
      { TAREFA: "CFF FOICE", MUNICIPIO: "ABAETETUBA", "COTA DIA": 80, "VALOR CACHO": 0.5 },
      { TAREFA: "CFF SACHO", MUNICIPIO: "MOJU", "COTA DIA": 95, "VALOR CACHO": 0.42 },
      { TAREFA: "CFF FOICE", MUNICIPIO: "MOJU", "COTA DIA": 85, "VALOR CACHO": 0.47 },
    ];
    const headersR = Object.keys(demoRegras[0]);
    setRegrasRaw({ rows: demoRegras, headers: headersR, fileName: "exemplo_regras.csv" });
    setMapRegras(guessMapping(headersR, REGRAS_ALIASES));

    const demoRetro = [
      { COLABORADOR: "JOÃO PEREIRA", "VALOR RETROATIVO": 150.0, "MES DE PAGAMENTO": "06/2026", MUNICIPIO: "ABAETETUBA", POLO: "POLO NORTE" },
      { COLABORADOR: "MARIA SOUZA", "VALOR RETROATIVO": 85.5, "MES DE PAGAMENTO": "06/2026", MUNICIPIO: "ABAETETUBA", POLO: "POLO NORTE" },
    ];
    const headersRet = Object.keys(demoRetro[0]);
    setRetroativoRaw({ rows: demoRetro, headers: headersRet, fileName: "exemplo_retroativos.csv" });
    setMapRetroativo(guessMapping(headersRet, RETROATIVO_ALIASES));

    setShowMapProd(false); setShowMapRegras(false); setShowMapRetroativo(false);
    setComputed(null); setComputeError(null);
  };

  const canCalculate =
    prodRaw && regrasRaw && mappingOk(mapProd, PRODUCAO_REQUIRED) && mappingOk(mapRegras, REGRAS_REQUIRED);

  const calcular = () => {
    try {
      // 1) canonicaliza produção
      const prodCanon = prodRaw.rows
        .map((r) => {
          const date = parseDateValue(r[mapProd.DATA]);
          return {
            DATA: date, DATA_STR: fmtDateBR(date), MES: monthKey(date),
            MATRICULA: mapProd.MATRICULA ? cleanMatricula(r[mapProd.MATRICULA]) : "",
            COLABORADOR: String(r[mapProd.COLABORADOR] ?? "").trim().toUpperCase(),
            TAREFA: String(r[mapProd.TAREFA] ?? "").trim().toUpperCase(),
            MUNICIPIO: mapProd.MUNICIPIO ? String(r[mapProd.MUNICIPIO] ?? "").trim().toUpperCase() : "",
            POLO: mapProd.POLO ? String(r[mapProd.POLO] ?? "").trim().toUpperCase() : "—",
            FAZENDA: mapProd.FAZENDA ? String(r[mapProd.FAZENDA] ?? "").trim().toUpperCase() : "",
            FISCAL: mapProd.FISCAL ? String(r[mapProd.FISCAL] ?? "").trim().toUpperCase() : "—",
            QUADRA: mapProd.QUADRA ? String(r[mapProd.QUADRA] ?? "").trim().toUpperCase() : "",
            UNIDADE: getUnidadeTarefa(String(r[mapProd.TAREFA] ?? ""), mapProd.UNIDADE ? r[mapProd.UNIDADE] : null),
            PRODUCAO: toNum(r[mapProd.PRODUCAO]),
          };
        })
        .filter((r) => r.DATA && r.COLABORADOR && r.TAREFA);

      if (!prodCanon.length) {
        setComputeError("Não achei nenhuma linha de produção válida após o mapeamento. Confira as colunas de DATA, COLABORADOR, TAREFA e PRODUÇÃO.");
        return;
      }

      // 1.1) Filtra tarefas que NÃO pagam produção (se a config estiver carregada)
      let prodFiltrado = prodCanon;
      let tarefasIgnoradas = 0;
      let tarefasNaoListadas = new Set();
      if (tarefasRaw && mappingOk(mapTarefas, TAREFAS_REQUIRED)) {
        const validas = new Set();
        tarefasRaw.rows.forEach((r) => {
          const tarefa = String(r[mapTarefas.TAREFA] ?? "").trim().toUpperCase();
          if (!tarefa) return;
          if (mapTarefas.PAGA_PRODUCAO) {
            const v = String(r[mapTarefas.PAGA_PRODUCAO] ?? "").trim().toUpperCase();
            if (["SIM", "S", "TRUE", "1", "X", "YES"].includes(v)) validas.add(tarefa);
          } else {
            validas.add(tarefa);
          }
        });
        const antes = prodFiltrado.length;
        prodFiltrado = prodFiltrado.filter((r) => {
          const ok = validas.has(r.TAREFA);
          if (!ok) tarefasNaoListadas.add(r.TAREFA);
          return ok;
        });
        tarefasIgnoradas = antes - prodFiltrado.length;
      }

      // 1.2) Aplica de-para de Fiscal (usuário -> nome completo), se a config estiver carregada
      let semNomeFiscal = 0;
      if (fiscalRaw && mappingOk(mapFiscal, FISCAL_REQUIRED)) {
        const nomeMap = new Map();
        fiscalRaw.rows.forEach((r) => {
          const usuario = String(r[mapFiscal.USUARIO] ?? "").trim().toUpperCase();
          const nome = String(r[mapFiscal.NOME_COMPLETO] ?? "").trim();
          if (usuario) nomeMap.set(usuario, nome || usuario);
        });
        prodFiltrado = prodFiltrado.map((r) => {
          const nome = nomeMap.get(r.FISCAL);
          if (!nome && r.FISCAL !== "—") semNomeFiscal++;
          return { ...r, FISCAL: nome || r.FISCAL };
        });
      }

      // 1.4) Mapa de regras padrão (chave TAREFA|MUNICIPIO, com fallback TAREFA|*)
      //      + Lista separada de Exceções por Fazenda (só quando a coluna FAZENDA estiver preenchida na linha da regra)
      const regraMap = new Map();
      const excecoesFazenda = [];
      regrasRaw.rows.forEach((r) => {
        const tarefa = String(r[mapRegras.TAREFA] ?? "").trim().toUpperCase();
        if (!tarefa) return;
        const municipio = mapRegras.MUNICIPIO ? String(r[mapRegras.MUNICIPIO] ?? "").trim().toUpperCase() : "";
        const fazenda = mapRegras.FAZENDA ? String(r[mapRegras.FAZENDA] ?? "").trim().toUpperCase() : "";
        const cotaDia = toNum(r[mapRegras.COTA_DIA]);
        const rawValor = mapRegras.VALOR_CACHO ? r[mapRegras.VALOR_CACHO] : "";
        const temValorExplicito = rawValor !== null && rawValor !== undefined && String(rawValor).trim() !== "";
        const valorCacho = toNum(rawValor);

        if (fazenda) {
          excecoesFazenda.push({
            tarefa,
            municipio,
            fazenda,
            fazendaNorm: cleanName(fazenda),
            cotaDia,
            valorCacho,
            temValorExplicito,
          });
        } else {
          const key = municipio ? `${tarefa}|${municipio}` : `${tarefa}|*`;
          regraMap.set(key, { cotaDia, valorCacho });
        }
      });

      const encontrarExcecaoFazenda = (r) => {
        if (!excecoesFazenda.length || !r.FAZENDA) return null;
        const fazRowNorm = cleanName(r.FAZENDA);
        if (!fazRowNorm) return null;
        // 1º Tenta exceção que especificou TAREFA + MUNICÍPIO + FAZENDA
        // 2º Tenta exceção que especificou apenas TAREFA + FAZENDA (município em branco na regra)
        return (
          excecoesFazenda.find(
            (ex) =>
              ex.tarefa === r.TAREFA &&
              ex.municipio &&
              ex.municipio === r.MUNICIPIO &&
              (fazRowNorm === ex.fazendaNorm || fazRowNorm.includes(ex.fazendaNorm))
          ) ||
          excecoesFazenda.find(
            (ex) =>
              ex.tarefa === r.TAREFA &&
              !ex.municipio &&
              (fazRowNorm === ex.fazendaNorm || fazRowNorm.includes(ex.fazendaNorm))
          ) ||
          null
        );
      };

      // 1.5) Consolida múltiplos lançamentos do MESMO dia/colaborador/tarefa/município
      // (a cota diária precisa comparar com o TOTAL produzido no dia, não com cada
      // lançamento avulso — um colaborador pode ter várias entradas no mesmo dia).
      // Se o lançamento cair numa exceção de fazenda, separa a chave apenas para essa exceção.
      const diaMap = new Map();
      prodFiltrado.forEach((r) => {
        const ex = encontrarExcecaoFazenda(r);
        const exKey = ex ? `EX:${ex.fazendaNorm}` : "";
        const key = [r.DATA_STR, r.MATRICULA, r.COLABORADOR, r.TAREFA, r.MUNICIPIO, exKey].join("|");
        if (!diaMap.has(key)) {
          diaMap.set(key, { ...r, PRODUCAO: 0, LANCAMENTOS: 0, _fazendas: new Set(), _quadras: new Set(), _excecaoFazenda: ex || null });
        }
        const g = diaMap.get(key);
        g.PRODUCAO += r.PRODUCAO;
        g.LANCAMENTOS += 1;
        if (r.FAZENDA) g._fazendas.add(r.FAZENDA);
        if (r.QUADRA) g._quadras.add(r.QUADRA);
      });
      const prodConsolidado = [...diaMap.values()].map((g) => ({
        ...g,
        FAZENDA: g._fazendas.size ? [...g._fazendas].join(" / ") : g.FAZENDA,
        QUADRA: g._quadras.size ? [...g._quadras].join(" / ") : g.QUADRA,
      }));

      // 2) aplica o motor de cota diária (agora em cima do dia já consolidado)
      let semRegra = 0;
      const withCalc = prodConsolidado.map((r) => {
        const regraPadrao =
          regraMap.get(`${r.TAREFA}|${r.MUNICIPIO}`) ||
          regraMap.get(`${r.TAREFA}|*`) ||
          null;
        const ex = r._excecaoFazenda || encontrarExcecaoFazenda(r);
        const temRegra = Boolean(ex || regraPadrao);
        if (!temRegra) semRegra++;

        const cotaDia = ex ? ex.cotaDia : (regraPadrao ? regraPadrao.cotaDia : 0);
        const valorCacho = ex
          ? ((ex.temValorExplicito && ex.valorCacho > 0) ? ex.valorCacho : (regraPadrao ? regraPadrao.valorCacho : ex.valorCacho))
          : (regraPadrao ? regraPadrao.valorCacho : 0);

        const excedente = Math.max(0, r.PRODUCAO - cotaDia);
        const premio = excedente * valorCacho;
        return {
          ...r, COTA_DIA: cotaDia, VALOR_CACHO: valorCacho,
          EXCEDENTE_DIA: excedente, PREMIO_COTA_DIA: premio,
          BATEU_COTA: temRegra ? (cotaDia > 0 ? r.PRODUCAO >= cotaDia : r.PRODUCAO > 0) : null,
          TEM_REGRA: temRegra,
          EXCECAO_FAZENDA: ex ? ex.fazenda : "",
        };
      });

      setComputed(withCalc);

      const avisos = [];
      if (tarefasIgnoradas > 0) {
        avisos.push(`${tarefasIgnoradas} lançamento(s) ignorado(s) por serem de tarefa(s) fora da lista "paga produção" (${[...tarefasNaoListadas].join(", ")}).`);
      }
      if (semNomeFiscal > 0) {
        avisos.push(`${semNomeFiscal} lançamento(s) com usuário de fiscal sem correspondência no de-para — mantive o código original.`);
      }
      if (semRegra > 0) {
        avisos.push(`${semRegra} lançamento(s) consolidado(s) não encontraram regra de cota (tarefa/município sem match) — prêmio ficou zerado para eles.`);
      }
      setComputeWarnings(avisos);
      setComputeError(null);
      setFMes("TODOS"); setFPolo("TODOS"); setFLider("TODOS"); setFTarefa("TODOS");
      setSinteseOverrides({});
      setSinteseEditMode(false);
      setExpanded(new Set());
    } catch (err) {
      setComputeError("Erro ao calcular: " + err.message);
    }
  };

  /* ---- opções de filtro ---- */
  const options = useMemo(() => {
    if (!computed) return { meses: [], polos: [], municipios: [], lideres: [], tarefas: [] };
    const meses = [...new Set(computed.map((r) => r.MES))].sort();
    const polos = [...new Set(computed.map((r) => r.POLO))].sort();
    const municipios = [...new Set(computed.map((r) => r.MUNICIPIO))].filter(Boolean).sort();
    const lideres = [...new Set(computed.map((r) => r.FISCAL))].sort();
    const tarefas = [...new Set(computed.map((r) => r.TAREFA))].sort();
    return { meses, polos, municipios, lideres, tarefas };
  }, [computed]);

  /* ---- linhas filtradas ---- */
  const filtered = useMemo(() => {
    if (!computed) return [];
    return computed.filter((r) =>
      (fMes === "TODOS" || r.MES === fMes) &&
      (fPolo === "TODOS" || r.POLO === fPolo) &&
      (fMunicipio === "TODOS" || r.MUNICIPIO === fMunicipio) &&
      (fLider === "TODOS" || r.FISCAL === fLider) &&
      (fTarefa === "TODOS" || r.TAREFA === fTarefa)
    );
  }, [computed, fMes, fPolo, fMunicipio, fLider, fTarefa]);

  /* ---- KPIs ---- */
  const kpis = useMemo(() => {
    const premioTotal = filtered.reduce((s, r) => s + r.PREMIO_COTA_DIA, 0);
    const excedenteTotal = filtered.reduce((s, r) => s + r.EXCEDENTE_DIA, 0);
    const colabs = new Set(filtered.map((r) => r.MATRICULA + "|" + r.COLABORADOR));
    const colabsComPremio = new Set(filtered.filter((r) => r.PREMIO_COTA_DIA > 0).map((r) => r.MATRICULA + "|" + r.COLABORADOR));
    const comRegra = filtered.filter((r) => r.TEM_REGRA);
    const bateram = comRegra.filter((r) => r.BATEU_COTA).length;
    const taxa = comRegra.length ? (bateram / comRegra.length) * 100 : 0;
    return { premioTotal, excedenteTotal, colabs: colabs.size, colabsComPremio: colabsComPremio.size, taxa };
  }, [filtered]);

  /* ---- séries dos gráficos ---- */
  const serieDiaria = useMemo(() => {
    const map = new Map();
    filtered.forEach((r) => {
      const k = r.DATA_STR;
      map.set(k, (map.get(k) || { data: k, ts: r.DATA.getTime(), premio: 0 }));
      map.get(k).premio += r.PREMIO_COTA_DIA;
    });
    return [...map.values()].sort((a, b) => a.ts - b.ts).map((d) => ({ data: d.data.slice(0, 5), premio: Math.round(d.premio * 100) / 100 }));
  }, [filtered]);

  const serieLider = useMemo(() => {
    const map = new Map();
    filtered.forEach((r) => {
      map.set(r.FISCAL, (map.get(r.FISCAL) || 0) + r.PREMIO_COTA_DIA);
    });
    return [...map.entries()]
      .map(([lider, premio]) => ({ lider: lider.length > 16 ? lider.slice(0, 15) + "…" : lider, premio: Math.round(premio * 100) / 100 }))
      .sort((a, b) => b.premio - a.premio)
      .slice(0, 8);
  }, [filtered]);

  /* ---- perfil de colaboradores (para inferência de município/polo quando ausente) ---- */
  const colabProfileMap = useMemo(() => {
    const map = new Map(); // cleanName -> { municipio, polo, fiscal, matricula, mesMap: Map(mes -> { municipio, polo, fiscal }) }
    if (!computed) return map;
    computed.forEach((r) => {
      const key = cleanName(r.COLABORADOR);
      if (!key) return;
      if (!map.has(key)) {
        map.set(key, {
          municipio: r.MUNICIPIO || "",
          polo: r.POLO || "—",
          fiscal: r.FISCAL || "—",
          matricula: r.MATRICULA || "",
          mesMap: new Map([[r.MES, { municipio: r.MUNICIPIO || "", polo: r.POLO || "—", fiscal: r.FISCAL || "—" }]]),
        });
      } else {
        const p = map.get(key);
        if (r.MUNICIPIO && !p.municipio) p.municipio = r.MUNICIPIO;
        if (r.POLO && r.POLO !== "—" && p.polo === "—") p.polo = r.POLO;
        if (r.FISCAL && r.FISCAL !== "—" && p.fiscal === "—") p.fiscal = r.FISCAL;
        if (r.MATRICULA && !p.matricula) p.matricula = r.MATRICULA;
        if (!p.mesMap.has(r.MES)) {
          p.mesMap.set(r.MES, { municipio: r.MUNICIPIO || "", polo: r.POLO || "—", fiscal: r.FISCAL || "—" });
        }
      }
    });
    return map;
  }, [computed]);

  /* ---- mapa de quadro de colaboradores / rescisão: nome -> {dataSaida, mesSaida, dataAdmissao, mesAdmissao, labelOriginal, municipio, polo, matricula, cei} ---- */
  const rescisaoMap = useMemo(() => {
    const map = new Map();
    if (!rescisaoRaw || !mappingOk(mapRescisao, RESCISAO_REQUIRED)) return map;
    rescisaoRaw.rows.forEach((r) => {
      const rawNome = String(r[mapRescisao.COLABORADOR] ?? "").trim();
      const nome = cleanName(rawNome);
      if (!nome) return;
      const dateSaida = mapRescisao.DATA_SAIDA ? parseDateValue(r[mapRescisao.DATA_SAIDA]) : null;
      const dateAdmissao = mapRescisao.ADMISSAO ? parseDateValue(r[mapRescisao.ADMISSAO]) : null;
      const rawMun = mapRescisao.MUNICIPIO ? String(r[mapRescisao.MUNICIPIO] ?? "").trim().toUpperCase() : "";
      const rawPolo = mapRescisao.POLO ? String(r[mapRescisao.POLO] ?? "").trim().toUpperCase() : "";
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
  }, [rescisaoRaw, mapRescisao]);

  /* ---- mapa de retroativo: mesPagamento -> Map(cleanName -> { valor, labelOriginal, municipio, polo, matricula }) ---- */
  const retroativoMap = useMemo(() => {
    const map = new Map();
    if (!retroativoRaw || !mappingOk(mapRetroativo, RETROATIVO_REQUIRED)) return map;
    retroativoRaw.rows.forEach((r) => {
      const rawNome = String(r[mapRetroativo.COLABORADOR] ?? "").trim();
      const nomeKey = cleanName(rawNome);
      const valor = toNum(r[mapRetroativo.VALOR_RETROATIVO]);
      const mesPag = parseMesPagamento(r[mapRetroativo.MES_PAGAMENTO]);
      if (!nomeKey || !valor || !mesPag) return;

      const rawMun = mapRetroativo.MUNICIPIO ? String(r[mapRetroativo.MUNICIPIO] ?? "").trim().toUpperCase() : "";
      const rawPolo = mapRetroativo.POLO ? String(r[mapRetroativo.POLO] ?? "").trim().toUpperCase() : "";
      const rawMat = mapRetroativo.MATRICULA ? cleanMatricula(r[mapRetroativo.MATRICULA]) : "";

      if (!map.has(mesPag)) map.set(mesPag, new Map());
      const m = map.get(mesPag);
      const cur = m.get(nomeKey) || { valor: 0, labelOriginal: rawNome, municipio: rawMun, polo: rawPolo, matricula: rawMat };
      m.set(nomeKey, {
        valor: cur.valor + valor,
        labelOriginal: rawNome || cur.labelOriginal,
        municipio: rawMun || cur.municipio || "",
        polo: rawPolo || cur.polo || "",
        matricula: rawMat || cur.matricula || "",
      });
    });
    return map;
  }, [retroativoRaw, mapRetroativo]);

  /* ---- mapa de retroativo aplicável ao filtro de mês selecionado com município/polo resolvidos ---- */
  const retroativoMesAtual = useMemo(() => {
    const map = new Map(); // cleanName -> { valor, labelOriginal, municipio, polo, fiscal, matricula }
    if (!retroativoMap.size) return map;

    const resolverInfo = (colab, obj, mesRef) => {
      const profile = colabProfileMap.get(colab);
      const mesInfo = (profile && mesRef && mesRef !== "TODOS") ? profile.mesMap.get(mesRef) : null;

      const municipio = obj.municipio || (mesInfo ? mesInfo.municipio : "") || (profile ? profile.municipio : "");
      const polo = obj.polo || (mesInfo ? mesInfo.polo : "") || (profile ? profile.polo : "—");
      const fiscal = (mesInfo ? mesInfo.fiscal : "") || (profile ? profile.fiscal : "—");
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

    if (fMes === "TODOS") {
      for (const [mesK, subMap] of retroativoMap.entries()) {
        for (const [colab, obj] of subMap.entries()) {
          const cur = map.get(colab);
          const resolved = resolverInfo(colab, obj, mesK);
          if (cur) {
            map.set(colab, {
              ...cur,
              valor: cur.valor + obj.valor,
              municipio: cur.municipio || resolved.municipio,
              polo: (cur.polo && cur.polo !== "—") ? cur.polo : resolved.polo,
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
  }, [retroativoMap, fMes, colabProfileMap]);

  /* ---- separa linhas normais das linhas de rescisão (mês da saída bate com o mês da linha) ---- */
  const { filteredNormal, filteredRescisao } = useMemo(() => {
    const normal = [];
    const rescisao = [];
    filtered.forEach((r) => {
      const info = rescisaoMap.get(cleanName(r.COLABORADOR));
      if (info && info.mesSaida === r.MES) rescisao.push(r);
      else normal.push(r);
    });
    return { filteredNormal: normal, filteredRescisao: rescisao };
  }, [filtered, rescisaoMap]);

  /* ---- agregação mensal por colaborador (reaproveitável: normal e rescisão) ---- */
  function agruparPorColaborador(rows) {
    const map = new Map();
    rows.forEach((r) => {
      const cleanColab = cleanName(r.COLABORADOR);
      const info = rescisaoMap ? rescisaoMap.get(cleanColab) : null;
      const mat = (info && info.matricula) ? info.matricula : r.MATRICULA;
      const cei = (info && info.cei) ? info.cei : (r.CEI || "");
      const key = mat ? (mat + "|" + r.COLABORADOR) : r.COLABORADOR;
      if (!map.has(key)) {
        map.set(key, {
          key, matricula: mat, cei, colaborador: r.COLABORADOR, fiscal: r.FISCAL, polo: r.POLO,
          tarefas: new Set(), dias: 0, diasComCota: 0, diasBateu: 0,
          producaoTotal: 0, excedenteTotal: 0, premioTotal: 0, detalhe: [],
        });
      }
      const g = map.get(key);
      g.tarefas.add(r.TAREFA);
      g.dias += 1;
      if (r.TEM_REGRA) { g.diasComCota += 1; if (r.BATEU_COTA) g.diasBateu += 1; }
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

  const resumo = useMemo(() => {
    let arr = agruparPorColaborador(filteredNormal);
    const dir = sortDir === "asc" ? 1 : -1;
    const keyMap = {
      COLABORADOR: (x) => x.colaborador, FISCAL: (x) => x.fiscal, DIAS: (x) => x.dias,
      PRODUCAO_TOTAL: (x) => x.producaoTotal, EXCEDENTE_TOTAL: (x) => x.excedenteTotal,
      PREMIO_TOTAL: (x) => x.premioTotal, ATINGIMENTO: (x) => x.atingimento,
    };
    const getter = keyMap[sortKey] || keyMap.PREMIO_TOTAL;
    arr.sort((a, b) => {
      const va = getter(a), vb = getter(b);
      if (typeof va === "string") return va.localeCompare(vb) * dir;
      return (va - vb) * dir;
    });
    return arr;
  }, [filteredNormal, sortKey, sortDir, rescisaoMap]);

  const resumoRescisao = useMemo(() => agruparPorColaborador(filteredRescisao), [filteredRescisao, rescisaoMap]);

  /* ---- agregação por Colaborador + Tarefa (grão usado nos relatórios, igual ao VBA) ---- */
  function agruparPorTarefa(rows) {
    const map = new Map();
    rows.forEach((r) => {
      const cleanColab = cleanName(r.COLABORADOR);
      const info = rescisaoMap ? rescisaoMap.get(cleanColab) : null;
      const mat = (info && info.matricula) ? info.matricula : r.MATRICULA;
      const key = mat + "|" + r.COLABORADOR + "|" + r.TAREFA + "|" + r.FISCAL + "|" + r.MUNICIPIO + (r.EXCECAO_FAZENDA ? "|" + r.EXCECAO_FAZENDA : "");
      if (!map.has(key)) {
        map.set(key, {
          key, matricula: mat, colaborador: r.COLABORADOR, fiscal: r.FISCAL,
          polo: r.POLO, tarefa: r.TAREFA, municipio: r.MUNICIPIO, diasSet: new Set(),
          producaoTotal: 0, excedenteTotal: 0, premioTotal: 0,
          cotaDia: r.COTA_DIA, valorCacho: r.VALOR_CACHO, temRegra: r.TEM_REGRA,
        });
      }
      const g = map.get(key);
      g.diasSet.add(r.DATA_STR);
      g.producaoTotal += r.PRODUCAO;
      g.excedenteTotal += r.EXCEDENTE_DIA;
      g.premioTotal += r.PREMIO_COTA_DIA;
    });
    return [...map.values()].map((g) => ({ ...g, dias: g.diasSet.size }));
  }

  const resumoPorTarefa = useMemo(() => agruparPorTarefa(filteredNormal), [filteredNormal, rescisaoMap]);
  const resumoPorTarefaRescisao = useMemo(() => agruparPorTarefa(filteredRescisao), [filteredRescisao, rescisaoMap]);

  const reportLiderOptions = useMemo(() => {
    return [...new Set(resumoPorTarefa.map((g) => g.fiscal))].sort();
  }, [resumoPorTarefa]);

  const reportColabOptions = useMemo(() => {
    return resumo.map((g) => ({ key: g.key, name: g.colaborador }));
  }, [resumo]);

  useEffect(() => {
    if (reportLiderSel !== "TODOS" && !reportLiderOptions.includes(reportLiderSel)) {
      setReportLiderSel("TODOS");
    }
  }, [reportLiderOptions, reportLiderSel]);

  useEffect(() => {
    if (reportColabSel !== "TODOS" && reportColabSel !== "RESCISAO" && !reportColabOptions.some(o => o.key === reportColabSel)) {
      setReportColabSel("TODOS");
    }
  }, [reportColabOptions, reportColabSel]);

  /* ---- agrupado por Líder (para o Relatório de Líder) — só gente "normal", rescisão some daqui ---- */
  const resumoPorLider = useMemo(() => {
    const map = new Map();
    resumoPorTarefa.forEach((g) => {
      if (!map.has(g.fiscal)) map.set(g.fiscal, { fiscal: g.fiscal, polo: g.polo, linhas: [], totalPP: 0, colabs: new Set() });
      const b = map.get(g.fiscal);
      b.linhas.push(g);
      b.totalPP += g.premioTotal;
      b.colabs.add(g.matricula + "|" + g.colaborador);
    });
    return [...map.values()]
      .map((b) => {
        const numColabs = b.colabs.size;
        const mediaPorColab = numColabs ? b.totalPP / numColabs : 0;
        // Regra de liderança: prêmio = média da equipe (todas as tarefas juntas).
        // Equipe com menos de LIDERANCA_TIME_MIN pessoas tem o prêmio limitado a LIDERANCA_TETO,
        // independente da atividade (poda ou colheita).
        const tetoAplicado = numColabs > 0 && numColabs < LIDERANCA_TIME_MIN && mediaPorColab > LIDERANCA_TETO;
        const premioLideranca = tetoAplicado ? LIDERANCA_TETO : mediaPorColab;
        return { ...b, mediaPorColab, numColabs, premioLideranca, tetoAplicado };
      })
      .sort((a, b) => a.fiscal.localeCompare(b.fiscal));
  }, [resumoPorTarefa]);

  const toggleSort = (key) => {
    if (sortKey === key) setSortDir((d) => (d === "asc" ? "desc" : "asc"));
    else { setSortKey(key); setSortDir("desc"); }
  };

  const toggleExpand = (key) => {
    setExpanded((prev) => {
      const next = new Set(prev);
      next.has(key) ? next.delete(key) : next.add(key);
      return next;
    });
  };

  const exportarDetalhe = () => {
    const rows = filtered.map((r) => ({
      DATA: r.DATA_STR, MATRICULA: r.MATRICULA, COLABORADOR: r.COLABORADOR, FISCAL: r.FISCAL,
      POLO: r.POLO, MUNICIPIO: r.MUNICIPIO, TAREFA: r.TAREFA, PRODUCAO: r.PRODUCAO,
      COTA_DIA: r.COTA_DIA, EXCEDENTE_DIA: r.EXCEDENTE_DIA, VALOR_CACHO: r.VALOR_CACHO,
      PREMIO_COTA_DIA: r.PREMIO_COTA_DIA.toFixed(2),
    }));
    downloadCSV(rows, "premio_cota_diaria_detalhe.csv");
  };

  const exportarResumo = () => {
    const rows = resumo.map((g) => ({
      MATRICULA: g.matricula, COLABORADOR: g.colaborador, FISCAL: g.fiscal, POLO: g.polo,
      TAREFAS: g.tarefas, DIAS_TRABALHADOS: g.dias, PRODUCAO_TOTAL: g.producaoTotal,
      EXCEDENTE_TOTAL: g.excedenteTotal, PREMIO_TOTAL: g.premioTotal.toFixed(2),
      ATINGIMENTO_PCT: g.atingimento.toFixed(1),
    }));
    downloadCSV(rows, "premio_cota_diaria_resumo_mensal.csv");
  };

  /* ---- linhas da síntese, já com edições manuais aplicadas (fonte única: tela + CSV) ---- */
  const sinteseLinhas = useMemo(() => {
    if (sinteseModo === "fiscais") {
      return resumoPorLider.map((r) => {
        const key = r.fiscal;
        const original = r.premioLideranca;
        const editado = Object.prototype.hasOwnProperty.call(sinteseOverrides, key);
        return {
          key,
          label: r.fiscal,
          polo: r.polo,
          extra: "",
          valor: editado ? sinteseOverrides[key] : original,
          editado,
          retroativo: 0,
        };
      });
    }

    if (sinteseModo === "rescisao") {
      const processadosRescisao = new Set();
      const linhasRescisao = resumoRescisao.map((r) => {
        const key = r.key;
        const cleanColab = cleanName(r.colaborador);
        processadosRescisao.add(cleanColab);
        const retroObj = retroativoMesAtual.get(cleanColab);
        const valorRetro = retroObj ? retroObj.valor : 0;
        const original = r.premioTotal + valorRetro;
        const editado = Object.prototype.hasOwnProperty.call(sinteseOverrides, key);
        const infoRescisao = rescisaoMap.get(cleanColab);
        return {
          key,
          label: r.colaborador,
          polo: r.polo,
          extra: infoRescisao ? fmtDateBR(infoRescisao.dataSaida) : "",
          valor: editado ? sinteseOverrides[key] : original,
          editado,
          retroativo: valorRetro,
        };
      });

      // Rescisões que tiveram apenas retroativo/férias no mês (sem produção diária)
      for (const [cleanColab, retroObj] of retroativoMesAtual.entries()) {
        const infoRescisao = rescisaoMap.get(cleanColab);
        if (infoRescisao && !processadosRescisao.has(cleanColab)) {
          if (fMes !== "TODOS" && infoRescisao.mesSaida !== fMes) continue;

          const mun = infoRescisao.municipio || retroObj.municipio || "";
          const polo = infoRescisao.polo || (retroObj.polo !== "—" ? retroObj.polo : "") || "—";

          if (fMunicipio !== "TODOS" && mun && mun !== fMunicipio) continue;
          if (fPolo !== "TODOS" && polo && polo !== "—" && polo !== fPolo) continue;

          const key = "RESCISAO_RETRO|" + cleanColab;
          const editado = Object.prototype.hasOwnProperty.call(sinteseOverrides, key);
          linhasRescisao.push({
            key,
            label: infoRescisao.labelOriginal || retroObj.labelOriginal || cleanColab,
            polo,
            extra: fmtDateBR(infoRescisao.dataSaida),
            valor: editado ? sinteseOverrides[key] : retroObj.valor,
            editado,
            retroativo: retroObj.valor,
          });
        }
      }

      return linhasRescisao;
    }

    // sinteseModo === "colaboradores"
    const processadosClean = new Set();
    const linhasBase = resumo.map((r) => {
      const key = r.key;
      const cleanColab = cleanName(r.colaborador);
      processadosClean.add(cleanColab);
      const retroObj = retroativoMesAtual.get(cleanColab);
      const valorRetro = retroObj ? retroObj.valor : 0;
      const original = r.premioTotal + valorRetro;
      const editado = Object.prototype.hasOwnProperty.call(sinteseOverrides, key);
      return {
        key,
        label: r.colaborador,
        polo: r.polo,
        extra: "",
        valor: editado ? sinteseOverrides[key] : original,
        editado,
        retroativo: valorRetro,
      };
    });

    // Colaboradores que possuem retroativo no mês mas NÃO tiveram produção diária no resumo atual
    for (const [cleanColab, retroObj] of retroativoMesAtual.entries()) {
      if (!processadosClean.has(cleanColab)) {
        // Se a pessoa está em rescisão no mês da saída, ela vai para a síntese de rescisão
        const infoRescisao = rescisaoMap.get(cleanColab);
        if (infoRescisao && (fMes === "TODOS" || infoRescisao.mesSaida === fMes)) {
          continue;
        }

        const mun = retroObj.municipio || "";
        const polo = retroObj.polo || "—";
        const fiscal = retroObj.fiscal || "—";

        // Aplica os filtros ativos para evitar vazamento entre municípios/polos/fiscais
        if (fMunicipio !== "TODOS" && mun !== fMunicipio) continue;
        if (fPolo !== "TODOS" && polo !== fPolo) continue;
        if (fLider !== "TODOS" && fiscal !== fLider) continue;
        if (fTarefa !== "TODOS") continue;

        const key = "RETRO|" + cleanColab;
        const editado = Object.prototype.hasOwnProperty.call(sinteseOverrides, key);
        linhasBase.push({
          key,
          label: retroObj.labelOriginal || cleanColab,
          polo,
          extra: "",
          valor: editado ? sinteseOverrides[key] : retroObj.valor,
          editado,
          retroativo: retroObj.valor,
        });
      }
    }

    return linhasBase;
  }, [sinteseModo, resumo, resumoRescisao, resumoPorLider, sinteseOverrides, rescisaoMap, retroativoMesAtual, fMes, fMunicipio, fPolo, fLider, fTarefa]);

  const handleSinteseEditValue = (key, rawValor) => {
    const parsed = toNum(rawValor);
    setSinteseOverrides((prev) => ({ ...prev, [key]: parsed }));
  };
  const handleSinteseRestoreValue = (key) => {
    setSinteseOverrides((prev) => {
      const next = { ...prev };
      delete next[key];
      return next;
    });
  };

  const exportarSinteseCSV = () => {
    const mesTag = fMes === "TODOS" ? "todos_os_meses" : fMes;
    const total = sinteseLinhas.reduce((s, r) => s + r.valor, 0);
    let rows;
    if (sinteseModo === "fiscais") {
      rows = [
        ...sinteseLinhas.map((r) => ({ Polo: r.polo, Fiscal: r.label, "Premio Produção": r.valor.toFixed(2).replace(".", ",") })),
        { Polo: "", Fiscal: "Total", "Premio Produção": total.toFixed(2).replace(".", ",") },
      ];
    } else if (sinteseModo === "rescisao") {
      rows = [
        ...sinteseLinhas.map((r) => ({ Colaborador: r.label, "Data de Saída": r.extra, "Premio Produção": r.valor.toFixed(2).replace(".", ",") })),
        { Colaborador: "Total", "Data de Saída": "", "Premio Produção": total.toFixed(2).replace(".", ",") },
      ];
    } else {
      rows = [
        ...sinteseLinhas.map((r) => ({ Colaborador: r.label, "Premio Produção": r.valor.toFixed(2).replace(".", ",") })),
        { Colaborador: "Total", "Premio Produção": total.toFixed(2).replace(".", ",") },
      ];
    }
    downloadCSV(rows, `sintese_premio_${sinteseModo}_${mesTag}.csv`);
  };

  const travaPoloExtrato = reportTab === "extrato" && fPolo === "TODOS";

  const docPrintTitle = useMemo(() => {
    const mesStr = monthNameUpper(fMes) || (fMes !== "TODOS" ? monthLabel(fMes).toUpperCase() : "");
    const poloStr = fPolo !== "TODOS" ? fPolo : "";
    if (reportTab === "extrato") {
      if (reportColabSel !== "TODOS" && reportColabSel !== "RESCISAO") {
        const c = resumo.find((x) => x.key === reportColabSel);
        const colabName = c ? c.colaborador : "";
        return ["Extrato", colabName, poloStr, mesStr].filter(Boolean).join(" ");
      }
      return ["Extratos", poloStr, mesStr].filter(Boolean).join(" ");
    }
    if (reportTab === "lider") {
      return ["Relatório Liderança", poloStr, mesStr].filter(Boolean).join(" ");
    }
    if (reportTab === "sintese") {
      const modoStr = sinteseModo === "rescisao" ? "Rescisão" : sinteseModo === "fiscais" ? "Liderança" : "Produção";
      return [`Síntese ${modoStr}`, poloStr, mesStr].filter(Boolean).join(" ");
    }
    return "Relatório — Motor de Cota Diária";
  }, [reportTab, fPolo, fMes, sinteseModo, reportColabSel, resumo]);

  const [pdfGerando, setPdfGerando] = useState(false);
  const [pdfProgresso, setPdfProgresso] = useState({ current: 0, total: 0, percent: 0 });

  const handleBaixarExtratosPDF = async (tipoSaida = "zip") => {
    const listaColabs =
      reportColabSel === "RESCISAO"
        ? resumoRescisao
        : resumo.filter((g) => reportColabSel === "TODOS" || g.key === reportColabSel);

    if (!listaColabs.length) {
      alert("Nenhum colaborador encontrado para gerar extrato.");
      return;
    }

    const listaResumoTarefas = reportColabSel === "RESCISAO" ? resumoPorTarefaRescisao : resumoPorTarefa;
    const baseNome = docPrintTitle || "Extratos";

    try {
      setPdfGerando(true);
      setPdfProgresso({ current: 0, total: listaColabs.length, percent: 0, status: "Verificando motor local..." });

      // 1. Testa se o servidor local Python (FastAPI + FPDF2) está ativo
      let backendAtivo = false;
      try {
        const ping = await fetch("http://localhost:8000/api/health", { signal: AbortSignal.timeout(1200) });
        if (ping.ok) backendAtivo = true;
      } catch {}

      if (backendAtivo) {
        setPdfProgresso({
          current: 0,
          total: listaColabs.length,
          percent: 50,
          status: `Processando no motor Python (${tipoSaida === "zip" ? "ZIP de Extratos" : "PDF Consolidado"})...`,
        });

        const payloadColabs = listaColabs.map((g) => {
          const cName = cleanName(g.colaborador);
          const infoRescisao = rescisaoMap ? rescisaoMap.get(cName) : null;
          const matExibida = infoRescisao?.matricula || g.matricula || "—";
          const ceiExibido = infoRescisao?.cei || g.cei || "—";
          const isRescisaoNoMes =
            infoRescisao?.dataSaida && g.detalhe?.some((d) => d.MES === infoRescisao.mesSaida);
          const demExibida = isRescisaoNoMes ? fmtDateBR(infoRescisao.dataSaida) : null;

          const diarioMap = new Map();
          (g.detalhe || []).forEach((d) => {
            const k = d.DATA_STR + "|" + (d.FAZENDA || "") + "|" + (d.TAREFA || "");
            let item = diarioMap.get(k);
            if (!item) {
              item = {
                DATA_STR: d.DATA_STR,
                FAZENDA: d.FAZENDA || "—",
                TAREFA: d.TAREFA,
                UNIDADE: getUnidadeTarefa(d.TAREFA, d.UNIDADE),
                PRODUCAO: 0,
                COTA_DIA: d.COTA_DIA || 0,
                TEM_REGRA: Boolean(d.TEM_REGRA),
                EXCEDENTE_DIA: 0,
                VALOR_CACHO: d.VALOR_CACHO || 0,
                PREMIO_COTA_DIA: 0,
              };
              diarioMap.set(k, item);
            }
            item.PRODUCAO += d.PRODUCAO || 0;
            item.EXCEDENTE_DIA += d.EXCEDENTE_DIA || 0;
            item.PREMIO_COTA_DIA += d.PREMIO_COTA_DIA || 0;
          });

          const tarefasColab = listaResumoTarefas.filter(
            (r) => (g.matricula && r.matricula === g.matricula) || r.colaborador === g.colaborador
          );
          const totalGeral = tarefasColab.reduce((s, r) => s + (r.premioTotal || 0), 0);

          return {
            colaborador: g.colaborador,
            matricula: matExibida,
            cei: ceiExibido,
            demissao_exibida: demExibida,
            linhas_diarias: Array.from(diarioMap.values()),
            resumo_tarefas: tarefasColab.map((r) => ({
              tarefa: r.tarefa,
              municipio: r.municipio || null,
              producao_total: r.producaoTotal || 0,
              excedente_total: r.excedenteTotal || 0,
              premio_total: r.premioTotal || 0,
            })),
            total_geral: totalGeral,
          };
        });

        const resp = await fetch("http://localhost:8000/api/gerar-extratos", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            colaboradores: payloadColabs,
            mes_label: fMes === "TODOS" ? "TODOS OS MESES" : monthLabel(fMes),
            config: {
              empresa: reportConfig.empresa,
              local: reportConfig.local,
              logo_base64: reportConfig.logoDataUrl || null,
            },
            filename: baseNome,
            tipo_saida: tipoSaida,
          }),
        });

        if (!resp.ok) {
          throw new Error("Erro retornado pelo servidor Python.");
        }

        setPdfProgresso({ current: listaColabs.length, total: listaColabs.length, percent: 100, status: "Download concluído!" });
        const blob = await resp.blob();
        const blobUrl = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = blobUrl;
        a.download = `${baseNome}.${tipoSaida === "zip" ? "zip" : "pdf"}`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        setTimeout(() => URL.revokeObjectURL(blobUrl), 10000);
      } else {
        // Fallback transparente para o gerador client-side caso o Python local não esteja aberto
        let lastUpdate = 0;
        await gerarExtratosPDF({
          colaboradores: listaColabs,
          resumoPorTarefa: listaResumoTarefas,
          mesLabel: fMes === "TODOS" ? "TODOS OS MESES" : monthLabel(fMes),
          config: reportConfig,
          rescisaoMap,
          filename: `${baseNome}.pdf`,
          onProgress: ({ current, total, percent, status }) => {
            const now = Date.now();
            if (now - lastUpdate > 80 || percent === 100 || current === 1) {
              lastUpdate = now;
              setPdfProgresso({ current, total, percent, status });
            }
          },
        });
      }
    } catch (err) {
      console.error("Erro ao gerar extratos:", err);
      alert("Ocorreu um erro ao gerar os extratos: " + err.message);
    } finally {
      setPdfGerando(false);
    }
  };

  const CacheBadge = ({ kind, url }) => {
    const info = cacheInfo[kind];
    if (!info) return null;
    const carregando = urlLoading === kind;
    return (
      <div style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 10.5, color: "var(--text-faint)", marginTop: 3, flexWrap: "wrap" }}>
        <span>🕒 lembrado de: {fmtCacheTime(info.savedAt)}</span>
        {url && (
          <span
            style={{ display: "inline-flex", alignItems: "center", gap: 3, color: carregando ? "var(--text-faint)" : "var(--green)", cursor: carregando ? "default" : "pointer" }}
            onClick={(e) => { e.stopPropagation(); if (!carregando) handleLoadUrl(url, kind); }}
            title="Buscar a versão mais recente dessa URL"
          >
            <RefreshCw size={11} className={carregando ? "pcd-spin" : ""} /> {carregando ? "atualizando..." : "atualizar do Sheets"}
          </span>
        )}
        <span
          style={{ color: "var(--accent)", cursor: "pointer", textDecoration: "underline" }}
          onClick={(e) => { e.stopPropagation(); esquecerCache(kind); }}
        >
          esquecer
        </span>
      </div>
    );
  };

  const MappingPanel = ({ title, headers, mapping, setMapping, aliasesObj, required }) => (
    <div>
      <div className="pcd-map-grid">
        {Object.keys(aliasesObj).map((field) => (
          <div className="pcd-map-field" key={field}>
            <label>{field.replace("_", " ")}{required.includes(field) && <span className="req">*</span>}</label>
            <select
              className="pcd-select"
              value={mapping[field] || ""}
              onChange={(e) => setMapping((m) => ({ ...m, [field]: e.target.value }))}
            >
              <option value="">— não mapear —</option>
              {headers.map((h) => <option key={h} value={h}>{h}</option>)}
            </select>
          </div>
        ))}
      </div>
    </div>
  );

  return (
    <div className="pcd-app">
      <style>{STYLE}</style>
      <div className="pcd-shell">

        {/* HEADER */}
        <div className="pcd-header">
          <div className="pcd-eyebrow"><Sprout size={13} /> PROJETO PANDORA <span className="dash" /> MOTOR DE PRÊMIO</div>
          <h1 className="pcd-title">Prêmio por Cota Diária</h1>
          <p className="pcd-subtitle">
            Substitui as faixas mensais do sistema antigo: aqui cada dia trabalhado é comparado
            com a cota da tarefa, e o excedente é pago no ato — sem esperar o mês fechar.
          </p>
        </div>

        {/* UPLOAD */}
        <div className="pcd-panel">
          <div className="pcd-panel-title"><UploadCloud size={14} /> 1. Carregar dados</div>
          <div className="pcd-upload-grid">
            <div
              className={`pcd-dropzone ${prodRaw ? "filled" : ""}`}
              onClick={() => inputProdRef.current?.click()}
            >
              <div className="pcd-dropzone-icon"><FileSpreadsheet size={17} /></div>
              <div>
                <div className="pcd-dropzone-label">Produção diária (consolidado de campo)</div>
                <div className="pcd-dropzone-hint">CSV ou XLSX exportado do pipeline PandoraPY — precisa ter DATA, COLABORADOR, TAREFA e PRODUÇÃO.</div>
                {prodRaw && <div className="pcd-dropzone-file">✓ {prodRaw.fileName} · {prodRaw.rows.length} linhas</div>}
              </div>
              <input ref={inputProdRef} type="file" accept=".csv,.xlsx,.xls" style={{ display: "none" }}
                onChange={(e) => e.target.files[0] && handleUpload(e.target.files[0], "prod")} />
            </div>

            <div>
              <div
                className={`pcd-dropzone ${regrasRaw ? "filled" : ""}`}
                onClick={() => inputRegrasRef.current?.click()}
              >
                <div className="pcd-dropzone-icon"><FileSpreadsheet size={17} /></div>
                <div>
                  <div className="pcd-dropzone-label">Regras de cota diária</div>
                  <div className="pcd-dropzone-hint">CSV ou XLSX com TAREFA, MUNICÍPIO (opcional), FAZENDA (opcional p/ exceções), COTA DIA e VALOR CACHO.</div>
                  {regrasRaw && <div className="pcd-dropzone-file">✓ {regrasRaw.fileName} · {regrasRaw.rows.length} regras</div>}
                  <CacheBadge kind="regras" url={urlRegras} />
                </div>
                <input ref={inputRegrasRef} type="file" accept=".csv,.xlsx,.xls" style={{ display: "none" }}
                  onChange={(e) => e.target.files[0] && handleUpload(e.target.files[0], "regras")} />
              </div>
              <div style={{ display: "flex", gap: 6, marginTop: 8 }} onClick={(e) => e.stopPropagation()}>
                <input className="pcd-select" placeholder="ou cole a URL do Google Sheets publicado (CSV)"
                  value={urlRegras} onChange={(e) => setUrlRegras(e.target.value)} />
                <button className="pcd-btn ghost small" disabled={urlLoading === "regras"} onClick={() => handleLoadUrl(urlRegras, "regras")}>
                  {urlLoading === "regras" ? "..." : "Carregar"}
                </button>
              </div>
            </div>
          </div>

          {prodRaw && (
            <>
              <div className="pcd-map-toggle" onClick={() => setShowMapProd((v) => !v)}>
                {showMapProd ? <ChevronDown size={13} /> : <ChevronRight size={13} />}
                Mapeamento de colunas — produção
                {mappingOk(mapProd, PRODUCAO_REQUIRED)
                  ? <CheckCircle2 size={13} color="#7C9A5E" style={{ marginLeft: 4 }} />
                  : <AlertTriangle size={13} color="#D6A13B" style={{ marginLeft: 4 }} />}
              </div>
              {showMapProd && (
                <MappingPanel headers={prodRaw.headers} mapping={mapProd} setMapping={setMapProd}
                  aliasesObj={PRODUCAO_ALIASES} required={PRODUCAO_REQUIRED} />
              )}
            </>
          )}

          {regrasRaw && (
            <>
              <div className="pcd-map-toggle" onClick={() => setShowMapRegras((v) => !v)}>
                {showMapRegras ? <ChevronDown size={13} /> : <ChevronRight size={13} />}
                Mapeamento de colunas — regras
                {mappingOk(mapRegras, REGRAS_REQUIRED)
                  ? <CheckCircle2 size={13} color="#7C9A5E" style={{ marginLeft: 4 }} />
                  : <AlertTriangle size={13} color="#D6A13B" style={{ marginLeft: 4 }} />}
              </div>
              {showMapRegras && (
                <MappingPanel headers={regrasRaw.headers} mapping={mapRegras} setMapping={setMapRegras}
                  aliasesObj={REGRAS_ALIASES} required={REGRAS_REQUIRED} />
              )}
            </>
          )}

          <div className="pcd-map-toggle" onClick={() => setShowConfig((v) => !v)} style={{ marginTop: 18 }}>
            {showConfig ? <ChevronDown size={13} /> : <ChevronRight size={13} />}
            Configurações opcionais — fiscal, tarefas, rescisão e retroativos/férias
          </div>

          {showConfig && (
            <div style={{ marginTop: 12 }}>
              <div className="pcd-upload-grid">
                {/* --- DE-PARA FISCAL --- */}
                <div>
                  <div
                    className={`pcd-dropzone ${fiscalRaw ? "filled" : ""}`}
                    onClick={() => inputFiscalRef.current?.click()}
                  >
                    <div className="pcd-dropzone-icon"><FileSpreadsheet size={17} /></div>
                    <div>
                      <div className="pcd-dropzone-label">De-para de Fiscal</div>
                      <div className="pcd-dropzone-hint">Colunas: USUARIO, NOME COMPLETO. Troca o código do sistema pelo nome do líder nos relatórios.</div>
                      {fiscalRaw && <div className="pcd-dropzone-file">✓ {fiscalRaw.fileName} · {fiscalRaw.rows.length} linhas</div>}
                      <CacheBadge kind="fiscal" url={urlFiscal} />
                    </div>
                    <input ref={inputFiscalRef} type="file" accept=".csv,.xlsx,.xls" style={{ display: "none" }}
                      onChange={(e) => e.target.files[0] && handleUpload(e.target.files[0], "fiscal")} />
                  </div>
                  <div style={{ display: "flex", gap: 6, marginTop: 8 }}>
                    <input className="pcd-select" placeholder="ou cole a URL do Google Sheets publicado (CSV)"
                      value={urlFiscal} onChange={(e) => setUrlFiscal(e.target.value)} />
                    <button className="pcd-btn ghost small" disabled={urlLoading === "fiscal"} onClick={() => handleLoadUrl(urlFiscal, "fiscal")}>
                      {urlLoading === "fiscal" ? "..." : "Carregar"}
                    </button>
                  </div>
                  {fiscalRaw && (
                    <>
                      <div className="pcd-map-toggle" onClick={() => setShowMapFiscal((v) => !v)} style={{ marginTop: 10 }}>
                        {showMapFiscal ? <ChevronDown size={13} /> : <ChevronRight size={13} />}
                        Mapeamento — de-para fiscal
                        {mappingOk(mapFiscal, FISCAL_REQUIRED)
                          ? <CheckCircle2 size={13} color="#7C9A5E" style={{ marginLeft: 4 }} />
                          : <AlertTriangle size={13} color="#D6A13B" style={{ marginLeft: 4 }} />}
                      </div>
                      {showMapFiscal && (
                        <MappingPanel headers={fiscalRaw.headers} mapping={mapFiscal} setMapping={setMapFiscal}
                          aliasesObj={FISCAL_ALIASES} required={FISCAL_REQUIRED} />
                      )}
                    </>
                  )}
                </div>

                {/* --- TAREFAS QUE PAGAM PRODUÇÃO --- */}
                <div>
                  <div
                    className={`pcd-dropzone ${tarefasRaw ? "filled" : ""}`}
                    onClick={() => inputTarefasRef.current?.click()}
                  >
                    <div className="pcd-dropzone-icon"><FileSpreadsheet size={17} /></div>
                    <div>
                      <div className="pcd-dropzone-label">Tarefas que pagam produção</div>
                      <div className="pcd-dropzone-hint">Coluna: TAREFA (+ PAGA PRODUÇÃO opcional). Tarefas fora da lista são ignoradas no cálculo.</div>
                      {tarefasRaw && <div className="pcd-dropzone-file">✓ {tarefasRaw.fileName} · {tarefasRaw.rows.length} linhas</div>}
                      <CacheBadge kind="tarefas" url={urlTarefas} />
                    </div>
                    <input ref={inputTarefasRef} type="file" accept=".csv,.xlsx,.xls" style={{ display: "none" }}
                      onChange={(e) => e.target.files[0] && handleUpload(e.target.files[0], "tarefas")} />
                  </div>
                  <div style={{ display: "flex", gap: 6, marginTop: 8 }}>
                    <input className="pcd-select" placeholder="ou cole a URL do Google Sheets publicado (CSV)"
                      value={urlTarefas} onChange={(e) => setUrlTarefas(e.target.value)} />
                    <button className="pcd-btn ghost small" disabled={urlLoading === "tarefas"} onClick={() => handleLoadUrl(urlTarefas, "tarefas")}>
                      {urlLoading === "tarefas" ? "..." : "Carregar"}
                    </button>
                  </div>
                  {tarefasRaw && (
                    <>
                      <div className="pcd-map-toggle" onClick={() => setShowMapTarefas((v) => !v)} style={{ marginTop: 10 }}>
                        {showMapTarefas ? <ChevronDown size={13} /> : <ChevronRight size={13} />}
                        Mapeamento — tarefas
                        {mappingOk(mapTarefas, TAREFAS_REQUIRED)
                          ? <CheckCircle2 size={13} color="#7C9A5E" style={{ marginLeft: 4 }} />
                          : <AlertTriangle size={13} color="#D6A13B" style={{ marginLeft: 4 }} />}
                      </div>
                      {showMapTarefas && (
                        <MappingPanel headers={tarefasRaw.headers} mapping={mapTarefas} setMapping={setMapTarefas}
                          aliasesObj={TAREFAS_ALIASES} required={TAREFAS_REQUIRED} />
                      )}
                    </>
                  )}
                </div>

                {/* --- LISTA DE RESCISÃO --- */}
                <div>
                  <div
                    className={`pcd-dropzone ${rescisaoRaw ? "filled" : ""}`}
                    onClick={() => inputRescisaoRef.current?.click()}
                  >
                    <div className="pcd-dropzone-icon"><FileSpreadsheet size={17} /></div>
                    <div>
                      <div className="pcd-dropzone-label">Quadro de Colaboradores / Movimentação</div>
                      <div className="pcd-dropzone-hint">Colunas: MATRICULA, NOME, ADMISSÃO, RESCISÃO, CEI. O nome é o elo oficial que vincula Matrícula e CEI no extrato e identifica admitidos/rescindidos.</div>
                      {rescisaoRaw && <div className="pcd-dropzone-file">✓ {rescisaoRaw.fileName} · {rescisaoRaw.rows.length} colaboradores cadastrados</div>}
                      <CacheBadge kind="rescisao" url={urlRescisao} />
                    </div>
                    <input ref={inputRescisaoRef} type="file" accept=".csv,.xlsx,.xls" style={{ display: "none" }}
                      onChange={(e) => e.target.files[0] && handleUpload(e.target.files[0], "rescisao")} />
                  </div>
                  <div style={{ display: "flex", gap: 6, marginTop: 8 }}>
                    <input className="pcd-select" placeholder="ou cole a URL do Google Sheets publicado (CSV)"
                      value={urlRescisao} onChange={(e) => setUrlRescisao(e.target.value)} />
                    <button className="pcd-btn ghost small" disabled={urlLoading === "rescisao"} onClick={() => handleLoadUrl(urlRescisao, "rescisao")}>
                      {urlLoading === "rescisao" ? "..." : "Carregar"}
                    </button>
                  </div>
                  {rescisaoRaw && (
                    <>
                      <div className="pcd-map-toggle" onClick={() => setShowMapRescisao((v) => !v)} style={{ marginTop: 10 }}>
                        {showMapRescisao ? <ChevronDown size={13} /> : <ChevronRight size={13} />}
                        Mapeamento — colaboradores / movimentação
                        {mappingOk(mapRescisao, RESCISAO_REQUIRED)
                          ? <CheckCircle2 size={13} color="#7C9A5E" style={{ marginLeft: 4 }} />
                          : <AlertTriangle size={13} color="#D6A13B" style={{ marginLeft: 4 }} />}
                      </div>
                      {showMapRescisao && (
                        <MappingPanel headers={rescisaoRaw.headers} mapping={mapRescisao} setMapping={setMapRescisao}
                          aliasesObj={RESCISAO_ALIASES} required={RESCISAO_REQUIRED} />
                      )}
                    </>
                  )}
                </div>

                {/* --- LISTA DE RETROATIVOS / FÉRIAS --- */}
                <div>
                  <div
                    className={`pcd-dropzone ${retroativoRaw ? "filled" : ""}`}
                    onClick={() => inputRetroativoRef.current?.click()}
                  >
                    <div className="pcd-dropzone-icon"><FileSpreadsheet size={17} /></div>
                    <div>
                      <div className="pcd-dropzone-label">Retroativos / Férias</div>
                      <div className="pcd-dropzone-hint">Colunas: COLABORADOR, VALOR RETROATIVO, MÊS DE PAGAMENTO (+ MUNICÍPIO, POLO, MATRÍCULA opcionais). Soma direto na síntese do mês/município sem aparecer no extrato.</div>
                      {retroativoRaw && (
                        <div className="pcd-dropzone-file">
                          ✓ {retroativoRaw.fileName} · {retroativoRaw.rows.length} registros
                          {retroativoMap.size > 0
                            ? ` · Competência(s): ${[...retroativoMap.keys()].map(monthLabel).join(", ")}`
                            : " · ⚠️ Nenhuma competência identificada — verifique o mapeamento abaixo"}
                        </div>
                      )}
                      <CacheBadge kind="retroativo" url={urlRetroativo} />
                    </div>
                    <input ref={inputRetroativoRef} type="file" accept=".csv,.xlsx,.xls" style={{ display: "none" }}
                      onChange={(e) => e.target.files[0] && handleUpload(e.target.files[0], "retroativo")} />
                  </div>
                  <div style={{ display: "flex", gap: 6, marginTop: 8 }}>
                    <input className="pcd-select" placeholder="ou cole a URL do Google Sheets publicado (CSV)"
                      value={urlRetroativo} onChange={(e) => setUrlRetroativo(e.target.value)} />
                    <button className="pcd-btn ghost small" disabled={urlLoading === "retroativo"} onClick={() => handleLoadUrl(urlRetroativo, "retroativo")}>
                      {urlLoading === "retroativo" ? "..." : "Carregar"}
                    </button>
                  </div>
                  {retroativoRaw && (
                    <>
                      <div className="pcd-map-toggle" onClick={() => setShowMapRetroativo((v) => !v)} style={{ marginTop: 10 }}>
                        {showMapRetroativo ? <ChevronDown size={13} /> : <ChevronRight size={13} />}
                        Mapeamento — retroativos / férias
                        {mappingOk(mapRetroativo, RETROATIVO_REQUIRED)
                          ? <CheckCircle2 size={13} color="#7C9A5E" style={{ marginLeft: 4 }} />
                          : <AlertTriangle size={13} color="#D6A13B" style={{ marginLeft: 4 }} />}
                      </div>
                      {showMapRetroativo && (
                        <MappingPanel headers={retroativoRaw.headers} mapping={mapRetroativo} setMapping={setMapRetroativo}
                          aliasesObj={RETROATIVO_ALIASES} required={RETROATIVO_REQUIRED} />
                      )}
                    </>
                  )}
                </div>
              </div>
            </div>
          )}

          <div className="pcd-actions-row">
            <button className="pcd-btn primary" disabled={!canCalculate} onClick={calcular}>
              <Calculator size={15} /> Calcular prêmios
            </button>
            <button className="pcd-btn ghost" onClick={loadDemo}>
              <Sparkles size={14} /> Usar dados de exemplo
            </button>
          </div>

          {computeError && (
            <div className="pcd-warn-box"><AlertTriangle size={15} /> {computeError}</div>
          )}
          {computeWarnings.length > 0 && (
            <div className="pcd-warn-box" style={{ flexDirection: "column", gap: 6 }}>
              {computeWarnings.map((w, i) => (
                <div key={i} style={{ display: "flex", gap: 10 }}><AlertTriangle size={15} style={{ flexShrink: 0, marginTop: 1 }} /> {w}</div>
              ))}
            </div>
          )}
        </div>

        {/* RESULTADO */}
        {!computed ? (
          <div className="pcd-panel">
            <div className="pcd-empty">
              <Calculator size={34} />
              <div className="t">Nenhum cálculo ainda</div>
              <div className="s">Envie a produção diária e as regras de cota (ou clique em "usar dados de exemplo") e depois em "Calcular prêmios".</div>
            </div>
          </div>
        ) : (
          <>
            {/* KPIs */}
            <div className="pcd-kpi-strip">
              <div className="pcd-kpi">
                <div className="pcd-kpi-label">Prêmio total no período</div>
                <div className="pcd-kpi-value accent">{fmtBRL(kpis.premioTotal)}</div>
              </div>
              <div className="pcd-kpi">
                <div className="pcd-kpi-label">Cachos excedentes</div>
                <div className="pcd-kpi-value">{fmtInt(kpis.excedenteTotal)}</div>
                <div className="pcd-kpi-sub">acima da cota diária</div>
              </div>
              <div className="pcd-kpi">
                <div className="pcd-kpi-label">Colaboradores premiados</div>
                <div className="pcd-kpi-value green">{kpis.colabsComPremio} <span style={{ color: "var(--text-faint)", fontSize: 14 }}>/ {kpis.colabs}</span></div>
              </div>
              <div className="pcd-kpi">
                <div className="pcd-kpi-label">Taxa de dias na cota</div>
                <div className="pcd-kpi-value">{fmtDec(kpis.taxa, 1)}%</div>
                <div className="pcd-kpi-sub">dias que bateram a cota</div>
              </div>
            </div>

            {/* FILTROS */}
            <div className="pcd-panel">
              <div className="pcd-panel-title"><Filter size={14} /> Filtros</div>
              <div className="pcd-filters">
                <div className="pcd-filter-field">
                  <label>Mês</label>
                  <select className="pcd-select" value={fMes} onChange={(e) => setFMes(e.target.value)}>
                    <option value="TODOS">Todos</option>
                    {options.meses.map((m) => <option key={m} value={m}>{monthLabel(m)}</option>)}
                  </select>
                </div>
                <div className="pcd-filter-field">
                  <label>Polo</label>
                  <select className="pcd-select" value={fPolo} onChange={(e) => setFPolo(e.target.value)}>
                    <option value="TODOS">Todos</option>
                    {options.polos.map((p) => <option key={p} value={p}>{p}</option>)}
                  </select>
                </div>
                <div className="pcd-filter-field">
                  <label>Município</label>
                  <select className="pcd-select" value={fMunicipio} onChange={(e) => setFMunicipio(e.target.value)}>
                    <option value="TODOS">Todos</option>
                    {options.municipios.map((m) => <option key={m} value={m}>{m}</option>)}
                  </select>
                </div>
                <div className="pcd-filter-field">
                  <label>Líder / Fiscal</label>
                  <select className="pcd-select" value={fLider} onChange={(e) => setFLider(e.target.value)}>
                    <option value="TODOS">Todos</option>
                    {options.lideres.map((l) => <option key={l} value={l}>{l}</option>)}
                  </select>
                </div>
                <div className="pcd-filter-field">
                  <label>Tarefa</label>
                  <select className="pcd-select" value={fTarefa} onChange={(e) => setFTarefa(e.target.value)}>
                    <option value="TODOS">Todas</option>
                    {options.tarefas.map((t) => <option key={t} value={t}>{t}</option>)}
                  </select>
                </div>
                <div className="spacer" />
                {(fMes !== "TODOS" || fPolo !== "TODOS" || fMunicipio !== "TODOS" || fLider !== "TODOS" || fTarefa !== "TODOS") && (
                  <button className="pcd-btn ghost small" onClick={() => { setFMes("TODOS"); setFPolo("TODOS"); setFMunicipio("TODOS"); setFLider("TODOS"); setFTarefa("TODOS"); }}>
                    <X size={12} /> Limpar
                  </button>
                )}
              </div>
            </div>

            {/* GRÁFICOS */}
            <div className="pcd-panel">
              <div className="pcd-charts-grid">
                <div>
                  <div className="pcd-panel-title" style={{ marginBottom: 6 }}>Prêmio por dia</div>
                  <div className="pcd-chart-box">
                    <ResponsiveContainer width="100%" height="100%">
                      <AreaChart data={serieDiaria} margin={{ top: 6, right: 8, left: -14, bottom: 0 }}>
                        <defs>
                          <linearGradient id="gPremio" x1="0" y1="0" x2="0" y2="1">
                            <stop offset="0%" stopColor="#C2531F" stopOpacity={0.55} />
                            <stop offset="100%" stopColor="#C2531F" stopOpacity={0.02} />
                          </linearGradient>
                        </defs>
                        <CartesianGrid stroke="#3C3225" strokeDasharray="3 3" vertical={false} />
                        <XAxis dataKey="data" stroke="#6E6150" fontSize={10.5} tickLine={false} axisLine={{ stroke: "#3C3225" }} />
                        <YAxis stroke="#6E6150" fontSize={10.5} tickLine={false} axisLine={false} width={46} />
                        <Tooltip
                          contentStyle={{ background: "#221C15", border: "1px solid #3C3225", borderRadius: 6, fontSize: 12 }}
                          labelStyle={{ color: "#A9977E" }}
                          formatter={(v) => [fmtBRL(v), "Prêmio"]}
                        />
                        <Area type="monotone" dataKey="premio" stroke="#C2531F" strokeWidth={2} fill="url(#gPremio)" />
                      </AreaChart>
                    </ResponsiveContainer>
                  </div>
                </div>
                <div>
                  <div className="pcd-panel-title" style={{ marginBottom: 6 }}>Prêmio por líder</div>
                  <div className="pcd-chart-box">
                    <ResponsiveContainer width="100%" height="100%">
                      <BarChart data={serieLider} layout="vertical" margin={{ top: 6, right: 14, left: 4, bottom: 0 }}>
                        <CartesianGrid stroke="#3C3225" strokeDasharray="3 3" horizontal={false} />
                        <XAxis type="number" stroke="#6E6150" fontSize={10.5} tickLine={false} axisLine={{ stroke: "#3C3225" }} />
                        <YAxis type="category" dataKey="lider" stroke="#A9977E" fontSize={10.5} tickLine={false} axisLine={false} width={90} />
                        <Tooltip
                          contentStyle={{ background: "#221C15", border: "1px solid #3C3225", borderRadius: 6, fontSize: 12 }}
                          labelStyle={{ color: "#A9977E" }}
                          formatter={(v) => [fmtBRL(v), "Prêmio"]}
                        />
                        <Bar dataKey="premio" fill="#7C9A5E" radius={[0, 4, 4, 0]} />
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                </div>
              </div>
            </div>

            {/* ================= RELATÓRIOS ================= */}
            <div className="pcd-panel pcd-no-print">
              <div className="pcd-panel-title" style={{ marginBottom: 10 }}>Relatórios para impressão / PDF</div>

              <div className="pcd-report-tabs">
                <div className={`pcd-report-tab ${reportTab === "lider" ? "active" : ""}`} onClick={() => setReportTab("lider")}>Relatório por líder</div>
                <div className={`pcd-report-tab ${reportTab === "extrato" ? "active" : ""}`} onClick={() => setReportTab("extrato")}>Extrato individual</div>
                <div className={`pcd-report-tab ${reportTab === "sintese" ? "active" : ""}`} onClick={() => setReportTab("sintese")}>Síntese de prêmio</div>
                {reportTab && <div className="pcd-report-tab" onClick={() => setReportTab(null)}><X size={12} style={{ marginRight: 4, verticalAlign: -2 }} />Fechar</div>}
              </div>

              {reportTab && (
                <>
                  {fMes === "TODOS" && (
                    <div className="pcd-warn-box" style={{ marginTop: 12 }}>
                      <AlertTriangle size={15} /> Sem filtro de mês, o relatório vai juntar todos os meses carregados. O ideal é escolher um Mês no filtro acima antes de imprimir.
                    </div>
                  )}

                  <div className="pcd-report-config">
                    <div className="pcd-map-field">
                      <label>Empresa (cabeçalho)</label>
                      <input className="pcd-select" value={reportConfig.empresa}
                        onChange={(e) => setReportConfig((c) => ({ ...c, empresa: e.target.value }))} />
                    </div>
                    <div className="pcd-map-field">
                      <label>Local / Ano</label>
                      <input className="pcd-select" value={reportConfig.local}
                        onChange={(e) => setReportConfig((c) => ({ ...c, local: e.target.value }))} />
                    </div>
                    <div className="pcd-map-field">
                      <label>Responsável (assinatura, opcional)</label>
                      <input className="pcd-select" placeholder="Nome do responsável" value={reportConfig.responsavelNome}
                        onChange={(e) => setReportConfig((c) => ({ ...c, responsavelNome: e.target.value }))} />
                    </div>
                    <div className="pcd-map-field">
                      <label>Cargo do responsável</label>
                      <input className="pcd-select" value={reportConfig.responsavelCargo}
                        onChange={(e) => setReportConfig((c) => ({ ...c, responsavelCargo: e.target.value }))} />
                    </div>
                    <div className="pcd-map-field">
                      <label>Logo (clique pra trocar)</label>
                      <div
                        onClick={() => inputLogoRef.current?.click()}
                        style={{ display: "flex", alignItems: "center", gap: 8, cursor: "pointer", padding: "5px 8px", border: "1px solid var(--border)", borderRadius: 6, background: "var(--bg-inset)" }}
                      >
                        {reportConfig.logoDataUrl
                          ? <img src={reportConfig.logoDataUrl} alt="logo" style={{ width: 22, height: 22, objectFit: "contain" }} />
                          : <FileSpreadsheet size={14} color="var(--text-faint)" />}
                        <span style={{ fontSize: 11.5, color: "var(--text-dim)" }}>{reportConfig.logoDataUrl ? "Trocar imagem" : "Enviar logo"}</span>
                      </div>
                      <input ref={inputLogoRef} type="file" accept="image/*" style={{ display: "none" }}
                        onChange={(e) => {
                          const file = e.target.files[0];
                          if (!file) return;
                          const reader = new FileReader();
                          reader.onload = (ev) => setReportConfig((c) => ({ ...c, logoDataUrl: ev.target.result }));
                          reader.readAsDataURL(file);
                        }} />
                    </div>

                    {reportTab === "lider" && (
                      <div className="pcd-map-field">
                        <label>Líder</label>
                        <select className="pcd-select" value={reportLiderSel} onChange={(e) => setReportLiderSel(e.target.value)}>
                          <option value="TODOS">Todos os líderes filtrados</option>
                          {reportLiderOptions.map((l) => <option key={l} value={l}>{l}</option>)}
                        </select>
                      </div>
                    )}
                    {reportTab === "extrato" && (
                      <div className="pcd-map-field">
                        <label>Colaborador</label>
                        <select className="pcd-select" value={reportColabSel} onChange={(e) => setReportColabSel(e.target.value)}>
                          <option value="TODOS">Todos os colaboradores do polo ({resumo.length})</option>
                          {resumoRescisao.length > 0 && (
                            <option value="RESCISAO">🔴 Somente rescisão ({resumoRescisao.length})</option>
                          )}
                          {resumo.map((g) => <option key={g.key} value={g.key}>{g.colaborador}</option>)}
                        </select>
                      </div>
                    )}
                    {reportTab === "sintese" && (
                      <>
                        <div className="pcd-map-field">
                          <label>Tipo</label>
                          <select className="pcd-select" value={sinteseModo} onChange={(e) => { setSinteseModo(e.target.value); setSinteseOverrides({}); setSinteseEditMode(false); }}>
                            <option value="colaboradores">Colaboradores</option>
                            <option value="fiscais">Fiscais / Líderes</option>
                            <option value="rescisao">Rescisão{resumoRescisao.length > 0 ? ` (${resumoRescisao.length})` : ""}</option>
                          </select>
                        </div>
                        <div className="pcd-map-field">
                          <label>Rótulo do grupo (opcional)</label>
                          <input className="pcd-select" placeholder={sinteseModo === "fiscais" ? "ex: Fiscais" : "ex: tra. Volante MDR"}
                            value={sinteseRotulo} onChange={(e) => setSinteseRotulo(e.target.value)} />
                        </div>
                      </>
                    )}
                  </div>

                  {travaPoloExtrato && (
                    <div style={{
                      margin: "0 0 10px 0",
                      padding: "8px 12px",
                      background: "#A5433A22",
                      border: "1px solid #A5433A",
                      borderRadius: 6,
                      fontSize: 12,
                      color: "var(--text)",
                      fontWeight: 600,
                      display: "flex",
                      alignItems: "center",
                      gap: 8,
                    }}>
                      <AlertTriangle size={16} color="#A5433A" />
                      Selecione um POLO no filtro superior para liberar a emissão dos extratos.
                    </div>
                  )}

                  <div className="pcd-actions-row" style={{ marginTop: 0 }}>
                    {reportTab === "extrato" ? (
                      <>
                        <button
                          className="pcd-btn primary"
                          disabled={travaPoloExtrato || pdfGerando}
                          title={travaPoloExtrato ? "Selecione um Polo no filtro superior para liberar a emissão" : ""}
                          onClick={() => handleBaixarExtratosPDF("zip")}
                        >
                          {pdfGerando ? (
                            <>
                              <RefreshCw size={14} className="pcd-spin" /> {pdfProgresso.status || "Processando..."}
                            </>
                          ) : (
                            <>
                              <Download size={14} /> Baixar Pacote ZIP (Extratos Individuais)
                            </>
                          )}
                        </button>
                        <button
                          className="pcd-btn ghost"
                          disabled={travaPoloExtrato || pdfGerando}
                          title="Gera um único PDF com todas as páginas concatenadas para impressão direta"
                          onClick={() => handleBaixarExtratosPDF("pdf_unico")}
                        >
                          <Download size={14} /> Baixar PDF Único
                        </button>
                        <button
                          className="pcd-btn ghost"
                          disabled={travaPoloExtrato || pdfGerando}
                          title="Imprimir visualização via caixa de diálogo do navegador"
                          onClick={() => imprimirRelatorio("portrait", reportConfig.logoDataUrl, docPrintTitle)}
                        >
                          Imprimir via navegador
                        </button>
                      </>
                    ) : (
                      <button
                        className="pcd-btn primary"
                        disabled={sinteseEditMode || travaPoloExtrato}
                        title={travaPoloExtrato ? "Selecione um Polo no filtro superior para liberar a impressão" : ""}
                        onClick={() => imprimirRelatorio(reportTab === "lider" ? "landscape" : "portrait", reportConfig.logoDataUrl, docPrintTitle)}
                      >
                        <Download size={14} /> Imprimir / salvar PDF
                      </button>
                    )}
                    {reportTab === "sintese" && (
                      <>
                        <button className="pcd-btn ghost" disabled={sinteseEditMode} onClick={exportarSinteseCSV}>
                          <Download size={14} /> Exportar CSV (pro RH)
                        </button>
                        <button
                          className={`pcd-btn ${sinteseEditMode ? "primary" : "ghost"}`}
                          onClick={() => setSinteseEditMode((v) => !v)}
                        >
                          <Pencil size={14} /> {sinteseEditMode ? "Concluir edição" : "Editar valores"}
                        </button>
                        {Object.keys(sinteseOverrides).length > 0 && (
                          <button className="pcd-btn ghost" onClick={() => setSinteseOverrides({})}>
                            <RotateCcw size={14} /> Restaurar todos ({Object.keys(sinteseOverrides).length})
                          </button>
                        )}
                      </>
                    )}
                    <span style={{ fontSize: 11.5, color: "var(--text-faint)" }}>
                      {sinteseEditMode
                        ? "Modo de edição ativo — clique em um valor pra mudar, clique no ✎ pra desfazer um. Termine a edição pra liberar impressão/CSV."
                        : reportTab === "extrato"
                        ? "O botão 'Baixar PDF dos Extratos' gera o documento vetorial compactado diretamente pelo motor JS, sem sobrecarregar a memória do navegador nem engasgar."
                        : `Abre uma janela só com o relatório (${reportTab === "lider" ? "paisagem" : "retrato"}) e já dispara a impressão — escolha "Salvar como PDF" no destino.`}
                    </span>
                  </div>

                  {reportTab === "sintese" && retroativoRaw && (
                    <div style={{ fontSize: 12, color: retroativoMesAtual.size > 0 ? "var(--green)" : "var(--amber)", marginTop: 10, padding: "6px 12px", background: "var(--bg-inset)", borderRadius: 6, border: "1px solid var(--border-soft)", display: "inline-block" }}>
                      {retroativoMesAtual.size > 0
                        ? `✓ ${sinteseLinhas.filter((r) => r.retroativo > 0).length} colaborador(es) com retroativo/férias nesta síntese (${fMes === "TODOS" ? "todos os meses" : monthLabel(fMes)}${fMunicipio !== "TODOS" ? ` · ${fMunicipio}` : ""}${fPolo !== "TODOS" ? ` · ${fPolo}` : ""}) de ${retroativoMesAtual.size} no mês.`
                        : `ℹ️ Planilha de retroativos carregada (${retroativoRaw.rows.length} registros), mas nenhuma linha casou com o mês selecionado (${fMes === "TODOS" ? "todos os meses" : monthLabel(fMes)}). Verifique o mapeamento das colunas.`}
                    </div>
                  )}

                  <div className="pcd-paper-scroll" style={{ marginTop: 14 }}>
                    <div id="pcd-print-area" style={{ '--paper-logo': reportConfig.logoDataUrl ? `url("${reportConfig.logoDataUrl}")` : 'none' }}>
                      {reportTab === "lider" && (
                        <RelatorioLider
                          blocos={resumoPorLider.filter((b) => reportLiderSel === "TODOS" || b.fiscal === reportLiderSel)}
                          mesLabel={fMes === "TODOS" ? "TODOS OS MESES" : monthLabel(fMes)}
                          config={reportConfig}
                        />
                      )}
                      {reportTab === "extrato" && (
                        <ExtratoIndividual
                          colaboradores={
                            travaPoloExtrato
                              ? []
                              : reportColabSel === "RESCISAO"
                              ? resumoRescisao
                              : resumo.filter((g) => reportColabSel === "TODOS" || g.key === reportColabSel)
                          }
                          resumoPorTarefa={reportColabSel === "RESCISAO" ? resumoPorTarefaRescisao : resumoPorTarefa}
                          mesLabel={fMes === "TODOS" ? "TODOS OS MESES" : monthLabel(fMes)}
                          config={reportConfig}
                          rescisaoMap={rescisaoMap}
                          emptyMsg={travaPoloExtrato ? "⚠️ Selecione um POLO no filtro superior para visualizar e emitir os extratos deste polo." : null}
                        />
                      )}
                      {reportTab === "sintese" && (
                        <SinteseRelatorio
                          modo={sinteseModo}
                          linhas={sinteseLinhas}
                          mesLabel={fMes === "TODOS" ? "TODOS OS MESES" : monthLabel(fMes)}
                          config={reportConfig}
                          rotulo={sinteseRotulo || (sinteseModo === "fiscais" ? "Fiscais" : sinteseModo === "rescisao" ? "Rescisão" : "Colaboradores")}
                          editMode={sinteseEditMode}
                          onEditValue={handleSinteseEditValue}
                          onRestoreValue={handleSinteseRestoreValue}
                        />
                      )}
                    </div>
                  </div>
                </>
              )}
            </div>

            {/* TABELA RESUMO MENSAL */}
            <div className="pcd-panel">
              <div className="pcd-actions-row" style={{ marginTop: 0, justifyContent: "space-between" }}>
                <div className="pcd-panel-title" style={{ margin: 0 }}>Resumo por colaborador ({resumo.length})</div>
                <div style={{ display: "flex", gap: 8 }}>
                  <button className="pcd-btn ghost small" onClick={exportarResumo}><Download size={12} /> Exportar resumo</button>
                  <button className="pcd-btn ghost small" onClick={exportarDetalhe}><Download size={12} /> Exportar detalhe diário</button>
                </div>
              </div>

              <div className="pcd-table-wrap" style={{ marginTop: 14 }}>
                <table className="pcd-table">
                  <thead>
                    <tr>
                      <th style={{ width: 20 }}></th>
                      <th onClick={() => toggleSort("COLABORADOR")}>Colaborador</th>
                      <th onClick={() => toggleSort("FISCAL")}>Líder</th>
                      <th>Tarefas</th>
                      <th onClick={() => toggleSort("DIAS")} className="pcd-num">Dias</th>
                      <th onClick={() => toggleSort("PRODUCAO_TOTAL")} className="pcd-num">Produção</th>
                      <th onClick={() => toggleSort("EXCEDENTE_TOTAL")} className="pcd-num">Excedente</th>
                      <th onClick={() => toggleSort("ATINGIMENTO")} className="pcd-num">Cota atingida</th>
                      <th onClick={() => toggleSort("PREMIO_TOTAL")} className="pcd-num">Prêmio</th>
                    </tr>
                  </thead>
                  <tbody>
                    {resumo.map((g) => {
                      const isOpen = expanded.has(g.key);
                      const pct = Math.min(100, g.atingimento);
                      return (
                        <React.Fragment key={g.key}>
                          <tr className="row-main" onClick={() => toggleExpand(g.key)}>
                            <td>{isOpen ? <ChevronDown size={14} /> : <ChevronRight size={14} />}</td>
                            <td>
                              <div style={{ fontWeight: 600 }}>{g.colaborador}</div>
                              <div className="pcd-mono" style={{ fontSize: 10.5, color: "var(--text-faint)" }}>{g.matricula}</div>
                            </td>
                            <td style={{ color: "var(--text-dim)" }}>{g.fiscal}</td>
                            <td style={{ color: "var(--text-dim)", fontSize: 11.5 }}>{g.tarefas}</td>
                            <td className="pcd-num pcd-mono">{g.dias}</td>
                            <td className="pcd-num pcd-mono">{fmtInt(g.producaoTotal)}</td>
                            <td className="pcd-num pcd-mono">{fmtInt(g.excedenteTotal)}</td>
                            <td className="pcd-num">
                              <div className="pcd-gauge-wrap" style={{ justifyContent: "flex-end" }}>
                                <span className="pcd-mono" style={{ fontSize: 11 }}>{fmtDec(g.atingimento, 0)}%</span>
                                <div className="pcd-gauge">
                                  <div className={`pcd-gauge-fill ${pct < 60 ? "partial" : ""}`} style={{ width: `${pct}%` }} />
                                </div>
                              </div>
                            </td>
                            <td className="pcd-num pcd-mono pcd-premio">{fmtBRL(g.premioTotal)}</td>
                          </tr>
                          {isOpen && (
                            <tr className="pcd-detail-row">
                              <td colSpan={9}>
                                <div className="pcd-detail-inner">
                                  <table className="pcd-detail">
                                    <thead>
                                      <tr>
                                        <th>Data</th><th>Tarefa</th><th>Lanç.</th><th>Produção</th><th>Cota dia</th>
                                        <th>Excedente</th><th>Valor cacho</th><th>Prêmio</th><th>Status</th>
                                      </tr>
                                    </thead>
                                    <tbody>
                                      {g.detalhe.map((d, i) => (
                                        <tr key={i}>
                                          <td className="pcd-mono">{d.DATA_STR}</td>
                                          <td>{d.TAREFA}</td>
                                          <td className="pcd-mono" style={{ color: "var(--text-faint)" }}>{d.LANCAMENTOS > 1 ? `${d.LANCAMENTOS}x` : "1x"}</td>
                                          <td className="pcd-mono">{fmtInt(d.PRODUCAO)}</td>
                                          <td className="pcd-mono">{d.TEM_REGRA ? fmtInt(d.COTA_DIA) : "—"}</td>
                                          <td className="pcd-mono">{fmtInt(d.EXCEDENTE_DIA)}</td>
                                          <td className="pcd-mono">{fmtBRL(d.VALOR_CACHO)}</td>
                                          <td className="pcd-mono pcd-premio">{fmtBRL(d.PREMIO_COTA_DIA)}</td>
                                          <td>
                                            {d.TEM_REGRA ? (
                                              <span className={`pcd-tag ${d.BATEU_COTA ? "ok" : "low"}`}>
                                                {d.BATEU_COTA ? "bateu cota" : "abaixo"}
                                              </span>
                                            ) : (
                                              <span className="pcd-tag low">sem regra</span>
                                            )}
                                          </td>
                                        </tr>
                                      ))}
                                    </tbody>
                                  </table>
                                </div>
                              </td>
                            </tr>
                          )}
                        </React.Fragment>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          </>
        )}

        <div className="pcd-footer">MOTOR DE COTA DIÁRIA · PROJETO PANDORA · cálculo 100% no navegador, nenhum dado sai daqui</div>
      </div>
    </div>
  );
}
