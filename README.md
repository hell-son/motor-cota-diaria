# Motor de Prêmio de Produção — Cota Diária (Projeto Pandora)

Aplicação híbrida de alta performance (React + FastAPI + Python FPDF2) para cálculo, apuração diária e geração industrial de relatórios de prêmio de produção agrícola baseado em cotas diárias por tarefa.

## 📖 Documentação Completa

A documentação técnica detalhada, diagramas de fluxo, arquitetura e todas as regras de negócio estão disponíveis em:
👉 **[DOCUMENTACAO.md](file:///c:/Users/ROJERRY/Documents/motor-cota-diaria/motor-cota-diaria/DOCUMENTACAO.md)**

---

## 🚀 Como Executar o Projeto

### 1. Modo Desenvolvimento
```bash
# Terminal 1 - Frontend React (Vite):
npm run dev -- --port 5173

# Terminal 2 - Backend Python (FastAPI + FPDF2):
backend\.venv\Scripts\uvicorn backend.app:app --host 127.0.0.1 --port 8000
```
Acesse no navegador: **`http://localhost:5173`**

### 2. Gerar Executável Desktop Autônomo (.exe)
Basta dar **dois cliques** no arquivo:
👉 **`build_desktop.bat`**

O executável final para Windows será gerado em:
`dist_desktop\MotorCotaDiaria\MotorCotaDiaria.exe` (roda em qualquer PC sem precisar instalar Node nem Python).

---

## 🛠️ Stack Tecnológica
- **Frontend:** React 18 + Vite 5 + Vanilla CSS Moderno
- **Backend:** FastAPI + Python FPDF2 (Streaming de ZIP e PDF em memória $O(1)$)
- **Desktop:** PyInstaller (Executável Windows nativo)
- **Parsers:** PapaParse (CSV) & XLSX / SheetJS (Excel)
- **Dashboards:** Recharts
- **Fallback Client-side:** jsPDF + jspdf-autotable
