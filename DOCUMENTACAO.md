# Documentação Técnica e Regras de Negócio — Motor de Prêmio de Produção (Cota Diária)

> **Projeto:** Projeto Pandora — Motor de Cota Diária  
> **Versão:** 2.0.0 (Arquitetura Híbrida: React PWA + Backend Industrial Python FPDF2 + PyInstaller Desktop)  
> **Finalidade:** Substituição do modelo antigo de faixas mensais por um motor de apuração diária de excedente de cota com liquidação de campo, controle de liderança, tratamento de rescisões, retroativos, emissão ultra-rápida de extratos em ZIP/PDF e geração de sínteses contábeis para o RH.

---

## 1. Stack Tecnológica e Arquitetura

O sistema adota uma **Arquitetura Híbrida Desacoplada de Alta Performance**:
- **Front-End:** React 18 SPA (Vite) reativo e leve para dashboards, filtros e conferência de dados.
- **Back-End Local:** FastAPI + FPDF2 em Python para processamento assíncrono e geração de PDFs com pegada de memória $O(1)$.
- **Empacotamento Desktop:** PyInstaller (`.exe` autônomo), permitindo execução em qualquer computador Windows sem necessidade de instalar Node.js ou Python.
- **Fallback Automático:** Caso o servidor Python não esteja ativo, o sistema aciona de forma 100% transparente o gerador client-side `src/pdfGenerator.js`.

```
┌────────────────────────────────────────────────────────────────────────┐
│                              FRONTEND                                  │
│  React 18 (SPA) + Vite 5 + Vanilla CSS Moderno (Design System Dark)    │
│  Lucide React (Ícones) + Recharts (Dashboards Analíticos)              │
└───────────────────────────────────┬────────────────────────────────────┘
                                    │
       ┌────────────────────────────┼────────────────────────────┐
       ▼                            ▼                            ▼
┌──────────────┐            ┌───────────────┐           ┌────────────────┐
│  PapaParse   │            │   SheetJS     │           │  LocalStorage  │
│  Leitura CSV │            │ (XLSX / XLS)  │           │ Cache de De-Para│
└──────────────┘            └───────────────┘           └────────────────┘
       │                            │                            │
       └────────────────────────────┼────────────────────────────┘
                                    ▼
┌────────────────────────────────────────────────────────────────────────┐
│                        MOTOR DE CÁLCULO (CORE)                         │
│  Pipeline em memória (Normalização, De-Para, Resolução de Cotas,       │
│  Consolidação Diária, Regras de Liderança, Rescisão e Retroativos)     │
└───────────────────────────────────┬────────────────────────────────────┘
                                    │
       ┌────────────────────────────┴────────────────────────────┐
       ▼                                                         ▼
┌───────────────────────────────┐         ┌──────────────────────────────┐
│  Extratos & Síntese Impressa  │         │       Exportações CSV        │
│  (CSS Paged Media Fac-símile) │         │ (Detalhe, Resumo, Fechamento)│
└───────────────────────────────┘         └──────────────────────────────┘
```

### Componentes da Stack

| Camada | Tecnologia / Biblioteca | Versão | Função Principal |
| :--- | :--- | :--- | :--- |
| **Runtime & UI** | **React** | `^18.3.1` | Gerenciamento de estado reativo, hooks (`useMemo`, `useState`, `useCallback`) e componentização. |
| **DOM** | **react-dom** | `^18.3.1` | Renderização do DOM e controle da área de impressão. |
| **Bundler & Dev** | **Vite** | `^5.4.2` | Compilação rápida, Hot Module Replacement (HMR) e otimização de bundle. |
| **PWA** | **vite-plugin-pwa** | `^1.3.0` | Instalação como aplicativo desktop/mobile e suporte a cache offline. |
| **Parser CSV** | **papaparse** | `^5.4.1` | Parsing e streaming de arquivos CSV e links publicados do Google Sheets. |
| **Parser Excel** | **xlsx** (SheetJS) | `^0.18.5` | Leitura binária de planilhas nos formatos `.xlsx` e `.xls`. |
| **Visualização** | **recharts** | `^2.12.7` | Gráficos responsivos de área (série temporal) e barras (ranking de fiscais). |
| **Ícones** | **lucide-react** | `^0.383.0` | Ícones vetoriais leves e consistentes. |
| **Estilização** | **Vanilla CSS (Design Tokens)** | — | Tema "Ficha de Pesagem" (*Dark Panel Ledger*), responsividade e fac-símile para impressão A4 (`@media print`). |

---

## 2. Entradas de Dados (Módulos & Mapeamento)

O motor consome **duas fontes obrigatórias** e **quatro fontes opcionais**, com mapeamento automático inteligente de cabeçalhos (`guessMapping`) e persistência em cache local (`localStorage`).

```mermaid
graph TD
    A[1. Produção Diária - Obrigatório] --> Core[Motor de Cálculo]
    B[2. Regras de Cota Diária - Obrigatório] --> Core
    C[3. De-Para Fiscais - Opcional] -.-> Core
    D[4. Tarefas Válidas - Opcional] -.-> Core
    E[5. Tabela Rescisão - Opcional] -.-> Core
    F[6. Retroativos / Férias - Opcional] -.-> Core
    Core --> Out1[Dashboard & KPIs]
    Core --> Out2[Extrato Individual de Produção]
    Core --> Out3[Relatório de Liderança]
    Core --> Out4[Síntese Folha / RH]
```

### 2.1. Fontes de Dados e Colunas

#### 1. Produção Diária (Obrigatório)
*Exportado do pipeline de pesagem/campo (ex: PandoraPY).*
- **`DATA`** *(Obrigatório)*: Data do lançamento (`DD/MM/YYYY`, `YYYY-MM-DD` ou serial Excel).
- **`COLABORADOR`** *(Obrigatório)*: Nome do trabalhador.
- **`TAREFA`** *(Obrigatório)*: Descrição/código da operação executada.
- **`PRODUCAO`** *(Obrigatório)*: Volume físico aferido (caixas, kg, árvores, etc.).
- **`MATRICULA`** *(Recomendado)*: Identificador único do colaborador.
- **`MUNICIPIO`**, **`POLO`**, **`FAZENDA`**, **`QUADRA`**, **`UNIDADE`**: Dimensões geográficas e operacionais.
- **`FISCAL`**: Login/código ou nome do líder de turma.

#### 2. Regras de Cota Diária (Obrigatório)
*Tabela com as metas mínimas e valores por cacho/unidade.*
- **`TAREFA`** *(Obrigatório)*: Nome exato da tarefa.
- **`COTA DIA`** *(Obrigatório)*: Meta mínima de produção no dia para iniciar a premiação.
- **`VALOR CACHO`** *(Obrigatório)*: Valor unitário em R$ pago por cada unidade excedente.
- **`MUNICIPIO`** *(Opcional)*: Permite criar regras específicas por praça/município.

#### 3. De-Para de Fiscais (Opcional)
- **`USUARIO`**: Login/código do fiscal lançado no coletor.
- **`NOME COMPLETO`**: Nome formal a ser exibido nos relatórios e extratos.

#### 4. Tarefas que Pagam Produção (Opcional)
- **`TAREFA`**: Nome da tarefa.
- **`PAGA PRODUCAO`**: `SIM`/`NÃO` (filtra e descarta automaticamente apontamentos de tarefas não bonificadas).

#### 5. Quadro de Colaboradores / Movimentação (Opcional)
*Lista cadastral oficial de pessoal para cruzamento e enriquecimento cadastral.*
- **`NOME` / `COLABORADOR`** *(Obrigatório)*: Nome do colaborador (elo exclusivo para cruzamento com o campo).
- **`MATRICULA`**: Matrícula oficial da lista a ser impressa no extrato.
- **`CEI`**: Código CEI / CAEPF da operação vinculado ao colaborador para constar no extrato.
- **`ADMISSÃO`**: Data de entrada na empresa.
- **`RESCISÃO`**: Data de corte/demissão (se houver no mês, direciona para o fechamento rescisório).

#### 6. Retroativos / Férias (Opcional)
- **`COLABORADOR`** *(Obrigatório)*: Nome do colaborador.
- **`VALOR RETROATIVO`** *(Obrigatório)*: Valor em R$ a ser acrescido na síntese.
- **`MES DE PAGAMENTO`** *(Obrigatório)*: Mês/competência do pagamento (`YYYY-MM`, `MM/YYYY`, serial Excel ou nome do mês).
- **`MUNICIPIO`**, **`POLO`**, **`MATRICULA`**: Dimensões para filtros.

---

## 3. Lógicas e Regras de Negócio do Motor

### 3.1. Normalização e Tratamento de Dados
1. **Padronização de Nomes (`cleanName`)**: Conversão para maiúsculas, remoção de acentos/diacríticos e eliminação de múltiplos espaços em branco para cruzamento confiável de strings entre diferentes sistemas.
2. **Normalização Numérica (`toNum`)**: Suporte a separadores decimais padrão brasileiro (vírgula) e americano (ponto), com sanitização de símbolos monetários (`R$`).
3. **Normalização de Datas (`parseDateValue`)**: Leitura flexível de strings `DD/MM/YYYY`, `YYYY-MM-DD`, objetos `Date` e inteiros seriais do Microsoft Excel (com correção de fuso horário UTC).

---

### 3.2. Hierarquia de Resolução de Regras de Cota
O motor busca a regra de cota aplicando a seguinte ordem de precedência:
1. **Regra Específica por Município**: Chave `TAREFA|MUNICIPIO` (ex: `COLHEITA|JUAZEIRO`).
2. **Regra Geral (Fallback)**: Chave `TAREFA|*` (aplicável a qualquer município se não houver regra local).
3. **Ausência de Regra**: Se a tarefa não constar na tabela de regras, o motor define `cotaDia = 0`, `valorCacho = 0`, sinalizando `TEM_REGRA = false` para auditoria nos relatórios.

---

### 3.3. Consolidação Diária e Cálculo da Produção

Ao contrário do sistema antigo, onde a apuração era feita sobre o acumulado mensal, o cálculo ocorre **estritamente por dia e por colaborador**.

#### 1. Chave de Agrupamento Diário
Se o mesmo colaborador tiver múltiplos apontamentos no mesmo dia, na mesma fazenda/tarefa/município (ex: lançamentos de pesagem matutinos e vespertinos), os registros são consolidados:
$$\text{Chave} = \text{DATA\_STR} + \text{MATRICULA} + \text{COLABORADOR} + \text{TAREFA} + \text{MUNICIPIO}$$

#### 2. Fórmulas de Excedente e Prêmio

$$\text{Excedente Diário} = \max\left(0, \; \text{Produção Consolidada do Dia} - \text{Cota do Dia}\right)$$

$$\text{Prêmio Diário (R\$)} = \text{Excedente Diário} \times \text{Valor do Cacho (R\$)}$$

$$\text{Bateu Cota} = \begin{cases} \text{true}, & \text{se } \text{Produção} \ge \text{Cota do Dia} \text{ e } \text{Cota do Dia} > 0 \\ \text{false}, & \text{caso contrário} \end{cases}$$

---

### 3.4. Regra de Premiação da Liderança (Fiscais / Encarregados)

A remuneração variável da liderança é calculada a partir do desempenho de sua equipe de campo, com regras de incentivo e salvaguarda de teto para turmas reduzidas.

1. **Agrupamento por Líder**:
   - Total de prêmio gerado pela equipe: $\text{TotalPP} = \sum \text{Prêmio dos Colaboradores da Turma}$
   - Quantidade de colaboradores ativos na turma: $N_{\text{colabs}}$
2. **Cálculo da Média por Colaborador**:
   $$\text{Média por Colaborador} = \frac{\text{TotalPP}}{N_{\text{colabs}}}$$
3. **Aplicação do Teto de Turma Pequena**:
   - Constante `LIDERANCA_TIME_MIN = 20`
   - Constante `LIDERANCA_TETO = R$ 500,00`
   
   $$\text{Prêmio da Liderança} = \begin{cases} \text{R\$ 500,00}, & \text{se } 0 < N_{\text{colabs}} < 20 \text{ e } \text{Média por Colaborador} > \text{R\$ 500,00} \\ \text{Média por Colaborador}, & \text{caso contrário} \end{cases}$$

> **Objetivo da Regra:** Evita distorções onde turmas muito pequenas com 1 ou 2 colaboradores hiper-produtivos gerem prêmios desproporcionais ao fiscal, ao mesmo tempo em que premia integralmente turmas padrão ($\ge 20$ trabalhadores).

---

### 3.5. Segregação de Fechamento de Rescisão

Quando uma tabela de rescisão é carregada:
1. Os colaboradores cuja **Data de Saída** pertença ao mês apurado são automaticamente segregados do fluxo normal de produção ativa.
2. Seus lançamentos de campo e extratos recebem o carimbo visual de destaque:  
   `FECHAMENTO DE RESCISÃO — DATA DE SAÍDA: DD/MM/YYYY`.
3. Na Síntese de Pagamento, seus valores são direcionados para o relatório exclusivo de **Rescisão**, contendo a coluna obrigatória de *Data de Saída* para conferência rescisória pelo DP/RH.

---

### 3.6. Regra de Retroativos e Férias

A inclusão de retroativos atende a colaboradores que tenham recebido ajustes de meses anteriores ou bonificações de férias:

```
                  ┌────────────────────────────────────────┐
                  │ Planilha de Retroativos / Férias       │
                  │ (COLABORADOR, VALOR, MES_PAGAMENTO)    │
                  └───────────────────┬────────────────────┘
                                      │
              ┌───────────────────────┴───────────────────────┐
              ▼                                               ▼
┌───────────────────────────────┐               ┌───────────────────────────────┐
│     SÍNTESE DE PAGAMENTO      │               │  EXTRATO INDIVIDUAL DE CAMPO  │
│       (Folha / RH / CSV)      │               │    (Assinatura Trabalhador)   │
│                               │               │                               │
│  Valor = Produção + Retroativo│               │  Apenas lançamentos diários   │
│  (Inclui colaboradores sem    │               │  e tarefas de campo.          │
│   produção diária no mês)     │               │  TOTALMENTE ISOLADO.          │
│          [ APLICADO ]         │               │         [ NÃO ENTRA ]         │
└───────────────────────────────┘               └───────────────────────────────┘
```

1. **Competência / Mês de Pagamento**:
   - Normalizado via `parseMesPagamento` para `YYYY-MM`.
   - Compatível com: `2026-06`, `06/2026`, `Jun/2026`, `Junho/2026`, datas completas e seriais Excel.
2. **Síntese de Pagamento**:
   - O valor retroativo é **somado diretamente** ao valor da produção do colaborador no mês de pagamento.
   - Colaboradores sem lançamentos de produção no mês (ex: de férias o período inteiro) são injetados automaticamente na Síntese com a sua respectiva linha de retroativo.
3. **Isolamento no Extrato Individual**:
   - O Extrato Individual do Trabalhador permanece **estritamente operacional**, detalhando apenas as tarefas, medições, cotas e excedentes de campo. O valor de retroativo **nunca** é exibido no extrato diário.

---

### 3.7. Modo de Edição e Sobrescrita Manual (Overrides)

A Síntese de Pagamento permite ajustes finos diretamente na tela antes da exportação definitiva:
- **Edição em Linha**: Habilitando o botão `Modo edição`, o gestor pode alterar manualmente qualquer valor final de prêmio.
- **Restauração Rápida**: Cada linha alterada exibe o símbolo de lápis (`✎`), permitindo reverter para o valor original calculado com um clique.
- **Totalizadores em Tempo Real**: A soma geral da página e a exportação CSV atualizam-se instantaneamente conforme as edições manuais.

---

## 4. Relatórios e Documentos Gerados

### 4.1. Extrato de Produção Individual
- **Finalidade:** Documento de prestação de contas entregue ao trabalhador para assinatura.
- **Formato:** Impressão em 2 vias por página (1ª Via Empregador / 2ª Via Colaborador).
- **Conteúdo:** 
  - **Cabeçalho Cadastral Oficial:** Colaborador, Matrícula da lista e CEI da operação.
  - **Carimbo de Rescisão:** Destacado em vermelho caso o colaborador tenha data de saída no mês apurado.
  - **Tabela Diária Detalhada:** Data, Fazenda, Tarefa, Unidade, Produção, Cota Dia, Excedente, Valor Unitário e Prêmio.
  - **Resumo por Tarefa:** Total consolidado por operação.
  - **Assinatura:** Campo formal de assinatura do trabalhador.
- **Emissão por Polo Obrigatório:** Para garantir segurança de memória, performance instantânea e organização de entrega no campo, a emissão de extratos exige a seleção de um **POLO** no filtro global.
- **Nomenclatura Automática do PDF:** O título do documento e sugestão de salvamento é gerado dinamicamente no padrão oficial: `Extratos [POLO] [MÊS]` (ex: `Extratos POLO 1 (CDP) SETEMBRO.pdf`).
- **Geração Binária de Alta Performance (Arquitetura Híbrida: Python FPDF2 + Fallback jsPDF):**
  - **Motor Principal Python (FastAPI + FPDF2):**
    - Processa os dados recebidos do front-end com instâncias descartáveis por colaborador ($O(1)$ de memória RAM).
    - Suporta download direto de **Pacote ZIP** com extratos individuais por trabalhador (`extrato_matricula_nome.pdf`) ou **PDF Único Consolidado**.
    - Implementa auto-shrink dinâmico de fonte: se o nome de uma fazenda ou tarefa for extenso, o tamanho da fonte é reduzido milimetricamente para travar a folha dentro dos limites da página.
    - Caching de logo otimizada a 150 DPI em memória.
  - **Fallback Automático:** Caso o servidor Python não esteja ativo, o sistema aciona de forma 100% transparente o gerador client-side nativo `src/pdfGenerator.js`.
  - **Aplicativo Desktop Autônomo (PyInstaller):**
    - Script `build_desktop.bat` compila a interface React e empacota tudo junto ao Python em um executável autônomo: `dist_desktop\MotorCotaDiaria\MotorCotaDiaria.exe`.
    - Permite distribuição sem necessidade de instalar Node.js, Python ou qualquer dependência na máquina final.



### 4.2. Relatório de Liderança (Fiscais)
- **Finalidade:** Apuração do prêmio dos encarregados e auditoria do rendimento de cada equipe.
- **Conteúdo:** Nome do fiscal, polo, total de colaboradores, prêmio acumulado da equipe, média por colaborador, teto aplicado (se houver) e valor final a pagar.

### 4.3. Síntese de Prêmio de Produção
- **Finalidade:** Relatório oficial de fechamento consolidado para aprovação da diretoria e envio ao RH.
- **Modos de Visualização:**
  1. *Colaboradores Ativos* (Produção + Retroativos)
  2. *Liderança / Fiscais* (Prêmio de Turma)
  3. *Fechamento de Rescisão* (Com coluna de Data de Saída)
- **Recursos:** Cabeçalho corporativo customizável (logo em Base64, empresa, polo, PCP, responsável e cargo).

---

## 5. Exportações CSV

O motor disponibiliza três layouts de exportação CSV estruturados para integração contábil e folha:

```
┌───────────────────────────┬─────────────────────────────────────────────────────────────┐
│ Tipo de Exportação        │ Colunas Geradas                                             │
├───────────────────────────┼─────────────────────────────────────────────────────────────┤
│ 1. Exportar Detalhe       │ DATA, MATRICULA, COLABORADOR, TAREFA, UNIDADE, PRODUCAO,    │
│    (Base Analítica)       │ COTA_DIA, EXCEDENTE, VALOR_CACHO, PREMIO, BATEU_COTA,       │
│                           │ MUNICIPIO, POLO, FAZENDA, QUADRA, FISCAL                    │
├───────────────────────────┼─────────────────────────────────────────────────────────────┤
│ 2. Exportar Resumo        │ MATRICULA, COLABORADOR, POLO, DIAS_TRABALHADOS,             │
│    (Consolidado Campo)    │ PRODUCAO_TOTAL, EXCEDENTE_TOTAL, PREMIO_TOTAL               │
├───────────────────────────┼─────────────────────────────────────────────────────────────┤
│ 3. Exportar CSV (pro RH)  │ MATRICULA, COLABORADOR, POLO, DATA_SAIDA,                   │
│    (Fechamento / Folha)   │ VALOR_BASE, VALOR_RETROATIVO, VALOR_TOTAL, STATUS           │
└───────────────────────────┴─────────────────────────────────────────────────────────────┘
```

---

## 6. Diagrama de Fluxo do Pipeline de Dados

```mermaid
sequenceDiagram
    autonumber
    actor Gestor as Gestor / PCP
    participant UI as Interface React
    participant Parser as PapaParse / SheetJS
    participant Engine as Motor de Cálculo
    participant Cache as LocalStorage
    actor RH as RH / Folha de Pagamento

    Gestor->>UI: Upload de Produção (CSV/XLSX) e Regras
    UI->>Parser: Conversão de arquivos em JSON
    UI->>Cache: Salva configurações e tabelas auxiliares
    Parser->>Engine: Envia linhas brutas + De-Paras
    Engine->>Engine: 1. Normalização de nomes e datas
    Engine->>Engine: 2. Filtro de tarefas válidas
    Engine->>Engine: 3. De-para de usuários de fiscais
    Engine->>Engine: 4. Consolidação diária por colaborador/tarefa
    Engine->>Engine: 5. Resolução de cotas (específica/fallback)
    Engine->>Engine: 6. Cálculo de excedente e prêmio
    Engine->>Engine: 7. Cruzamento com rescisão e retroativos
    Engine->>Engine: 8. Apuração de premiação de liderança
    Engine->>UI: Retorna Computed State, KPIs e Séries
    UI->>Gestor: Exibe Dashboards, Extratos e Síntese
    Gestor->>UI: (Opcional) Ajustes manuais na Síntese
    Gestor->>UI: Clique em Imprimir / Exportar
    UI->>RH: Gera CSV de Folha e PDFs impressos assinados
```

---

## 7. Estrutura de Arquivos do Projeto

```
motor-cota-diaria/
├── build_desktop.bat            # Script 1-click para compilação completa (React + PyInstaller .exe)
├── package.json                 # Definição de dependências e scripts Vite
├── vite.config.js               # Configuração do Vite e plugin PWA
├── index.html                   # Entry point HTML com fontes e tags PWA
├── DOCUMENTACAO.md              # Documentação completa de regras e arquitetura
├── src/
│   ├── main.jsx                 # Bootstrap React 18
│   ├── pdfGenerator.js          # Módulo isolado de geração vetorial JS (fallback)
│   └── MotorCotaDiaria.jsx      # Componente visual principal (UI, Gráficos, Mapeamentos)
├── backend/                     # Backend Industrial de Alta Performance em Python
│   ├── app.py                   # Servidor FastAPI com endpoints e montagem de estáticos
│   ├── models.py                # Modelos de dados e validações Pydantic
│   ├── main_desktop.py          # Entrypoint desktop PyInstaller com auto-abertura de navegador
│   └── generators/
│       ├── pdf_extrato.py       # Classe ExtratoIndividualPDF (FPDF2 + Auto-shrink de fonte)
│       └── zip_builder.py       # Classe ExtratosZipBuilder (Streaming de ZIP em memória RAM O(1))
├── dist/                        # Build estático otimizado do React (gerado pelo Vite)
├── dist_desktop/                # Aplicativo Windows autônomo gerado pelo PyInstaller
│   └── MotorCotaDiaria/
│       └── MotorCotaDiaria.exe  # Executável autônomo final (zero dependências)
└── public/                      # Favicons, manifest.json e assets estáticos
```

---

## 8. Guia de Execução e Compilação Desktop

### Como rodar em Desenvolvimento:
1. **Frontend (Vite):**
   ```bash
   npm run dev -- --port 5173
   ```
2. **Backend Python (FastAPI):**
   ```bash
   backend\.venv\Scripts\uvicorn backend.app:app --host 127.0.0.1 --port 8000
   ```
   *O front-end conecta-se automaticamente ao backend em `http://localhost:8000` ou utiliza o gerador nativo em caso de ausência do servidor.*

### Como gerar e rodar o Aplicativo Desktop `.exe`:
1. Dê dois cliques no arquivo **`build_desktop.bat`** na raiz do projeto.
2. O script compilará a interface React e empacotará o interpretador Python, o FastAPI e os estáticos dentro de:
   `dist_desktop\MotorCotaDiaria\MotorCotaDiaria.exe`
3. Para usar em qualquer máquina com Windows (mesmo sem Node e sem Python):
   - Basta copiar a pasta `dist_desktop\MotorCotaDiaria` e dar dois cliques em `MotorCotaDiaria.exe`.

---

## 9. Resumo das Regras de Negócio Críticas (Cheat Sheet)

1. **Apuração Diária:** Cada dia trabalhado tem sua própria cota; excedentes de um dia superavitário não são anulados por dias abaixo da meta.
2. **Cota Zero / Sem Regra:** Tarefas sem regras de cota cadastradas pagam R$ 0,00 de prêmio e são sinalizadas para conferência.
3. **Múltiplos Lançamentos no Dia:** Múltiplas pesagens do mesmo colaborador na mesma tarefa/dia são somadas antes da aplicação da cota.
4. **Liderança:** Recebe a média de prêmio da equipe, sujeita ao teto de R$ 500,00 caso a turma tenha menos de 20 trabalhadores.
5. **Retroativos:** Entram na Síntese de Pagamento do mês de competência e no CSV do RH, mas **nunca** no Extrato Individual de produção.
6. **Demissões:** Trabalhadores desligados no mês são automaticamente transferidos para a Síntese de Rescisão com indicação da data de saída.
7. **Polo Obrigatório:** A emissão de extratos exige seleção de um Polo específico para garantir organização operacional e rapidez no campo.

