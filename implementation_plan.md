# Plano de Implementação: Configuração de Retroativos / Férias

Adicionar suporte a uma nova configuração opcional no **Motor de Cota Diária** para leitura de planilha de **Retroativos / Férias** (via arquivo CSV/XLSX ou link publicado do Google Sheets).

O valor retroativo de cada colaborador referente ao mês de pagamento configurado será somado diretamente na **Síntese de Prêmio de Produção** daquele mês (e na exportação CSV para o RH), **sem aparecer no extrato individual de produção** (que se mantém estritamente focado nos lançamentos diários de campo e tarefas).

---

## 1. Requisitos e Regras de Negócio

1. **Leitura e Importação**:
   - Suporte a upload manual (.csv, .xlsx, .xls) e link publicado do Google Sheets (CSV).
   - Armazenamento em cache local no navegador (`localStorage`), com opção de atualização direta do Sheets e botão "esquecer".
   - Detecção e mapeamento automático de colunas (`guessMapping`) com painel de ajuste manual.
   - Colunas esperadas:
     - **Colaborador**: `COLABORADOR`, `NOME`, `NOME COLABORADOR`, `FUNCIONARIO`, `NOME COMPLETO`
     - **Valor Retroativo**: `VALOR RETROATIVO`, `VALOR`, `RETROATIVO`, `VALOR FERIAS`, `FERIAS`, `PREMIO RETROATIVO`
     - **Mês de Pagamento**: `MES DE PAGAMENTO`, `MES PAGAMENTO`, `MES DE REFERENCIA`, `MES REFERENCIA`, `MES`, `DATA DE PAGAMENTO`, `COMPETENCIA`, `REFERENCIA`

2. **Formato Flexível de Mês de Pagamento**:
   - Reconhecimento automático de formatos como: `YYYY-MM` (ex: `2026-06`), `MM/YYYY` (ex: `06/2026`), datas completas (`01/06/2026`, `2026-06-01`), datas seriais do Excel e nomes de meses (`Jun/2026`, `Junho/2026`).

3. **Aplicação na Síntese (`sinteseLinhas`)**:
   - Quando o filtro de mês estiver ativo (ex: `2026-06`), os valores retroativos cuja competência/pagamento seja `2026-06` são somados ao valor original do colaborador na **Síntese de Colaboradores** (e rescisão, caso aplicável).
   - Se o colaborador não teve lançamentos de produção naquele mês (por exemplo, esteve de férias o mês inteiro), ele será incluído na Síntese com a linha do retroativo.
   - O totalizador da Síntese e o arquivo CSV exportado para o RH refletirão a soma total exata (produção + retroativo).
   - O modo de edição manual de valores da Síntese e o botão de restauração funcionarão normalmente.

4. **Isolamento do Extrato Individual (`ExtratoIndividual`)**:
   - O extrato individual permanece restrito às medições físicas e diárias de campo (tarefas, cotas, excedentes). O valor retroativo **não** entra nas tabelas de produção diária nem no extrato de jeito nenhum.

---

## 2. Mudanças Propostas

### `src/MotorCotaDiaria.jsx`

#### [MODIFY] [MotorCotaDiaria.jsx](file:///c:/Users/ROJERRY/Documents/motor-cota-diaria/motor-cota-diaria/src/MotorCotaDiaria.jsx)
1. **Definições de Constantes e Aliases**:
   - Adicionar `RETROATIVO_ALIASES` e `RETROATIVO_REQUIRED = ["COLABORADOR", "VALOR_RETROATIVO", "MES_PAGAMENTO"]`.
   - Adicionar helper `parseMesPagamento(raw)` para normalizar qualquer formato de mês/data em chave `YYYY-MM`.

2. **Estados e Cache**:
   - Estados: `retroativoRaw`, `mapRetroativo`, `showMapRetroativo`, `urlRetroativo`.
   - Adicionar `"retroativo"` na lista `CACHEAVEIS` e no objeto `CONFIG_KIND`.
   - Incluir `retroativo` no carregamento e persistência de cache no `localStorage`.

3. **Agregação e Cruzamento**:
   - Criar `retroativoMap` (`mesPagamento -> Map(colaborador -> valorTotal)`).
   - Criar `retroativoMesAtual` baseado no filtro `fMes`.
   - Atualizar a geração de `sinteseLinhas` para somar `retroativo` ao valor base e incluir colaboradores que tenham apenas retroativo no mês.

4. **Interface (UI)**:
   - Adicionar o 4º card na seção de **Configurações Opcionais**: "Retroativos / Férias", com dropzone, campo de URL do Google Sheets e painel de mapeamento de colunas.
   - Atualizar o título do acordeão de configurações opcionais.
   - Na tabela da Síntese, permitir visualização clara de que o valor inclui o retroativo (com indicador sutil na visualização em tela, mantendo a impressão em papel/PDF 100% limpa e profissional).

---

## 3. Plano de Verificação

### Testes Manuais e de Interface:
1. **Upload de Planilha / URL**:
   - Testar o upload de uma planilha de retroativo (ou entrada via URL do Sheets).
   - Verificar se o mapeamento automático identifica as colunas `COLABORADOR`, `VALOR RETROATIVO` e `MES DE PAGAMENTO`.
2. **Conferência da Síntese**:
   - Selecionar um mês (ex: Junho/2026) e verificar se o colaborador recebe o acréscimo do valor retroativo na Síntese.
   - Verificar se o total da Síntese e o botão "Exportar CSV (pro RH)" incluem o retroativo.
   - Testar colaborador que só tem retroativo (sem produção no mês) e conferir se ele aparece na Síntese.
3. **Conferência do Extrato Individual**:
   - Abrir a aba "Extrato individual" e verificar que o extrato exibe apenas os dias e tarefas de produção, sem qualquer menção ao retroativo.
4. **Persistência de Cache**:
   - Recarregar a página e confirmar que os dados e a URL do Sheets de retroativo continuam lembrados no cache.
