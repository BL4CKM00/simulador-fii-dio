# 💰 Simulador de Renda Passiva — Fundos Imobiliários (FIIs)

> Desafio prático do bootcamp DIO: construção de uma ferramenta de simulação de investimentos em Fundos Imobiliários utilizando Excel.

---

## 📋 Descrição do Projeto

Este projeto consiste em uma planilha Excel interativa que permite ao investidor simular o crescimento do patrimônio e a geração de renda passiva mensal através de Fundos Imobiliários (FIIs). A ferramenta automatiza cálculos financeiros complexos e oferece uma visão clara do potencial de retorno ao longo do tempo.

A planilha foi desenvolvida do zero com características próprias, incluindo recursos adicionais em relação ao modelo base, como:

- Cálculo de **rendimento real descontando a inflação (IPCA)**
- Seção de **Meta de Renda Passiva**, que calcula quanto é necessário investir para atingir uma renda mensal desejada
- **Alocação dinâmica por perfil de investidor** via fórmula `PROCV`
- **Comparativo lado a lado** entre os três perfis de investimento
- Categorias de FIIs mais detalhadas e alinhadas ao mercado atual

---

## 🎯 Objetivos de Aprendizagem

Ao concluir este desafio, foram aplicados os seguintes conceitos:

- Criação de ferramentas de simulação de investimentos no Excel
- Aplicação de fórmulas financeiras: juros compostos, cálculo de patrimônio acumulado e dividendos mensais
- Uso de `PROCV` para tornar a planilha dinâmica e responsiva à escolha do usuário
- Organização de dados em múltiplas abas com relacionamento entre elas
- Documentação técnica clara e estruturada
- Utilização do GitHub para versionamento e compartilhamento do projeto

---

## 🗂️ Estrutura da Planilha

O arquivo `Simulador_Renda_Passiva_FIIs.xlsx` é composto por **3 abas**:

### 1. `SIMULADOR` — Aba principal
A interface central da ferramenta, dividida em seções:

| Seção | Descrição |
|---|---|
| ⚙️ Configurações do Investidor | Renda mensal, Selic, IPCA e sugestão de aporte |
| 📥 Parâmetros de Simulação | Aporte mensal, prazo, taxa de rendimento e rendimento real |
| 📊 Resultados da Simulação | Patrimônio acumulado, dividendos nominais e reais, rentabilidade total |
| 🎯 Meta de Renda Passiva | Renda passiva desejada, patrimônio necessário e aporte ideal |
| 🗓️ Projeção por Prazo | Projeção do patrimônio em 2, 5, 10, 15, 20 e 30 anos |
| 📋 Perfil e Alocação | Seleção de perfil com distribuição automática entre categorias de FIIs |

### 2. `TABELA_PERFIS` — Base de dados dos perfis
Tabela auxiliar usada pelo `PROCV` da aba principal. Contém as alocações percentuais para cada combinação de perfil e categoria de FII.

### 3. `COMPARATIVO_PERFIS` — Análise comparativa
Tabela que exibe lado a lado os três perfis de investimento (Conservador, Moderado e Arrojado), comparando patrimônio projetado, dividendos e nível de risco.

---

## 🔢 Principais Fórmulas Utilizadas

### Patrimônio Acumulado (Juros Compostos)
Calcula o valor futuro de aportes mensais regulares:
```
=C12 * ((1 + C14)^(C13*12) - 1) / C14
```

### Dividendos Mensais
Rendimento mensal gerado pelo patrimônio acumulado:
```
=Patrimônio_Acumulado * Taxa_Rendimento_Mensal
```

### Rendimento Real (Descontado pelo IPCA)
```
=Taxa_Rendimento_Mensal - (IPCA_Anual / 12)
```

### Patrimônio Necessário para Meta de Renda
```
=Renda_Passiva_Desejada / Taxa_Yield_Mensal
```

### Alocação Dinâmica por Perfil (PROCV)
Busca o percentual correto na `TABELA_PERFIS` de acordo com o perfil selecionado:
```
=PROCV($C$27 & "-" & B29, TABELA_PERFIS!$B$4:$E$21, 4, 0)
```

---

## 👤 Perfis de Investidor

| Perfil | Foco | Risco | Yield Estimado |
|---|---|---|---|
| **Conservador** | Recebíveis (CRI/LCI) e FoFs | Baixo | ~0,72%/mês |
| **Moderado** | Logística, Lajes e Recebíveis | Médio | ~0,89%/mês |
| **Arrojado** | Logística, Lajes e Residencial | Alto | ~1,05%/mês |

---

## 🏢 Categorias de FIIs Utilizadas

| Categoria | Descrição |
|---|---|
| Logística e Galpões | Centros de distribuição e armazéns |
| Lajes Corporativas | Escritórios classe A e B |
| Recebíveis (CRI/LCI) | Títulos de crédito imobiliário |
| Fundos de Fundos (FoFs) | Diversificação via cotas de outros FIIs |
| Residencial | Imóveis residenciais para locação |
| Hotéis e Turismo | Ativos hoteleiros e resorts |

---

## 🎨 Convenções de Cores da Planilha

| Cor | Significado |
|---|---|
| 🔵 **Azul** | Células editáveis pelo usuário (inputs) |
| ⚫ **Preto** | Células calculadas automaticamente (fórmulas) |
| 🟠 **Laranja** | Seção de meta de renda passiva |
| 🟢 **Verde** | Resultados e totais calculados |

---

## 🚀 Como Utilizar

1. Abra o arquivo `Simulador_Renda_Passiva_FIIs.xlsx` no Excel ou LibreOffice Calc
2. Na aba **SIMULADOR**, edite apenas as células em **azul**:
   - Informe sua renda mensal líquida
   - Defina o aporte mensal que pretende fazer
   - Escolha o prazo em anos
   - Informe a taxa de rendimento mensal esperada dos FIIs
   - Defina sua meta de renda passiva mensal
3. Escolha seu **perfil de investidor** (Conservador, Moderado ou Arrojado) na célula indicada
4. Todos os resultados serão calculados automaticamente

---

## 🛠️ Tecnologias

- **Microsoft Excel** / LibreOffice Calc
- Fórmulas: `PROCV`, `SE`, `SEERRO`, `LOG`, `SOMA`, juros compostos
- Python + `openpyxl` (para geração programática do arquivo)

---

## 📚 Referências

- [Documentação DIO — Desafio Excel FIIs](https://www.dio.me)
- [B3 — Fundos de Investimento Imobiliário](https://www.b3.com.br/pt_br/produtos-e-servicos/negociacao/renda-variavel/fundos-de-investimentos/fii/)
- [Clube FII — Portal de informações sobre FIIs](https://www.clubefii.com.br)

---

*Projeto desenvolvido como parte do bootcamp da [DIO](https://www.dio.me) — Digital Innovation One.*
