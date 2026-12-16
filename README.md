<div align="center">

# 📈 MSCInvest — Aplicação de Investimentos

**Planilha pessoal para projetar patrimônio, estimar dividendos e montar uma carteira recomendada de acordo com o seu perfil de investidor.**

</div>

---

## 📑 Sumário

- [Sobre o projeto](#-sobre-o-projeto)
- [Perguntas de negócio respondidas](#-perguntas-de-negócio-respondidas)
- [O que a aplicação faz](#-o-que-a-aplicação-faz)
- [Como usar](#-como-usar)
- [Como funciona por dentro](#-como-funciona-por-dentro)
- [Carteiras recomendadas por perfil](#-carteiras-recomendadas-por-perfil)
- [Diferenciais em relação à ferramenta base](#-diferenciais-em-relação-à-ferramenta-base)
- [Identidade visual](#-identidade-visual)
- [Premissas e limitações](#-premissas-e-limitações)
- [Contato](#-contato)

---

## 💡 Sobre o projeto

A **MSCInvest** é uma aplicação de investimentos pessoal feita em Excel. Com poucos dados (salário, quanto aportar, por quantos anos e qual a taxa de rendimento) ela projeta o **patrimônio acumulado**, estima a **renda passiva mensal** e ainda sugere **como dividir o dinheiro entre os tipos de ativo**, conforme o seu perfil de risco.

A ideia é simples: tirar o investidor do "achismo" e mostrar, em uma única tela, quanto ele pode construir e onde aplicar.

---

## 🎯 Perguntas de negócio respondidas

| # | Pergunta | Onde responde | Como calcula |
|---|----------|---------------|--------------|
| 1 | **Quanto investir por mês?** | Campo *Quanto investir por mês?* (`aporte`) e sugestão em *Configurações* | Entrada do usuário + sugestão de **20% do salário** |
| 2 | **Por quantos anos?** | Campo *Por quantos anos?* (`qtde_anos`) | Entrada do usuário |
| 3 | **Qual a taxa de rendimento mensal?** | Campo *Taxa de rendimento mensal* (`taxa_mensal`) | Entrada do usuário |
| 4 | **Quanto de patrimônio vai acumular?** | *Patrimônio acumulado* (`patrimonio_acumulado`) | Função **VF** (valor futuro) |
| 5 | **Quanto vai receber de dividendos por mês?** | *Dividendos Mensais* | Patrimônio acumulado × taxa de rendimento |

Além delas, a aplicação responde uma sexta pergunta: **"onde eu coloco esse dinheiro?"**, com a carteira recomendada por perfil de investidor.

---

## ⚙️ O que a aplicação faz

### 1. Configurações
- Recebe o **salário** e o **rendimento da carteira**.
- **Sugere investir 20% do salário por mês**, referência comum em finanças pessoais.

### 2. Investimento mensal
- Recebe **quanto investir por mês**, **por quantos anos** e a **taxa de rendimento mensal**.
- Calcula automaticamente o **patrimônio acumulado** e os **dividendos mensais** que ele geraria.

### 3. Cenários
Projeção pronta para **2, 10, 20 e 30 anos**, usando o aporte e a taxa informados, com o patrimônio e o dividendo de cada horizonte.

### 4. Carteira recomendada por perfil
Escolha o perfil na lista suspensa (**Conservador**, **Moderado** ou **Agressivo**) e a planilha mostra, com **percentual e valor em reais** para o seu aporte mensal:

| Carteira | Divisão sugerida |
|----------|------------------|
| 🧩 **Carteira geral** | Renda Fixa · Ações · FII's · Criptomoedas · Exterior |
| 🏢 **FII's** | Papel · Tijolo · Híbridos · FOF's · Desenvolvimento · Hotelarias |
| 🏦 **Renda Fixa** | Pós-fixado · Pré-fixado · IPCA+ · Tesouro Renda+ Aposentadoria Extra |
| 📊 **Ações** | Setores: Financeiro · Elétrico · Saneamento · Telecomunicação · Commodities · Varejo |
| ₿ **Criptomoedas** | Bitcoin · Ethereum · Altcoins · Stablecoins |
| 🌎 **Exterior** | ETF's de Renda Fixa · ETF's de Ações · ETF's de Reits |

Cada tabela vem acompanhada de um **gráfico de pizza** ao lado.

### 5. Planilha auxiliar
Guarda as **matrizes de percentuais** por perfil, que são a base da lógica das carteiras. Elas podem ser editadas para ajustar a estratégia.

---

## 🚀 Como usar

1. **Configurações:** informe o **salário** e o **rendimento da carteira**. A planilha sugere 20% do salário como aporte mensal.
2. **Investimento mensal:** informe **quanto quer investir por mês**, **por quantos anos** e a **taxa de rendimento mensal**. O patrimônio acumulado e os dividendos mensais aparecem automaticamente.
3. **Cenários:** veja as projeções para 2, 10, 20 e 30 anos com os valores informados.
4. **Perfil de investidor:** escolha **Conservador**, **Moderado** ou **Agressivo** e veja as recomendações de alocação por tipo de ativo, segmento e setor.
5. **Planilha auxiliar:** se quiser, ajuste os percentuais de cada perfil conforme a sua necessidade.

> ℹ️ **Células em cinza são calculadas e não podem ser alteradas.** Preencha apenas as células brancas.

### Exemplo (valores iniciais da planilha)

| Entrada | Valor |
|---------|------:|
| Salário | R$ 5.000,00 |
| Sugestão de aporte (20%) | R$ 1.000,00 |
| Aporte mensal | R$ 1.000,00 |
| Prazo | 6 anos |
| Taxa mensal | 1,079% |

| Resultado | Valor |
|-----------|------:|
| **Patrimônio acumulado** | **R$ 108.030,20** |
| **Dividendos mensais** | **R$ 1.165,65** |

**Cenários** (aporte de R$ 1.000/mês, taxa de 1,079% a.m.):

| Horizonte | Patrimônio | Dividendo mensal (rendimento da carteira de 1%) |
|----------:|-----------:|------------------------------------------------:|
| 2 anos  | R$ 27.227,63 | R$ 272,28 |
| 10 anos | R$ 243.284,21 | R$ 2.432,84 |
| 20 anos | R$ 1.125.198,40 | R$ 11.251,98 |
| 30 anos | R$ 4.322.169,66 | R$ 43.221,70 |

---

## 🔧 Como funciona por dentro

### Fórmulas principais

**1. Patrimônio acumulado: função `VF`** (`FV` no Excel em inglês)

```excel
=VF(taxa_mensal; qtde_anos*12; aporte) * -1
```

Calcula o valor futuro de aportes mensais iguais. Os anos são convertidos em meses (`qtde_anos*12`) e o resultado é multiplicado por `-1` porque a função devolve o valor com sinal negativo.

Em termos matemáticos:

$$VF = aporte \times \frac{(1 + taxa)^{n} - 1}{taxa}$$

**2. Dividendos mensais**

```excel
=patrimonio_acumulado * taxa_mensal
```

**3. Sugestão de investimento mensal**

```excel
=salario * 20%
```

**4. Carteira recomendada: função `PROCX`** (`XLOOKUP` em inglês)

Cada percentual é buscado na planilha **Auxiliar** por uma **chave composta** (`Perfil - Tipo de ativo`):

```excel
=PROCX($C$29 & " - " & B34; Auxiliar!C24:C38; Auxiliar!F24:F38; "Não encontrado"; 0)
```

| Argumento | O que faz |
|-----------|-----------|
| `$C$29 & " - " & B34` | Monta a chave, por exemplo `Conservador - Renda Fixa` |
| `Auxiliar!C24:C38` | Coluna **CHAVE** da matriz |
| `Auxiliar!F24:F38` | Coluna **%** com o percentual do perfil |
| `"Não encontrado"` | Mensagem caso a chave não exista |
| `0` | Correspondência exata |

O valor em reais de cada linha é o percentual multiplicado pelo valor da categoria de cima. Por exemplo, o valor de cada tipo de FII é `% × valor total destinado a FII's`.

### Intervalos nomeados

Para deixar as fórmulas legíveis, as células-chave têm nomes:

| Nome | Célula | Descrição |
|------|:------:|-----------|
| `salario` | `Principal!D12` | Salário mensal |
| `rendimento_carteira` | `Principal!D13` | Rendimento da carteira (usado nos cenários) |
| `sugestao_investimento` | `Principal!D14` | 20% do salário |
| `aporte` | `Principal!D17` | Quanto investir por mês |
| `qtde_anos` / `tempo_investimento` | `Principal!D18` | Prazo em anos |
| `taxa_mensal` / `taxa_rendimento_mensal` | `Principal!D19` | Taxa de rendimento mensal |
| `patrimonio_acumulado` | `Principal!D20` | Resultado do `VF` |

### Estrutura do arquivo

```
Aplicação_investimentos.xlsx
├── Principal   → painel de boas-vindas, configurações, projeção, cenários,
│                 perfil de investidor, tabelas de carteira e gráficos de pizza
└── Auxiliar    → lista de perfis (validação de dados) e matrizes de percentuais
                  usadas pelo PROCX
```

### Validações e proteção

- Os campos de entrada têm **validação de dados** e exibem *"Favor insira um número válido"* quando o valor está fora do esperado.
- O **perfil de investidor** é escolhido por **lista suspensa** (Conservador, Moderado, Agressivo).
- As planilhas são **protegidas**, e as células calculadas ficam em **cinza e bloqueadas**.

---

## 🧭 Carteiras recomendadas por perfil

> Estes percentuais estão na planilha **Auxiliar** e podem ser alterados. Para cada perfil, cada matriz soma **100%**.

### Carteira geral

| Tipo de investimento | Conservador | Moderado | Agressivo |
|----------------------|:-----------:|:--------:|:---------:|
| Renda Fixa   | 60% | 30% | 20% |
| Ações        | 0%  | 27% | 30% |
| FII's        | 20% | 20% | 25% |
| Criptomoedas | 0%  | 3%  | 5%  |
| Exterior     | 20% | 20% | 20% |

### FII's

| Tipo de FII | Conservador | Moderado | Agressivo |
|-------------|:-----------:|:--------:|:---------:|
| Papel           | 30% | 32% | 50% |
| Tijolo          | 50% | 35% | 10% |
| Híbridos        | 10% | 8%  | 5%  |
| FOF's           | 10% | 5%  | 5%  |
| Desenvolvimento | 0%  | 10% | 20% |
| Hotelarias      | 0%  | 10% | 10% |

### Renda Fixa

| Tipo | Conservador | Moderado | Agressivo |
|------|:-----------:|:--------:|:---------:|
| Pós-fixado (Tesouro Direto, CDB etc.) | 75% | 45% | 25% |
| Pré-fixado (Tesouro Direto, CDB etc.) | 15% | 30% | 35% |
| IPCA+                                 | 5%  | 15% | 25% |
| Tesouro Renda+ Aposentadoria Extra    | 5%  | 10% | 15% |

### Ações por setor

| Setor | Conservador | Moderado | Agressivo |
|-------|:-----------:|:--------:|:---------:|
| Financeiro      | 0% | 30% | 25% |
| Elétrico        | 0% | 25% | 25% |
| Saneamento      | 0% | 15% | 15% |
| Telecomunicação | 0% | 10% | 15% |
| Commodities     | 0% | 15% | 12% |
| Varejo          | 0% | 5%  | 8%  |

### Criptomoedas

| Criptomoeda | Conservador | Moderado | Agressivo |
|-------------|:-----------:|:--------:|:---------:|
| Bitcoin (BTC)                 | 0% | 70% | 50% |
| Ethereum (ETH)                | 0% | 20% | 25% |
| Altcoins (Solana, Chainlink)  | 0% | 0%  | 15% |
| Stablecoins (USDC, USDT)      | 0% | 10% | 10% |

### Exterior

| Tipo | Conservador | Moderado | Agressivo |
|------|:-----------:|:--------:|:---------:|
| ETF's de Renda Fixa | 80% | 45% | 10% |
| ETF's de Ações      | 15% | 40% | 70% |
| ETF's de Reits      | 5%  | 15% | 20% |

> No perfil **Conservador**, Ações e Criptomoedas têm 0% na carteira geral. Por isso as tabelas de setores e de criptomoedas ficam zeradas para esse perfil.

---

## ✨ Diferenciais em relação à ferramenta base

A ferramenta base do desafio fazia a projeção de patrimônio e dividendos. Esta versão **acrescenta a recomendação de carteira por perfil**:

- ✅ Percentual de cada tipo de investimento (**Ações, FII's, Renda Fixa, Exterior e Criptomoedas**)
- ✅ Sugestão de carteira de **Renda Fixa**
- ✅ Sugestão de carteira de **Ações** (por setor)
- ✅ Sugestão de carteira de **Criptomoedas**
- ✅ Sugestão de carteira de **Exterior**
- ✅ Sugestão de carteira de **FII's** (por tipo)
- ✅ **Gráfico de pizza** ao lado de cada tabela
- ✅ **Planilha auxiliar** com as matrizes de percentuais editáveis por perfil
- ✅ **Intervalos nomeados** para fórmulas mais legíveis
- ✅ **Painel de boas-vindas** com as instruções de uso dentro da própria planilha

---

## 🎨 Identidade visual

| Elemento | Detalhe |
|----------|---------|
| **Paleta** | `#4472C4` (azul) e `#F59846` (laranja) |
| **Logo** | Criada pelo autor: dois ícones agrupados que formam um só |
| **Tipografia** | Fonte personalizada |
| **Painel de apresentação** | Caixa de texto no espaço em branco com as instruções de uso |
| **Padrão de células** | Branco para entrada, cinza para valores calculados e bloqueados |

---

## ⚠️ Premissas e limitações

- **Requer Excel 2021 ou Microsoft 365**, por causa do `PROCX` (`XLOOKUP`). Versões anteriores não calculam as carteiras.
- Os aportes são considerados **no fim de cada mês** (padrão da função `VF`).
- A projeção usa **taxa constante**. Não considera inflação, impostos, taxas de corretagem nem variação de mercado.
- Os dividendos mensais são uma **estimativa** (patrimônio × taxa) e não uma garantia de renda.
- Os dividendos da seção **Investimento mensal** usam a *taxa de rendimento mensal*. Os da seção **Cenários** usam o *rendimento da carteira* (campo de Configurações). Mantenha os dois campos coerentes se quiser resultados comparáveis.
- As carteiras recomendadas são **sugestões educacionais**, baseadas na lógica da planilha Auxiliar. Não constituem recomendação de investimento.

---

## 📬 Contato

Gostou da ferramenta? **Deixe uma ⭐ no repositório!**

Quer trocar uma ideia ou fazer networking?

📧 **mateus_cadete@outlook.com**

---

<div align="center">
Feito com 💙 e 🧡 por Mateus
</div>
