# Simulador de Investimentos em Fundos Imobiliários (FIIs) — Excel

Ferramenta interativa desenvolvida no Microsoft Excel para simular o acúmulo de patrimônio e a geração de renda passiva mensal (dividendos) com Fundos Imobiliários, combinando juros compostos, projeções de longo prazo e alocação dinâmica por perfil de investidor.

---

## 1. Perguntas de Negócio Respondidas

Na aba **`Simulador`**, o bloco **1. Parâmetros e Perguntas de Negócio (`B5:E12`)** centraliza todas as entradas e respostas principais:

| # | Pergunta de Negócio | Célula / Intervalo Nomeado | Tipo |
| :- | :--- | :--- | :--- |
| **1** | **Quanto investir por mês?** | `E8` (`aporte_mensal`) | Entrada (editável) |
| **2** | **Por quantos anos?** | `E9` (`prazo_anos`) | Entrada (editável) |
| **3** | **Qual a taxa de rendimento mensal?** | `E10` (`taxa_mensal`) | Entrada (editável) |
| **4** | **Quanto de patrimônio vai acumular?** | `E11` (`patrimonio_acumulado`) | Calculada (cinza) |
| **5** | **Quanto vai receber de dividendos por mês?** | `E12` (`dividendos_mensais`) | Calculada (cinza) |

---

## 2. Como `VF` e `PROCV` Entram nos Cálculos

### Cálculo de Patrimônio Acumulado (`VF`)
Para calcular o valor futuro de aportes mensais constantes sob juros compostos, utiliza-se a função `VF`:

```excel
=VF(taxa_mensal; prazo_anos*12; -aporte_mensal; 0; 0)
