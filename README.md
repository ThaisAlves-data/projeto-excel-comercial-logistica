# projeto-excel-comercial-logistica
Dashboard executivo e análise comercial e logística no Excel Avançado.
# 📦 Controle Comercial & Logística — Excel Avançado (Microsoft 365)

Projeto prático de Análise de Dados desenvolvido no **Microsoft Excel**, simulando a gestão de pedidos, cruzamento de cadastro de produtos, controle de prazos de entrega (SLA) e monitoramento executivo por meio de dashboard interativo.

---

## 🎯 Problema de Negócio Resolvido
Consolidar bases operacionais de vendas e cadastro de produtos para:
* Identificar automaticamente **pedidos entregues com atraso** e ranqueá-los por impacto financeiro.
* Tratar códigos de produtos inválidos (`P99`) sem quebrar os indicadores gerenciais.
* Permitir análise interativa de faturamento por **vendedor** e **região**.

---

## 🛠️ Ferramentas e Funções Aplicadas

* **Organização e Integridade:** Formatação como Tabela oficial, Congelar Painéis e **Validação de Dados** (listas suspensas para evitar erros de entrada).
* **Cruzamento e Tratamento de Erros:** `PROCV`, `PROCX`, `ÍNDICE` + `CORRESP` combinados com `SEERRO`.
* **Cálculos Condicionais e Estatísticos:** `SOMASES`, `CONT.SES`, `MÉDIASES`, `SOMARPRODUTO`, `MÁXIMO`, `MÍNIMO` e `ARRED`.
* **Lógica e Datas:** Cálculo de dias corridos de entrega, `SE` aninhado e `E` para classificação de prioridade e status logístico (*No Prazo* vs. *Atrasado*).
* **Matrizes Dinâmicas (Excel 365):** `FILTRO`, `ÚNICO` e `CLASSIFICAR` para geração automática de listas únicas e ranking decrescente de atrasos.
* **Visualização Interativa:** Tabela Dinâmica, Gráfico de Colunas e **Segmentação de Dados (Slicers)**.

---

## 🧮 Principais Fórmulas Aplicadas

* **Ranking Automático de Atrasos (Matriz Dinâmica):**
  `=CLASSIFICAR(FILTRO(Vendas!A5:N12; Vendas!N5:N12="Atrasado"); 12; -1)`
* **Cruzamento e Tratamento de Erros:**
  `=SEERRO(PROCV(E5; Cadastro!$A$2:$E$6; 2; 0); "Código Inválido")`
* **Busca Moderna (`PROCX`):**
  `=PROCX(104; Vendas!A5:A12; Vendas!C5:C12; "Não achou")`
* **Indicadores Condicionais por Vendedor:**
  `=SOMASES(Vendas!$L$5:$L$12; Vendas!$C$5:$C$12; B5)`

---

## 🖼️ Visão Geral do Projeto

### 1. Dashboard Executivo e Monitoramento de Atrasos
*(Arraste e so<img width="1283" height="337" alt="Captura de tela 2026-12-24 142657" src="https://github.com/user-attachments/assets/0b98a756-7af0-490f-ab1c-1460eb99671c" />
lte aqui o print da aba Dashboard)*

### 2. Laboratório de Funções Avançadas e Matrizes Dinâmicas
*(Arraste e sol<img width="1225" height="90" alt="Captura de tela 2026-12-24 142754" src="https://github.com/user-attachments/assets/95347204-2247-4653-b106-4955d1717c06" />
te aqui o print da aba Complemento Avançado)*

---

## 📂 Estrutura do Arquivo (`.xlsx`)
1. **`Cadastro`**: Base mestre de produtos, categorias, preços unitários e prazos padrão de entrega.
2. **`Vendas`**: Base transacional com cálculos automáticos de tempo de entrega, faturamento e status logístico.
3. **`Dashboard`**: Painel executivo com indicadores por vendedor, gráfico dinâmico por região, filtros interativos e ranking automático de pedidos atrasados.
4. **`Complemento Avançado`**: Demonstração técnica de funções modernas e matriciais aplicadas à base.
