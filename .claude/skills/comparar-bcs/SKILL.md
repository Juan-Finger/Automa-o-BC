---
name: comparar-bcs
description: Compara a estrutura dos BCs (Business Control) das unidades CD lado a lado — abas, tabelas, fórmulas-chave da Principal (PESSOAS, CSP - Pessoas, Combustível, MOD Terceiros…), fonte do rateio de mão de obra (% MO UNIDADE / quadro × salário / folha por CC) e histórico de contas da C_DIRETOS. Use para visão MACRO do projeto: antes de replicar uma aba ou fórmula para outras unidades, para descobrir por que uma unidade se comporta diferente, ou para decidir quais contas/lançamentos de custo direto vão para a operação.
---

# Comparar os BCs entre unidades

Os 12 BCs nasceram de cópias, mas cada unidade foi ganhando abas e fórmulas próprias. Antes de mexer em qualquer regra "para todas as unidades", rode a comparação e mostre ao usuário onde cada uma está.

## Entrada

Uma pasta com os BCs do mês (`.xlsx`). Se houver várias cópias por unidade (`_ATUALIZADO_<data>`), use só a mais recente (ex.: glob `*_1656.xlsx`). Descompacte zips num diretório próprio do scratchpad.

## Scripts (rodar com `python3 -I`)

1. **Estrutura e rateio de pessoas** (≈1 min por BC):
   ```bash
   python3 -I .claude/skills/comparar-bcs/scripts/estrutura_bcs.py "<pasta>/*.xlsx" > estrutura.md
   ```
   Gera: matriz aba × unidade; de onde vem o `PESSOAS` da Principal em cada unidade (T_MOP, quadro × salário médio, folha por CC, ROL); driver de cada coluna CSP (C_Diretos por cliente, × PESSOAS, × Ocupação, A01); colunas da Principal que só algumas unidades têm. `--colunas "A,B"` escolhe as colunas.

2. **Contas da C_DIRETOS por unidade** (ponto "o que vai para a operação"):
   ```bash
   python3 -I .claude/skills/comparar-bcs/scripts/c_diretos_por_conta.py "<pasta>/*.xlsx" cdir.json > cdir.md
   ```
   Para cada unidade × conta × categoria CSP: linhas, valor, meses, quantas estão sem cliente, INDIRETO, MULTILOG, e **se a Principal usa aquela categoria por cliente** (`cliente`), só rateia (`rateio`) ou as duas coisas. Regra prática: só vale pedir cliente à operação para lançamentos cuja categoria a Principal lê **por cliente**; nas categorias só rateadas o cliente não muda nada no resultado.

## Como apresentar

- Tabela curta por unidade + lista de divergências ("Barueri e Salvador não têm % MO UNIDADE"; "Itajaí 5 tem T_MOP mas a Principal não usa").
- Separe **fato** (o que a fórmula faz) de **hipótese** (por que foi feito assim) e pergunte ao usuário antes de padronizar.
- Nunca copie para a resposta nomes, matrículas ou salários individuais (abas de pessoal: QUADRO OP, PESSOAS, CSP - Pessoas, G.PESSOAL-PLANO). Só agregados por cargo/cliente.
- Os BCs e os resultados ficam fora do repositório (dados da empresa).
