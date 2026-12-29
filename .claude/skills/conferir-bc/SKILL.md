---
name: conferir-bc
description: Confere UM BC (Business Control de uma unidade CD) num mês — erros de fórmula, clientes "??", % de pessoas (PESSOAS / % MO UNIDADE) fechando 100%, C_Diretos sem cliente por conta, PECLD da T_PCLD x linha COM - PCLD da A01 x Principal, NOMES_SAP duplicado. Use para visão MICRO: depois que a macro AtualizarBCs roda, quando o usuário manda um BC e pergunta "está certo?", ou quando um número da Principal não bate com a A01.
---

# Conferir um BC

## Como usar

```bash
python3 -I .claude/skills/conferir-bc/scripts/conferir_bc.py "<pasta>/CD ITAJAÍ 1 2610_ATUALIZADO_....xlsx" 2026.11
```

Leva ~1–2 min por BC (o arquivo é carregado inteiro). Para várias unidades, rode em segundo plano e junte as saídas.

O script usa os **valores salvos** no arquivo: se o usuário mexeu e não recalculou/salvou no Excel, os números são os antigos. A cópia gerada pela macro já sai calculada.

## O que ele confere

| Item | Regra |
|---|---|
| Erros | #REF!, #N/D, #DIV/0!, #VALOR!, #NOME? por aba |
| Principal | linhas do mês; CLIENTE vazio ou "??"; soma de PESSOAS = 100% |
| % MO UNIDADE (T_MOP) | mês presente; soma = 100%; cliente "??"; cliente do T_MOP que não está na Principal (o % dele se perde) |
| C_Diretos | linhas do mês sem NOME, por conta e valor; NOME que não existe no NOMES_SAP |
| PECLD | A01 "COM - PCLD" (colunas B..M = jan..dez) × soma T_PCLD do mês × soma da coluna COM - PCLD da Principal |
| NOMES_SAP | nome DE repetido (o PROCV usa só o 1º) |

## Como apresentar ao usuário

- Primeiro as linhas `ATENÇÃO`, cada uma com o que fazer (ex.: "incluir HOYA LENS no NOMES").
- Valores em formato brasileiro (1.234,56).
- Não copie nomes de pessoas das abas de pessoal. Clientes (empresas) podem aparecer.
- Se um problema se repete em várias unidades, sugira corrigir na macro (ver skill `comparar-bcs`) em vez de unidade por unidade.

## Conferência DRE × A01 (mesma regra da macro v20)

`scripts/conf_dre.py` reproduz em Python a conferência que a macro grava nas abas CONFERENCIA / CONFERENCIA_DETALHE
(A01 × soma da coluna da Principal por linha e mês, sem totais, com a causa provável pela fórmula da coluna):

```bash
python3 -I .claude/skills/conferir-bc/scripts/conf_dre.py "<pasta>/CD ... 2611_ATUALIZADO.xlsx" [saida.json]
```

Use para conferir cópias enviadas pelo usuário sem o Excel, ou para comparar com o que a macro gravou na Base.
