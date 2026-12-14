# Automação BC (Business Control dos CDs)

Ferramentas para montar os arquivos de Business Control (BC) das unidades CD a partir do Plano (AllStrategy), com o mínimo de trabalho manual e sem mudar a estrutura (abas) dos BCs.

> **Sem dados aqui.** BCs, a Base preenchida, exportações (.csv) e qualquer arquivo com dados da empresa ou de pessoas ficam fora do repositório (ver `.gitignore`). O link de exportação do Plano também não é versionado.

## Fluxo

```
Plano (Chrome)            Base_Plano_CD.xlsx (Excel)                  BCs do mês
botão "Baixar Plano BC" → pasta Plano_Exportacoes → Power Query → macro AtualizarBCs → cópias _ATUALIZADO_
```

1. **Plano:** com o Plano logado e a DRE aberta, clique no favorito *Baixar Plano BC*. Ele consulta e exporta cada conta e grava `plano_<conta>.csv` na pasta escolhida (no 1º uso o Chrome pede a pasta):
   - 41102106 Mão de obra de terceiros, 41102108 Peação/armazenagem, 41102109 Etiquetagem, 41102111 Combustível;
   - 42101201 Outras receitas de locação;
   - ROL (linha Receita Líquida da DRE, várias contas 311…).
2. **Base:** na `Base_Plano_CD.xlsx` (que fica na mesma pasta dos BCs), rode `AtualizarBase` uma vez (grava a pasta da Base nos parâmetros) e depois `AtualizarBCs`.
3. **Conferência:** coluna *Status* da aba BCS e aba LOG_BC.

## Conteúdo

| Pasta | O quê |
|---|---|
| `plano/botao_plano_legivel.js` | Código do botão (bookmarklet) v3.4: IDs fixos das contas, espera e até 4 tentativas por conta (o Plano demora a trocar a consulta da sessão), confere a conta dentro do CSV, painel de andamento, grava numa pasta (File System Access API). |
| `plano/diagnostico_console.js` | Diagnóstico para colar no console do Plano: consulta + exporta cada ID e mostra a conta que veio. |
| `ferramentas/gerar_favorito.py` | Gera o favorito a partir do `.js`, colocando o **seu** link de exportação. |
| `base/consultas/*.txt` | Consultas do Power Query da Base (1 a 9). |
| `base/modAtualizarBCs.bas` | Macro `AtualizarBCs` / `AtualizarBase` (VBA nativo, sem Shell/ADODB/CreateObject). |
| `legado/modPlanoExport.bas` | Versão antiga (exportação pelo Excel), substituída pelo botão. |
| `prototipos/modAlocacao.bas` | Protótipo de alocação de custos por cliente. |

## Instalar o botão

1. No Plano logado: DRE > uma conta > *Mostrar documentos* > *Exportar*. Copie o link `exportar-documentos?dados=...&idpro=...` (qualquer um serve: ele exporta a última consulta da sessão).
2. `python ferramentas/gerar_favorito.py "<link copiado>"` → gera `plano/botao_plano_favorito.txt`.
3. Chrome: crie um favorito e cole o conteúdo do arquivo no campo URL.
4. Trocar a pasta de destino: no console do Plano, `indexedDB.deleteDatabase('bcPlanoBC')`.

IDs das linhas da DRE (parâmetro `C=` da consulta): 41102106=466, 41102108=468, 41102109=469, 41102111=471, 42101201=607, ROL=343.

## Montar a Base (Power Query)

Abas com tabelas: `T_PARAM` (PARAMETROS), `T_BCS` (BCS), `T_LOG` (LOG_BC), `T_UNID` (DE-PARA unidade do Plano → unidade BC), `T_CONTAS` (CONTAS: Código Conta → Destino; aceita faixa terminada em `*`, ex. `311*` → ROL), `T_AJUSTES` (AJUSTES).

| Consulta | Carregar como |
|---|---|
| 1 Plano_Bruto, 2 Ajustes_Manuais, 3 Plano_Docs | Somente conexão |
| 4 OUTRAS_RECEITAS, 5 C_DIRETOS, 6 EXCECOES, 7 CONF_ARQUIVOS, 8 RESUMO, 9 ROL | **Tabela** (aba de mesmo nome) |

Parâmetros (aba PARAMETROS):

| Parâmetro | Exemplo |
|---|---|
| Pasta das exportações | `Plano_Exportacoes` (relativo à pasta da Base) |
| Prefixo dos arquivos | `plano_` |
| Pasta dos BCs | `{AAAA}\{AAAA.MM}\CD` (`{AAAA}`, `{AAAA.MM}`, `{AAMM}`) |
| Mês dos BCs (AAAA.MM) | vazio = pasta de mês mais recente |
| Atualizar a partir de (AAAA.MM) | vazio = só o mês do BC (meses anteriores não são alterados; diferenças viram AVISO no LOG) |
| Modo de gravação | `CÓPIA` (padrão) ou `ORIGINAL` (com backup) |
| Pasta de saída (cópias e backups) | `_BCs_atualizados\{AAAA.MM}` |
| Pasta da Base (automático) | preenchida pela macro |

## Regras da macro `AtualizarBCs`

Para cada BC marcado (`Atualizar = SIM`) e cada tabela (OUTRAS RECEITAS `T_OutrasReceitas`, C_DIRETOS `C_Diretos`, ROL `T_ROL`/`_RAZAO`/`_ROL`):

1. Só mudam as competências **de "Atualizar a partir de" até o mês do BC** (padrão: só o mês do BC; pasta `2026.10` → só out/2026). Meses fechados ficam como estão; se o total deles diferir do Plano, o LOG registra um AVISO.
2. **Total do mês primeiro:** se o total da conta no mês já bate com o Plano (±0,05), o mês fica exatamente como está no BC (o BC costuma juntar documentos por cliente / ratear).
3. Meses que não batem, por documento (Documento + Conta + Competência):
   - igual → mantém as linhas do BC;
   - novo → entram as linhas do Plano (NOME em branco);
   - diferente → saem as do BC, entram as do Plano e o NOME volta quando dá;
   - removido → saem as do BC.
4. Linhas de outras contas não são tocadas; colunas calculadas recebem a fórmula da coluna.
5. Antes de recalcular, abre (só leitura) os arquivos ligados ao BC (SOMASES em arquivo fechado vira `#VALOR!`) e compara as fórmulas com erro antes/depois.
6. Filtros das abas são limpos; BC aberto é copiado como está na tela (modo CÓPIA).

Tudo o que mudou vai para LOG_BC (por conta × mês, e cada documento diferente/removido).

## Encoding

Os `.bas` estão em Windows-1252 com CRLF: importe pelo editor do VBA (*Arquivo > Importar arquivo*), não copie e cole. As consultas `.txt` estão em UTF-8: cole no Editor Avançado do Power Query.

## Próximos passos

- PECLD (relatório SAP em pasta de rede) → tabela `T_PCLD`.
- OCUPAÇÃO (BI) → matriz cliente × mês.
- Padronização das abas entre os 12 BCs.
