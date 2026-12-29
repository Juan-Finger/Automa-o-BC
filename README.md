# Automação BC (Business Control dos CDs)

Ferramentas para montar os arquivos de Business Control (BC) das unidades CD a partir do Plano (AllStrategy), com o mínimo de trabalho manual e sem mudar a estrutura (abas) dos BCs.

> **Sem dados aqui.** BCs, a Base preenchida, exportações (.csv) e qualquer arquivo com dados da empresa ou de pessoas ficam fora do repositório (ver `.gitignore`). O link de exportação do Plano também não é versionado.

## Fluxo

```
Plano (Chrome)            Base_Plano_CD.xlsx (Excel)                  BCs do mês
botão "Baixar Plano BC" → pasta Plano_Exportacoes → Power Query → macro AtualizarBCs → cópia de trabalho <BC>_ATUALIZADO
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
| Atualizar a partir de (AAAA.MM) | vazio = só o mês do BC (meses anteriores que o BC já tem não são alterados; os que faltam são preenchidos) |
| Modo de gravação | `CÓPIA` (padrão) ou `ORIGINAL` (com backup) |
| Pasta de saída (cópias e backups) | `_BCs_atualizados\{AAAA.MM}` |
| Pasta da Base (automático) | preenchida pela macro |

## Regras da macro `AtualizarBCs`

Para cada BC marcado (`Atualizar = SIM`) e cada tabela (OUTRAS RECEITAS `T_OutrasReceitas`, C_DIRETOS `C_Diretos`, ROL `T_ROL`/`_RAZAO`/`_ROL`):

1. Competências:
   - **mês do BC** (e, se informado, de "Atualizar a partir de" em diante): concilia;
   - **meses anteriores que o BC já tem**: não mexe; se o total diferir do Plano, AVISO no LOG;
   - **meses anteriores que faltam no BC** (conta sem nenhuma linha naquele mês): só preenche com `Preencher meses anteriores que faltam no BC` = `SIM` (padrão `NÃO`: vai só para o LOG). Mesmo com SIM, não preenche mês em que o BC tem linhas sem Código Conta (podem ser os mesmos lançamentos, digitados sem a conta) — v18.2;
   - depois do mês do BC: fica de fora.
   Conta que **nunca apareceu** naquela aba do BC (ex.: combustível onde não é custo direto) é ignorada e listada no LOG (não vale para a ROL).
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

## Rodar de novo sem perder o que já foi preenchido

- `Abas que a macro atualiza` (PARAMETROS): `TODAS` ou só algumas, separadas por `;` (`OUTRAS RECEITAS; C_DIRETOS; ROL; PECLD; PRINCIPAL; OCUPAÇÃO`). As outras abas do BC ficam como estão.
- `BC de partida (modo CÓPIA)`: `ORIGINAL` (padrão) parte do BC da pasta do mês; `ÚLTIMA CÓPIA` parte da cópia de trabalho, com o que já foi preenchido nela.
- Nas abas que a macro mexe, mês e documento com o mesmo total ficam como estão (rateio e NOME preservados).

## Cópia de trabalho (v16)

No modo CÓPIA cada BC tem **uma** cópia na pasta de saída: `<nome do BC com o AAMM do mês>_ATUALIZADO.xlsx` (ex.: `CD ITAJAÍ 1 2610.xlsx` no mês 2026.11 → `CD ITAJAÍ 1 2611_ATUALIZADO.xlsx`).

- A cada rodada (AtualizarBCs ou ImportarNomesOperacao) a cópia atual vai antes para `<pasta de saída>\_versoes\<nome>_<data_hora>.xlsx`; ficam as últimas `Versões guardadas (modo CÓPIA)` (padrão 3), as mais antigas são apagadas.
- Se der erro no meio, a cópia incompleta é apagada e a anterior volta para o lugar.
- A cópia de trabalho precisa estar **fechada** quando a macro roda.
- Cópias antigas `<BC>_ATUALIZADO_<data>` e `<BC>_NOMES_<data>` (até a v15) não são mais criadas: na 1ª rodada com `ÚLTIMA CÓPIA` a macro parte da mais recente delas; depois podem ser apagadas.

## Custos diretos para a operação (v16)

Com `C_DIRETOS para operação: só o que falta identificar` = `SIM` (padrão), o arquivo `<UNIDADE> - C_DIRETOS <mês>.xlsx` leva só:

- linhas sem NOME cujo CLIENTE a fórmula do BC não achou (nem pelo fornecedor ou centro de custo), **e**
- cuja categoria (`CSP - VARIAVEL`) a Principal soma **por cliente** — lido das fórmulas da própria Principal de cada BC (coluna com `SOMASES(...;C_Diretos[CHAVE];<CHAVE da linha>;...)`), sem tabela para manter;
- mais as outras linhas do mesmo documento (a volta troca o documento inteiro).

Ficam fora e vão para o LOG: categorias que a Principal só rateia (ex.: combustível em Barueri e Joinville — o cliente não muda nada) e o que é do FP&A (categoria `#N/D`, NOME que não está no NOMES, cliente que não está na Principal). Sem nada a identificar, a unidade não recebe arquivo. Uma 2ª aba `LEIA` explica o preenchimento (INDIRETO, dividir linha). Arquivo anterior com o mesmo nome vai para `_anteriores` (nunca é apagado: pode já estar preenchido).

Linha sem cliente numa categoria lida por cliente **não chega à Principal** (nem pela parte INDIRETO nem pelo "resto da A01"), por isso é o que a operação precisa identificar.

## Clientes novos na Principal (v18)

Até a v17 a Principal só ganhava, nos meses novos, os clientes do mês anterior: cliente que começou a faturar não entrava e a receita dele não chegava à Principal.

Com `Principal: incluir clientes novos com receita` = `SIM` (padrão), depois de incluir os meses a macro:

- calcula a tabela da ROL e, para cada mês que pode mudar, soma a receita bruta (`TIPO` = ROB) por `CLIENTE`;
- cliente com receita e sem linha na Principal no mês ganha uma linha, copiada da última linha de cliente do mês (fórmulas e formatos). Colunas digitadas iguais em todos os clientes do mês ficam; as que variam (ex.: CNPJ) ficam em branco;
- receita com `CLIENTE` vazio, `0` ou `??` (NOME em branco ou fora do NOMES_SAP) vai para o LOG como ATENÇÃO, por Gerador.

O cliente novo entra sem ocupação nem % de pessoas: confira a OCUPAÇÃO e o T_MOP/PESSOAS dele (o LOG avisa).

## % MO UNIDADE: quadro × salário (v17)

Padrão das 12 unidades para o % de PESSOAS da Principal (que rateia CSP - Pessoas, PPR e o que for × PESSOAS):

- **% do cliente** = soma de (pessoas do cargo no cliente × salário médio do cargo) ÷ total do mês. Pessoas **INDIRETO** (supervisão, apoio) ficam fora da conta, ou seja, seguem o % dos diretos.
- **Quadro**: consulta `11_QUADRO_MO` (tabela `QUADRO_MO` da Base) lê a pasta do parâmetro `Pasta do quadro MO`. Layout: `Unidade | Competência | Cliente | Cargo | Quantidade` (tabela `QUADRO` ou 1ª aba; sem nome nem matrícula). Arquivo fora do layout vira aviso no LOG, não trava a rodada. Quando os arquivos da operação forem padronizados, só a consulta muda.
- **Salários** (v19): aba `MO_SALARIOS` da Base (a macro cria vazia, já antes da confirmação): `T_SALARIO_CARGO` (Unidade | Cargo | Salário médio | Fonte), uma tabela só, com os valores de cada unidade. Unidade como na `T_BCS`; cargo como no quadro (maiúscula, acento e espaço sobrando não importam; cargo repetido na unidade: vale a 1ª linha). Fonte é só informativa (ex.: provisório). Cargo sem salário na unidade: aquele mês da unidade vai só pela quantidade de pessoas (ATENÇÃO no LOG). A tabela por região da v17, se ainda vazia, é trocada sozinha.
- **No BC**: tabela `T_MOP` (aba % MO UNIDADE: `CHAVE | COMPETENCIA | CLIENTE | DATA | NOME | %`). A macro troca as linhas dos meses que podem mudar e que têm quadro; mês sem quadro e sem linhas repete o último mês (ATENÇÃO no LOG). Cliente do quadro pode vir como o `DE` ou como o `OFICIAL` do NOMES_SAP (nome da Principal): no 2º caso a macro grava um `DE` que leva a ele (v19). Fora dos dois vai para o LOG (ficaria `??`). Unidade sem quadro na Base: nada muda.
- Parâmetros: `% MO: criar a aba nos BCs sem T_MOP` (NÃO; Barueri e Salvador não têm) e `% MO: Principal usa o T_MOP a partir de (AAAA.MM)` (vazio = não mexe). Com um mês, nos BCs com quadro a coluna PESSOAS vira `SE(COMPETENCIA >= mês; SOMASE(T_MOP); fórmula antiga)`: os meses anteriores não mudam. BC que já lê o T_MOP fica como está.
- Etapa `% MO UNIDADE` na lista de `Abas que a macro atualiza`.

## Conferência DRE × A01 (v20)

O que falta para cada unidade bater com a A01, por linha da DRE e mês.

- **Quando roda**: no fim de cada BC em `AtualizarBCs`, na volta da operação (`ImportarNomesOperacao`) e sozinha em **`ConferirBCs`** (BCs com Atualizar = SIM). `ConferirBCs` não muda nada: abre a cópia de trabalho só para leitura (BC já aberto: confere o que está na tela, com o que não foi salvo), recalcula na memória, confere e fecha sem salvar. Serve para conferir de novo depois de um ajuste feito à mão.
- **Como confere**: para cada coluna da Principal ligada à A01 (linha 1 com o nº da linha da A01), menos os totais (coluna que só soma outras linhas), e cada mês até o mês do BC: A01 do mês × soma da coluna na Principal (o mesmo que a dinâmica da aba DRE atualizada). Diferença acima de `Conferência DRE × A01: tolerância (R$)` (padrão 1) entra no detalhe.
- **Causa provável**, pela fórmula da coluna: lançamentos da C_DIRETOS / ROL com CHAVE fora da Principal (sem cliente); C_DIRETOS sem o valor da A01 (conta fora da aba); PESSOAS que não soma 100% no mês; rateio de ocupação ou de ROL que não soma 100%; PECLD; falta da linha MULTILOG; coluna `=0` com valor na A01 (classificação a rever com o FP&A).
- **Na Base** (v21): aba `CONFERENCIA`, só leitura, com o mês e a unidade escolhidos nas células azuis: (1) unidades × tópico; (2) uma unidade, com quanto falta, o que fazer e onde. Tópicos: % de pessoas, ROL sem cliente, C_DIRETOS sem cliente, conta fora da C_DIRETOS, PECLD, ocupação, classificação (`=0`) e outros. Diferença com mais de uma causa entra no tópico da primeira. Linha a linha: `CONFERENCIA_DETALHE` (`T_CONF_DET`, com a coluna Tópico). A `T_CONF` (1 linha por unidade) fica na aba oculta `CONFERENCIA_DADOS`. Cada conferência troca só as linhas das unidades conferidas.

## Visual da Base (v21)

`OrganizarBase` (rodar 1 vez; pode repetir, ex.: depois de criar uma aba) guarda antes uma cópia da Base em `_backup_Base` e:

- cria a aba `INICIO`: situação da última conferência, passo a passo do mês com botões e lista das abas com link;
- separa as abas por cor: azul = você preenche; verde = resultado (só ler); laranja = de-para e cadastros; cinza = consultas, ocultas (`MostrarAbasDados` mostra e oculta);
- coloca 3 linhas no topo de cada aba (nome, para que serve, link para a `INICIO`). Aba que não é da automação fica como está;
- na `PARAMETROS`, cria a coluna `Assunto` e agrupa as linhas por ela; a coluna `Valor` fica azul.
- **exemplos de preenchimento** (v21.2): aba `EXEMPLOS` com cenários por aba (link no topo de cada aba de preenchimento e de cadastro), coluna `Exemplos` na `PARAMETROS` e uma dica que aparece ao clicar na célula, com lista suspensa onde há opções fixas (valor fora da lista avisa, mas é aceito). Para mudar os textos: `CenariosDe`, `ExemploParam` e `PorDicasColunas` no módulo;
- ajusta a largura das colunas ao conteúdo; texto longo quebra na célula (v21.2). O `LOG_BC` e a conferência são formatados de novo a cada rodada.

Não muda dados, nomes de abas nem valores de parâmetros (cria as linhas de parâmetro que faltarem e preenche observação vazia). Sem impressora disponível, só a configuração de impressão das abas fica de fora (v21.1). Se der erro no meio: feche a Base sem salvar. `VerDetalheUnidade` (botão da `CONFERENCIA`) abre o detalhe filtrado na unidade escolhida.

## Encoding

Os `.bas` estão em Windows-1252 com CRLF: importe pelo editor do VBA (*Arquivo > Importar arquivo*), não copie e cole. As consultas `.txt` estão em UTF-8: cole no Editor Avançado do Power Query.

## Próximos passos

- Padronização das abas entre os 12 BCs (layout da `T_PCLD` e fórmula COM - PCLD da Principal).
- Recuperação e perda de crédito (contas 4.1.1.12.1.10 e .11) no botão do Plano, liberadas com `*|conta`.

## PECLD (v15)

- Provisão do mês = relatório CPC48 do mês (consulta `10_PECLD`).
- Estorno do mês = Provisão do mês anterior, lida do relatório CPC48 do mês anterior (a consulta lê um mês a mais; em janeiro, dezembro na pasta do ano anterior). Sem esse relatório, usa as Provisões que já estão no BC; sem nenhum dos dois, o LOG avisa que o Estorno ficou zerado.
- Depois do cálculo, a macro confere mês a mês a Principal (COM - PCLD) com a A01 e grava no LOG a diferença e a causa provável: aba PECLD diferente da A01, clientes que não chegam à Principal, BC sem aba PECLD.
