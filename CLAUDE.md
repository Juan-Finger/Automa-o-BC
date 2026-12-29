# CLAUDE.md — Automação BC (Business Control dos CDs)

Instruções para o Claude Code neste repositório. Responda ao usuário em **português**.

## O projeto

Montar os BCs (Business Control) mensais das 12 unidades CD: Barueri 1, Curitiba, Itajaí 1–5, Joinville 1, Salvador, SJP 1, SJP 2, Sumaré 1.

Fluxo: botão do Plano (bookmarklet, `plano/`) exporta CSVs → `Base_Plano_CD.xlsm` (Power Query, `base/consultas/`) → macro `AtualizarBCs` (`base/modAtualizarBCs.bas`) grava cópias dos BCs com OUTRAS RECEITAS, C_DIRETOS, ROL, PECLD, Principal e OCUPAÇÃO atualizadas → C_DIRETOS vai para a operação identificar clientes e volta (`ImportarNomesOperacao`).

Detalhes de uso, parâmetros e histórico de versões: `README.md` e o cabeçalho do módulo VBA.

## Regras que não mudam

- **VBA nativo apenas**: nada de `Shell`, `CreateObject`, `GetObject`, `ADODB`, `WScript`, `Declare` (o antivírus bloqueia). Dicionário = `Collection`.
- `.bas` no repositório: **cp1252 + CRLF**. Edite numa cópia UTF-8 e converta de volta (ver skill `validar-macro`).
- Rode `python3 .claude/skills/validar-macro/scripts/validar_vba.py base/modAtualizarBCs.bas` antes de todo commit que mexe em `.bas`.
- Ao mudar a macro: nova linha `vNN` no cabeçalho do módulo e README atualizado (parâmetros novos entram também em `GarantirParametros`).
- A macro nunca altera estrutura (abas/colunas) dos BCs sem o usuário pedir; trabalha em cópia (modo CÓPIA) ou com backup (modo ORIGINAL).

## Dados e segurança (repositório é público)

Nunca versionar nem colar em issues/PRs:
- BCs, Base preenchida, CSVs do Plano, arquivos CPC48/PECLD, modelos de custo, zips de mês;
- caminhos de rede internos, caminhos com nome de usuário, links SharePoint reais;
- o link de exportação do Plano (`dados=...`) e o favorito gerado (`plano/botao_plano_favorito.txt`);
- e-mails, senhas, tokens.

Abas de pessoal dos BCs (QUADRO OP, PESSOAS, CSP - Pessoas, G.PESSOAL-PLANO) têm nome, matrícula e salário: dado pessoal (LGPD). Só agregados (por cargo/cliente) em respostas e relatórios; nada disso vai para a operação.

Não acessar URLs do Plano nem tentar contornar login/captcha/2FA.

## Skills do projeto (`.claude/skills/`)

| Skill | Quando |
|---|---|
| `validar-macro` | Qualquer mudança em `.bas`; usuário relata erro de compilação |
| `conferir-bc` | Visão micro: conferir um BC num mês (erros, "??", % pessoas, C_Diretos sem cliente, PECLD × A01) |
| `comparar-bcs` | Visão macro: comparar abas, fórmulas e rateio entre unidades; histórico de contas da C_DIRETOS |

Também úteis: `/code-review` (bugs no diff), `/security-review` (vazamento de dados no repositório), `llm-council` (decisões com trade-off), `anthropic-skills:xlsx` (gerar planilhas de diagnóstico).

## Arquivos do usuário

Arquivos enviados (BCs, Base) chegam em `/mnt/user-data/uploads/` ou na pasta de uploads da sessão. Descompacte num diretório próprio no scratchpad; leia com `python3 -I`. Entregáveis para o usuário (planilhas de diagnóstico, .bas novo) vão para a pasta de saída da sessão, nunca para o repositório.

## Estado atual (atualize ao fim de cada etapa)

Versão da macro: **v21.2** (cabeçalho do módulo e README têm o histórico).

- **Fechamento**: cada rodada grava a conferência DRE × A01 nas abas CONFERENCIA / CONFERENCIA_DETALHE da Base; `ConferirBCs` confere de novo sem salvar. Para saber o que falta numa unidade, comece por essas abas (ou por `conferir-bc/scripts/conf_dre.py` nas cópias enviadas), não por análise manual.
- **Esperando teste do usuário**:
  - v19: demonstração do % MO UNIDADE só na SJP 1 (quadro jan–jun no modelo do arquivo de quadro, `Atualizar a partir de` = 2026.01, abas = `% MO UNIDADE`); conferir o T_MOP com a aba CONFERENCIA do arquivo de demonstração. Na T_sm da SJP 1 o cargo LÍDER (com acento) está sem salário, por isso hoje pesa zero.
  - v20: `ConferirBCs` funcionou na Barueri 1; falta rodar nas 12 e comparar com a prévia enviada.
  - v21.2: `OrganizarBase` já rodou na Base real (v21.1) e o visual foi aprovado; falta testar os ajustes de largura/texto cortado e os exemplos de preenchimento (aba EXEMPLOS, coluna na PARAMETROS, dica na célula). Largura, dica e lista suspensa só dá para testar no Excel do usuário.
- **Pendências de estrutura** (aparecem na conferência): unidades sem % de pessoas em meses recentes; OCUPAÇÃO de uma unidade que não soma 100%; colunas `=0` na Principal com valor na A01 (classificação a rever com o FP&A); C_DIRETOS sem cliente esperando a operação.
- **Depois**: salários reais por unidade na `T_SALARIO_CARGO` (hoje provisórios: SJP 1 + Barueri); padronizar o arquivo de quadro da operação; layout da T_PCLD igual entre unidades; duplicados no NOMES_SAP.
- **Lição v18.2**: a macro não preenche meses anteriores sem o parâmetro `Preencher meses anteriores que faltam no BC` = SIM (duplicava a C_DIRETOS onde havia lançamentos sem Código Conta).
