---
name: validar-macro
description: Valida o módulo VBA da automação BC (base/modAtualizarBCs.bas e outros .bas) antes de commit ou de entregar ao usuário. Use sempre que alterar um .bas deste repositório, quando o usuário relatar "erro de sintaxe"/"erro de compilação" no VBA, ou antes de subir a macro para o GitHub.
---

# Validar a macro VBA

O Excel do usuário não aceita qualquer arquivo: o `.bas` precisa estar em **cp1252 com CRLF**, e a macro só pode usar **VBA nativo** (o antivírus da empresa bloqueia Shell, ADODB, CreateObject, WScript…). Erros de bloco (If sem End If etc.) só aparecem quando o usuário roda no Excel — por isso a checagem aqui.

## Como usar

```bash
python3 .claude/skills/validar-macro/scripts/validar_vba.py base/modAtualizarBCs.bas
```

Aceita vários arquivos. Sai com código 1 se houver ERRO (avisos não bloqueiam).

O script confere:
1. **Codificação**: decodifica em cp1252 (ou UTF-8, avisando que precisa converter) e aponta caracteres que não existem em cp1252.
2. **Fim de linha**: CRLF no arquivo do repositório.
3. **Blocos**: Sub/Function/Property, If…End If (ignora If de uma linha), For…Next, Do…Loop, With, Select Case, While…Wend, Type, Enum — com a linha de abertura que ficou sem fechamento.
4. **Proibidos**: `Shell`, `CreateObject`, `GetObject`, `ADODB`, `WScript`, `Declare` (API do Windows), `Scripting.`.
5. **Dados sensíveis**: caminho com `C:\Users\<nome>`, `dados=` (token do link do Plano), `sharepoint.com`, e-mail, `I:\` — nada disso pode ir ao repositório público.
6. **Linhas longas** com muitos `_` (o VBA aceita no máximo 24 continuações).
7. **Nome repetido**: dois procedimentos (ou procedimento e variável de módulo) com o mesmo nome — no Excel dá "Nome repetido encontrado".
8. **Variável sem Dim** (com `Option Explicit`): atribuição a nome que não é variável local, parâmetro, variável de módulo nem procedimento — no Excel dá "Variável não definida". Heurística: pega atribuições (`x = `, `Set x =`, `For x =`), não usos.

## Fluxo de edição recomendado

1. Converter para uma cópia de trabalho UTF-8/LF: `iconv -f cp1252 -t utf-8 base/modAtualizarBCs.bas | tr -d '\r' > /tmp/mod.bas`.
2. Editar a cópia.
3. Voltar: `iconv -f utf-8 -t cp1252 /tmp/mod.bas | sed 's/$/\r/' > base/modAtualizarBCs.bas`. Se o `iconv` reclamar de caractere (ex.: `Σ`), o arquivo sai cortado: troque o caractere e converta de novo.
4. Rodar este validador. Corrigir tudo que for ERRO.
5. Atualizar a linha de versão no cabeçalho do módulo (`' v16: ...`) e o README se mudou parâmetro.

Antes de criar um procedimento novo, procure o nome no módulo (`grep -n "Function Nome\|Sub Nome"`): já houve `ChaveDoc` duplicado.

Lembrete de VBA que já causou bug aqui: `IIf` avalia os dois lados (um `Mid$` com tamanho negativo quebra mesmo quando a condição é falsa).
