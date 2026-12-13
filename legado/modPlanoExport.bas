Attribute VB_Name = "modPlanoExport"
Option Explicit

'==============================================================================
' Exportações do Plano (AllStrategy) – v6, só VBA nativo do Excel.
' O Plano exporta a ÚLTIMA consulta da sessão. Por isso, para cada conta a macro:
'   1) abre no navegador a URL de consulta da conta (lstdocumentos ... C=<ID>);
'   2) espera alguns segundos;
'   3) abre o link de exportação (sempre o mesmo) e espera o download;
'   4) confere se o arquivo é da conta certa e move para a pasta com nome fixo.
' Você só precisa estar logado no Plano no navegador padrão, com o filtro de
' unidades da DRE marcando todas as unidades CD.
'
' Aba LINKS:
'   B1 = pasta de destino (vazia = pasta deste arquivo \Plano_Exportacoes)
'   B2 = pasta de Downloads (vazia = Downloads do usuário)
'   B3 = link de exportação (qualquer link exportar-documentos?dados=... capturado)
'   B4 = PLANEJAMENTO (31 = 2026)
'   B5 = segundos de espera depois de abrir a consulta (sugestão: 8)
'   Linha 7 em diante: A Conta (8 dígitos) | B Descrição | C ID da conta no Plano (C=)
'                      D Nome do arquivo | E Última execução | F Status | G Tamanho (KB)
'==============================================================================

Private Const ABA_LINKS As String = "LINKS"
Private Const LINHA_INI As Long = 7
Private Const URL_CONSULTA As String = "https://plano.allstrategy.com.br/performance/dre/lstdocumentos?PLANEJAMENTO={P}&RAA=0&TABELA=anual&COLUNA_SELECIONADO=RTOTAL&R_ACUMULADO=0&C={C}&U=0&CC=0"
Private Const ESPERA_MAX_SEG As Long = 180

Public Sub AtualizarExportacoesPlano()
    Dim ws As Worksheet, pasta As String, downloads As String
    Dim linkExp As String, plan As String, espera As Long, idConta As String, consulta As String
    Dim ult As Long, r As Long, url As String, arq As String, msg As String
    Dim baixado As String, destino As String, ok As Long, falha As Long, parar As Boolean

    Set ws = ThisWorkbook.Worksheets(ABA_LINKS)
    pasta = Trim$(CStr(ws.Range("B1").Value))
    If pasta = "" Then pasta = ThisWorkbook.Path & "\Plano_Exportacoes"
    pasta = ComBarra(pasta)
    downloads = Trim$(CStr(ws.Range("B2").Value))
    If downloads = "" Then downloads = Environ$("USERPROFILE") & "\Downloads"
    downloads = ComBarra(downloads)
    linkExp = Trim$(CStr(ws.Range("B3").Value))
    plan = Trim$(CStr(ws.Range("B4").Value))
    espera = Val(ws.Range("B5").Value): If espera < 2 Then espera = 8
    If LCase$(Left$(linkExp, 8)) <> "https://" Or InStr(linkExp, "exportar-documentos") = 0 Then
        MsgBox "Cole na célula B3 um link de exportação do Plano (exportar-documentos?dados=...).", vbExclamation
        Exit Sub
    End If
    If plan = "" Then
        MsgBox "Informe o PLANEJAMENTO na célula B4 (31 = 2026).", vbExclamation
        Exit Sub
    End If

    If Not PastaExiste(downloads) Then
        MsgBox "Não achei a pasta de Downloads:" & vbCrLf & downloads & vbCrLf & _
               "Informe a pasta correta na célula B2 da aba " & ABA_LINKS & ".", vbExclamation
        Exit Sub
    End If
    If Not CriarPasta(pasta) Then
        MsgBox "Não consegui criar a pasta de destino:" & vbCrLf & pasta, vbExclamation
        Exit Sub
    End If

    If MsgBox("Você já está logado no Plano no navegador?" & vbCrLf & vbCrLf & _
              "A macro vai abrir cada link no navegador, esperar o download e mover o arquivo para:" & vbCrLf & pasta, _
              vbQuestion + vbYesNo, "Exportações do Plano") <> vbYes Then Exit Sub

    ult = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row
    For r = LINHA_INI To ult
        idConta = Trim$(CStr(ws.Cells(r, "C").Value))
        arq = Trim$(CStr(ws.Cells(r, "D").Value))
        If idConta <> "" And IsNumeric(idConta) Then
            If arq = "" Then arq = CStr(ws.Cells(r, "A").Value)
            ws.Cells(r, "E").Value = Now
            msg = ""
            If parar Then
                msg = "não executado: uma linha anterior falhou (veja o Status acima)"
            Else
                Application.StatusBar = "Plano: consultando " & ws.Cells(r, "B").Value & "..."
                consulta = Replace(Replace(URL_CONSULTA, "{P}", plan), "{C}", idConta)
                msg = AbrirNoNavegador(consulta)
                If msg = "" Then
                    Esperar espera
                    Application.StatusBar = "Plano: exportando " & ws.Cells(r, "B").Value & "..."
                    msg = BaixarPeloNavegador(linkExp, downloads, baixado)
                End If
                If msg = "" Then msg = ValidarArquivo(baixado, CStr(ws.Cells(r, "A").Value))
                If msg = "SESSAO" Then
                    msg = "o Plano devolveu a tela de login: entre no Plano pelo navegador e rode de novo"
                    parar = True
                ElseIf Left$(msg, 7) = "nenhum " Or InStr(msg, "não é da conta") > 0 Then
                    parar = True
                End If
                If msg = "" Then
                    destino = pasta & TrocarExtensao(arq, ExtensaoDe(baixado))
                    msg = Mover(baixado, destino)
                End If
            End If

            If msg = "" Then
                ws.Cells(r, "F").Value = "OK - " & Mid$(destino, InStrRev(destino, "\") + 1)
                ws.Cells(r, "G").Value = Round(FileLen(destino) / 1024, 1)
                ok = ok + 1
            Else
                ws.Cells(r, "F").Value = "ERRO: " & msg
                ws.Cells(r, "G").ClearContents
                falha = falha + 1
            End If
        End If
    Next r
    Application.StatusBar = False
    ThisWorkbook.Activate

    If falha = 0 Then
        MsgBox ok & " exportação(ões) atualizada(s) em:" & vbCrLf & pasta, vbInformation
    Else
        MsgBox ok & " OK e " & falha & " com erro. Veja a coluna Status." & vbCrLf & _
               "Nas linhas com erro o arquivo anterior foi mantido.", vbExclamation
    End If
End Sub

' Abre o link no navegador padrão e espera um arquivo novo e completo em Downloads.
Private Function BaixarPeloNavegador(ByVal url As String, ByVal downloads As String, _
                                     ByRef baixado As String) As String
    Dim antes As New Collection, f As String, ini As Single, novo As String
    Dim tam1 As Long, tam2 As Long, temParcial As Boolean

    On Error Resume Next
    f = Dir$(downloads & "*.*")
    Do While f <> ""
        antes.Add True, LCase$(f)
        f = Dir$()
    Loop
    BaixarPeloNavegador = AbrirNoNavegador(url)
    If BaixarPeloNavegador <> "" Then Exit Function

    ini = Timer
    Do
        Esperar 1
        novo = "": temParcial = False
        f = Dir$(downloads & "*.*")
        Do While f <> ""
            If Not JaExistia(antes, f) Then
                If EhParcial(f) Then temParcial = True Else novo = f
            End If
            f = Dir$()
        Loop
        If novo <> "" And Not temParcial Then
            tam1 = -1
            Do
                tam2 = FileLen(downloads & novo)
                If tam2 = tam1 And tam2 > 0 Then Exit Do
                tam1 = tam2
                Esperar 1
            Loop While SegDesde(ini) < ESPERA_MAX_SEG
            baixado = downloads & novo
            Exit Function
        End If
    Loop While SegDesde(ini) < ESPERA_MAX_SEG

    BaixarPeloNavegador = "nenhum download apareceu em " & ESPERA_MAX_SEG & "s na pasta " & downloads & _
        " (o navegador pergunta onde salvar, bloqueou o download ou a sessão do Plano caiu)"
End Function

' explorer.exe entrega o link direto ao navegador padrão (sem passar pelo Office)
Private Function AbrirNoNavegador(ByVal url As String) As String
    On Error GoTo NaoAbriu
    Shell "explorer.exe """ & url & """", vbNormalFocus
    Exit Function
NaoAbriu:
    AbrirNoNavegador = "não consegui abrir o navegador (" & Err.Description & ")"
End Function

Private Function JaExistia(c As Collection, ByVal f As String) As Boolean
    Dim v As Variant
    On Error GoTo Nao
    v = c(LCase$(f))
    JaExistia = True
    Exit Function
Nao:
    JaExistia = False
End Function

' xlsx/xls/csv = OK; tela de login do Plano = "SESSAO".
' Se a coluna Conta tiver o código de 8 dígitos (ex.: 41102106 ou 42101201),
' confere se o arquivo baixado é mesmo dessa conta.
Private Function ValidarArquivo(ByVal caminho As String, ByVal contaEsperada As String) As String
    Dim fn As Integer, n As Long, b() As Byte, ini As String, i As Long
    On Error GoTo Falhou
    n = FileLen(caminho)
    If n < 4 Then ValidarArquivo = "arquivo vazio": Exit Function
    If n > 4000 Then n = 4000
    ReDim b(0 To n - 1)
    fn = FreeFile
    Open caminho For Binary Access Read As #fn
    Get #fn, 1, b
    Close #fn
    For i = 0 To n - 1: ini = ini & Chr$(b(i)): Next i
    If Left$(ini, 2) = "PK" Then Exit Function
    ini = LCase$(ini)
    If InStr(ini, "autenticac") > 0 Or InStr(ini, "saiu do sistema") > 0 Or _
       InStr(ini, "name=""pass""") > 0 Or InStr(ini, "/logout") > 0 Then
        ValidarArquivo = "SESSAO"
        Exit Function
    End If
    contaEsperada = Trim$(contaEsperada)
    If Len(contaEsperada) = 8 And contaEsperada Like "########" Then
        If InStr(ini, contaEsperada) = 0 Then
            Kill caminho
            ValidarArquivo = "o arquivo baixado não é da conta " & contaEsperada & _
                " (a consulta não trocou a conta: confira o ID na coluna C ou aumente a espera em B5)"
        End If
    End If
    Exit Function
Falhou:
    On Error Resume Next
    Close #fn
    ValidarArquivo = "não consegui ler o arquivo baixado"
End Function

Private Function Mover(ByVal origem As String, ByVal destino As String) As String
    On Error GoTo Falhou
    If Dir$(destino) <> "" Then Kill destino
    If UCase$(Left$(origem, 2)) = UCase$(Left$(destino, 2)) Then
        Name origem As destino
    Else
        FileCopy origem, destino
        Kill origem
    End If
    Exit Function
Falhou:
    Mover = "não consegui gravar " & destino & " (" & Err.Description & "). O arquivo está aberto?"
End Function

Private Function EhParcial(ByVal f As String) As Boolean
    Dim e As String
    e = LCase$(ExtensaoDe(f))
    EhParcial = (e = ".crdownload" Or e = ".part" Or e = ".tmp" Or e = ".partial" Or e = ".download" _
                 Or Left$(f, 1) = "." Or Left$(f, 2) = "~$")
End Function

Private Function ExtensaoDe(ByVal f As String) As String
    Dim p As Long
    p = InStrRev(f, ".")
    If p > 0 And p > InStrRev(f, "\") Then ExtensaoDe = Mid$(f, p)
End Function

Private Function TrocarExtensao(ByVal nome As String, ByVal ext As String) As String
    Dim p As Long
    p = InStrRev(nome, ".")
    If p > 0 Then nome = Left$(nome, p - 1)
    TrocarExtensao = nome & ext
End Function

Private Function ComBarra(ByVal p As String) As String
    If Right$(p, 1) <> "\" Then p = p & "\"
    ComBarra = p
End Function

Private Function PastaExiste(ByVal p As String) As Boolean
    On Error Resume Next
    PastaExiste = ((GetAttr(p) And vbDirectory) = vbDirectory)
End Function

' Cria a pasta e as pastas-mãe que faltarem.
Private Function CriarPasta(ByVal p As String) As Boolean
    Dim partes() As String, i As Long, atual As String, ini As Long
    If PastaExiste(p) Then CriarPasta = True: Exit Function
    If Right$(p, 1) = "\" Then p = Left$(p, Len(p) - 1)
    partes = Split(p, "\")
    If Left$(p, 2) = "\\" Then
        atual = "\\" & partes(2) & "\" & partes(3): ini = 4   ' \\servidor\compartilhamento
    Else
        atual = partes(0): ini = 1                          ' C:
    End If
    On Error Resume Next
    For i = ini To UBound(partes)
        atual = atual & "\" & partes(i)
        If Not PastaExiste(atual) Then MkDir atual
    Next i
    On Error GoTo 0
    CriarPasta = PastaExiste(p)
End Function

Private Sub Esperar(ByVal seg As Long)
    Dim t As Single
    t = Timer
    Do While SegDesde(t) < seg
        DoEvents
    Loop
End Sub

Private Function SegDesde(ByVal t As Single) As Single
    SegDesde = Timer - t
    If SegDesde < 0 Then SegDesde = SegDesde + 86400
End Function
