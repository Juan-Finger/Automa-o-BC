Attribute VB_Name = "modAlocacao"
Option Explicit

'==============================================================================
' Gera as linhas da ALOCAÇÃO a partir da coluna "Dividir em" da DOCUMENTOS.
' Para cada documento com "Dividir em" = N, cria na ALOCAÇÃO as linhas que
' faltarem até N (com a Chave já preenchida). Depois é só escolher o Cliente
' e, se quiser, o % fixo de algum deles.
' Nunca apaga linhas: se já houver mais linhas que N, apenas avisa.
'==============================================================================

Public Sub GerarLinhasAlocacao()
    Dim loDoc As ListObject, loAl As ListObject
    Dim cChave As Long, cDiv As Long, cAlChave As Long, cAlCli As Long
    Dim r As Long, n As Variant, chave As String, existentes As Long, k As Long
    Dim criadas As Long, docs As Long, avisos As String, novaLinha As ListRow, primeira As Range

    Set loDoc = ThisWorkbook.Worksheets("DOCUMENTOS").ListObjects("T_DOC")
    Set loAl = ThisWorkbook.Worksheets("ALOCAÇÃO").ListObjects("T_ALOC")
    cChave = loDoc.ListColumns("Chave").Index
    cDiv = loDoc.ListColumns("Dividir em").Index
    cAlChave = loAl.ListColumns("Chave").Index
    cAlCli = loAl.ListColumns("Cliente").Index

    Application.ScreenUpdating = False
    For r = 1 To loDoc.ListRows.Count
        n = loDoc.DataBodyRange.Cells(r, cDiv).Value
        If IsNumeric(n) And Not IsEmpty(n) Then
            If n >= 1 Then
                chave = CStr(loDoc.DataBodyRange.Cells(r, cChave).Value)
                existentes = ContarChave(loAl, cAlChave, chave)
                If existentes > CLng(n) Then
                    avisos = avisos & vbCrLf & "- " & chave & ": já tem " & existentes & " linhas (Dividir em = " & n & ")"
                End If
                If existentes < CLng(n) Then docs = docs + 1
                For k = existentes + 1 To CLng(n)
                    Set novaLinha = loAl.ListRows.Add
                    novaLinha.Range.Cells(1, cAlChave).Value = chave
                    If primeira Is Nothing Then Set primeira = novaLinha.Range.Cells(1, cAlCli)
                    criadas = criadas + 1
                Next k
            End If
        End If
    Next r
    Application.ScreenUpdating = True

    If criadas = 0 And avisos = "" Then
        MsgBox "Nenhuma linha nova. Preencha a coluna 'Dividir em' dos documentos que quer alocar.", vbInformation
        Exit Sub
    End If
    If Not primeira Is Nothing Then
        primeira.Worksheet.Activate
        primeira.Select
    End If
    MsgBox criadas & " linha(s) criada(s) para " & docs & " documento(s). Escolha o Cliente de cada linha" & _
           " e, se precisar, o % fixo." & IIf(avisos <> "", vbCrLf & vbCrLf & "Atenção (nada foi apagado):" & avisos, ""), _
           IIf(avisos <> "", vbExclamation, vbInformation)
End Sub

Private Function ContarChave(lo As ListObject, ByVal col As Long, ByVal chave As String) As Long
    If lo.ListRows.Count = 0 Then Exit Function
    ContarChave = Application.WorksheetFunction.CountIf(lo.ListColumns(col).DataBodyRange, chave)
End Function
