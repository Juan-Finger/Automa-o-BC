Attribute VB_Name = "modAtualizarBCs"
Option Explicit
Private Const TOL As Double = 0.05
'==========================================================================================
' Atualizar BCs - v21 (v8: desempenho; v9: PECLD; v10: contas liberadas; v11: exporta C_DIRETOS p/ operação; v12: volta do NOME; v13: clientes na Principal; v14: ocupação do Power BI, arredondada; cria na PARAMETROS as linhas de escolha que faltarem; v15: PECLD com Estorno do relatório do mês anterior e conferência com a A01; escolha das abas e partida da última cópia; tempos por etapa;
'   v16: exportação só do que falta identificar e 1 cópia de trabalho por BC, com versões; v17: % MO UNIDADE pelo quadro × salário médio do cargo; v18: clientes novos com receita entram na Principal; v18.1: corrige nome repetido ChaveDoc; v18.2: meses anteriores que faltam no BC só com parâmetro, nunca onde o BC tem linha sem conta; v19: salário médio do cargo por unidade, numa tabela só na Base; v20: conferência DRE × A01 por unidade, no fim da rodada, na volta da operação e avulsa em ConferirBCs; v21: visual da Base (OrganizarBase: aba INICIO, cores, PARAMETROS por assunto) e CONFERENCIA por tópicos; v21.1: sem impressora não para mais;
'   v21.2: exemplos de preenchimento (aba EXEMPLOS, coluna na PARAMETROS e dica na célula), larguras de coluna e texto longo sem cortar)
' Preenche as tabelas T_OutrasReceitas (aba OUTRAS RECEITAS) e C_Diretos (aba C_DIRETOS)
' de cada BC marcado na aba BCS com as linhas da unidade nas tabelas OUTRAS_RECEITAS e
' C_DIRETOS deste arquivo (Base_Plano_CD).
'
' Concilia por documento (Documento + Conta + Competência), só nas contas da aba CONTAS:
'   IGUAL: linhas do BC ficam como estão (rateio entre clientes e NOME preservados)
'   NOVO: linhas do Plano entram no fim da tabela (NOME em branco para preencher)
'   DIFERENTE: linhas do BC saem e entram as do Plano (NOME devolvido quando dá)
'   REMOVIDO: doc que não está mais no Plano sai do BC
' Linhas de outras contas, abas, fórmulas e tabelas dinâmicas não são tocadas.
' Principal (v13): só inclui os meses que faltam, copiando as linhas de clientes do último mês.
'
' Modo CÓPIA (padrão): o BC original não é alterado; mantém UMA cópia de trabalho por BC na pasta
' de saída, <nome com o AAMM do mês>_ATUALIZADO.xlsx (v16). A versão anterior vai para _versoes
' (guarda as últimas N). Modo ORIGINAL: copia o BC para a pasta de saída (backup) e salva por cima.
' Só usa recursos do próprio Excel/VBA (sem Shell, sem ADODB, sem CreateObject).
'==========================================================================================

Private Const COLS_PLANO As String = "Documento|Competência|Data de entrada|Natureza|Gerador|Valor|Unidade|Histórico|Código Conta|Conta|Código Centro de custo|Centro de custo|Projeto|Estrutura da conta gerencial|Nome da conta gerencial"
' posições na lista acima
Private Const P_DOC As Long = 1, P_COMP As Long = 2, P_DATA As Long = 3, P_VALOR As Long = 6
Private Const P_CONTA As Long = 9, P_ESTR As Long = 14

Private mNomes() As String          ' 1..15 nomes das colunas do Plano
Private mLog() As Variant           ' linhas do log (1..n, 1..11)
Private mNLog As Long
Private mModo As String, mPastaSaida As String, mCarimbo As String, mAgora As Date
Private mPastaBCs As String, mMes As String, mMesAuto As Boolean, mPastaBase As String
Private mLimComp As Long              ' 1º dia do mês seguinte ao do BC (0 = sem limite)
Private mIniComp As Long              ' 1º dia do 1º mês que pode ser alterado (0 = sem limite)
Private mIniTxt As String             ' o mesmo em AAAA.MM, para mensagens
Private mFontes As Collection         ' links externos abertos (ficam abertos até o fim da rodada)
Private mTempoBase As String          ' tempo de cada consulta da Base
Private mPCLD As ListObject           ' consulta PECLD da Base (opcional)
Private mLiberadas As String          ' ";unidade|conta;" que entram mesmo nunca usadas no BC
Private mExportar As Boolean          ' exportar a C_Diretos de cada BC para a operação (identificar clientes)
Private mExpIni As Long, mExpIniTxt As String, mPastaExp As String
Private mPrincipal As Boolean         ' incluir na Principal (RESULT_novo) os meses que faltam
Private mOcup As Collection           ' ocupação do Power BI: chave "unidade|mês" -> Array(nomes, valores, n, arquivo, data)
Private mOcupUnid As String           ' ";unidade;" das unidades com ocupação lida
Private mAbas As String               ' ";pecld;c_diretos;" = só essas abas; "" = todas
Private mUltCopia As Boolean          ' modo CÓPIA: partir da cópia de trabalho (o que já foi preenchido nela fica)
Private mVersoes As Long              ' versões anteriores da cópia de trabalho guardadas em _versoes
Private mExpSoPend As Boolean         ' exportar para a operação só o que falta identificar (v16)
' % MO UNIDADE (v17): quadro da Base agregado por unidade|mês|cliente
Private mQIdx As Collection           ' "unidade|mês|cliente" -> índice em mQ*
Private mQU() As String, mQM() As Long, mQCli() As String, mQQtd() As Double, mQCusto() As Double, mQN As Long
Private mQMIdx As Collection          ' "unidade|mês" -> índice em mQM*
Private mQMSemSal() As String, mQMInd() As Double, mQMN As Long
Private mQuadroUnid As String         ' ";unidade;" com quadro na Base
Private mMOPrincDe As Long            ' 1º dia do mês em que PESSOAS da Principal passa a ler o T_MOP (0 = não mexe)
Private mMOCriar As Boolean           ' criar aba/T_MOP nos BCs que não têm
Private mCliNovos As Boolean          ' incluir na Principal os clientes com receita e sem linha (v18)
Private mPreencherAnt As Boolean      ' preencher conta/mês anterior que falta no BC (v18.2; padrão NÃO)
Private mConfN As Long, mConf() As Variant   ' conferência DRE × A01 (v20): 1 linha por unidade
Private mDetN As Long, mDet() As Variant     ' conferência: detalhe por unidade, mês e linha da DRE
Private mConfTol As Double                   ' diferença mínima (R$) que aparece na conferência
Private Const CAB_CONF As String = "Unidade|Situação|Mês do BC|Linhas com diferença no mês|Diferença no mês (A01 - DRE)|Meses anteriores com diferença|O que falta (maiores diferenças do mês)|Arquivo conferido|Conferido em"
Private Const CAB_DET As String = "Unidade|Competência|Tópico|Linha da DRE|Rateio|A01|DRE|Diferença (A01 - DRE)|Causa provável"
' visual da Base (v21)
Private Const TIT_EXEMPLOS As String = "Exemplos de preenchimento"
Private Const TIT_INICIO As String = "Base Plano CD: Business Control dos CDs"
Private Const TOPICOS As String = "% de pessoas|ROL sem cliente|C_DIRETOS sem cliente|Conta fora da C_DIRETOS|PECLD|Ocupação|Classificação (=0)|Outros"
Private Const TOP_FAZER As String = "Preencher o % do mês até somar 100%|Preencher o NOME; se não existir, cadastrar|Enviar para a operação e importar a volta|Incluir a conta na exportação do Plano e na aba CONTAS|Comparar a aba PECLD do BC com a A01|Conferir se o mês soma 100%|Rever a fórmula ou a classificação|Ver a causa na CONFERENCIA_DETALHE"
Private Const TOP_ONDE As String = "BC: PESSOAS UNIDADE ou % MO UNIDADE|BC: ROL e NOMES_SAP|INICIO: passos 5 e 6|Base: CONTAS e PARAMETROS (Contas liberadas)|Base: LOG_BC, linhas de PECLD|BC: OCUPAÇÃO|Com o FP&A|BC: Principal"

Public Sub AtualizarBCs()
    Dim loBCS As ListObject, loOR As ListObject, loCD As ListObject, loROL As ListObject
    Dim contasOR As String, contasCD As String, contasROL As String
    Dim i As Long, nSel As Long, unidade As String, caminho As String, status As String
    Dim cU As Long, cArq As Long, cAtu As Long, cStatus As Long, cData As Long
    Dim calcAnt As XlCalculation, calcSalvarAnt As Boolean, t0 As Single, t1 As Single, tCons As Single, tEsp As Single, tBCs As Single

    mNomes = Split("|" & COLS_PLANO, "|")
    mAgora = Now
    mCarimbo = Format$(mAgora, "yyyymmdd_hhnn")
    If Not PrepararPastaBase() Then Exit Sub

    Set loBCS = AcharTabela(ThisWorkbook, "T_BCS")
    Set loOR = AcharTabelaBase("OUTRAS_RECEITAS")
    Set loCD = AcharTabelaBase("C_DIRETOS")
    Set mPCLD = AcharTabelaBase("PECLD")       ' opcional: sem a consulta PECLD, a aba PECLD dos BCs não é mexida
    Set loROL = AcharTabelaBase("ROL")          ' opcional: sem a consulta ROL, a aba ROL dos BCs não é mexida
    If loBCS Is Nothing Then MsgBox "Não achei a tabela T_BCS (aba BCS).", vbCritical: Exit Sub
    If loOR Is Nothing Or loCD Is Nothing Then
        MsgBox "Não achei as tabelas OUTRAS_RECEITAS e/ou C_DIRETOS deste arquivo." & vbLf & _
               "Monte as consultas (LEIA-ME) e carregue as duas como Tabela.", vbCritical
        Exit Sub
    End If

    mModo = UCase$(Trim$(ParamValor("Modo de gravação")))
    If mModo <> "ORIGINAL" Then mModo = "CÓPIA"
    ' pasta dos BCs do mês ({AAAA}, {AAAA.MM}, {AAMM})
    mPastaBCs = ResolverPastaBCs()
    If mPastaBCs <> "" Then
        If Dir$(mPastaBCs, vbDirectory) = "" Then
            MsgBox "A pasta dos BCs do mês " & mMes & " não existe:" & vbLf & mPastaBCs & vbLf & vbLf & _
                   "Confira 'Pasta dos BCs' e 'Mês dos BCs' na aba PARAMETROS.", vbCritical
            Exit Sub
        End If
    End If
    mPastaSaida = Absoluto(TrocarMarcadores(Trim$(ParamValor("Pasta de saída (cópias e backups)"))))
    If mPastaSaida = "" Then mPastaSaida = ThisWorkbook.Path & "\BCs_atualizados"
    If Right$(mPastaSaida, 1) <> "\" Then mPastaSaida = mPastaSaida & "\"
    If Not CriarPasta(mPastaSaida) Then MsgBox "Não consegui criar a pasta de saída:" & vbLf & mPastaSaida, vbCritical: Exit Sub

    cU = IdxCol(loBCS, "Unidade BC"): cArq = IdxCol(loBCS, "Arquivo do BC")
    cAtu = IdxCol(loBCS, "Atualizar"): cStatus = IdxCol(loBCS, "Status"): cData = IdxCol(loBCS, "Última atualização")
    If cU * cArq * cAtu * cStatus * cData = 0 Then MsgBox "A tabela T_BCS precisa das colunas Unidade BC, Arquivo do BC, Atualizar, Última atualização e Status.", vbCritical: Exit Sub
    If loBCS.DataBodyRange Is Nothing Then MsgBox "A tabela T_BCS está vazia.", vbExclamation: Exit Sub
    For i = 1 To loBCS.ListRows.Count
        If UCase$(Trim$(Txt(loBCS.DataBodyRange.Cells(i, cAtu).Value))) = "SIM" Then nSel = nSel + 1
    Next i
    If nSel = 0 Then MsgBox "Nenhum BC com Atualizar = SIM na aba BCS.", vbExclamation: Exit Sub

    DefinirLimiteComp
    GarantirParametros
    mAbas = LerAbas()
    mUltCopia = (mModo = "CÓPIA" And Left$(Norm(ParamValor("BC de partida (modo CÓPIA)")), 6) = "ultima")
    mVersoes = LerVersoes()
    mMOCriar = (Left$(UCase$(Trim$(ParamValor("% MO: criar a aba nos BCs sem T_MOP"))), 1) = "S")
    mMOPrincDe = MesParaData(NormMes(ParamValor("% MO: Principal usa o T_MOP a partir de (AAAA.MM)")))
    mExportar = False                         ' lido de novo do parâmetro a cada rodada
    If Not DefinirExportacao() Then Exit Sub
    If MsgBox("Atualizar " & nSel & " BC(s) com os dados deste arquivo?" & vbLf & vbLf & _
              IIf(mExportar, "Exporta a C_DIRETOS de " & IIf(mExpIniTxt = mMes, mMes, mExpIniTxt & " a " & mMes) & IIf(mExpSoPend, " (só o que falta identificar)", " (todas as linhas)") & " para a operação em:" & vbLf & mPastaExp & vbLf & vbLf, "") & _
              "Modo: " & mModo & IIf(mModo = "CÓPIA", " (os BCs originais não são alterados; 1 cópia de trabalho por BC, <BC>_ATUALIZADO, e as " & mVersoes & " versões anteriores em _versoes)", " (backup antes de salvar por cima)") & vbLf & _
              IIf(mModo = "CÓPIA", IIf(mUltCopia, "Parte da CÓPIA DE TRABALHO de cada BC (o que você já preencheu nela fica)", "Parte do BC ORIGINAL da pasta do mês (a cópia de trabalho atual vai para _versoes)") & vbLf, "") & _
              "Abas que podem mudar: " & AbasTxt() & vbLf & _
              IIf(mMOPrincDe > 0 And AbaLigada("% MO UNIDADE"), "ATENÇÃO: nos BCs com quadro, PESSOAS da Principal passa a ler o T_MOP a partir de " & Format$(CDate(mMOPrincDe), "mm/yyyy") & vbLf, "") & _
              IIf(mPastaBCs <> "", "BCs do mês " & mMes & IIf(mMesAuto, " (pasta mais recente)", "") & ":" & vbLf & mPastaBCs & vbLf, "") & _
              IIf(mIniTxt <> "", "Meses que podem mudar: " & IIf(mIniTxt = mMes, "só " & mMes, "de " & mIniTxt & " a " & mMes) & " (anteriores ficam como estão)" & vbLf, "") & _
              "Saída: " & mPastaSaida & vbLf & vbLf & _
              "Antes, este arquivo vai fazer Atualizar Tudo (leva alguns segundos).", vbOKCancel + vbQuestion, "Atualizar BCs") <> vbOK Then Exit Sub

    ' 1) atualiza as consultas deste arquivo
    PublicarMeses
    t0 = Timer
    If Not AtualizarConsultas() Then Exit Sub
    tCons = Timer - t0
    If ContarLinhas("EXCECOES") > 0 Then
        t1 = Timer
        If MsgBox("A aba EXCECOES tem " & ContarLinhas("EXCECOES") & " linha(s) (unidade sem de-para ou conta fora da lista)." & vbLf & _
                  "Essas linhas NÃO vão para os BCs. Continuar mesmo assim?", vbYesNo + vbExclamation) <> vbYes Then
            Application.StatusBar = False: Exit Sub
        End If
        tEsp = Timer - t1                         ' tempo parado na pergunta: não conta como processamento
    End If

    contasOR = ContasDoDestino("OUTRAS RECEITAS")
    contasCD = ContasDoDestino("C_DIRETOS")
    contasROL = ContasDoDestino("ROL")
    mLiberadas = LerLiberadas()
    mPrincipal = (Left$(UCase$(Trim$(ParamValor("Preencher clientes na Principal"))), 1) <> "N")    ' vazio ou SIM = preenche
    mCliNovos = (Left$(UCase$(Trim$(ParamValor("Principal: incluir clientes novos com receita"))), 1) <> "N")
    mPreencherAnt = (Left$(UCase$(Trim$(ParamValor("Preencher meses anteriores que faltam no BC"))), 1) = "S")

    ReDim mLog(1 To 11, 1 To 1): mNLog = 0
    IniciarConferencia
    AddLog "BASE", "", "", Empty, 0, 0, 0, 0, "Tempo das consultas (s): " & mTempoBase
    Set mFontes = New Collection
    calcAnt = Application.Calculation
    calcSalvarAnt = Application.CalculateBeforeSave
    ' manual a rodada inteira: voltar para automático a cada BC recalculava também os links abertos
    Application.Calculation = xlCalculationManual
    Application.CalculateBeforeSave = False
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Set mOcup = Nothing
    If AbaLigada("OCUPAÇÃO") Then                ' só lê os exports do Power BI se a aba OCUPAÇÃO vai ser mexida
        Application.StatusBar = "Lendo os arquivos de ocupação do Power BI..."
        t1 = Timer
        LerOcupacao
        AddLog "BASE", "", "", Empty, 0, 0, 0, 0, "Tempo da leitura da ocupação do Power BI (s): " & Format$(Timer - t1, "0")
    End If
    Set mQIdx = Nothing: mQuadroUnid = ";"
    If AbaLigada("% MO UNIDADE") Then LerQuadroMO     ' quadro de pessoas da Base (v17); sem quadro, não mexe no % MO
    On Error GoTo Falhou

    t1 = Timer
    For i = 1 To loBCS.ListRows.Count
        If UCase$(Trim$(Txt(loBCS.DataBodyRange.Cells(i, cAtu).Value))) = "SIM" Then
            unidade = Trim$(Txt(loBCS.DataBodyRange.Cells(i, cU).Value))
            caminho = ResolverArquivo(MontarCaminho(Txt(loBCS.DataBodyRange.Cells(i, cArq).Value)))
            Application.StatusBar = "Atualizando " & unidade & "..."
            status = AtualizarUmBC(unidade, caminho, loOR, loCD, loROL, contasOR, contasCD, contasROL)
            loBCS.DataBodyRange.Cells(i, cStatus).Value = status
            loBCS.DataBodyRange.Cells(i, cData).Value = mAgora
        End If
    Next i
    tBCs = Timer - t1
    AddLog "BASE", "", "", Empty, 0, 0, 0, 0, "Tempo total (s): consultas da Base " & Format$(tCons, "0") & " | BCs " & Format$(tBCs, "0") & _
           " | parado na pergunta da EXCECOES " & Format$(tEsp, "0") & " | rodada inteira " & Format$(Timer - t0, "0")

Limpeza:
    On Error Resume Next
    FecharFontes mFontes
    Application.CalculateBeforeSave = calcSalvarAnt
    Application.Calculation = calcAnt
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Application.StatusBar = False
    GravarLog
    GravarConferencia
    On Error GoTo 0
    ThisWorkbook.Worksheets("BCS").Activate
    MsgBox "Pronto em " & Format$((Timer - t0) / 60, "0.0") & " min" & IIf(tEsp > 5, " (" & Format$(tEsp / 60, "0.0") & " min parado na pergunta da EXCECOES)", "") & ". Veja a coluna Status na aba BCS e o detalhe por conta e mês na aba LOG_BC." & vbLf & _
           "Conferência DRE × A01 de cada unidade (o que falta para bater): aba CONFERENCIA." & vbLf & _
           IIf(mModo = "CÓPIA", "Os arquivos atualizados estão em: " & mPastaSaida, "Backups em: " & mPastaSaida), vbInformation, "Atualizar BCs"
    Exit Sub
Falhou:
    MsgBox "Erro inesperado: " & Err.Description, vbCritical
    Resume Limpeza
End Sub

'------------------------------------------------------------------------------------------
' Conferência DRE × A01 (v20). Para cada linha da DRE (coluna da Principal ligada à A01, sem os totais) e cada mês
' até o mês do BC: DRE = soma da coluna na Principal (o mesmo que a dinâmica da aba DRE atualizada) e A01 = o mês na A01.
' Diferença (A01 - DRE) acima da tolerância vai para a aba CONFERENCIA_DETALHE com a causa provável; a aba CONFERENCIA
' mostra tudo por unidade e tópico (v21). Só lê o BC. Roda no fim de cada BC em AtualizarBCs,
' na volta da operação (ImportarNomesOperacao) e sozinha em ConferirBCs.
Public Sub ConferirBCs()
    Dim loBCS As ListObject, i As Long, nSel As Long, unidade As String, caminho As String, arq As String
    Dim cU As Long, cArq As Long, cAtu As Long, calcAnt As XlCalculation, wb As Workbook, aberto As Boolean
    Dim t0 As Single, txtU As String, lista As String

    mAgora = Now
    If Not PrepararPastaBase() Then Exit Sub
    Set loBCS = AcharTabela(ThisWorkbook, "T_BCS")
    If loBCS Is Nothing Then MsgBox "Não achei a tabela T_BCS (aba BCS).", vbCritical: Exit Sub
    If loBCS.DataBodyRange Is Nothing Then MsgBox "A tabela T_BCS está vazia.", vbExclamation: Exit Sub
    mModo = UCase$(Trim$(ParamValor("Modo de gravação")))
    If mModo <> "ORIGINAL" Then mModo = "CÓPIA"
    mPastaBCs = ResolverPastaBCs()
    mPastaSaida = Absoluto(TrocarMarcadores(Trim$(ParamValor("Pasta de saída (cópias e backups)"))))
    If mPastaSaida = "" Then mPastaSaida = ThisWorkbook.Path & "\BCs_atualizados"
    If Right$(mPastaSaida, 1) <> "\" Then mPastaSaida = mPastaSaida & "\"
    DefinirLimiteComp
    GarantirParametros
    cU = IdxCol(loBCS, "Unidade BC"): cArq = IdxCol(loBCS, "Arquivo do BC"): cAtu = IdxCol(loBCS, "Atualizar")
    If cU * cArq * cAtu = 0 Then MsgBox "A tabela T_BCS precisa das colunas Unidade BC, Arquivo do BC e Atualizar.", vbCritical: Exit Sub
    For i = 1 To loBCS.ListRows.Count
        If UCase$(Trim$(Txt(loBCS.DataBodyRange.Cells(i, cAtu).Value))) = "SIM" Then nSel = nSel + 1
    Next i
    If nSel = 0 Then MsgBox "Nenhum BC com Atualizar = SIM na aba BCS.", vbExclamation: Exit Sub
    If MsgBox("Conferir DRE × A01 de " & nSel & " BC(s), sem atualizar nada?" & vbLf & vbLf & _
              IIf(mModo = "CÓPIA", "Confere a cópia de trabalho de cada BC em: " & mPastaSaida, "Confere o próprio BC da pasta do mês") & vbLf & _
              "O BC é aberto só para leitura, recalculado na memória e fechado SEM salvar. BC já aberto: confere o que está na tela." & vbLf & _
              "Meses: até " & mMes & ". Resultado nas abas CONFERENCIA e CONFERENCIA_DETALHE (só destas unidades).", _
              vbOKCancel + vbQuestion, "Conferir BCs") <> vbOK Then Exit Sub

    ReDim mLog(1 To 11, 1 To 1): mNLog = 0
    IniciarConferencia
    Set mFontes = New Collection
    t0 = Timer
    calcAnt = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False: Application.EnableEvents = False: Application.DisplayAlerts = False
    On Error GoTo Falhou
    For i = 1 To loBCS.ListRows.Count
        If UCase$(Trim$(Txt(loBCS.DataBodyRange.Cells(i, cAtu).Value))) = "SIM" Then
            unidade = Trim$(Txt(loBCS.DataBodyRange.Cells(i, cU).Value))
            caminho = ResolverArquivo(MontarCaminho(Txt(loBCS.DataBodyRange.Cells(i, cArq).Value)))
            Application.StatusBar = "Conferindo DRE × A01: " & unidade & "..."
            arq = ArquivoConferir(caminho)
            If arq = "" Then
                AddConf unidade, "NÃO CONFERIDO", Empty, 0, 0, "", "arquivo não encontrado: " & caminho, ""
                txtU = "arquivo não encontrado"
            Else
                Set wb = ArquivoAberto(arq): aberto = Not (wb Is Nothing)
                If Not aberto Then Set wb = Workbooks.Open(Filename:=arq, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
                AbrirFontes wb, mFontes
                RecalcularBC wb
                txtU = ConferirDRE(wb, unidade, arq & IIf(aberto, " (aberto: conferido como está na tela)", ""))
                If Not aberto Then wb.Close SaveChanges:=False
                Set wb = Nothing
            End If
            lista = lista & vbLf & unidade & ": " & txtU
        End If
    Next i
Limpeza:
    On Error Resume Next
    If Not wb Is Nothing And Not aberto Then wb.Close SaveChanges:=False
    FecharFontes mFontes
    Application.Calculation = calcAnt
    Application.ScreenUpdating = True: Application.EnableEvents = True: Application.DisplayAlerts = True
    Application.StatusBar = False
    GravarConferencia
    ThisWorkbook.Worksheets("CONFERENCIA").Activate
    On Error GoTo 0
    MsgBox "Conferência DRE × A01 pronta em " & Format$((Timer - t0) / 60, "0.0") & " min:" & vbLf & lista & vbLf & vbLf & _
           "O que falta, por linha e mês: aba CONFERENCIA_DETALHE.", vbInformation, "Conferir BCs"
    Exit Sub
Falhou:
    MsgBox "Erro inesperado: " & Err.Description, vbCritical
    Resume Limpeza
End Sub

' arquivo a conferir: modo CÓPIA = cópia de trabalho (sem ela, a cópia antiga mais recente; sem nenhuma, o original)
Private Function ArquivoConferir(caminho As String) As String
    Dim nomeArq As String, f As String
    If caminho = "" Then Exit Function
    nomeArq = Mid$(caminho, InStrRev(caminho, "\") + 1)
    If mModo = "CÓPIA" Then
        f = mPastaSaida & NomeTrabalho(nomeArq)
        If Dir$(f) <> "" Then ArquivoConferir = f: Exit Function
        f = UltimoAtualizado(nomeArq)
        If f <> "" Then ArquivoConferir = f: Exit Function
    End If
    If Dir$(caminho) <> "" Then ArquivoConferir = caminho
End Function

Private Sub IniciarConferencia()
    mConfN = 0: mDetN = 0
    ReDim mConf(1 To 9, 1 To 1): ReDim mDet(1 To 9, 1 To 1)
    mConfTol = NumOuZero(ParamValor("Conferência DRE × A01: tolerância (R$)"))
    If mConfTol <= 0 Then mConfTol = 1
End Sub

Private Sub AddConf(unidade As String, situacao As String, mes As Variant, nLin As Long, dif As Double, ant As String, falta As String, arquivo As String)
    mConfN = mConfN + 1
    ReDim Preserve mConf(1 To 9, 1 To mConfN)
    mConf(1, mConfN) = unidade: mConf(2, mConfN) = situacao: mConf(3, mConfN) = mes: mConf(4, mConfN) = nLin
    mConf(5, mConfN) = dif: mConf(6, mConfN) = ant: mConf(7, mConfN) = falta: mConf(8, mConfN) = arquivo: mConf(9, mConfN) = Now
End Sub

Private Sub AddDet(unidade As String, mes As Long, linha As String, rateio As String, av As Double, dv As Double, causa As String)
    mDetN = mDetN + 1
    ReDim Preserve mDet(1 To 9, 1 To mDetN)
    mDet(1, mDetN) = unidade: mDet(2, mDetN) = CDate(mes): mDet(3, mDetN) = TopicoDaCausa(causa): mDet(4, mDetN) = linha: mDet(5, mDetN) = rateio
    mDet(6, mDetN) = av: mDet(7, mDetN) = dv: mDet(8, mDetN) = av - dv: mDet(9, mDetN) = causa
End Sub

' índice (1 a 12) do mês m nas colunas da A01; 0 = fora
Private Function MesIdx(mesA() As Long, m As Long) As Long
    Dim k As Long
    If m = 0 Then Exit Function
    For k = 1 To 12
        If mesA(k) = m Then MesIdx = k: Exit Function
    Next k
End Function

Private Function ConferirDRE(wb As Workbook, unidade As String, arquivo As String) As String
    Dim lo As ListObject, ws As Worksheet, wa As Worksheet, lt As ListObject, v As Variant, a As Variant, x As Variant
    Dim nL As Long, lCol() As Long, lNome() As String, lForm() As String, lTipo() As String, lLinA() As Long, lFolha() As Boolean
    Dim linA As New Collection, chaves As New Collection, semCli As New Collection, chSem As New Collection, totCD As New Collection
    Dim i As Long, j As Long, k As Long, L As Long, L2 As Long, r As Long, hdr As Long, c0 As Long, km As Long
    Dim iC As Long, iK As Long, iCli As Long, iPes As Long, iV As Long, iCat As Long, iNg As Long, iTp As Long
    Dim mesA(1 To 12) As Long, mesBC As Long, soma() As Double, nLinMes(1 To 12) As Long, pes(1 To 12) As Double, temMulti(1 To 12) As Boolean
    Dim av As Double, dv As Double, d As Double, f As String, s As String, causa As String, msg As String
    Dim nCur As Long, somaCur As Double, nAnt(1 To 12) As Long, antTxt As String, nErrA As Long
    Dim curTxt() As String, curAbs() As Double, falta As String, best As Long, nTop As Long, situacao As String

    On Error GoTo Falhou
    Set lo = AcharTabela(wb, "RESULT_novo")
    If lo Is Nothing Then msg = "o BC não tem a tabela RESULT_novo (Principal)": GoTo SemConferir
    If lo.DataBodyRange Is Nothing Then msg = "a Principal está vazia": GoTo SemConferir
    Set ws = lo.Parent: hdr = lo.HeaderRowRange.Row: c0 = lo.Range.Column
    If hdr < 3 Then msg = "a Principal não tem as linhas 1 e 2 (nº da linha da A01 e rateio) acima do cabeçalho": GoTo SemConferir
    On Error Resume Next
    Set wa = wb.Worksheets("A01")
    On Error GoTo Falhou
    If wa Is Nothing Then msg = "o BC não tem a aba A01": GoTo SemConferir
    a = wa.Range("A1:M400").Value
    For k = 1 To 12: mesA(k) = PrimeiroDia(a(1, k + 1)): Next k
    For r = 2 To UBound(a, 1)
        If Not IsError(a(r, 1)) Then
            s = Norm(Txt(a(r, 1)))
            If s <> "" Then GuardarSeNovo linA, s, r          ' nome repetido na A01: vale o 1º (como o PROCV da DRE)
        End If
    Next r
    If mLimComp > 0 Then mesBC = CLng(DateSerial(Year(mLimComp), Month(mLimComp) - 1, 1))
    If mesBC = 0 Then
        For k = 1 To 12
            If mesA(k) > mesBC Then mesBC = mesA(k)
        Next k
    End If

    ' linhas da DRE: colunas da Principal com fórmula na linha 1 (nº da linha da A01) e nome que existe na A01
    ReDim lCol(1 To lo.ListColumns.Count): ReDim lNome(1 To lo.ListColumns.Count): ReDim lForm(1 To lo.ListColumns.Count)
    ReDim lTipo(1 To lo.ListColumns.Count): ReDim lLinA(1 To lo.ListColumns.Count): ReDim lFolha(1 To lo.ListColumns.Count)
    For j = 1 To lo.ListColumns.Count
        s = Trim$(lo.ListColumns(j).Name)
        If ws.Cells(hdr - 2, c0 + j - 1).HasFormula And s <> "" Then
            If Existe(linA, Norm(s)) Then
                nL = nL + 1
                lCol(nL) = j: lNome(nL) = s: lLinA(nL) = linA(Norm(s))
                lTipo(nL) = Trim$(Txt(ws.Cells(hdr - 1, c0 + j - 1).Value))
                lForm(nL) = UCase$(CStr(lo.ListColumns(j).DataBodyRange.Cells(1, 1).Formula))
            End If
        End If
    Next j
    If nL = 0 Then msg = "nenhuma coluna da Principal ligada à A01 (linha 1 com o nº da linha da A01)": GoTo SemConferir
    ' total (soma de outras linhas, ex.: RECEITA BRUTA, CSP - FIXA) fica fora: a diferença aparece nas linhas de baixo
    For L = 1 To nL
        f = lForm(L): lFolha(L) = True
        If InStr(f, "SUMIF") = 0 And InStr(f, "LOOKUP") = 0 And InStr(f, "OFFSET") = 0 And InStr(f, "INDEX(") = 0 Then
            For L2 = 1 To nL
                If L2 <> L Then
                    s = UCase$(lNome(L2))
                    If InStr(f, "[" & s & "]") > 0 Or InStr(f, "@" & s & "]") > 0 Then lFolha(L) = False: Exit For
                End If
            Next L2
        End If
    Next L

    ' Principal: soma por linha e mês, CHAVEs, PESSOAS e MULTILOG por mês
    v = lo.DataBodyRange.Value
    iC = IdxCol(lo, "COMPETENCIA"): iK = IdxCol(lo, "CHAVE"): iCli = IdxCol(lo, "CLIENTE"): iPes = IdxCol(lo, "PESSOAS")
    If iC = 0 Or iK = 0 Then msg = "a Principal não tem as colunas COMPETENCIA e CHAVE": GoTo SemConferir
    ReDim soma(1 To nL, 1 To 12)
    For i = 1 To UBound(v, 1)
        s = LCase$(Trim$(Txt(v(i, iK))))
        If s <> "" Then GuardarSeNovo chaves, s, True
        km = MesIdx(mesA, PrimeiroDia(v(i, iC)))
        If km > 0 Then
            nLinMes(km) = nLinMes(km) + 1
            If iPes > 0 Then pes(km) = pes(km) + NumOuZero(v(i, iPes))
            If iCli > 0 Then
                If UCase$(Trim$(Txt(v(i, iCli)))) = "MULTILOG" Then temMulti(km) = True
            End If
            For L = 1 To nL
                soma(L, km) = soma(L, km) + NumOuZero(v(i, lCol(L)))
            Next L
        End If
    Next i

    ' lançamentos da C_Diretos e da ROL cuja CHAVE não está na Principal (não chegam a cliente nenhum)
    Set lt = AcharTabela(wb, "C_Diretos")
    If Not lt Is Nothing Then
        If Not lt.DataBodyRange Is Nothing Then
            iC = IdxCol(lt, "Competência"): iV = IdxCol(lt, "Valor"): iK = IdxCol(lt, "CHAVE"): iCat = IdxCol(lt, "CSP - VARIAVEL"): iCli = IdxCol(lt, "CLIENTE")
            If iC * iV * iK * iCat > 0 Then
                v = lt.DataBodyRange.Value
                For i = 1 To UBound(v, 1)
                    km = MesIdx(mesA, PrimeiroDia(v(i, iC)))
                    If km > 0 Then
                        s = UCase$(Trim$(Txt(v(i, iCat)))) & "|" & km
                        SomarEm totCD, s, NumOuZero(v(i, iV))
                        If Not Existe(chaves, LCase$(Trim$(Txt(v(i, iK))))) Then
                            x = ""
                            If iCli > 0 Then x = UCase$(Trim$(Txt(v(i, iCli))))
                            Somar semCli, chSem, IIf(x = "INDIRETO", "IND|", "CD|") & s, NumOuZero(v(i, iV))
                        End If
                    End If
                Next i
            End If
        End If
    End If
    Set lt = AcharTabela(wb, "T_ROL|_RAZAO|_ROL")
    If Not lt Is Nothing Then
        If Not lt.DataBodyRange Is Nothing Then
            iC = IdxCol(lt, "Competência"): iV = IdxCol(lt, "Valor"): iK = IdxCol(lt, "CHAVE")
            iNg = IdxCol(lt, "Nome da conta gerencial"): iTp = IdxCol(lt, "TIPO")
            If iC * iV * iK > 0 Then
                v = lt.DataBodyRange.Value
                For i = 1 To UBound(v, 1)
                    km = MesIdx(mesA, PrimeiroDia(v(i, iC)))
                    If km > 0 Then
                        If Not Existe(chaves, LCase$(Trim$(Txt(v(i, iK))))) Then
                            s = ""
                            If iTp > 0 Then
                                Select Case UCase$(Trim$(Txt(v(i, iTp))))
                                    Case "CAN": s = "CANCELAMENTO"
                                    Case "TRI": s = "TRIBUTOS"
                                    Case "DES": s = "DESCONTO E ABATIMENTOS"
                                End Select
                            End If
                            If s = "" And iNg > 0 Then s = UCase$(Trim$(Txt(v(i, iNg))))
                            Somar semCli, chSem, "ROL|" & s & "|" & km, NumOuZero(v(i, iV))
                        End If
                    End If
                Next i
            End If
        End If
    End If

    ' diferença por linha e mês (do mês do BC para trás)
    ReDim curTxt(1 To nL + 1): ReDim curAbs(1 To nL + 1)
    For km = 12 To 1 Step -1
        If mesA(km) > 0 And mesA(km) <= mesBC Then
            For L = 1 To nL
                If lFolha(L) Then
                    x = a(lLinA(L), km + 1)
                    If IsError(x) Then
                        If mesA(km) = mesBC Then nErrA = nErrA + 1
                    Else
                        av = NumOuZero(x): dv = soma(L, km): d = av - dv
                        If Abs(d) > mConfTol Then
                            causa = CausaDRE(lForm(L), lTipo(L), lNome(L), km, av, dv, nLinMes(km), pes(km), temMulti(km), semCli, totCD)
                            AddDet unidade, mesA(km), lNome(L), lTipo(L), av, dv, causa
                            If mesA(km) = mesBC Then
                                nCur = nCur + 1: somaCur = somaCur + d
                                curTxt(nCur) = lNome(L) & " (" & Format$(d, "#,##0.00") & "): " & causa: curAbs(nCur) = Abs(d)
                            Else
                                nAnt(km) = nAnt(km) + 1
                            End If
                        End If
                    End If
                End If
            Next L
        End If
    Next km
    For km = 1 To 12
        If nAnt(km) > 0 Then antTxt = antTxt & IIf(antTxt = "", "", ", ") & Format$(CDate(mesA(km)), "mm/yyyy") & " (" & nAnt(km) & ")"
    Next km
    ' o que falta: as 5 maiores diferenças do mês
    For nTop = 1 To 5
        best = 0
        For L = 1 To nCur
            If curAbs(L) >= 0 Then
                If best = 0 Then
                    best = L
                ElseIf curAbs(L) > curAbs(best) Then
                    best = L
                End If
            End If
        Next L
        If best = 0 Then Exit For
        falta = falta & IIf(falta = "", "", " | ") & curTxt(best): curAbs(best) = -1
    Next nTop
    If nCur > 5 Then falta = falta & " | e mais " & nCur - 5 & " linha(s): ver CONFERENCIA_DETALHE"
    If nErrA > 0 Then falta = "A01 com erro em " & nErrA & " linha(s) do mês (o link da A01 não abriu?)" & IIf(falta = "", "", " | ") & falta
    situacao = IIf(nErrA > 0, "A01 COM ERRO", IIf(nCur = 0, "FECHADO", "PENDENTE"))
    AddConf unidade, situacao, CDate(mesBC), nCur, somaCur, antTxt, falta, arquivo
    ConferirDRE = "DRE × A01 " & Format$(CDate(mesBC), "mm/yyyy") & ": " & IIf(situacao = "PENDENTE", "PENDENTE, " & nCur & " linha(s) com diferença (aba CONFERENCIA)", situacao) & _
                  IIf(antTxt <> "", "; meses anteriores com diferença: " & antTxt, "")
    Exit Function
SemConferir:
    AddConf unidade, "NÃO CONFERIDO", Empty, 0, 0, "", msg, arquivo
    ConferirDRE = "DRE × A01 não conferida: " & msg
    Exit Function
Falhou:
    msg = Err.Description
    Resume Erro2
Erro2:
    On Error Resume Next
    AddConf unidade, "NÃO CONFERIDO", Empty, 0, 0, "", "erro na conferência: " & msg, arquivo
    ConferirDRE = "DRE × A01 não conferida (erro: " & msg & ")"
End Function

' causa provável da diferença de uma linha da DRE num mês, pela fórmula da coluna na Principal
Private Function CausaDRE(f As String, tipo As String, nome As String, km As Long, av As Double, dv As Double, nLin As Long, _
                          pesMes As Double, multi As Boolean, semCli As Collection, totCD As Collection) As String
    Dim c As String, x As Variant, k As String, t As Double, pct As String, temPes As Boolean, temROL As Boolean, temPCLD As Boolean
    k = UCase$(Trim$(nome)) & "|" & km
    If av <> 0 Then pct = Format$(dv / av, "0.0%") Else pct = "-"
    If nLin = 0 Then CausaDRE = "a Principal não tem linhas deste mês": Exit Function
    temPes = (InStr(f, "[PESSOAS]") > 0 Or InStr(f, "@PESSOAS]") > 0)
    temROL = (InStr(f, "T_ROL[") > 0 Or InStr(f, "_RAZAO[") > 0 Or InStr(f, "_ROL[") > 0)
    temPCLD = (InStr(f, "PCLD") > 0 Or InStr(f, "PECLD") > 0)
    If temPCLD Then c = c & "; PECLD: a aba PECLD não bate com a A01 neste mês (ver a conferência PECLD no LOG_BC)"
    If InStr(f, "C_DIRETOS[") > 0 Then
        If Existe(semCli, "CD|" & k) Then
            x = semCli("CD|" & k)
            c = c & "; C_DIRETOS: " & x(0) & " lançamento(s) sem cliente na Principal (" & Format$(x(1), "#,##0.00") & ")"
        End If
        If Not temPes And Existe(semCli, "IND|" & k) Then
            x = semCli("IND|" & k)
            c = c & "; C_DIRETOS: " & x(0) & " lançamento(s) INDIRETO, que esta coluna não rateia (" & Format$(x(1), "#,##0.00") & ")"
        End If
        If Not temPCLD And InStr(f, "A01") = 0 And Not temROL Then
            t = 0
            If Existe(totCD, k) Then t = totCD(k)
            If Abs(av - t) > mConfTol Then c = c & "; a C_DIRETOS tem " & Format$(t, "#,##0.00") & " desta linha no mês e a A01 " & _
                                                 Format$(av, "#,##0.00") & ": faltam lançamentos na aba (conta fora das CONTAS da C_DIRETOS ou de 'Contas liberadas sem histórico'?)"
        End If
    End If
    If temROL And Existe(semCli, "ROL|" & k) Then
        x = semCli("ROL|" & k)
        c = c & "; ROL: " & x(0) & " lançamento(s) sem cliente na Principal (" & Format$(x(1), "#,##0.00") & ")"
    End If
    If temPes And Abs(pesMes - 1) > 0.0005 Then c = c & "; PESSOAS da Principal soma " & Format$(pesMes, "0.0%") & " no mês" & _
                                                    IIf(Abs(pesMes) < 0.0005, " (falta o % de pessoas do mês: % MO UNIDADE / PESSOAS UNIDADE)", "")
    If InStr(f, "MULTILOG") > 0 And Not multi Then c = c & "; a Principal não tem a linha MULTILOG neste mês"
    If Replace(f, " ", "") = "=0" Or f = "0" Or f = "" Then c = c & "; a coluna da Principal é =0 (" & IIf(tipo = "", "sem rateio", "rateio " & tipo) & _
                                                             ") e a A01 tem valor: rever a fórmula ou a classificação com o FP&A"
    ' sem causa direta: o % do rateio do mês não fecha 100%
    If c = "" And InStr(f, "OCUPA") > 0 Then c = "; o rateio de ocupação soma " & pct & " no mês (confira a aba OCUPAÇÃO do mês)"
    If c = "" And InStr(f, "ROL DO M") > 0 Then c = "; o rateio pela ROL soma " & pct & " no mês"
    If c = "" And InStr(f, "A01") > 0 Then c = "; o rateio da A01 soma " & pct & " no mês"
    If c = "" Then c = "; sem causa identificada: confira a fórmula desta coluna na Principal"
    CausaDRE = Mid$(c, 3)
End Function

' grava a T_CONF (CONFERENCIA_DADOS, oculta) e a T_CONF_DET (CONFERENCIA_DETALHE): troca só as linhas das unidades
' conferidas agora. Depois monta a aba CONFERENCIA, que mostra as duas por tópico (v21).
Private Sub GravarConferencia()
    Dim lo As ListObject, unids As String, i As Long
    If mConfN = 0 Then Exit Sub
    On Error GoTo Falhou
    unids = ";"
    For i = 1 To mConfN
        unids = unids & Norm(CStr(mConf(1, i))) & ";"
    Next i
    SepararDadosConf
    Set lo = TabelaConferencia("CONFERENCIA_DADOS", "T_CONF", CAB_CONF, "Dados da aba CONFERENCIA (1 linha por unidade). Não mexer.")
    TrocarLinhas lo, unids, mConf, mConfN
    PrepararDetalhe
    Set lo = TabelaConferencia("CONFERENCIA_DETALHE", "T_CONF_DET", CAB_DET, "Diferença A01 - DRE por linha da DRE e mês (a DRE é a soma da Principal).")
    TrocarLinhas lo, unids, mDet, mDetN
    MontarPainelConf
    Exit Sub
Falhou:
    MsgBox "Não consegui gravar a conferência na Base: " & Err.Description, vbExclamation, "Conferência"
End Sub

Private Function TabelaConferencia(aba As String, nomeTab As String, cab As String, titulo As String) As ListObject
    Dim ws As Worksheet, lo As ListObject, c() As String
    Set lo = AcharTabela(ThisWorkbook, nomeTab)
    If Not lo Is Nothing Then Set TabelaConferencia = lo: Exit Function
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(aba)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = aba
    End If
    c = Split(cab, "|")
    ws.Range("A1").Value = titulo: ws.Range("A1").Font.Bold = True
    ws.Range("A3").Resize(1, UBound(c) + 1).Value = c
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A3").Resize(2, UBound(c) + 1), , xlYes)
    lo.Name = nomeTab: lo.TableStyle = "TableStyleLight9"
    ws.Range("A3").Resize(1, UBound(c) + 1).EntireColumn.ColumnWidth = 16
    Set TabelaConferencia = lo
End Function

' troca as linhas das unidades em unids (";unid;unid;" com Norm) pelas novas (novos: colunas × linhas)
Private Sub TrocarLinhas(lo As ListObject, unids As String, novos As Variant, nNovos As Long)
    Dim v As Variant, nc As Long, n0 As Long, i As Long, j As Long, nK As Long, arr() As Variant
    nc = lo.ListColumns.Count
    If Not lo.DataBodyRange Is Nothing Then
        n0 = lo.ListRows.Count
        v = lo.DataBodyRange.Value
    End If
    ReDim arr(1 To n0 + nNovos + 1, 1 To nc)
    For i = 1 To n0
        If Trim$(Txt(v(i, 1))) <> "" And InStr(unids, ";" & Norm(Txt(v(i, 1))) & ";") = 0 Then
            nK = nK + 1
            For j = 1 To nc: arr(nK, j) = v(i, j): Next j
        End If
    Next i
    For i = 1 To nNovos
        nK = nK + 1
        For j = 1 To nc
            If j <= UBound(novos, 1) Then arr(nK, j) = novos(j, i)
        Next j
    Next i
    If nK = 0 Then nK = 1
    lo.Resize lo.HeaderRowRange.Resize(nK + 1)
    If n0 > nK Then lo.HeaderRowRange.Offset(nK + 1).Resize(n0 - nK).Clear
    lo.DataBodyRange.Value = arr
End Sub

'------------------------------------------------------------------------------------------
' Visual da Base (v21)
' OrganizarBase: aba INICIO (situação, passo a passo com botões e lista das abas com link), abas em 4 grupos de cor,
' cabeçalho com "INÍCIO" em cada aba, PARAMETROS por assunto e consultas ocultas. Não muda dados, nomes de abas nem
' valores de parâmetros. Pode rodar de novo a qualquer momento (ex.: depois de criar uma aba).
Public Sub OrganizarBase()
    Dim info As Collection, ws As Worksheet, x As Variant, pasta As String, copia As String, erros As String, i As Long
    Dim ordem As Variant, k As Long, ultima As Worksheet, wsI As Worksheet

    If Not PrepararPastaBase() Then Exit Sub
    If ThisWorkbook.ProtectStructure Then MsgBox "A estrutura desta pasta de trabalho está protegida: desproteja e rode de novo.", vbExclamation: Exit Sub
    Set wsI = AbaPorNome("INICIO")
    If Not wsI Is Nothing Then
        If Txt(wsI.Range("B1").Value) <> TIT_INICIO And Application.WorksheetFunction.CountA(wsI.Cells) > 0 Then
            MsgBox "Já existe uma aba INICIO que não foi criada por esta macro. Renomeie essa aba e rode de novo.", vbExclamation: Exit Sub
        End If
    End If
    pasta = mPastaBase & "\_backup_Base\"
    copia = pasta & SemExtensao(ThisWorkbook.Name) & "_" & Format$(Now, "yyyymmdd_hhnnss") & Extensao(ThisWorkbook.Name)
    If MsgBox("Organizar o visual desta Base?" & vbLf & vbLf & _
              "Cria a aba INICIO, separa as abas por cor, agrupa a PARAMETROS por assunto e oculta as consultas." & vbLf & _
              "Dados, nomes das abas e valores dos parâmetros não mudam." & vbLf & vbLf & _
              "Antes, guarda uma cópia da Base em:" & vbLf & pasta, vbOKCancel + vbQuestion, "Organizar a Base") <> vbOK Then Exit Sub
    On Error GoTo SemCopia
    If Not CriarPasta(pasta) Then Err.Raise vbObjectError + 521, , "não consegui criar a pasta"
    ThisWorkbook.SaveCopyAs copia
    On Error GoTo Falhou

    mAgora = Now
    Application.ScreenUpdating = False: Application.EnableEvents = False: Application.DisplayAlerts = False
    ResolverPastaBCs
    GarantirParametros
    If Not OrganizarParametros() Then erros = erros & vbLf & "PARAMETROS: não consegui agrupar por assunto (a aba continua funcionando)"
    If wsI Is Nothing Then                                   ' antes do painel, que tem o link para ela
        Set wsI = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Sheets(1))
        wsI.Name = "INICIO"
    End If
    PrepararDetalhe
    MontarPainelConf
    MontarExemplos
    PorDicasColunas

    Set info = InfoAbas()
    For Each x In info
        Set ws = ThisWorkbook.Worksheets(CStr(x(0)))
        If Norm(ws.Name) <> "conferencia" And Norm(ws.Name) <> "exemplos" And x(1) <> "O" And x(1) <> "X" Then      ' aba que não é da automação fica como está
            If Not CabecalhoAba(ws, CStr(x(1)), CStr(x(2))) Then erros = erros & vbLf & ws.Name & ": não consegui colocar o cabeçalho (aba protegida?)"
        End If
    Next x
    Set wsI = MontarInicio(info)

    ' ordem: INICIO, você preenche, resultado, cadastros, outras, consultas
    If wsI.Index > 1 Then wsI.Move Before:=ThisWorkbook.Sheets(1)
    Set ultima = wsI
    ordem = Array("V", "R", "C", "O", "D", "X")
    For k = 0 To 5
        For Each x In info
            If x(1) = ordem(k) Then
                Set ws = ThisWorkbook.Worksheets(CStr(x(0)))
                ws.Visible = xlSheetVisible
                ws.Move After:=ultima
                Set ultima = ws
            End If
        Next x
    Next k
    wsI.Activate
    wsI.Range("A1").Select
    For Each x In info
        If x(1) = "D" Or x(1) = "X" Then ThisWorkbook.Worksheets(CStr(x(0))).Visible = xlSheetHidden
    Next x
Limpeza:
    Application.ScreenUpdating = True: Application.EnableEvents = True: Application.DisplayAlerts = True
    If i = 0 Then
        MsgBox "Base organizada. Comece pela aba INICIO." & vbLf & vbLf & "Confira e salve a Base. Cópia de antes:" & vbLf & copia & _
               IIf(erros = "", "", vbLf & vbLf & "Atenção:" & erros), vbInformation, "Organizar a Base"
    End If
    Exit Sub
SemCopia:
    MsgBox "Não guardei a cópia da Base (" & Err.Description & "), então não mudei nada.", vbCritical, "Organizar a Base"
    Exit Sub
Falhou:
    i = 1
    MsgBox "Erro ao organizar: " & Err.Description & vbLf & vbLf & "Feche a Base SEM salvar para voltar ao que era. Cópia de antes:" & vbLf & copia, vbCritical, "Organizar a Base"
    Resume Limpeza
End Sub

' mostra ou oculta as abas de consulta (grupo cinza)
Public Sub MostrarAbasDados()
    Dim ws As Worksheet, mostrar As Boolean, ini As Worksheet
    Set ini = AbaPorNome("INICIO")
    If ini Is Nothing Then MsgBox "Rode OrganizarBase primeiro.", vbExclamation: Exit Sub
    For Each ws In ThisWorkbook.Worksheets
        If ws.Tab.Color = CorGrupo("D") And Norm(ws.Name) <> "conferencia_dados" And ws.Visible <> xlSheetVisible Then mostrar = True
    Next ws
    If Not mostrar Then ini.Activate
    For Each ws In ThisWorkbook.Worksheets
        If ws.Tab.Color = CorGrupo("D") And Norm(ws.Name) <> "conferencia_dados" Then ws.Visible = IIf(mostrar, xlSheetVisible, xlSheetHidden)
    Next ws
End Sub

' abre a CONFERENCIA_DETALHE só com a unidade escolhida na CONFERENCIA
Public Sub VerDetalheUnidade()
    Dim ws As Worksheet, lo As ListObject, u As String, r As Long
    Set ws = AbaPorNome("CONFERENCIA")
    Set lo = AcharTabela(ThisWorkbook, "T_CONF_DET")
    If ws Is Nothing Or lo Is Nothing Then MsgBox "Rode ConferirBCs primeiro.", vbExclamation: Exit Sub
    For r = 9 To 200
        If Txt(ws.Cells(r, 1).Value) = "Unidade escolhida" Then u = Trim$(Txt(ws.Cells(r, 2).Value)): Exit For
    Next r
    If u = "" Then Exit Sub
    LimparFiltroTab lo
    lo.Range.AutoFilter Field:=IdxCol(lo, "Unidade"), Criteria1:=u
    lo.Parent.Activate
End Sub

Private Function AbaPorNome(nome As String) As Worksheet
    On Error Resume Next
    Set AbaPorNome = ThisWorkbook.Worksheets(nome)
    On Error GoTo 0
End Function

Private Sub LimparFiltroTab(lo As ListObject)
    On Error Resume Next
    If lo.ShowAutoFilter Then
        If lo.AutoFilter.FilterMode Then lo.AutoFilter.ShowAllData
    End If
    On Error GoTo 0
End Sub

Private Function CorGrupo(g As String) As Long
    Select Case g
        Case "V": CorGrupo = RGB(47, 111, 178)
        Case "R": CorGrupo = RGB(46, 139, 98)
        Case "C": CorGrupo = RGB(183, 121, 31)
        Case "D": CorGrupo = RGB(124, 135, 148)
        Case Else: CorGrupo = RGB(90, 90, 110)
    End Select
End Function

Private Function CorClara(g As String) As Long
    Select Case g
        Case "V": CorClara = RGB(232, 240, 249)
        Case "R": CorClara = RGB(231, 244, 238)
        Case "C": CorClara = RGB(251, 243, 228)
        Case Else: CorClara = RGB(238, 241, 244)
    End Select
End Function

Private Function NomeGrupo(g As String) As String
    Select Case g
        Case "V": NomeGrupo = "Você preenche"
        Case "R": NomeGrupo = "Resultado (só ler)"
        Case "C": NomeGrupo = "De-para e cadastros"
        Case "D": NomeGrupo = "Dados automáticos"
        Case Else: NomeGrupo = "Outras abas"
    End Select
End Function

' cada aba da Base: Array(nome, grupo, descrição, quando). Reconhece pela tabela que está na aba (o nome da aba pode ser outro)
Private Function InfoAbas() As Collection
    Dim c As New Collection, feitas As New Collection, lista As Variant, p() As String, i As Long, lo As ListObject, ws As Worksheet, n As String
    lista = Array( _
        "T_BCS|V|Unidades: qual BC atualizar ou conferir (SIM/NÃO) e o status|Toda rodada", "T_PARAM|V|Mês, pastas e opções da macro|Virada do mês", _
        "T_AJUSTES|V|Lançamentos manuais que não vêm do Plano|Quando houver ajuste", "T_SALARIO_CARGO|V|Salário médio por unidade e cargo|Mudança de salário", _
        "=CONFERENCIA|R|DRE × A01: o que falta, por unidade e por tópico|Depois de cada rodada", _
        "=EXEMPLOS|R|Como preencher cada aba, com cenários|Na dúvida ao preencher", _
        "T_CONF_DET|R|As diferenças linha a linha, com filtro|Para investigar", "T_LOG|R|Tudo o que a última rodada mudou|Para investigar", _
        "EXCECOES|R|Linhas que não foram para nenhum BC; deve ficar vazia|Depois de cada rodada", _
        "CONF_ARQUIVOS|R|Arquivos do Plano lidos e contas que faltam|Depois de exportar", _
        "RESUMO|R|Totais por unidade, conta e mês|Para consulta", _
        "T_UNID|C|Unidade do Plano -> unidade do BC|Unidade nova", "T_CONTAS|C|Conta contábil -> aba do BC|Conta nova", _
        "T_PECLD_UNID|C|Unidade do relatório CPC48 -> unidade do BC|Unidade nova", _
        "T_OCUP_UNID|C|Unidade do Power BI -> unidade do BC|Unidade nova", _
        "OUTRAS_RECEITAS|D|Consulta: outras receitas|Nunca", "C_DIRETOS|D|Consulta: custos diretos|Nunca", _
        "ROL|D|Consulta: receita líquida|Nunca", "PECLD|D|Consulta: provisão CPC48|Nunca", _
        "QUADRO_MO|D|Consulta: pessoas por cargo e cliente|Nunca", _
        "PLANO_DOCS|D|Consulta: lançamentos do Plano, já com unidade e destino|Nunca", _
        "AJUSTES_MANUAIS|D|Consulta: os lançamentos da aba AJUSTES|Nunca", _
        "PLANO_BRUTO|D|Consulta: os CSVs do Plano|Nunca", _
        "T_CONF|X|Dados que alimentam a CONFERENCIA|Nunca")
    For i = LBound(lista) To UBound(lista)
        p = Split(lista(i), "|")
        Set ws = Nothing
        If Left$(p(0), 1) = "=" Then
            Set ws = AbaPorNome(Mid$(p(0), 2))
        Else
            Set lo = AcharTabelaBase(p(0))
            If Not lo Is Nothing Then Set ws = lo.Parent
        End If
        If Not ws Is Nothing Then
            If Not Existe(feitas, UCase$(ws.Name)) Then
                feitas.Add True, UCase$(ws.Name)
                c.Add Array(ws.Name, p(1), p(2), p(3))
            End If
        End If
    Next i
    For Each ws In ThisWorkbook.Worksheets
        If Not Existe(feitas, UCase$(ws.Name)) And ws.Name <> "INICIO" And ws.Visible = xlSheetVisible Then
            n = Norm(ws.Name)
            If n Like "leia*" Then
                c.Add Array(ws.Name, "R", "Instruções de montagem da Base", "Para consulta")
            Else
                c.Add Array(ws.Name, "O", "Aba que não faz parte da automação", "")
            End If
        End If
    Next ws
    Set InfoAbas = c
End Function

' 3 linhas no topo da aba: nome, para que serve e o link para a INICIO (na 2ª vez só atualiza o texto)
Private Function CabecalhoAba(ws As Worksheet, g As String, desc As String) As Boolean
    Dim nc As Long, lo As ListObject, h As Long, k As Long
    On Error GoTo Sair
    If ws.ProtectContents Then Exit Function
    ws.Visible = xlSheetVisible
    ws.Activate
    ActiveWindow.FreezePanes = False
    If Txt(ws.Range("A3").Value) <> ChrW(8592) & " INÍCIO" Then
        ws.Rows("1:3").Insert
        ws.Rows("1:3").ClearFormats
    End If
    nc = 4: h = 0
    For Each lo In ws.ListObjects
        If lo.Range.Column + lo.Range.Columns.Count - 1 > nc Then nc = lo.Range.Column + lo.Range.Columns.Count - 1
        If h = 0 Or lo.Range.Row < h Then h = lo.Range.Row
        If g <> "D" Then                                     ' PARAMETROS, detalhe e LOG têm formato próprio
            Select Case UCase$(lo.Name)
                Case "T_PARAM", "T_CONF_DET"
                Case "T_LOG": FormatarLog lo
                Case Else: AjustarColunas lo, 60
            End Select
        End If
    Next lo
    If nc > 30 Then nc = 30
    PintarTopo ws, nc, ws.Name, NomeGrupo(g) & ". " & desc & ".", g
    k = LinhaExemplo(ws.Name)
    If k > 0 Then
        ws.Hyperlinks.Add Anchor:=ws.Range("B3"), Address:="", SubAddress:="'EXEMPLOS'!A" & k, TextToDisplay:="Ver exemplos de preenchimento " & ChrW(8594)
        Celula ws.Range("B3"), "", True, 10, RGB(31, 78, 140)
    End If
    ' congela até o cabeçalho da tabela, se ele estiver perto do topo
    If h > 0 And h <= 9 Then
        ActiveWindow.ScrollRow = 1: ActiveWindow.ScrollColumn = 1
        ActiveWindow.SplitColumn = 0: ActiveWindow.SplitRow = h
        ActiveWindow.FreezePanes = True
    End If
    CabecalhoAba = True
Sair:
End Function

Private Sub PintarTopo(ws As Worksheet, nc As Long, titulo As String, desc As String, g As String)
    ws.Range("A1:AD3").Interior.Pattern = xlNone                ' a faixa vai só até o fim da tabela
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, nc))
        .Interior.Color = RGB(31, 50, 71)
        .VerticalAlignment = xlCenter
    End With
    ws.Range(ws.Cells(2, 1), ws.Cells(3, nc)).Interior.Color = CorClara(g)
    Celula ws.Range("A1"), titulo, True, 15, RGB(255, 255, 255)
    Celula ws.Range("A2"), desc, False, 10, RGB(34, 43, 54)
    ws.Hyperlinks.Add Anchor:=ws.Range("A3"), Address:="", SubAddress:="'INICIO'!A1", TextToDisplay:=ChrW(8592) & " INÍCIO"
    Celula ws.Range("A3"), "", True, 10, RGB(31, 78, 140)
    ws.Rows(1).RowHeight = 30: ws.Rows(2).RowHeight = 20: ws.Rows(3).RowHeight = 18
    ws.Tab.Color = CorGrupo(g)
End Sub

' valor (texto que começa com = é fórmula em inglês; "" = não mexe no valor) e fonte da célula
Private Sub Celula(c As Range, v As Variant, negrito As Boolean, tam As Double, cor As Long)
    If VarType(v) = vbString Then
        If v <> "" Then
            If Left$(v, 1) = "=" Then c.Formula = v Else c.Value = v
        End If
    Else
        c.Value = v
    End If
    c.Font.Name = "Arial": c.Font.Bold = negrito: c.Font.Size = tam: c.Font.Color = cor
    c.VerticalAlignment = xlCenter
End Sub

Private Sub Titulos(ws As Worksheet, r As Long, c0 As Long, txtCols As String, cor As Long)
    Dim p() As String, i As Long
    p = Split(txtCols, "|")
    For i = LBound(p) To UBound(p)
        Celula ws.Cells(r, c0 + i), p(i), True, 9, RGB(255, 255, 255)
        ws.Cells(r, c0 + i).Interior.Color = cor
        ws.Cells(r, c0 + i).WrapText = True
    Next i
End Sub

Private Sub LinhaFina(r As Range)
    With r.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(217, 222, 228)
    End With
End Sub

Private Sub Botao(ws As Worksheet, c As Range, texto As String, macro As String, cor As Long)
    With ws.Shapes.AddShape(5, c.Left + 2, c.Top + 3, c.Width - 4, c.Height - 6)
        .Fill.ForeColor.RGB = cor
        .Line.Visible = 0
        .TextFrame.Characters.Text = texto
        .TextFrame.Characters.Font.Size = 9
        .TextFrame.Characters.Font.Bold = True
        .TextFrame.Characters.Font.Color = RGB(255, 255, 255)
        .TextFrame.HorizontalAlignment = xlCenter
        .TextFrame.VerticalAlignment = xlCenter
        .OnAction = macro
    End With
End Sub

Private Sub LimparAba(ws As Worksheet)
    Dim i As Long
    For i = ws.Shapes.Count To 1 Step -1
        ws.Shapes(i).Delete
    Next i
    ws.Cells.UnMerge
    ws.Cells.Hyperlinks.Delete
    ws.Cells.Validation.Delete
    ws.Cells.FormatConditions.Delete
    ws.Cells.Clear
    ws.Columns.Hidden = False
End Sub

Private Function MontarInicio(info As Collection) As Worksheet
    Dim ws As Worksheet, r As Long, rE As Long, rD As Long, i As Long, p() As String, passos As Variant, cores As Variant, escuro As Long, cinza As Long
    escuro = RGB(31, 50, 71): cinza = RGB(107, 119, 133)
    Set ws = AbaPorNome("INICIO")
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Sheets(1))
        ws.Name = "INICIO"
    Else
        LimparAba ws
    End If
    ws.Visible = xlSheetVisible
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ws.Columns("A").ColumnWidth = 2.5: ws.Columns("B").ColumnWidth = 28: ws.Columns("C").ColumnWidth = 50: ws.Columns("D").ColumnWidth = 24
    ws.Columns("E").ColumnWidth = 3: ws.Columns("F").ColumnWidth = 28: ws.Columns("G").ColumnWidth = 50: ws.Columns("H").ColumnWidth = 24
    ws.Range("A1:H1").Interior.Color = escuro: ws.Range("A2:H2").Interior.Color = CorClara("O")
    Celula ws.Range("B1"), TIT_INICIO, True, 16, RGB(255, 255, 255)
    Celula ws.Range("B2"), "Comece aqui. Clique no nome da aba para abrir; em cada aba, o link INÍCIO (no topo) volta para cá.", False, 10, RGB(34, 43, 54)
    ws.Rows(1).RowHeight = 34: ws.Rows(2).RowHeight = 22: ws.Tab.Color = escuro

    Celula ws.Range("B4"), "Situação da última conferência (DRE × A01)", True, 12, escuro
    ws.Range("B5:D6").Interior.Color = RGB(245, 247, 249): ws.Range("F5:H6").Interior.Color = RGB(245, 247, 249)
    Celula ws.Range("B5"), "Mês", False, 9, cinza
    Celula ws.Range("C5"), "Unidades com pendência", False, 9, cinza
    Celula ws.Range("F5"), "Unidades fechadas", False, 9, cinza
    Celula ws.Range("G5"), "Unidades não conferidas", False, 9, cinza
    Celula ws.Range("B6"), "=CONFERENCIA!$B$5", True, 18, escuro
    ws.Range("B6").NumberFormat = "mm/yyyy"
    Celula ws.Range("C6"), "=COUNTIF(CONFERENCIA!$B$9:$B$200,""PENDENTE"")+COUNTIF(CONFERENCIA!$B$9:$B$200,""A01 COM ERRO"")", True, 18, escuro
    Celula ws.Range("F6"), "=COUNTIF(CONFERENCIA!$B$9:$B$200,""FECHADO"")", True, 18, escuro
    Celula ws.Range("G6"), "=COUNTIF(CONFERENCIA!$B$9:$B$200,""não conferido"")", True, 18, escuro
    ws.Range("B6:G6").HorizontalAlignment = xlLeft
    ws.Rows(6).RowHeight = 32

    Celula ws.Range("B8"), "Passo a passo do mês", True, 12, escuro
    Titulos ws, 9, 2, "Passo|O que fazer|Clique para rodar", RGB(68, 84, 106)
    passos = Array("1. Exportar|No Plano, clicar no favorito Baixar Plano BC||", _
                   "2. Escolher|PARAMETROS: o mês. BCS: marcar SIM nas unidades||", _
                   "3. Atualizar|Traz o Plano para os BCs marcados com SIM|Atualizar BCs|AtualizarBCs", _
                   "4. Conferir|Vê o que falta para a DRE bater com a A01 (não altera os BCs)|Conferir BCs|ConferirBCs", _
                   "5. Enviar à operação|Gera os arquivos dos custos diretos sem cliente|Exportar C_DIRETOS|ExportarCDiretos", _
                   "6. Receber da operação|Traz para os BCs os clientes identificados|Importar nomes|ImportarNomesOperacao")
    For i = 0 To UBound(passos)
        p = Split(passos(i), "|"): r = 10 + i
        ws.Rows(r).RowHeight = 27
        Celula ws.Cells(r, 2), p(0), True, 10, RGB(34, 43, 54)
        Celula ws.Cells(r, 3), p(1), False, 10, RGB(34, 43, 54)
        ws.Cells(r, 3).WrapText = True
        LinhaFina ws.Range(ws.Cells(r, 2), ws.Cells(r, 4))
        If p(3) <> "" Then Botao ws, ws.Cells(r, 4), p(2), p(3), RGB(47, 111, 178)
    Next i

    Celula ws.Range("F8"), "Cores das abas", True, 12, escuro
    Titulos ws, 9, 6, "Cor|O que significa|", RGB(68, 84, 106)
    cores = Array("V|Aqui você digita. São as abas da rotina.", "R|A macro escreve; você lê e filtra.", _
                  "C|Só muda quando surge unidade ou conta nova.", "D|Consultas do Power Query. Ficam ocultas; não precisa abrir.")
    For i = 0 To 3
        p = Split(cores(i), "|"): r = 10 + i
        Celula ws.Cells(r, 6), NomeGrupo(p(0)), True, 10, RGB(255, 255, 255)
        ws.Cells(r, 6).Interior.Color = CorGrupo(p(0))
        Celula ws.Cells(r, 7), p(1), False, 10, RGB(34, 43, 54)
        ws.Cells(r, 7).WrapText = True
        LinhaFina ws.Range(ws.Cells(r, 6), ws.Cells(r, 8))
    Next i
    Botao ws, ws.Cells(13, 8), "Mostrar / ocultar", "MostrarAbasDados", CorGrupo("D")

    rE = 17: rD = 17
    BlocoAbas ws, info, "V", 2, rE
    BlocoAbas ws, info, "R", 6, rD
    BlocoAbas ws, info, "C", 2, rE
    BlocoAbas ws, info, "D", 6, rD
    BlocoAbas ws, info, "O", 2, rE
    ws.Range("B5:B" & rE).IndentLevel = 1
    ws.Range("F5:F" & rD).IndentLevel = 1
    ConfigurarImpressao ws
    Set MontarInicio = ws
End Function

Private Sub BlocoAbas(ws As Worksheet, info As Collection, g As String, c0 As Long, ByRef r As Long)
    Dim x As Variant, n As Long
    For Each x In info
        If x(1) = g Then
            If n = 0 Then
                Titulos ws, r, c0, NomeGrupo(g) & "||" & IIf(g = "R", "Quando olhar", IIf(g = "O", "", "Quando mexer")), CorGrupo(g)
                ws.Cells(r, c0).Font.Size = 11
                ws.Rows(r).RowHeight = 22
            End If
            n = n + 1: r = r + 1
            ws.Rows(r).RowHeight = 27
            If g = "D" Then
                Celula ws.Cells(r, c0), x(0), True, 10, CorGrupo(g)          ' oculta: link do Excel não abre aba oculta
            Else
                ws.Hyperlinks.Add Anchor:=ws.Cells(r, c0), Address:="", SubAddress:="'" & Replace(x(0), "'", "''") & "'!A1", TextToDisplay:=CStr(x(0))
                Celula ws.Cells(r, c0), "", True, 10, CorGrupo(g)
            End If
            Celula ws.Cells(r, c0 + 1), x(2), False, 10, RGB(34, 43, 54)
            ws.Cells(r, c0 + 1).WrapText = True
            Celula ws.Cells(r, c0 + 2), x(3), False, 9, RGB(107, 119, 133)
            LinhaFina ws.Range(ws.Cells(r, c0), ws.Cells(r, c0 + 2))
        End If
    Next x
    If n > 0 Then r = r + 2
End Sub

' assunto de cada parâmetro (coluna Assunto da T_PARAM; o número dá a ordem)
Private Function AssuntoParam(nome As String) As String
    Dim n As String
    n = Norm(nome)
    If n Like "*(automatico)*" Then
        AssuntoParam = "8. Automáticos (não mexer)"
    ElseIf n Like "mes dos bcs*" Or n Like "atualizar a partir de*" Or n Like "bc de partida*" Or n Like "abas que a macro*" Then
        AssuntoParam = "1. Todo mês"
    ElseIf n Like "pasta*" Then
        AssuntoParam = "6. Pastas"
    ElseIf n Like "exportar*" Or n Like "c_diretos para operacao*" Then
        AssuntoParam = "2. Operação (C_DIRETOS)"
    ElseIf n Like "preencher*" Or n Like "principal*" Then
        AssuntoParam = "3. Principal"
    ElseIf n Like "% mo*" Then
        AssuntoParam = "4. % de pessoas"
    ElseIf n Like "pecld*" Or n Like "conferencia*" Or n Like "contas liberadas*" Then
        AssuntoParam = "5. PECLD, contas e conferência"
    Else
        AssuntoParam = "7. Fixos"
    End If
End Function

' T_PARAM: coluna Assunto, linhas em ordem de assunto e a coluna Valor em azul (nenhum valor muda)
Private Function OrganizarParametros() As Boolean
    Dim lo As ListObject, i As Long, cA As Long, cP As Long, cV As Long, cE As Long, a As String, ant As String, rg As Range, nome As String
    On Error GoTo Sair
    Set lo = AcharTabela(ThisWorkbook, "T_PARAM")
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function
    LimparFiltroTab lo
    If IdxCol(lo, "Assunto") = 0 Then
        lo.ListColumns.Add 1
        lo.ListColumns(1).Name = "Assunto"
        lo.ListColumns(1).DataBodyRange.NumberFormat = "General"
    End If
    If IdxCol(lo, "Exemplos") = 0 Then
        lo.ListColumns.Add
        lo.ListColumns(lo.ListColumns.Count).Name = "Exemplos"
        lo.ListColumns(lo.ListColumns.Count).DataBodyRange.NumberFormat = "General"
    End If
    cE = IdxCol(lo, "Exemplos")
    cA = IdxCol(lo, "Assunto"): cP = IdxCol(lo, "Parâmetro"): cV = IdxCol(lo, "Valor")
    If cP = 0 Or cV = 0 Then Exit Function
    For i = 1 To lo.ListRows.Count
        lo.DataBodyRange.Cells(i, cA).Value = AssuntoParam(Txt(lo.DataBodyRange.Cells(i, cP).Value))
    Next i
    With lo.Sort
        .SortFields.Clear
        .SortFields.Add Key:=lo.ListColumns(cA).DataBodyRange, SortOn:=xlSortOnValues, Order:=xlAscending
        .Header = xlYes
        .Apply
        .SortFields.Clear
    End With
    For i = 1 To lo.ListRows.Count
        Set rg = lo.DataBodyRange.Rows(i)
        a = Txt(rg.Cells(1, cA).Value)
        rg.Cells(1, cV).Interior.Color = IIf(Left$(a, 1) = "8", RGB(240, 242, 244), RGB(220, 233, 247))
        rg.Cells(1, cA).Font.Bold = (a <> ant)
        rg.Cells(1, cA).Font.Color = IIf(a <> ant, RGB(31, 50, 71), RGB(163, 172, 182))
        With rg.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = IIf(a <> ant, xlMedium, xlThin)
            .Color = IIf(a <> ant, RGB(143, 163, 184), RGB(217, 222, 228))
        End With
        ant = a
        nome = Txt(rg.Cells(1, cP).Value)
        rg.Cells(1, cE).Value = ExemploParam(nome)
        If Norm(nome) Like "*(aaaa.mm)*" And IsEmpty(rg.Cells(1, cV).Value) Then rg.Cells(1, cV).NumberFormat = "@"   ' 2026.10 não vira 2026,1
        rg.Cells(1, cV).Errors(xlNumberAsText).Ignore = True
        PorDica rg.Cells(1, cV), nome, ExemploParam(nome), OpcoesParam(nome)
    Next i
    lo.ShowTableStyleRowStripes = False
    For i = 1 To lo.ListColumns.Count
        Select Case i
            Case cA: lo.ListColumns(i).Range.ColumnWidth = 31
            Case cP: lo.ListColumns(i).Range.ColumnWidth = 48
            Case cV: lo.ListColumns(i).Range.ColumnWidth = 42
            Case cE: lo.ListColumns(i).Range.ColumnWidth = 52
            Case Else: lo.ListColumns(i).Range.ColumnWidth = 64
        End Select
    Next i
    lo.DataBodyRange.WrapText = True
    lo.DataBodyRange.VerticalAlignment = xlCenter
    lo.HeaderRowRange.VerticalAlignment = xlCenter
    lo.HeaderRowRange.EntireRow.RowHeight = 22
    lo.DataBodyRange.EntireRow.AutoFit
    OrganizarParametros = True
Sair:
End Function

'------------------------------------------------------------------------------------------
' Exemplos de preenchimento (v21.2): aba EXEMPLOS (cenários por aba), coluna Exemplos na PARAMETROS e uma dica que
' aparece ao clicar na célula (mensagem de entrada da validação de dados, até 255 caracteres).

' cenários de cada tabela que o usuário preenche: "situação~como preencher~o que acontece", 1 por linha. Valores fictícios
Private Function CenariosDe(nomeTab As String) As String
    Dim s As String, L As String
    L = vbLf
    Select Case nomeTab
    Case "T_BCS"
        s = "Atualizar ou conferir uma unidade só~Atualizar = SIM nela e NÃO nas outras~As macros só abrem os BCs com SIM"
        s = s & L & "Arquivo com o mês no nome~Arquivo do BC = CD ITAJAÍ 1 {AAMM}.xlsx~Em 2026.11 procura CD ITAJAÍ 1 2611.xlsx na pasta do mês"
        s = s & L & "Nome do arquivo varia~Arquivo do BC = CD ITAJAÍ 1 *.xlsx~Usa o arquivo mais recente que começa assim"
        s = s & L & "BC fora da pasta do mês~Arquivo do BC = C:\Pasta\CD ITAJAÍ 1 {AAMM}.xlsx~Usa o caminho completo"
        s = s & L & "Status e Última atualização~Não preencher~A macro escreve o resultado da rodada"
    Case "T_PARAM"
        s = "Fechar só o mês atual~Mês dos BCs = 2026.11" & "; Atualizar a partir de = vazio~Só novembro muda; os meses anteriores ficam como estão"
        s = s & L & "Corrigir também o mês anterior~Mês dos BCs = 2026.11; Atualizar a partir de = 2026.10~Outubro e novembro podem mudar"
        s = s & L & "Continuar do que já preenchi na cópia~BC de partida = ÚLTIMA CÓPIA~A macro parte da cópia de trabalho e mantém o que está nela"
        s = s & L & "Recomeçar do BC da pasta do mês~BC de partida = ORIGINAL~A cópia de trabalho atual vai para _versoes e a nova sai sem os ajustes feitos nela"
        s = s & L & "Atualizar só algumas abas do BC~Abas que a macro atualiza = C_DIRETOS; ROL~As outras abas do BC não são tocadas"
        s = s & L & "Enviar dois meses para a operação~Exportar a partir de = 2026.10 e clicar em Exportar C_DIRETOS na INICIO~Um arquivo por unidade, com outubro e novembro"
        s = s & L & "Liberar conta que a unidade nunca usou~Contas liberadas sem histórico = CD SALVADOR|41102111~A conta entra só nessa unidade"
        s = s & L & "Liberar a conta em todas as unidades~Contas liberadas sem histórico = *|41102111~Mais de uma conta: separar por ponto e vírgula"
    Case "T_AJUSTES"
        s = "Custo que não veio do Plano~Unidade BC = CD CURITIBA; Destino = C_DIRETOS; Código Conta = 41102106; Competência = 01/11/2026; Valor = -1.500,00~Entra como mais um lançamento de novembro. Custo é negativo"
        s = s & L & "Estorno de um custo~Os mesmos dados, com Valor = 1.500,00 (positivo)~Reduz o custo do mês"
        s = s & L & "Receita que não veio do Plano~Destino = OUTRAS RECEITAS; Código Conta = 42101201; Valor = 800,00~Entra na aba OUTRAS RECEITAS do BC"
        s = s & L & "Linha incompleta~Sem Unidade BC, Destino ou Valor~A linha é ignorada"
    Case "T_SALARIO_CARGO"
        s = "Salário real da unidade~Unidade = CD CURITIBA; Cargo = CONFERENTE; Salário médio = 2.500,00; Fonte = RH 11/2026~Pesa o cargo no % de pessoas dessa unidade"
        s = s & L & "Mesmo cargo em outra unidade~Outra linha, com a outra Unidade e o salário dela~Cada unidade usa só as suas linhas"
        s = s & L & "Ainda sem o valor real~Preencher um valor de referência e Fonte = provisório~Funciona igual; a Fonte só avisa quem lê"
        s = s & L & "Cargo repetido na mesma unidade~Deixar uma linha só~Se houver duas, vale a primeira"
        s = s & L & "Cargo do quadro sem salário~Não preencher~O mês dessa unidade é rateado só pela quantidade de pessoas (aviso no LOG_BC)"
    Case "T_UNID"
        s = "Unidade nova~Unidade no Plano = o nome como vem no Plano; Unidade BC = CD CURITIBA~Os lançamentos passam a ir para esse BC"
        s = s & L & "Dois nomes no Plano para o mesmo BC~Duas linhas com a mesma Unidade BC~Os lançamentos das duas somam no mesmo BC"
        s = s & L & "Unidade sem linha aqui~-~Os lançamentos dela aparecem na EXCECOES e não vão para nenhum BC"
    Case "T_CONTAS"
        s = "Uma conta de custo~Código Conta = 41102111; Destino = C_DIRETOS~A conta vai para a aba C_DIRETOS dos BCs"
        s = s & L & "Um grupo de contas~Código Conta = 311*; Destino = ROL~Todas as contas que começam com 311"
        s = s & L & "Conta de receita~Código Conta = 42101201; Destino = OUTRAS RECEITAS~A conta vai para a aba OUTRAS RECEITAS"
        s = s & L & "Conta nova que a unidade nunca usou~Cadastrar aqui e também em PARAMETROS > Contas liberadas sem histórico~Sem a liberação, a macro ignora a conta e avisa no LOG_BC"
    Case "T_PECLD_UNID"
        s = "Uma unidade com um local~Unidade BC = CD ITAJAÍ 5; Empresa = 5101; Loc.negócios = 0008~Traz do CPC48 só essa empresa e esse local"
        s = s & L & "Uma unidade com dois locais~Duas linhas com a mesma Unidade BC e um Loc.negócios em cada~Soma os dois locais"
    Case "T_OCUP_UNID"
        s = "Nome no Power BI diferente do BC~Unidade BC = CD ITAJAÍ 4; NOME_UNIDADE = o nome como aparece no filtro do arquivo exportado~A ocupação desse arquivo vai para esse BC"
        s = s & L & "Arquivo já começa com o nome do BC~Não precisa cadastrar (ex.: CD ITAJAÍ 4 - 2026.11.xlsx)~A unidade é reconhecida pelo nome do arquivo"
    End Select
    CenariosDe = s
End Function

Private Function TabelasComExemplo() As Variant
    TabelasComExemplo = Array("T_BCS", "T_PARAM", "T_AJUSTES", "T_SALARIO_CARGO", "T_UNID", "T_CONTAS", "T_PECLD_UNID", "T_OCUP_UNID")
End Function

' aba EXEMPLOS: um bloco por aba de preenchimento. Refeita a cada OrganizarBase
Private Sub MontarExemplos()
    Dim ws As Worksheet, tabs As Variant, i As Long, lo As ListObject, r As Long
    Set ws = AbaPorNome("EXEMPLOS")
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = "EXEMPLOS"
    Else
        If Txt(ws.Range("A1").Value) <> TIT_EXEMPLOS Then Err.Raise vbObjectError + 523, , "já existe uma aba EXEMPLOS que não foi criada por esta macro: renomeie essa aba"
        LimparAba ws
    End If
    ws.Activate
    ActiveWindow.FreezePanes = False
    ActiveWindow.DisplayGridlines = False
    ws.Columns("A").ColumnWidth = 40: ws.Columns("B").ColumnWidth = 66: ws.Columns("C").ColumnWidth = 66
    PintarTopo ws, 3, TIT_EXEMPLOS, "Cenários por aba. Valores fictícios. Na própria aba, clique na célula para ver a dica.", "R"
    r = 5
    tabs = TabelasComExemplo()
    For i = LBound(tabs) To UBound(tabs)
        Set lo = AcharTabela(ThisWorkbook, CStr(tabs(i)))
        If Not lo Is Nothing Then BlocoExemplos ws, lo.Parent.Name, CenariosDe(CStr(tabs(i))), r
    Next i
    ConfigurarImpressao ws
End Sub

Private Sub BlocoExemplos(ws As Worksheet, nomeAba As String, cenarios As String, ByRef r As Long)
    Dim linhas() As String, p() As String, i As Long, k As Long
    ws.Hyperlinks.Add Anchor:=ws.Cells(r, 1), Address:="", SubAddress:="'" & Replace(nomeAba, "'", "''") & "'!A1", TextToDisplay:=nomeAba
    Celula ws.Cells(r, 1), "", True, 12, RGB(31, 78, 140)
    Titulos ws, r + 1, 1, "Situação|Como preencher|O que acontece", RGB(68, 84, 106)
    ws.Rows(r + 1).RowHeight = 20
    r = r + 2
    linhas = Split(cenarios, vbLf)
    For i = LBound(linhas) To UBound(linhas)
        p = Split(linhas(i), "~")
        For k = 0 To 2
            ws.Cells(r, k + 1).NumberFormat = "@"
            Celula ws.Cells(r, k + 1), p(k), (k = 0), 10, RGB(34, 43, 54)
            ws.Cells(r, k + 1).WrapText = True
        Next k
        ws.Cells(r, 2).Interior.Color = RGB(232, 240, 249)
        ws.Rows(r).RowHeight = IIf(Len(p(1)) > 65 Or Len(p(2)) > 65 Or Len(p(0)) > 38, IIf(Len(p(1)) > 125 Or Len(p(2)) > 125, 44, 31), 19)
        LinhaFina ws.Range(ws.Cells(r, 1), ws.Cells(r, 3))
        r = r + 1
    Next i
    r = r + 1
End Sub

' linha do bloco de uma aba na EXEMPLOS (0 = não tem)
Private Function LinhaExemplo(nomeAba As String) As Long
    Dim ws As Worksheet, r As Long
    Set ws = AbaPorNome("EXEMPLOS")
    If ws Is Nothing Then Exit Function
    For r = 5 To 150
        If Txt(ws.Cells(r, 1).Value) = nomeAba And Txt(ws.Cells(r + 1, 1).Value) = "Situação" Then LinhaExemplo = r: Exit Function
    Next r
End Function

' exemplos de cada parâmetro (coluna Exemplos da T_PARAM e dica da célula)
Private Function ExemploParam(nome As String) As String
    Dim n As String, L As String
    n = Norm(nome): L = vbLf
    If n Like "*(automatico)*" Then
        ExemploParam = "Não preencher: a macro escreve aqui"
    ElseIf n Like "mes dos bcs*" Then
        ExemploParam = "2026.11 = BCs de novembro" & L & "vazio = pasta de mês mais recente"
    ElseIf n Like "atualizar a partir de*" Then
        ExemploParam = "vazio = só o mês do BC" & L & "2026.10 = de outubro até o mês do BC"
    ElseIf n Like "abas que a macro*" Then
        ExemploParam = "TODAS" & L & "C_DIRETOS; ROL = só essas duas" & L & "% MO UNIDADE = só o % de pessoas"
    ElseIf n Like "bc de partida*" Then
        ExemploParam = "ÚLTIMA CÓPIA = continua do que já foi preenchido" & L & "ORIGINAL = recomeça do BC da pasta do mês"
    ElseIf n Like "exportar a partir de*" Then
        ExemploParam = "vazio = só o mês do BC" & L & "2026.10 = de outubro até o mês do BC"
    ElseIf n Like "exportar c_diretos*" Then
        ExemploParam = "SIM = a Atualizar BCs já gera os arquivos" & L & "NÃO = só pelo botão Exportar C_DIRETOS"
    ElseIf n Like "c_diretos para operacao*" Then
        ExemploParam = "SIM = só o que falta identificar" & L & "NÃO = todas as linhas do período"
    ElseIf n Like "preencher clientes*" Then
        ExemploParam = "SIM = cria os meses que faltam na Principal" & L & "NÃO = não cria"
    ElseIf n Like "preencher meses anteriores*" Then
        ExemploParam = "NÃO = meses anteriores não mudam (recomendado)" & L & "SIM = preenche conta/mês que falta"
    ElseIf n Like "principal: incluir*" Then
        ExemploParam = "SIM = cliente novo com receita ganha linha" & L & "NÃO = só os clientes do mês anterior"
    ElseIf n Like "% mo: criar*" Then
        ExemploParam = "NÃO = não cria a aba" & L & "SIM = cria nos BCs que têm quadro"
    ElseIf n Like "% mo: principal*" Then
        ExemploParam = "vazio = não mexe na fórmula" & L & "2026.11 = usa o T_MOP de novembro em diante"
    ElseIf n Like "pecld: so*" Then
        ExemploParam = "NÃO = traz também anos anteriores em aberto" & L & "SIM = só documentos do ano"
    ElseIf n Like "contas liberadas*" Then
        ExemploParam = "CD SALVADOR|41102111 = uma unidade" & L & "*|41102111 = todas" & L & "mais de uma: separar por ;"
    ElseIf n Like "conferencia dre*" Then
        ExemploParam = "1 = mostra diferença acima de R$ 1" & L & "100 = só acima de R$ 100"
    ElseIf n Like "pasta das exportacoes*" Then
        ExemploParam = "Plano_Exportacoes = pasta ao lado da Base" & L & "C:\Pasta\Exportacoes = caminho completo"
    ElseIf n Like "pasta dos bcs*" Then
        ExemploParam = "{AAAA}\{AAAA.MM}\CD = 2026\2026.11\CD"
    ElseIf n Like "pasta de saida*" Then
        ExemploParam = "_BCs_atualizados\{AAAA.MM} = uma pasta por mês"
    ElseIf n Like "pasta pecld*" Then
        ExemploParam = "a pasta que fica acima das pastas de ano (2025, 2026...)"
    ElseIf n Like "pasta da ocupacao*" Then
        ExemploParam = "Ocupacao\{AAAA.MM} = uma pasta por mês" & L & "vazio = não preenche a OCUPAÇÃO"
    ElseIf n Like "pasta de exportacao*" Then
        ExemploParam = "vazio = Para_operacao, na pasta de saída" & L & "Operacao\{AAAA.MM} = outra pasta"
    ElseIf n Like "pasta de retorno*" Then
        ExemploParam = "vazio = a mesma pasta da exportação" & L & "Operacao\{AAAA.MM}\Retorno = outra pasta"
    ElseIf n Like "pasta do quadro*" Then
        ExemploParam = "Quadro_MO = pasta ao lado da Base" & L & "vazio = não mexe no % de pessoas"
    ElseIf n Like "prefixo*" Then
        ExemploParam = "plano_ = lê plano_41102106.csv"
    ElseIf n Like "modo de gravacao*" Then
        ExemploParam = "CÓPIA = não altera o BC original" & L & "ORIGINAL = salva por cima, com backup"
    ElseIf n Like "versoes guardadas*" Then
        ExemploParam = "3 = guarda as 3 últimas cópias de cada BC"
    End If
End Function

' opções da lista suspensa de um parâmetro ("" = texto livre)
Private Function OpcoesParam(nome As String) As String
    Dim n As String
    n = Norm(nome)
    If n Like "bc de partida*" Then
        OpcoesParam = "ORIGINAL,ÚLTIMA CÓPIA"
    ElseIf n Like "modo de gravacao*" Then
        OpcoesParam = "CÓPIA,ORIGINAL"
    ElseIf n Like "exportar c_diretos*" Or n Like "c_diretos para operacao*" Or n Like "preencher*" Or n Like "principal: incluir*" _
        Or n Like "% mo: criar*" Or n Like "pecld: so*" Then
        OpcoesParam = "SIM,NÃO"
    End If
End Function

' dica que aparece ao clicar na célula, com lista suspensa se houver opções. Valor fora da lista: avisa, mas deixa
Private Sub PorDica(rg As Range, titulo As String, texto As String, opcoes As String)
    On Error Resume Next                                     ' a dica é só ajuda: nunca para a macro
    With rg.Validation
        .Delete
        If opcoes = "" Then
            .Add Type:=xlValidateInputOnly
        Else
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertWarning, Formula1:=opcoes
            .InCellDropdown = True
            .ErrorTitle = "Valor fora da lista"
            .ErrorMessage = "As opções são: " & Replace(opcoes, ",", ", ") & "."
        End If
        .IgnoreBlank = True
        .InputTitle = Left$(titulo, 32)
        .InputMessage = Left$(texto, 255)
        .ShowInput = True
    End With
    On Error GoTo 0
End Sub

' dicas das colunas que o usuário preenche (a PARAMETROS tem uma por linha: OrganizarParametros)
Private Sub PorDicasColunas()
    Dim lista As Variant, i As Long, p() As String, lo As ListObject, c As Long
    lista = Array( _
        "T_BCS~Atualizar~SIM = as macros usam este BC" & vbLf & "NÃO = pula~SIM,NÃO", _
        "T_BCS~Unidade BC~Nome da unidade, igual na DE-PARA. Ex.: CD ITAJAÍ 1~", _
        "T_BCS~Arquivo do BC~CD ITAJAÍ 1 {AAMM}.xlsx = com o mês no nome" & vbLf & "CD ITAJAÍ 1 *.xlsx = o mais recente que começa assim" & vbLf & "C:\Pasta\arquivo.xlsx = caminho completo~", _
        "T_AJUSTES~Unidade BC~Como na aba BCS. Ex.: CD CURITIBA~", _
        "T_AJUSTES~Destino~Aba do BC que recebe o lançamento~C_DIRETOS,OUTRAS RECEITAS,ROL", _
        "T_AJUSTES~Código Conta~8 números, sem pontos. Ex.: 41102106~", _
        "T_AJUSTES~Competência~1º dia do mês. Ex.: 01/11/2026 = novembro~", _
        "T_AJUSTES~Valor~-1.500,00 = custo" & vbLf & "1.500,00 = estorno de custo ou receita~", _
        "T_SALARIO_CARGO~Unidade~Como na aba BCS. Ex.: CD CURITIBA~", _
        "T_SALARIO_CARGO~Cargo~Como no arquivo do quadro. Ex.: CONFERENTE. Acento e maiúscula não importam~", _
        "T_SALARIO_CARGO~Salário médio~Ex.: 2.500,00" & vbLf & "vazio = o mês é rateado só pela quantidade de pessoas~", _
        "T_SALARIO_CARGO~Fonte~Só informativo. Ex.: RH 11/2026 ou provisório~", _
        "T_UNID~Unidade no Plano~O nome exatamente como vem no Plano~", _
        "T_UNID~Unidade BC~Como na aba BCS. Ex.: CD CURITIBA~", _
        "T_CONTAS~Código Conta~41102111 = uma conta" & vbLf & "311* = todas que começam com 311~", _
        "T_CONTAS~Destino~Aba do BC que recebe a conta~C_DIRETOS,OUTRAS RECEITAS,ROL", _
        "T_PECLD_UNID~Empresa~4 números. Ex.: 5101~", _
        "T_PECLD_UNID~Loc.negócios~4 números. Ex.: 0008. Dois locais: duas linhas~", _
        "T_OCUP_UNID~NOME_UNIDADE~O nome como aparece no filtro do arquivo do Power BI~")
    For i = LBound(lista) To UBound(lista)
        p = Split(lista(i), "~")
        Set lo = AcharTabela(ThisWorkbook, p(0))
        If Not lo Is Nothing Then
            c = IdxCol(lo, p(1))
            If c > 0 And Not lo.DataBodyRange Is Nothing Then PorDica lo.ListColumns(c).DataBodyRange, p(1), p(2), p(3)
        End If
    Next i
End Sub

'------------------------------------------------------------------------------------------
' largura das colunas pelo conteúdo, até maxLarg; acima disso o texto quebra na célula em vez de vazar ou ser cortado
Private Sub AjustarColunas(lo As ListObject, maxLarg As Double)
    Dim i As Long, w As Double, rg As Range, quebra As Boolean
    On Error Resume Next                                     ' só aparência
    lo.QueryTable.AdjustColumnWidth = False                  ' o Power Query não desfaz a largura ao atualizar
    lo.HeaderRowRange.WrapText = False
    For i = 1 To lo.ListColumns.Count
        Set rg = lo.ListColumns(i).Range
        rg.WrapText = False
        rg.Columns.AutoFit
        w = rg.ColumnWidth + 3                               ' + a seta do filtro
        If w < 12 Then w = 12
        If w > maxLarg Then
            w = maxLarg: quebra = True
            lo.ListColumns(i).DataBodyRange.WrapText = True
        End If
        rg.ColumnWidth = w
    Next i
    lo.HeaderRowRange.VerticalAlignment = xlCenter
    lo.HeaderRowRange.EntireRow.RowHeight = 22
    If Not lo.DataBodyRange Is Nothing Then
        lo.DataBodyRange.VerticalAlignment = xlCenter
        If quebra Or lo.ListRows.Count < 3000 Then lo.DataBodyRange.EntireRow.AutoFit
    End If
    On Error GoTo 0
End Sub

Private Sub FormatarDetalhe(lo As ListObject)
    Dim i As Long
    On Error Resume Next
    lo.ListColumns(2).DataBodyRange.NumberFormat = "mm/yyyy"
    For i = 6 To 8
        lo.ListColumns(i).DataBodyRange.NumberFormat = "#,##0.00;[Red]-#,##0.00"
    Next i
    ApagarTituloAntigo lo
    AjustarColunas lo, 100
    On Error GoTo 0
End Sub

Private Sub FormatarDadosConf(lo As ListObject)
    On Error Resume Next
    lo.ListColumns(3).DataBodyRange.NumberFormat = "mm/yyyy"
    lo.ListColumns(5).DataBodyRange.NumberFormat = "#,##0.00"
    lo.ListColumns(9).DataBodyRange.NumberFormat = "dd/mm/yyyy hh:mm"
    ApagarTituloAntigo lo
    AjustarColunas lo, 60
    lo.DataBodyRange.WrapText = False
    lo.DataBodyRange.EntireRow.RowHeight = 18
    On Error GoTo 0
End Sub

' título da v20, 2 linhas acima da tabela: o cabeçalho novo já diz o mesmo
Private Sub ApagarTituloAntigo(lo As ListObject)
    Dim c As Range
    If lo.HeaderRowRange.Row < 6 Then Exit Sub
    Set c = lo.HeaderRowRange.Cells(1, 1).Offset(-2, 0)
    If Txt(c.Value) Like "Conferência DRE*" Or Txt(c.Value) Like "Diferença A01*" Or Txt(c.Value) Like "Dados da aba CONFERENCIA*" Then c.ClearContents
End Sub

Private Sub FormatarLog(lo As ListObject)
    On Error Resume Next
    lo.ListColumns(6).DataBodyRange.NumberFormat = "#,##0;-#,##0;""–"""
    lo.ListColumns(8).DataBodyRange.NumberFormat = "#,##0;-#,##0;""–"""
    lo.ListColumns(7).DataBodyRange.NumberFormat = "#,##0.00;[Red]-#,##0.00;""–"""
    lo.ListColumns(9).DataBodyRange.NumberFormat = "#,##0.00;[Red]-#,##0.00;""–"""
    lo.ListColumns(10).DataBodyRange.NumberFormat = "#,##0.00;[Red]-#,##0.00;""–"""
    AjustarColunas lo, 110
    On Error GoTo 0
End Sub

'------------------------------------------------------------------------------------------
' tópico da diferença, pela 1ª causa provável (texto de CausaDRE)
Private Function TopicoDaCausa(causa As String) As String
    Dim p() As String, s As String
    If causa = "" Then Exit Function
    p = Split(causa, "; "): s = p(0)
    If s Like "PESSOAS da Principal*" Then
        TopicoDaCausa = "% de pessoas"
    ElseIf s Like "ROL: *" Then
        TopicoDaCausa = "ROL sem cliente"
    ElseIf s Like "C_DIRETOS: *sem cliente*" Then
        TopicoDaCausa = "C_DIRETOS sem cliente"
    ElseIf s Like "a C_DIRETOS tem *" Then
        TopicoDaCausa = "Conta fora da C_DIRETOS"
    ElseIf s Like "PECLD: *" Then
        TopicoDaCausa = "PECLD"
    ElseIf s Like "o rateio de ocupação*" Then
        TopicoDaCausa = "Ocupação"
    ElseIf s Like "a coluna da Principal é =0*" Then
        TopicoDaCausa = "Classificação (=0)"
    Else
        TopicoDaCausa = "Outros"
    End If
End Function

' T_CONF_DET da v20 (sem a coluna Tópico): cria a coluna e preenche pela causa
Private Sub PrepararDetalhe()
    Dim lo As ListObject, i As Long, c As Long
    Set lo = AcharTabela(ThisWorkbook, "T_CONF_DET")
    If lo Is Nothing Then Exit Sub
    LimparFiltroTab lo
    If IdxCol(lo, "Tópico") > 0 Then Exit Sub
    lo.ListColumns.Add 3
    lo.ListColumns(3).Name = "Tópico"
    If lo.DataBodyRange Is Nothing Then Exit Sub
    lo.ListColumns(3).DataBodyRange.NumberFormat = "General"
    c = IdxCol(lo, "Causa provável")
    For i = 1 To lo.ListRows.Count
        lo.DataBodyRange.Cells(i, 3).Value = TopicoDaCausa(Txt(lo.DataBodyRange.Cells(i, c).Value))
    Next i
End Sub

' v20: a T_CONF ficava na aba CONFERENCIA. Agora ela fica na CONFERENCIA_DADOS (oculta) e a CONFERENCIA é o painel
Private Sub SepararDadosConf()
    Dim lo As ListObject, ws As Worksheet
    Set lo = AcharTabela(ThisWorkbook, "T_CONF")
    If lo Is Nothing Then Exit Sub
    LimparFiltroTab lo
    Set ws = lo.Parent
    If Norm(ws.Name) = "conferencia" Then
        If Not AbaPorNome("CONFERENCIA_DADOS") Is Nothing Then Err.Raise vbObjectError + 522, , "já existe uma aba CONFERENCIA_DADOS sem a tabela T_CONF: renomeie essa aba"
        ws.Name = "CONFERENCIA_DADOS"
    End If
End Sub

' endereço (com a aba) dos dados de uma coluna da tabela
Private Function RefCol(lo As ListObject, nome As String) As String
    RefCol = "'" & lo.Parent.Name & "'!" & lo.ListColumns(IdxCol(lo, nome)).DataBodyRange.Address
End Function

' aba CONFERENCIA (v21): 1) unidades × tópico; 2) uma unidade, com o que fazer em cada tópico. É só leitura:
' tudo sai por fórmula da T_CONF e da T_CONF_DET, no mês e na unidade escolhidos nas células azuis.
Private Sub MontarPainelConf()
    Dim loC As ListObject, loD As ListObject, loB As ListObject, ws As Worksheet, wsAnt As Object
    Dim unids As New Collection, v As Variant, i As Long, u As String, mes As Long, m As Long, pior As String, vPior As Double
    On Error GoTo Falhou
    Set wsAnt = ActiveSheet
    SepararDadosConf
    Set loC = TabelaConferencia("CONFERENCIA_DADOS", "T_CONF", CAB_CONF, "Dados da aba CONFERENCIA (1 linha por unidade). Não mexer.")
    Set loD = TabelaConferencia("CONFERENCIA_DETALHE", "T_CONF_DET", CAB_DET, "Diferença A01 - DRE por linha da DRE e mês (a DRE é a soma da Principal).")
    FormatarDadosConf loC
    FormatarDetalhe loD
    Set loB = AcharTabela(ThisWorkbook, "T_BCS")
    If Not loB Is Nothing Then
        For i = 1 To loB.ListRows.Count
            u = Trim$(Txt(loB.DataBodyRange.Cells(i, IdxCol(loB, "Unidade BC")).Value))
            If u <> "" Then GuardarSeNovo unids, UCase$(u), u
        Next i
    End If
    v = loC.DataBodyRange.Value
    For i = 1 To UBound(v, 1)
        u = Trim$(Txt(v(i, 1)))
        If u <> "" Then GuardarSeNovo unids, UCase$(u), u
        m = PrimeiroDia(v(i, 3))
        If m > mes Then mes = m
    Next i
    If mes = 0 Then mes = CLng(DateSerial(Year(Date), Month(Date), 1))
    For i = 1 To UBound(v, 1)                         ' começa pela unidade com a maior diferença do mês
        If PrimeiroDia(v(i, 3)) = mes And Abs(NumOuZero(v(i, 5))) > vPior Then vPior = Abs(NumOuZero(v(i, 5))): pior = Trim$(Txt(v(i, 1)))
    Next i
    If unids.Count = 0 Then unids.Add "(sem unidades na aba BCS)"
    If pior = "" Then pior = unids(1)

    Set ws = AbaPorNome("CONFERENCIA")
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(Before:=loD.Parent)
        ws.Name = "CONFERENCIA"
    Else
        LimparAba ws
    End If
    ws.Activate
    ActiveWindow.FreezePanes = False
    ActiveWindow.DisplayGridlines = False
    DesenharPainel ws, unids, mes, pior, _
        Array(RefCol(loC, "Unidade"), RefCol(loC, "Situação"), RefCol(loC, "Mês do BC"), RefCol(loC, "O que falta (maiores diferenças do mês)"), RefCol(loC, "Arquivo conferido"), RefCol(loC, "Conferido em")), _
        Array(RefCol(loD, "Unidade"), RefCol(loD, "Competência"), RefCol(loD, "Tópico"), RefCol(loD, "Diferença (A01 - DRE)"))
    If AbaPorNome("INICIO") Is Nothing Then ws.Range("A3").Hyperlinks.Delete: ws.Range("A3").ClearContents
    ws.Range("A1").Select
    loC.Parent.Tab.Color = CorGrupo("D")
    loC.Parent.Visible = xlSheetHidden
    ws.Calculate
    On Error Resume Next
    wsAnt.Activate
    Exit Sub
Falhou:
    MsgBox "Não consegui montar o painel da aba CONFERENCIA: " & Err.Description & vbLf & _
           "As diferenças estão na aba CONFERENCIA_DETALHE.", vbExclamation, "Conferência"
End Sub

' c = colunas da T_CONF (unidade, situação, mês, o que falta, arquivo, conferido em); d = da T_CONF_DET (unidade, mês, tópico, diferença)
Private Sub DesenharPainel(ws As Worksheet, unids As Collection, mes As Long, unidIni As String, c As Variant, d As Variant)
    Dim tp() As String, fz() As String, onde() As String, i As Long, k As Long, r As Long, r1 As Long, r2 As Long, rU As Long, t1 As Long, t2 As Long
    Dim escuro As Long, normal As Long, cinza As Long, azul As Long, L As String, nf As String, pos As String, cu As String
    escuro = RGB(31, 50, 71): normal = RGB(34, 43, 54): cinza = RGB(107, 119, 133): azul = RGB(220, 233, 247)
    nf = "#,##0;[Red]-#,##0;""–"""
    tp = Split(TOPICOS, "|"): fz = Split(TOP_FAZER, "|"): onde = Split(TOP_ONDE, "|")
    ws.Columns("A").ColumnWidth = 27: ws.Columns("B").ColumnWidth = 18: ws.Columns("C:J").ColumnWidth = 15: ws.Columns("K").ColumnWidth = 18
    PintarTopo ws, 11, "Conferência DRE × A01", "Resultado (só ler). Escolha o mês e a unidade nas células azuis; o resto se ajusta.", "R"

    Celula ws.Range("A5"), "Mês", True, 10, normal
    Celula ws.Range("B5"), CDate(mes), True, 11, RGB(27, 79, 134)
    ws.Range("B5").NumberFormat = "mm/yyyy"
    For i = 0 To Month(CDate(mes)) - 1                ' meses do ano do BC, para a lista
        ws.Cells(5 + i, 13).Value = DateSerial(Year(CDate(mes)), Month(CDate(mes)) - i, 1)
        ws.Cells(5 + i, 13).NumberFormat = "mm/yyyy"
    Next i
    ws.Columns("M").Hidden = True
    ws.Range("B5").Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=$M$5:$M$" & 4 + Month(CDate(mes))

    ' 1) todas as unidades
    Celula ws.Range("A7"), "1. Todas as unidades: quanto falta, por tópico (R$)", True, 12, escuro
    Titulos ws, 8, 1, "Unidade|Situação|" & TOPICOS & "|Total", RGB(68, 84, 106)
    ws.Rows(8).RowHeight = 32
    r1 = 9: r2 = 8 + unids.Count
    For r = r1 To r2
        ws.Rows(r).RowHeight = 19
        Celula ws.Cells(r, 1), unids(r - 8), True, 10, normal
        pos = "MATCH($A" & r & "," & c(0) & ",0)"
        Celula ws.Cells(r, 2), "=IF(COUNTIF(" & c(0) & ",$A" & r & ")=0,""não conferido"",IF(N(INDEX(" & c(2) & "," & pos & "))<$B$5,""não conferido""," & _
               "IF(AND(INDEX(" & c(2) & "," & pos & ")=$B$5,INDEX(" & c(1) & "," & pos & ")=""A01 COM ERRO""),""A01 COM ERRO""," & _
               "IF(COUNTIFS(" & d(0) & ",$A" & r & "," & d(1) & ",$B$5)=0,""FECHADO"",""PENDENTE""))))", True, 9, cinza
        For k = 0 To 7
            L = Chr$(67 + k)
            Celula ws.Cells(r, 3 + k), "=IF($B" & r & "=""não conferido"","""",SUMIFS(" & d(3) & "," & d(0) & ",$A" & r & "," & d(1) & ",$B$5," & d(2) & "," & L & "$8))", False, 10, normal
        Next k
        Celula ws.Cells(r, 11), "=IF($B" & r & "=""não conferido"","""",SUM($C" & r & ":$J" & r & "))", True, 10, normal
        LinhaFina ws.Range(ws.Cells(r, 1), ws.Cells(r, 11))
    Next r
    ws.Range(ws.Cells(r1, 3), ws.Cells(r2, 11)).NumberFormat = nf
    ws.Range(ws.Cells(r1, 3), ws.Cells(r2, 11)).HorizontalAlignment = xlRight
    ws.Range(ws.Cells(r1, 2), ws.Cells(r2, 2)).HorizontalAlignment = xlCenter
    Celula ws.Cells(r2 + 1, 1), "Vermelho forte: R$ 100 mil ou mais. Custo é negativo: diferença negativa em linha de custo = custo que não chegou à Principal.", False, 9, cinza

    ' 2) uma unidade
    rU = r2 + 3
    Celula ws.Cells(rU, 1), "2. Uma unidade: o que fazer, por tópico", True, 12, escuro
    Celula ws.Cells(rU + 1, 1), "Unidade escolhida", True, 10, normal
    Celula ws.Cells(rU + 1, 2), unidIni, True, 11, RGB(27, 79, 134)
    ws.Range(ws.Cells(rU + 1, 2), ws.Cells(rU + 1, 3)).Merge
    ws.Range(ws.Cells(rU + 1, 2), ws.Cells(rU + 1, 3)).Interior.Color = azul
    ws.Range("B5").Interior.Color = azul
    ws.Cells(rU + 1, 2).HorizontalAlignment = xlCenter: ws.Range("B5").HorizontalAlignment = xlCenter
    ws.Cells(rU + 1, 2).Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=$A$" & r1 & ":$A$" & r2
    ws.Rows(rU + 1).RowHeight = 24
    Botao ws, ws.Range(ws.Cells(rU + 1, 10), ws.Cells(rU + 1, 11)), "Ver linha a linha", "VerDetalheUnidade", CorGrupo("R")
    cu = "$B$" & rU + 1
    pos = "MATCH(" & cu & "," & c(0) & ",0)"
    Celula ws.Cells(rU + 2, 1), "Arquivo conferido", False, 9, cinza
    Celula ws.Cells(rU + 2, 2), "=IFERROR(TRIM(RIGHT(SUBSTITUTE(INDEX(" & c(4) & "," & pos & "),""\"",REPT("" "",250)),250))&""  em ""&TEXT(INDEX(" & c(5) & "," & pos & "),""dd/mm"")&"" ""&TEXT(INDEX(" & c(5) & "," & pos & "),""hh:mm""),""ainda não conferida"")", False, 9, cinza
    Celula ws.Cells(rU + 3, 1), "Aviso", False, 9, cinza
    Celula ws.Cells(rU + 3, 2), "=IFERROR(IF(OR(INDEX(" & c(1) & "," & pos & ")=""NÃO CONFERIDO"",INDEX(" & c(1) & "," & pos & ")=""A01 COM ERRO""),INDEX(" & c(3) & "," & pos & "),""-""),""-"")", False, 9, RGB(156, 43, 30)
    With ws.Range(ws.Cells(rU + 3, 2), ws.Cells(rU + 3, 11))
        .Merge: .WrapText = True: .HorizontalAlignment = xlLeft
    End With
    ws.Rows(rU + 3).RowHeight = 26

    t1 = rU + 6: t2 = t1 + 7
    Titulos ws, t1 - 1, 1, "Tópico|Falta no mês (R$)|Linhas|% do total|O que fazer|||Onde|||Meses anteriores (R$)", RGB(68, 84, 106)
    ws.Rows(t1 - 1).RowHeight = 32
    For k = 0 To 7
        r = t1 + k
        ws.Rows(r).RowHeight = 28
        Celula ws.Cells(r, 1), tp(k), True, 10, normal
        Celula ws.Cells(r, 2), "=SUMIFS(" & d(3) & "," & d(0) & "," & cu & "," & d(1) & ",$B$5," & d(2) & ",$A" & r & ")", True, 10, normal
        Celula ws.Cells(r, 3), "=COUNTIFS(" & d(0) & "," & cu & "," & d(1) & ",$B$5," & d(2) & ",$A" & r & ")", False, 10, normal
        Celula ws.Cells(r, 4), "=IF($B$" & t2 + 1 & "=0,0,$B" & r & "/$B$" & t2 + 1 & ")", False, 10, normal
        Celula ws.Cells(r, 5), "=IF($C" & r & "+ABS($K" & r & ")=0,""nada a fazer"",""" & fz(k) & """)", False, 10, normal
        Celula ws.Cells(r, 8), "=IF($C" & r & "+ABS($K" & r & ")=0,"""",""" & onde(k) & """)", False, 9, cinza
        Celula ws.Cells(r, 11), "=SUMIFS(" & d(3) & "," & d(0) & "," & cu & "," & d(1) & ",""<""&$B$5," & d(2) & ",$A" & r & ")", False, 10, normal
        ws.Range(ws.Cells(r, 5), ws.Cells(r, 7)).Merge: ws.Cells(r, 5).WrapText = True
        ws.Range(ws.Cells(r, 8), ws.Cells(r, 10)).Merge: ws.Cells(r, 8).WrapText = True
        LinhaFina ws.Range(ws.Cells(r, 1), ws.Cells(r, 11))
    Next k
    r = t2 + 1
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 11)).Interior.Color = RGB(238, 241, 244)
    ws.Rows(r).RowHeight = 22
    Celula ws.Cells(r, 1), "Total", True, 10, normal
    Celula ws.Cells(r, 2), "=SUM(B" & t1 & ":B" & t2 & ")", True, 10, normal
    Celula ws.Cells(r, 3), "=SUM(C" & t1 & ":C" & t2 & ")", True, 10, normal
    Celula ws.Cells(r, 11), "=SUM(K" & t1 & ":K" & t2 & ")", True, 10, normal
    ws.Range(ws.Cells(t1, 2), ws.Cells(r, 2)).NumberFormat = nf
    ws.Range(ws.Cells(t1, 11), ws.Cells(r, 11)).NumberFormat = nf
    ws.Range(ws.Cells(t1, 3), ws.Cells(r, 3)).NumberFormat = "0;-0;""–"""
    ws.Range(ws.Cells(t1, 4), ws.Cells(r, 4)).NumberFormat = "0%;-0%;""–"""
    ws.Range(ws.Cells(t1, 3), ws.Cells(r, 4)).HorizontalAlignment = xlCenter

    ws.Range("B8:K8").HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(t1 - 1, 2), ws.Cells(t1 - 1, 4)).HorizontalAlignment = xlCenter
    ws.Cells(t1 - 1, 11).HorizontalAlignment = xlCenter

    ' cores: sem função nem separador na fórmula (a formatação condicional usa o idioma do Excel);
    ' a referência relativa vale a partir da célula ativa, por isso o Select antes de cada uma
    ws.Range("B" & r1).Select
    CorSe ws.Range("B" & r1 & ":B" & r2), "=$B" & r1 & "=""PENDENTE""", RGB(251, 227, 223), RGB(156, 43, 30)
    CorSe ws.Range("B" & r1 & ":B" & r2), "=$B" & r1 & "=""A01 COM ERRO""", RGB(251, 227, 223), RGB(156, 43, 30)
    CorSe ws.Range("B" & r1 & ":B" & r2), "=$B" & r1 & "=""FECHADO""", RGB(221, 241, 230), RGB(30, 107, 72)
    ws.Range("C" & r1).Select
    CorSe ws.Range("C" & r1 & ":J" & r2), "=($B" & r1 & "<>""não conferido"")*((C" & r1 & "<=-100000)+(C" & r1 & ">=100000))>0", RGB(246, 201, 193), -1
    CorSe ws.Range("C" & r1 & ":J" & r2), "=($B" & r1 & "<>""não conferido"")*(C" & r1 & "<>0)>0", RGB(252, 235, 232), -1
    ws.Range("A" & t1).Select
    CorSe ws.Range("A" & t1 & ":K" & t2), "=($C" & t1 & "=0)*($K" & t1 & "=0)>0", -1, RGB(163, 172, 182)
    ConfigurarImpressao ws
End Sub

' paisagem, 1 página. Sem impressora disponível o Excel dá erro no PageSetup: é opcional, segue sem isso (v21.1)
Private Sub ConfigurarImpressao(ws As Worksheet)
    On Error Resume Next
    With ws.PageSetup
        .Orientation = xlLandscape: .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = 1
    End With
    On Error GoTo 0
End Sub

Private Sub CorSe(rg As Range, f As String, fundo As Long, fonte As Long)
    With rg.FormatConditions.Add(Type:=xlExpression, Formula1:=f)
        If fundo >= 0 Then .Interior.Color = fundo
        If fonte >= 0 Then .Font.Color = fonte
        .StopIfTrue = True
    End With
End Sub

'------------------------------------------------------------------------------------------
' Só atualiza as consultas deste arquivo (sem mexer nos BCs).
Public Sub AtualizarBase()
    If Not PrepararPastaBase() Then Exit Sub
    ResolverPastaBCs
    DefinirLimiteComp
    PublicarMeses
    If Not AtualizarConsultas() Then Application.StatusBar = False: Exit Sub
    Application.StatusBar = False
    MsgBox "Base atualizada." & vbLf & "Pasta deste arquivo: " & mPastaBase & vbLf & _
           "Mês do BC: " & mMes & vbLf & "Tempo por consulta (s): " & mTempoBase & vbLf & _
           "Exportações lidas de: " & Absoluto(ParamValor("Pasta das exportações")), vbInformation, "Atualizar Base"
End Sub

' Atualiza as consultas UMA A UMA, em primeiro plano (sem Atualizar Tudo / espera assíncrona,
' que travavam o Excel). Salvamento Automático fica desligado durante a atualização.
Private Function AtualizarConsultas() As Boolean
    Dim cn As WorkbookConnection, n As Long, i As Long, t0 As Single, autoAnt As Boolean, temAuto As Boolean
    On Error Resume Next
    autoAnt = ThisWorkbook.AutoSaveOn: temAuto = (Err.Number = 0): Err.Clear
    If temAuto And autoAnt Then ThisWorkbook.AutoSaveOn = False
    On Error GoTo 0
    mTempoBase = ""
    n = ThisWorkbook.Connections.Count
    For Each cn In ThisWorkbook.Connections
        i = i + 1
        If cn.Type = xlConnectionTypeOLEDB Then
            ' só as que carregam em planilha; as "somente conexão" são calculadas por dentro delas
            If cn.RefreshWithRefreshAll Then
                Application.StatusBar = "Atualizando a Base: " & cn.Name & " (" & i & " de " & n & ")..."
                DoEvents
                t0 = Timer
                On Error GoTo Falhou
                cn.OLEDBConnection.BackgroundQuery = False
                If TemPlanilha(cn) Then cn.Refresh
                On Error GoTo 0
                Debug.Print cn.Name, Format$(Timer - t0, "0.0") & " s"
                mTempoBase = mTempoBase & IIf(mTempoBase = "", "", " | ") & cn.Name & " " & Format$(Timer - t0, "0")
            End If
        End If
    Next cn
    AtualizarConsultas = True
Sair:
    On Error Resume Next
    If temAuto And autoAnt Then ThisWorkbook.AutoSaveOn = True
    Application.StatusBar = False
    Exit Function
Falhou:
    MsgBox "A consulta '" & cn.Name & "' deu erro ao atualizar:" & vbLf & vbLf & Err.Description & vbLf & vbLf & _
           "Abra Dados > Consultas e Conexões, clique duas vezes nela e veja a etapa com erro.", vbCritical, "Atualizar Base"
    Resume Sair
End Function

' a conexão tem tabela carregada em alguma planilha? (somente conexão = não)
Private Function TemPlanilha(cn As WorkbookConnection) As Boolean
    Dim r As Variant
    On Error Resume Next
    r = cn.Ranges.Count
    TemPlanilha = (Err.Number = 0 And r > 0)
    On Error GoTo 0
End Function

' Descobre a pasta local deste arquivo (também quando aberto do SharePoint/OneDrive)
' e grava em PARAMETROS > "Pasta da Base (automático)", que as consultas usam.
Private Function PrepararPastaBase() As Boolean
    mPastaBase = PastaDaBase()
    If mPastaBase = "" Then
        MsgBox "Não consegui descobrir a pasta local deste arquivo (" & ThisWorkbook.Path & ")." & vbLf & vbLf & _
               "Abra a Base pela pasta sincronizada no Explorador de Arquivos (não pelo navegador) " & _
               "ou preencha caminhos completos na aba PARAMETROS.", vbCritical, "Pasta da Base"
        Exit Function
    End If
    DefinirParam "Pasta da Base (automático)", mPastaBase
    PrepararPastaBase = True
End Function

'------------------------------------------------------------------------------------------
Private Function AtualizarUmBC(unidade As String, ByVal caminho As String, loOR As ListObject, loCD As ListObject, loROL As ListObject, _
                               contasOR As String, contasCD As String, contasROL As String) As String
    Dim wb As Workbook, resumo As String, ok1 As Boolean, ok2 As Boolean, ok3 As Boolean, nomeArq As String, destino As String
    Dim nPivErro As Long, msgErro As String
    Dim wbAberto As Workbook, usarAberto As Boolean
    Dim falhaFontes As String, errAntes As Collection, errDepois As Collection, avisoErros As String
    Dim pc As PivotCache, t As Single, tempos As String, trab As String, versao As String

    If caminho = "" Or Dir$(caminho) = "" Then
        AtualizarUmBC = "ARQUIVO NÃO ENCONTRADO: confira o caminho na coluna Arquivo do BC"
        AddLog unidade, "", "", Empty, 0, 0, 0, 0, "arquivo não encontrado"
        Exit Function
    End If
    nomeArq = Mid$(caminho, InStrRev(caminho, "\") + 1)
    If mModo = "CÓPIA" Then
        trab = mPastaSaida & NomeTrabalho(nomeArq)
        If LCase$(trab) = LCase$(caminho) Then
            AtualizarUmBC = "A PASTA DE SAÍDA É A MESMA DO BC: troque 'Pasta de saída' na PARAMETROS"
            Exit Function
        End If
        If Not ArquivoAberto(trab) Is Nothing Then
            AtualizarUmBC = "A CÓPIA DE TRABALHO ESTÁ ABERTA (" & NomeTrabalho(nomeArq) & "): salve, feche e rode de novo"
            Exit Function
        End If
        If mUltCopia Then
            If Dir$(trab) <> "" Then
                resumo = "partiu da cópia de trabalho | "
                AddLog unidade, "", "", Empty, 0, 0, 0, 0, "BC de partida: cópia de trabalho " & trab
            Else
                destino = UltimaCopia(nomeArq)          ' cópias antigas <BC>_ATUALIZADO_<data> (até a v15)
                If destino <> "" Then
                    caminho = destino
                    resumo = "partiu de " & Mid$(destino, InStrRev(destino, "\") + 1) & " | "
                    AddLog unidade, "", "", Empty, 0, 0, 0, 0, "BC de partida: cópia antiga " & destino
                Else
                    resumo = "sem cópia de trabalho na pasta de saída: partiu do original | "
                End If
                destino = ""
            End If
        End If
    End If
    Set wbAberto = ArquivoAberto(caminho)
    If Not wbAberto Is Nothing Then
        If mModo <> "CÓPIA" And Not wbAberto.ReadOnly And Not wbAberto.Saved Then
            AtualizarUmBC = "O BC ESTÁ ABERTO COM ALTERAÇÕES NÃO SALVAS: salve (ou feche) e rode de novo"
            Exit Function
        End If
        If mModo <> "CÓPIA" And wbAberto.ReadOnly Then
            AtualizarUmBC = "O BC ESTÁ ABERTO SOMENTE LEITURA: feche e rode de novo"
            Exit Function
        End If
    End If

    On Error GoTo Erro
    ' cálculo manual ANTES de abrir: o Excel não recalcula o BC com os links externos fechados
    Application.Calculation = xlCalculationManual
    If mFontes Is Nothing Then Set mFontes = New Collection
    DefinirLimiteComp
    t = Timer
    If mModo = "CÓPIA" Then
        ' trabalha direto na cópia de trabalho: o BC original nunca é aberto para edição.
        ' A cópia de trabalho atual vai antes para _versoes (e é dela que parte no modo ÚLTIMA CÓPIA).
        If Dir$(trab) <> "" Then
            versao = GuardarVersao(trab)
            If mUltCopia Then caminho = versao: Set wbAberto = Nothing
        End If
        destino = trab
        If wbAberto Is Nothing Then
            FileCopy caminho, destino
        Else
            wbAberto.SaveCopyAs destino      ' BC aberto: copia como está na tela
        End If
        Set wb = Workbooks.Open(Filename:=destino, UpdateLinks:=0)
    ElseIf wbAberto Is Nothing Then
        FileCopy caminho, mPastaSaida & SemExtensao(nomeArq) & "_BACKUP_" & mCarimbo & Extensao(nomeArq)
        Set wb = Workbooks.Open(Filename:=caminho, UpdateLinks:=0)
    Else
        wbAberto.SaveCopyAs mPastaSaida & SemExtensao(nomeArq) & "_BACKUP_" & mCarimbo & Extensao(nomeArq)
        Set wb = wbAberto: usarAberto = True
    End If
    Marcar tempos, "copiar e abrir", t
    Set errAntes = ContarErros(wb)

    ' abre (só leitura) os arquivos ligados ao BC (A01_..._DRE_REAL, BASE NOMES...):
    ' SOMASES em arquivo fechado vira #VALOR! e isso se espalha pela Principal e pela DRE.
    ' Ficam abertos até o fim da rodada (o próximo BC costuma usar os mesmos).
    falhaFontes = AbrirFontes(wb, mFontes)
    Marcar tempos, "links", t

    ok1 = True: ok2 = True: ok3 = True
    If mAbas <> "" Then resumo = resumo & "só as abas " & AbasTxt() & ": "
    If AbaLigada("OUTRAS RECEITAS") Then ok1 = ProcessarTabela(wb, "T_OutrasReceitas", "OUTRAS RECEITAS", loOR, unidade, contasOR, resumo)
    If AbaLigada("C_DIRETOS") Then ok2 = ProcessarTabela(wb, "C_Diretos", "C_DIRETOS", loCD, unidade, contasCD, resumo)
    If Not loROL Is Nothing And contasROL <> "|" And AbaLigada("ROL") Then
        ' a tabela da aba ROL tem nomes diferentes nos BCs (T_ROL, _RAZAO, _ROL)
        ok3 = ProcessarTabela(wb, "T_ROL|_RAZAO|_ROL", "ROL", loROL, unidade, contasROL, resumo)
    End If
    If Not mPCLD Is Nothing And AbaLigada("PECLD") Then
        If Not ProcessarPECLD(wb, mPCLD, unidade, resumo) Then ok3 = False
    End If
    If mPrincipal And AbaLigada("PRINCIPAL") Then
        If Not ProcessarPrincipal(wb, unidade, resumo) Then ok3 = False
        If mCliNovos Then
            If Not ClientesNovosPrincipal(wb, unidade, resumo) Then ok3 = False
        End If
    End If
    If Not mOcup Is Nothing And AbaLigada("OCUPAÇÃO") Then
        If mOcup.Count > 0 Then
            If Not ProcessarOcupacao(wb, unidade, resumo) Then ok3 = False
        End If
    End If
    If Not mQIdx Is Nothing And AbaLigada("% MO UNIDADE") Then
        If Not ProcessarMO(wb, unidade, resumo) Then ok3 = False
    End If

    Marcar tempos, "tabelas", t

    ' recalcula SÓ o BC (marca as células como pendentes); antes era CalculateFull,
    ' que recalculava também os links abertos e a própria Base
    RecalcularBC wb
    Marcar tempos, "cálculo", t
    ' cada cache de dinâmica uma vez (várias dinâmicas podem dividir o mesmo cache),
    ' depois do cálculo para as dinâmicas lerem os valores já recalculados
    For Each pc In wb.PivotCaches
        On Error Resume Next
        pc.Refresh
        If Err.Number <> 0 Then nPivErro = nPivErro + 1: Err.Clear
        On Error GoTo Erro
    Next pc
    Application.Calculate                    ' fórmulas que leem as dinâmicas
    Marcar tempos, "dinâmicas", t
    If Not ConferirPECLD(wb, unidade, resumo) Then ok3 = False
    resumo = resumo & " | " & ConferirDRE(wb, unidade, IIf(mModo = "CÓPIA", destino, caminho))
    Marcar tempos, "conferência DRE", t
    If mExportar Then
        resumo = resumo & ExportarCDiretosDoBC(wb, unidade)
        Marcar tempos, "exportar operação", t
    End If
    Set errDepois = ContarErros(wb)
    avisoErros = CompararErros(errAntes, errDepois)

    If usarAberto Then
        wb.Save                              ' estava aberto: salva e deixa aberto
    Else
        wb.Close SaveChanges:=True
    End If
    Set wb = Nothing
    Marcar tempos, "salvar", t
    AddLog unidade, "", "", Empty, 0, 0, 0, 0, "Tempo (s): " & tempos

    If nPivErro > 0 Then resumo = resumo & " | " & nPivErro & " tabela(s) dinâmica(s) não atualizaram"
    If falhaFontes <> "" Then
        resumo = resumo & " | NÃO ABRIU os links: " & falhaFontes
        AddLog unidade, "", "", Empty, 0, 0, 0, 0, "Links externos que não abriram (fórmulas ligadas a eles podem dar #VALOR!): " & falhaFontes
    End If
    If avisoErros <> "" Then
        resumo = resumo & " | ERROS NOVOS EM FÓRMULAS: " & avisoErros
        AddLog unidade, "", "", Empty, 0, 0, 0, 0, "Erros novos em fórmulas depois de recalcular: " & avisoErros
    End If
    AtualizarUmBC = IIf(ok1 And ok2 And ok3 And falhaFontes = "" And avisoErros = "", "OK", "VER LOG") & " | " & resumo & IIf(mModo = "CÓPIA", " | salvo em " & destino, "")
    Exit Function

Erro:
    msgErro = Err.Description
    Resume Fechar
Fechar:
    On Error Resume Next
    If Not wb Is Nothing And Not usarAberto Then wb.Close SaveChanges:=False
    If mModo = "CÓPIA" And destino <> "" Then
        Kill destino                                       ' cópia incompleta não fica na pasta
        If versao <> "" Then Name versao As destino         ' e a cópia de trabalho anterior volta
    End If
    If usarAberto Then
        AtualizarUmBC = "ERRO: " & msgErro & " (o BC aberto pode ter ficado pela metade: feche SEM salvar; o backup está na pasta de saída)"
    Else
        AtualizarUmBC = "ERRO: " & msgErro & " (nada foi salvo neste BC" & IIf(versao <> "", "; a cópia de trabalho anterior foi mantida", "") & ")"
    End If
    AddLog unidade, "", "", Empty, 0, 0, 0, 0, "ERRO: " & msgErro
End Function

'------------------------------------------------------------------------------------------
' Concilia, por documento, a tabela nomeTab do BC com as linhas da unidade na Base.
' Grupo = Documento + Conta + Competência (só contas da aba CONTAS deste destino).
'   IGUAL     (mesmo total no BC e no Plano): linhas do BC ficam como estão (rateio e NOME preservados)
'   NOVO      (só no Plano): linhas do Plano entram no fim da tabela, NOME em branco
'   DIFERENTE (total mudou): linhas do BC saem, entram as do Plano; NOME devolvido quando dá
'   REMOVIDO  (só no BC): linhas do BC saem
' Linhas de outras contas não são tocadas.
Private Function ProcessarTabela(wb As Workbook, nomeTab As String, rotulo As String, src As ListObject, _
                                 unidade As String, contas As String, ByRef resumo As String) As Boolean
    Dim lo As ListObject, ws As Worksheet, hdrR As Range, rng As Range
    Dim vS As Variant, nS As Long, idxS() As Long, sIdx(1 To 15) As Long, sU As Long
    Dim tIdx(1 To 15) As Long, ehPlano() As Boolean, ehFormula() As Boolean, fCol() As String
    Dim vOld As Variant, fOld As Variant, oldN As Long, ncol As Long
    Dim i As Long, j As Long, k As Long, g As Long, conta As String, chave As String
    Dim gCol As New Collection, nG As Long, cap As Long
    Dim gSumO() As Double, gSumN() As Double, gNO() As Long, gNN() As Long, gCat() As Long, gDoc() As String, gConta() As String, gComp() As Variant
    Dim oG() As Long, sG() As Long, apagar() As Boolean, nApagar As Long, addIdx() As Long, nAdd As Long
    Dim cFull As New Collection, cGrp As New Collection, cAmb As New Collection
    Dim nForm As Long, nConst As Long, jNome As Long, nNomeVolta As Long, nNomeVazio As Long, achou As Boolean
    Dim totAnt As New Collection, totDep As New Collection, chaves As New Collection
    Dim nIg As Long, nNovo As Long, nDif As Long, nRem As Long, linNovo As Long, valNovo As Double
    Dim curN As Long, falta As Long, saida() As Variant, v As Variant, tinhaTotais As Boolean, obs As String
    Dim nFora As Long, valFora As Double, cls As Long
    Dim fechBC As New Collection, fechPl As New Collection, chFech As New Collection, nFechDif As Long
    Dim clsS() As Long, usadas As New Collection, mesesBC As New Collection, nunca As New Collection, chNunca As New Collection
    Dim nCand As Long, nMesFalt As Long, mesFalt As New Collection, ch As Variant
    Dim mesSemConta As New Collection, faltPl As New Collection, chFalt As New Collection, compTxt As String
    Dim totPl As New Collection, chavesPl As New Collection, mk As String, somaO As Double, somaN As Double, a As Variant, nMesIg As Long

    Set lo = AcharTabela(wb, nomeTab)

    ' linhas da Base para esta unidade
    sU = IdxCol(src, "Unidade BC")
    For k = 1 To 15: sIdx(k) = IdxCol(src, mNomes(k)): Next k
    If Not src.DataBodyRange Is Nothing Then vS = src.DataBodyRange.Value
    If Not IsEmpty(vS) Then
        ReDim idxS(1 To UBound(vS, 1)): ReDim clsS(1 To UBound(vS, 1))
        For i = 1 To UBound(vS, 1)
            If UCase$(Trim$(Txt(vS(i, sU)))) = UCase$(unidade) Then
                If ContaNaLista(ContaDaLinha(vS, i, sIdx), contas) Then
                    cls = ClasseComp(vS(i, sIdx(P_COMP)))
                    If cls = 1 Then
                        nFora = nFora + 1: valFora = valFora + NumOuZero(vS(i, sIdx(P_VALOR)))
                    Else
                        ' candidata: o filtro (conta nunca usada / mês fechado) é feito depois de ler o BC
                        nS = nS + 1: idxS(nS) = i: clsS(nS) = cls
                    End If
                End If
            End If
        Next i
    End If

    If lo Is Nothing Then
        If nS > 0 Then
            resumo = resumo & rotulo & ": BC SEM A TABELA " & nomeTab & " (" & nS & " linhas do Plano ficaram de fora). "
            AddLog unidade, rotulo, "", Empty, 0, 0, nS, 0, "BC sem a tabela " & nomeTab & ": linhas do Plano não entraram"
            ProcessarTabela = False
        Else
            resumo = resumo & rotulo & ": sem tabela e sem dados. "
            ProcessarTabela = True
        End If
        Exit Function
    End If

    Set ws = lo.Parent
    ncol = lo.ListColumns.Count
    ReDim ehPlano(1 To ncol): ReDim ehFormula(1 To ncol): ReDim fCol(1 To ncol)
    For k = 1 To 15
        tIdx(k) = IdxCol(lo, mNomes(k))
        If tIdx(k) = 0 And Norm(mNomes(k)) = "codigo centro de custo" Then tIdx(k) = IdxCol(lo, "CC")   ' Itajaí 5 e Sumaré
        If tIdx(k) = 0 Then
            resumo = resumo & rotulo & ": ERRO, a tabela não tem a coluna '" & mNomes(k) & "' (nada mudou nesta aba). "
            AddLog unidade, rotulo, "", Empty, 0, 0, 0, 0, "ERRO: falta a coluna " & mNomes(k)
            ProcessarTabela = False
            Exit Function
        End If
        ehPlano(tIdx(k)) = True
    Next k
    jNome = IdxCol(lo, "NOME")
    If jNome = 0 Then jNome = IdxCol(lo, "NOME CLIENTE")
    If rotulo = "ROL" Then jNome = 0          ' na ROL o CLIENTE sai do Gerador: NOME em branco é normal
    If jNome > 0 Then
        If ehPlano(jNome) Then jNome = 0
    End If

    If Not lo.DataBodyRange Is Nothing Then
        oldN = lo.ListRows.Count
        vOld = lo.DataBodyRange.Value
        fOld = lo.DataBodyRange.FormulaR1C1
    End If

    ' fórmula de cada coluna extra (a da maioria das linhas)
    For j = 1 To ncol
        If Not ehPlano(j) Then
            nForm = 0: nConst = 0
            For i = 1 To oldN
                If Left$(CStr(fOld(i, j)), 1) = "=" Then
                    nForm = nForm + 1
                    If fCol(j) = "" Then
                        fCol(j) = CStr(fOld(i, j))
                    End If
                ElseIf CStr(fOld(i, j)) <> "" Then
                    nConst = nConst + 1
                End If
            Next i
            ehFormula(j) = (nForm > 0 And nForm >= nConst)
        End If
    Next j

    ' o que o BC já tem: contas usadas nesta aba (qualquer mês) e meses de cada conta
    For i = 1 To oldN
        If Not LinhaVazia(vOld, i, tIdx) Then
            conta = ContaDaLinha(vOld, i, tIdx)
            If ContaNaLista(conta, contas) Then
                GuardarSeNovo usadas, conta, True
                GuardarSeNovo mesesBC, conta & "|" & ChaveComp(vOld(i, tIdx(P_COMP))), True
            ElseIf Trim$(conta) = "" Then
                GuardarSeNovo mesSemConta, CStr(ChaveComp(vOld(i, tIdx(P_COMP)))), True     ' linha lançada sem Código Conta
            End If
        End If
    Next i
    ' filtra as linhas do Plano:
    '  - conta que nunca apareceu nesta aba do BC: ignora (ex.: combustível onde não é custo direto; não vale para a ROL)
    '  - mês fechado que o BC JÁ TEM: não mexe (só aviso no LOG)
    '  - mês fechado que o BC NÃO tem: só entra com o parâmetro "Preencher meses anteriores que faltam no BC" = SIM
    '    e se o BC não tem, naquele mês, linhas sem Código Conta (podem ser estes mesmos lançamentos; v18.2)
    nCand = nS: nS = 0
    For i = 1 To nCand
        conta = ContaDaLinha(vS, idxS(i), sIdx)
        mk = conta & "|" & ChaveComp(vS(idxS(i), sIdx(P_COMP)))
        If Not Existe(usadas, conta) And rotulo <> "ROL" And Not ContaLiberada(unidade, conta) Then   ' na ROL conta nova de receita entra
            Somar nunca, chNunca, conta, NumOuZero(vS(idxS(i), sIdx(P_VALOR)))
        ElseIf clsS(i) = -1 And Existe(mesesBC, mk) Then
            Somar fechPl, chFech, mk, NumOuZero(vS(idxS(i), sIdx(P_VALOR)))
        ElseIf clsS(i) = -1 And (Not mPreencherAnt Or Existe(mesSemConta, CStr(ChaveComp(vS(idxS(i), sIdx(P_COMP)))))) Then
            Somar faltPl, chFalt, mk, NumOuZero(vS(idxS(i), sIdx(P_VALOR)))
        Else
            If clsS(i) = -1 Then GuardarSeNovo mesFalt, mk, True
            nS = nS + 1: idxS(nS) = idxS(i)
        End If
    Next i

    ' grupos documento + conta + competência
    cap = oldN + nS + 1
    ReDim gSumO(1 To cap): ReDim gSumN(1 To cap): ReDim gNO(1 To cap): ReDim gNN(1 To cap): ReDim gCat(1 To cap)
    ReDim gDoc(1 To cap): ReDim gConta(1 To cap): ReDim gComp(1 To cap)
    ReDim oG(1 To oldN + 1): ReDim sG(1 To nS + 1): ReDim apagar(1 To oldN + 1): ReDim addIdx(1 To nS + 1)
    For i = 1 To oldN
        If LinhaVazia(vOld, i, tIdx) Then
            apagar(i) = True: nApagar = nApagar + 1          ' linha em branco sai
        Else
            conta = ContaDaLinha(vOld, i, tIdx)
            cls = 9
            If ContaNaLista(conta, contas) Then cls = ClasseComp(vOld(i, tIdx(P_COMP)))
            If cls = -1 Then Somar fechBC, chFech, conta & "|" & ChaveComp(vOld(i, tIdx(P_COMP))), NumOuZero(vOld(i, tIdx(P_VALOR)))
            If cls = 0 Then
                chave = ChaveGrupo(vOld, i, tIdx, conta)
                g = IdGrupo(gCol, chave, nG): oG(i) = g
                If gDoc(g) = "" Then gDoc(g) = Txt(vOld(i, tIdx(P_DOC))): gConta(g) = conta: gComp(g) = vOld(i, tIdx(P_COMP))
                gSumO(g) = gSumO(g) + NumOuZero(vOld(i, tIdx(P_VALOR))): gNO(g) = gNO(g) + 1
                Somar totAnt, chaves, conta & "|" & ChaveComp(vOld(i, tIdx(P_COMP))), NumOuZero(vOld(i, tIdx(P_VALOR)))
            End If
        End If
    Next i
    For i = 1 To nS
        conta = ContaDaLinha(vS, idxS(i), sIdx)
        chave = ChaveGrupo(vS, idxS(i), sIdx, conta)
        g = IdGrupo(gCol, chave, nG): sG(i) = g
        If gDoc(g) = "" Then gDoc(g) = Txt(vS(idxS(i), sIdx(P_DOC))): gConta(g) = conta: gComp(g) = vS(idxS(i), sIdx(P_COMP))
        gSumN(g) = gSumN(g) + NumOuZero(vS(idxS(i), sIdx(P_VALOR))): gNN(g) = gNN(g) + 1
        Somar totPl, chavesPl, conta & "|" & ChaveComp(vS(idxS(i), sIdx(P_COMP))), NumOuZero(vS(idxS(i), sIdx(P_VALOR)))
    Next i
    For g = 1 To nG
        ' 1º o mês: se o total da conta no mês já bate com o Plano, o mês fica como está no BC
        ' (o BC costuma juntar vários documentos num lançamento por cliente / ratear)
        mk = gConta(g) & "|" & ChaveComp(gComp(g))
        somaO = 0: somaN = 0
        If Existe(totAnt, mk) Then
            a = totAnt(mk): somaO = a(1)
        End If
        If Existe(totPl, mk) Then
            a = totPl(mk): somaN = a(1)
        End If
        If Abs(somaO - somaN) < TOL Then
            gCat(g) = 1: nIg = nIg + 1
            If gNO(g) = 0 Or gNN(g) = 0 Or Abs(gSumN(g) - gSumO(g)) >= TOL Then nMesIg = nMesIg + 1
        ElseIf gNN(g) = 0 Then
            gCat(g) = 3: nRem = nRem + 1
        ElseIf gNO(g) = 0 Then
            gCat(g) = 2: nNovo = nNovo + 1
        ElseIf Abs(gSumN(g) - gSumO(g)) < TOL Then
            gCat(g) = 1: nIg = nIg + 1
        Else
            gCat(g) = 4: nDif = nDif + 1
        End If
    Next g

    ' linhas do BC que saem (removido / diferente); guarda o que era digitado nas diferentes
    For i = 1 To oldN
        If oG(i) > 0 Then
            If gCat(oG(i)) = 3 Or gCat(oG(i)) = 4 Then
                apagar(i) = True: nApagar = nApagar + 1
                If gCat(oG(i)) = 4 Then
                    conta = ContaDaLinha(vOld, i, tIdx)
                    For j = 1 To ncol
                        If Not ehPlano(j) Then
                            If Left$(CStr(fOld(i, j)), 1) <> "=" And CStr(fOld(i, j)) <> "" Then
                                GuardarSeNovo cFull, j & "#" & ChaveCompleta(vOld, i, tIdx, conta), vOld(i, j)
                                If Existe(cGrp, j & "#" & oG(i)) Then
                                    If Txt(Pegar(cGrp, j & "#" & oG(i))) <> Txt(vOld(i, j)) Then GuardarSeNovo cAmb, j & "#" & oG(i), True
                                Else
                                    cGrp.Add vOld(i, j), j & "#" & oG(i)
                                End If
                            End If
                        End If
                    Next j
                End If
            Else
                Somar totDep, chaves, gConta(oG(i)) & "|" & ChaveComp(vOld(i, tIdx(P_COMP))), NumOuZero(vOld(i, tIdx(P_VALOR)))
            End If
        End If
    Next i
    ' linhas do Plano que entram (novo / diferente)
    For i = 1 To nS
        If gCat(sG(i)) = 2 Or gCat(sG(i)) = 4 Then
            nAdd = nAdd + 1: addIdx(nAdd) = i
            Somar totDep, chaves, gConta(sG(i)) & "|" & ChaveComp(vS(idxS(i), sIdx(P_COMP))), NumOuZero(vS(idxS(i), sIdx(P_VALOR)))
            If gCat(sG(i)) = 2 Then linNovo = linNovo + 1: valNovo = valNovo + NumOuZero(vS(idxS(i), sIdx(P_VALOR)))
        End If
    Next i

    ' espaço abaixo da tabela (conferido ANTES de mexer)
    Set hdrR = lo.HeaderRowRange
    falta = nAdd - nApagar
    If falta > 0 Then
        Set rng = hdrR.Offset(oldN + 1).Resize(falta)
        If Application.WorksheetFunction.CountA(rng) > 0 Then
            resumo = resumo & rotulo & ": ERRO, há conteúdo logo abaixo da tabela (linhas " & rng.Row & " a " & rng.Row + rng.Rows.Count - 1 & "); nada mudou nesta aba. "
            AddLog unidade, rotulo, "", Empty, 0, 0, 0, 0, "ERRO: conteúdo abaixo da tabela impede incluir " & nAdd & " linhas"
            ProcessarTabela = False
            Exit Function
        End If
    End If
    tinhaTotais = lo.ShowTotals
    If tinhaTotais Then lo.ShowTotals = False
    If LimparFiltros(ws) Then resumo = resumo & rotulo & ": filtros da aba foram limpos. "

    ' 1) apaga de baixo para cima, em blocos de linhas seguidas (uma exclusão por bloco)
    i = oldN
    Do While i >= 1
        If apagar(i) Then
            j = i
            Do While j > 1
                If Not apagar(j - 1) Then Exit Do
                j = j - 1
            Loop
            If i - j + 1 >= lo.ListRows.Count Then
                For k = i To j Step -1
                    lo.ListRows(k).Delete
                Next k
            Else
                lo.DataBodyRange.Rows(j).Resize(i - j + 1).Delete xlShiftUp
            End If
            i = j - 1
        Else
            i = i - 1
        End If
    Loop

    ' 2) inclui no fim
    If nAdd > 0 Then
        If lo.DataBodyRange Is Nothing Then
            curN = 0
        Else
            curN = lo.ListRows.Count
        End If
        lo.Resize hdrR.Resize(curN + nAdd + 1)
        ReDim saida(1 To nAdd, 1 To 1)
        For k = 1 To 15
            For i = 1 To nAdd
                v = vS(idxS(addIdx(i)), sIdx(k))
                If k = P_CONTA Then v = ContaDaLinha(vS, idxS(addIdx(i)), sIdx)
                saida(i, 1) = v
            Next i
            Set rng = lo.ListColumns(tIdx(k)).DataBodyRange.Rows(curN + 1).Resize(nAdd)
            If k = P_COMP Or k = P_DATA Or k = P_VALOR Then
                If curN > 0 Then rng.NumberFormat = lo.ListColumns(tIdx(k)).DataBodyRange.Cells(1, 1).NumberFormat
            Else
                rng.NumberFormat = "@"
            End If
            EscreverColuna rng, saida
        Next k
        For j = 1 To ncol
            If Not ehPlano(j) Then
                Set rng = lo.ListColumns(j).DataBodyRange.Rows(curN + 1).Resize(nAdd)
                If ehFormula(j) Then rng.FormulaR1C1 = fCol(j)
                For i = 1 To nAdd
                    achou = False
                    g = sG(addIdx(i))
                    If gCat(g) = 4 Then
                        conta = gConta(g)
                        chave = j & "#" & ChaveCompleta(vS, idxS(addIdx(i)), sIdx, conta)
                        If Existe(cFull, chave) Then
                            PorValor rng.Cells(i, 1), Pegar(cFull, chave): achou = True
                        ElseIf Existe(cGrp, j & "#" & g) And Not Existe(cAmb, j & "#" & g) Then
                            PorValor rng.Cells(i, 1), Pegar(cGrp, j & "#" & g): achou = True
                        End If
                    End If
                    If j = jNome Then
                        If achou Then
                            nNomeVolta = nNomeVolta + 1
                        Else
                            nNomeVazio = nNomeVazio + 1
                        End If
                    End If
                Next i
            End If
        Next j
    End If
    If tinhaTotais Then lo.ShowTotals = True

    ' log
    LogTotais unidade, rotulo, chaves, totAnt, totDep
    For g = 1 To nG
        If gCat(g) = 3 Or gCat(g) = 4 Then
            If gCat(g) = 3 Then
                obs = "REMOVIDO: doc " & gDoc(g) & " não está mais no Plano nesta competência"
            Else
                obs = "DIFERENTE: doc " & gDoc(g) & " mudou de valor; linhas do BC trocadas pelas do Plano (refazer rateio se havia)"
            End If
            AddLog unidade, rotulo, gConta(g), gComp(g), gNO(g), gSumO(g), gNN(g), gSumN(g), obs
        End If
    Next g
    If jNome > 0 And nNomeVazio > 0 Then AddLog unidade, rotulo, "NOME", Empty, 0, 0, nNomeVazio, 0, nNomeVazio & " linha(s) nova(s) com NOME em branco: preencher no BC (CLIENTE fica #N/D até lá)"

    resumo = resumo & rotulo & ": " & nIg & " doc(s) mantidos (" & nMesIg & " só porque o total do mês já batia); " & nNovo & " novo(s) (" & linNovo & " linhas, R$ " & Format$(valNovo, "#,##0") & "); " & _
             nDif & " diferente(s); " & nRem & " removido(s)"
    If jNome > 0 And nAdd > 0 Then resumo = resumo & "; NOME: " & nNomeVolta & " devolvido(s), " & nNomeVazio & " EM BRANCO"
    nFechDif = AvisarMesesFechados(unidade, rotulo, chFech, fechBC, fechPl)
    For Each ch In chNunca
        a = nunca(CStr(ch))
        AddLog unidade, rotulo, CStr(ch), Empty, 0, 0, a(0), a(1), "Conta nunca usada nesta aba do BC: " & a(0) & " linha(s) do Plano ignoradas"
    Next ch
    If chNunca.Count > 0 Then resumo = resumo & "; " & chNunca.Count & " conta(s) ignorada(s) por nunca terem sido usadas neste BC"
    For Each ch In chFalt
        a = faltPl(CStr(ch))
        compTxt = Mid$(CStr(ch), InStr(CStr(ch), "|") + 1)
        mk = compTxt
        If IsNumeric(compTxt) Then mk = Format$(CDate(CLng(compTxt)), "yyyy.mm")
        AddLog unidade, rotulo, Left$(CStr(ch), InStr(CStr(ch), "|") - 1), Empty, 0, 0, a(0), a(1), _
               "AVISO: mês anterior (" & mk & ") em que o BC não tem esta conta e o Plano tem: NÃO preenchido" & _
               IIf(Existe(mesSemConta, compTxt), " (o BC tem linhas sem Código Conta nesse mês: podem ser estes lançamentos)", " (parâmetro 'Preencher meses anteriores que faltam no BC' = NÃO)")
    Next ch
    If chFalt.Count > 0 Then resumo = resumo & "; AVISO: " & chFalt.Count & " conta(s)/mês(es) anteriores que faltam no BC não foram preenchidos (ver LOG)"
    nMesFalt = mesFalt.Count
    If nMesFalt > 0 Then resumo = resumo & "; " & nMesFalt & " conta(s)/mês(es) anteriores que faltavam no BC foram preenchidos"
    If nFechDif > 0 Then resumo = resumo & "; AVISO: " & nFechDif & " conta(s)/mês(es) antes de " & mIniTxt & " diferem do Plano (não mexidos, ver LOG)"
    If nFora > 0 Then
        resumo = resumo & "; " & nFora & " linha(s) do Plano com competência depois de " & mMes & " ficaram de fora"
        AddLog unidade, rotulo, "", Empty, 0, 0, nFora, valFora, "Competência depois do mês do BC (" & mMes & "): linhas do Plano não entraram"
    End If
    resumo = resumo & ". "
    ProcessarTabela = True
End Function

'------------------------------------------------------------------------------------------
' OCUPAÇÃO (Power BI, medida "média de posições por cliente")
' Pasta do parâmetro "Pasta da ocupação (Power BI)": um .xlsx exportado por unidade e mês.
' O mês e a unidade vêm do texto "Filtros aplicados" que o Power BI põe na A1:
'   "Date é igual a ou está depois de 01/10/2026 e está antes de 01/11/2026" / "NOME_UNIDADE é AGQ Itajaí"
' Unidade BC: pela tabela T_OCUP_UNID (Unidade BC x NOME_UNIDADE do Power BI) ou, se não estiver lá,
' pelo nome do arquivo começando/contendo a Unidade BC (ex.: "CD ITAJAÍ 4 - 2026.10.xlsx").
Private Sub LerOcupacao()
    Dim pasta As String, f As String, lo As ListObject, cU As Long, cN As Long, i As Long, mapa As New Collection
    Dim wbO As Workbook, ws As Worksheet, filtro As String, ini As Long, fim As Long, uniPBI As String, uniBC As String
    Dim v As Variant, jN As Long, jV As Long, r As Long, r0 As Long, nR As Long, ch As String, n As Long
    Dim nomes() As String, vals() As Double, dt As Date, ant As Variant, nArq As Long, nOk As Long
    Dim loB As ListObject, unidsBC As String

    Set mOcup = New Collection: mOcupUnid = ";"
    pasta = Absoluto(TrocarMarcadores(Trim$(ParamValor("Pasta da ocupação (Power BI)"))))
    If pasta = "" Then Exit Sub
    If Right$(pasta, 1) <> "\" Then pasta = pasta & "\"
    If Dir$(pasta, vbDirectory) = "" Then
        AddLog "BASE", "OCUPAÇÃO", "", Empty, 0, 0, 0, 0, "Ocupação: pasta não encontrada: " & pasta
        Exit Sub
    End If
    Set lo = AcharTabela(ThisWorkbook, "T_OCUP_UNID")
    If Not lo Is Nothing Then
        cU = IdxCol(lo, "Unidade BC"): cN = IdxCol(lo, "NOME_UNIDADE")
        If cU = 0 Or cN = 0 Then
            AddLog "BASE", "OCUPAÇÃO", "", Empty, 0, 0, 0, 0, "Ocupação: a T_OCUP_UNID precisa das colunas 'Unidade BC' e 'NOME_UNIDADE'"
        ElseIf Not lo.DataBodyRange Is Nothing Then
            For i = 1 To lo.ListRows.Count
                ch = Norm(Txt(lo.DataBodyRange.Cells(i, cN).Value))
                If ch <> "" And Not Existe(mapa, ch) Then mapa.Add Trim$(Txt(lo.DataBodyRange.Cells(i, cU).Value)), ch
            Next i
        End If
    End If
    ' unidades do T_BCS, para reconhecer pelo nome do arquivo
    Set loB = AcharTabela(ThisWorkbook, "T_BCS")
    unidsBC = ""
    If Not loB Is Nothing Then
        If Not loB.DataBodyRange Is Nothing And IdxCol(loB, "Unidade BC") > 0 Then
            For i = 1 To loB.ListRows.Count
                unidsBC = unidsBC & "|" & Trim$(Txt(loB.DataBodyRange.Cells(i, IdxCol(loB, "Unidade BC")).Value))
            Next i
        End If
    End If

    f = Dir$(pasta & "*.xlsx")
    Do While f <> ""
        If Left$(f, 2) <> "~$" Then
            nArq = nArq + 1
            Set wbO = Nothing
            On Error Resume Next
            Set wbO = Workbooks.Open(Filename:=pasta & f, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
            On Error GoTo 0
            If wbO Is Nothing Then
                AddLog "BASE", "OCUPAÇÃO", "", Empty, 0, 0, 0, 0, "Ocupação: não consegui abrir " & f
            Else
                Set ws = wbO.Worksheets(1)
                filtro = Replace(Txt(ws.Range("A1").Value), vbCr, vbLf)
                ini = DataDoFiltro(filtro, "depois de ")
                fim = DataDoFiltro(filtro, "antes de ")
                uniPBI = TextoDoFiltro(filtro, "NOME_UNIDADE é ")
                ' cabeçalho: a linha com NOME_EMPRESA (nas primeiras 10)
                r0 = 0: jN = 0: jV = 0
                For r = 1 To 10
                    For i = 1 To 5
                        If Norm(Txt(ws.Cells(r, i).Value)) = "nome_empresa" Then r0 = r: jN = i
                    Next i
                    If r0 > 0 Then Exit For
                Next r
                If r0 > 0 Then jV = jN + 1
                If ini = 0 Or fim <> CLng(DateSerial(Year(ini), Month(ini) + 1, 1)) Or Day(CDate(ini)) <> 1 Then
                    AddLog "BASE", "OCUPAÇÃO", "", Empty, 0, 0, 0, 0, "Ocupação: " & f & " ignorado: o filtro de data precisa ser um mês inteiro (de 01/MM até 01 do mês seguinte)"
                Else
                    uniBC = ""
                    If uniPBI <> "" Then
                        If Existe(mapa, Norm(uniPBI)) Then uniBC = mapa(Norm(uniPBI))
                    End If
                    If uniBC = "" Then uniBC = UnidadePeloArquivo(f, unidsBC)
                End If
                If ini = 0 Or fim <> CLng(DateSerial(Year(ini), Month(ini) + 1, 1)) Or Day(CDate(ini)) <> 1 Then
                    ' já avisado acima
                ElseIf r0 = 0 Then
                    AddLog "BASE", "OCUPAÇÃO", "", CDate(ini), 0, 0, 0, 0, "Ocupação: " & f & " ignorado: não achei a coluna NOME_EMPRESA"
                ElseIf uniBC = "" Then
                    AddLog "BASE", "OCUPAÇÃO", "", CDate(ini), 0, 0, 0, 0, "Ocupação: " & f & " ignorado: unidade do Power BI '" & uniPBI & _
                           "' sem linha na T_OCUP_UNID e o nome do arquivo não traz a Unidade BC"
                Else
                    If uniPBI <> "" And Not Existe(mapa, Norm(uniPBI)) Then
                        AddLog uniBC, "OCUPAÇÃO", "", CDate(ini), 0, 0, 0, 0, "Ocupação: unidade reconhecida pelo nome do arquivo " & f & _
                               "; no Power BI ela se chama '" & uniPBI & "' (pode incluir na T_OCUP_UNID)"
                    End If
                    nR = ws.Cells(ws.Rows.Count, jN).End(xlUp).Row - r0
                    n = 0
                    If nR > 0 Then
                        v = ws.Cells(r0 + 1, jN).Resize(nR, 2).Value
                        ReDim nomes(1 To nR): ReDim vals(1 To nR)
                        For r = 1 To nR
                            If Trim$(Txt(v(r, 1))) <> "" And Not IsError(v(r, 2)) Then
                                ' quebrado -> inteiro mais próximo (0,5 sobe; o Round do VBA arredondaria 0,5 para o par)
                                n = n + 1: nomes(n) = Trim$(Txt(v(r, 1))): vals(n) = Application.WorksheetFunction.Round(NumOuZero(v(r, 2)), 0)
                            End If
                        Next r
                    End If
                    If n > 0 Then
                        ch = Norm(uniBC) & "|" & ini
                        dt = FileDateTime(pasta & f)
                        If Existe(mOcup, ch) Then
                            ant = mOcup(ch)
                            AddLog uniBC, "OCUPAÇÃO", "", CDate(ini), 0, 0, 0, 0, "Ocupação: dois arquivos do mesmo mês (" & ant(3) & " e " & f & "); vale o mais novo"
                            If dt > ant(4) Then mOcup.Remove ch: mOcup.Add Array(nomes, vals, n, f, dt), ch
                        Else
                            mOcup.Add Array(nomes, vals, n, f, dt), ch
                            nOk = nOk + 1
                            If InStr(mOcupUnid, ";" & Norm(uniBC) & ";") = 0 Then mOcupUnid = mOcupUnid & Norm(uniBC) & ";"
                        End If
                    End If
                End If
                wbO.Close SaveChanges:=False
            End If
        End If
        f = Dir$()
    Loop
    AddLog "BASE", "OCUPAÇÃO", "", Empty, nArq, 0, nOk, 0, "Ocupação: " & nArq & " arquivo(s) em " & pasta & "; " & nOk & " unidade/mês lidos"
End Sub

' Unidade BC cujo nome aparece no nome do arquivo (a mais longa, para "CD ITAJAÍ 1" não pegar "CD ITAJAÍ 10")
Private Function UnidadePeloArquivo(arquivo As String, unidsBC As String) As String
    Dim a() As String, i As Long, nA As String
    nA = Norm(Replace(Replace(SemExtensao(arquivo), "_", " "), "-", " "))
    a = Split(unidsBC, "|")
    For i = 0 To UBound(a)
        If Trim$(a(i)) <> "" Then
            If InStr(1, " " & nA & " ", " " & Norm(a(i)) & " ") > 0 Then
                If Len(a(i)) > Len(UnidadePeloArquivo) Then UnidadePeloArquivo = Trim$(a(i))
            End If
        End If
    Next i
End Function

' data dd/mm/aaaa logo depois do marcador no texto de filtros do Power BI (0 se não achar)
Private Function DataDoFiltro(filtro As String, marcador As String) As Long
    Dim p As Long, t As String
    p = InStr(1, filtro, marcador, vbTextCompare)
    If p = 0 Then Exit Function
    t = Mid$(filtro, p + Len(marcador), 10)
    If Mid$(t, 3, 1) <> "/" Or Mid$(t, 6, 1) <> "/" Then Exit Function
    If Not IsNumeric(Left$(t, 2)) Or Not IsNumeric(Mid$(t, 4, 2)) Or Not IsNumeric(Right$(t, 4)) Then Exit Function
    DataDoFiltro = CLng(DateSerial(CInt(Right$(t, 4)), CInt(Mid$(t, 4, 2)), CInt(Left$(t, 2))))
End Function

' resto da linha depois do marcador ("NOME_UNIDADE é AGQ Itajaí" -> "AGQ Itajaí")
Private Function TextoDoFiltro(filtro As String, marcador As String) As String
    Dim p As Long, q As Long
    p = InStr(1, filtro, marcador, vbTextCompare)
    If p = 0 Then Exit Function
    p = p + Len(marcador)
    q = InStr(p, filtro, vbLf)
    If q = 0 Then q = Len(filtro) + 1
    TextoDoFiltro = Trim$(Mid$(filtro, p, q - p))
End Function

' nome de cliente para comparar: sem acento, maiúsculas, pontuação vira espaço
Private Function NomeOcup(ByVal s As String) As String
    Dim i As Long, c As String
    s = Replace(s, Chr$(160), " ")
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If InStr(".,-/&()'""", c) > 0 Then Mid$(s, i, 1) = " "
    Next i
    NomeOcup = Norm(s)
End Function

' grava a ocupação do Power BI na aba OCUPAÇÃO (layout: C = NOMES do Power BI, D = tipo, linha 1 = meses)
' Valor do Power BI arredondado para o inteiro mais próximo (2661,57 -> 2662; 87,58 -> 88).
' Só linhas de tipo "PP ..." ou "Armazém" (o Power BI traz posições); m², Pátio, Lonado e DESCONSIDERAR não mudam.
' Nome: igual (sem acento/pontuação) ou um começando pelo outro (o Power BI corta em 30 letras), se só um servir.
' Cliente do BC que o Power BI não traz: não mexe (só avisa se o BC tem valor). Cliente do Power BI sem linha: LOG.
Private Function ProcessarOcupacao(wb As Workbook, unidade As String, ByRef resumo As String) As Boolean
    Dim ws As Worksheet, ultLin As Long, c As Long, r As Long, mes As Long, i As Long, k As Long, ch As String
    Dim it As Variant, nomesP() As String, valsP() As Double, nP As Long, usadoP() As Boolean, chP() As String
    Dim vCD As Variant, nL As Long, linR() As Long, linN() As String, ehPP() As Boolean, cand As Long, nCand As Long
    Dim nGrav As Long, nMeses As Long, nNovos As Long, ant As Double, txtMeses As String, msg As String

    ProcessarOcupacao = True
    If InStr(mOcupUnid, ";" & Norm(unidade) & ";") = 0 Then Exit Function      ' nenhum arquivo desta unidade
    On Error Resume Next
    Set ws = wb.Worksheets("OCUPAÇÃO")
    On Error GoTo 0
    If ws Is Nothing Then
        resumo = resumo & "Ocupação: BC sem aba OCUPAÇÃO. "
        Exit Function
    End If
    If Norm(Txt(ws.Cells(1, 3).Value)) <> "nomes" Then
        resumo = resumo & "Ocupação: aba OCUPAÇÃO com layout diferente (preencher à mão). "
        AddLog unidade, "OCUPAÇÃO", "", Empty, 0, 0, 0, 0, "Ocupação: layout diferente do padrão (C1 = NOMES); não preenchida"
        Exit Function
    End If
    ultLin = ws.Cells(ws.Rows.Count, 3).End(xlUp).Row
    If ultLin < 2 Then Exit Function
    vCD = ws.Range("C1:D" & ultLin).Value
    ReDim linR(1 To ultLin): ReDim linN(1 To ultLin): ReDim ehPP(1 To ultLin)
    For r = 2 To ultLin
        ch = Trim$(Txt(vCD(r, 1)))
        If ch <> "" And ch <> "-" And ch <> "--" Then
            nL = nL + 1: linR(nL) = r: linN(nL) = NomeOcup(ch)
            ch = Norm(Txt(vCD(r, 2)))
            ehPP(nL) = (Left$(ch, 2) = "pp" Or ch = "armazem")
        End If
    Next r

    For c = 5 To 20
        mes = PrimeiroDia(ws.Cells(1, c).Value)
        If mes > 0 And (mIniComp = 0 Or mes >= mIniComp) And (mLimComp = 0 Or mes < mLimComp) Then
            If Existe(mOcup, Norm(unidade) & "|" & mes) Then
                it = mOcup(Norm(unidade) & "|" & mes)
                nomesP = it(0): valsP = it(1): nP = it(2)
                ReDim usadoP(1 To nP): ReDim chP(1 To nP)
                For i = 1 To nP: chP(i) = NomeOcup(nomesP(i)): Next i
                nMeses = nMeses + 1
                txtMeses = txtMeses & IIf(txtMeses = "", "", ", ") & Format$(CDate(mes), "mm/yyyy")
                For k = 1 To nL
                    If ehPP(k) Then
                        ' igual; senão um começa pelo outro (só se for um único)
                        cand = 0
                        For i = 1 To nP
                            If chP(i) = linN(k) Then cand = i: Exit For
                        Next i
                        If cand = 0 Then
                            nCand = 0
                            For i = 1 To nP
                                If Len(chP(i)) >= 8 And Len(linN(k)) >= 8 Then
                                    If Left$(chP(i), Len(linN(k))) = linN(k) Or Left$(linN(k), Len(chP(i))) = chP(i) Then cand = i: nCand = nCand + 1
                                End If
                            Next i
                            If nCand > 1 Then
                                AddLog unidade, "OCUPAÇÃO", Txt(vCD(linR(k), 1)), CDate(mes), 0, 0, 0, 0, "Ocupação: nome bate com mais de um cliente do Power BI; não preenchido"
                                cand = 0
                            End If
                        End If
                        If cand > 0 Then
                            If usadoP(cand) Then
                                AddLog unidade, "OCUPAÇÃO", Txt(vCD(linR(k), 1)), CDate(mes), 0, 0, 0, valsP(cand), "Ocupação: '" & nomesP(cand) & "' já foi usado em outra linha; esta não foi preenchida"
                            ElseIf ws.Cells(linR(k), c).HasFormula Then
                                usadoP(cand) = True
                                AddLog unidade, "OCUPAÇÃO", Txt(vCD(linR(k), 1)), CDate(mes), 0, 0, 0, valsP(cand), "Ocupação: célula com fórmula; não alterada"
                            Else
                                usadoP(cand) = True
                                ant = NumOuZero(ws.Cells(linR(k), c).Value)
                                If Abs(ant - valsP(cand)) > 0.005 Or IsEmpty(ws.Cells(linR(k), c).Value) Then
                                    ws.Cells(linR(k), c).Value = valsP(cand)
                                    nGrav = nGrav + 1
                                    AddLog unidade, "OCUPAÇÃO", Txt(vCD(linR(k), 1)), CDate(mes), 0, ant, 0, valsP(cand), "Ocupação do Power BI (" & nomesP(cand) & ")"
                                End If
                            End If
                        ElseIf NumOuZero(ws.Cells(linR(k), c).Value) <> 0 Then
                            AddLog unidade, "OCUPAÇÃO", Txt(vCD(linR(k), 1)), CDate(mes), 0, NumOuZero(ws.Cells(linR(k), c).Value), 0, 0, _
                                   "Ocupação: o BC tem valor e o Power BI não traz este cliente no mês; não alterado"
                        End If
                    End If
                Next k
                ' clientes do Power BI que não acharam linha
                For i = 1 To nP
                    If Not usadoP(i) Then
                        msg = "sem linha na OCUPAÇÃO (incluir a linha e o NOMES_SAP)"
                        For k = 1 To nL
                            If Not ehPP(k) Then
                                If linN(k) = chP(i) Or (Len(chP(i)) >= 8 And Len(linN(k)) >= 8 And (Left$(chP(i), Len(linN(k))) = linN(k) Or Left$(linN(k), Len(chP(i))) = chP(i))) Then
                                    msg = "na OCUPAÇÃO como '" & Txt(vCD(linR(k), 2)) & "' (não preenchido automaticamente)": Exit For
                                End If
                            End If
                        Next k
                        nNovos = nNovos + 1
                        AddLog unidade, "OCUPAÇÃO", nomesP(i), CDate(mes), 0, 0, 0, valsP(i), "Ocupação: cliente do Power BI " & msg
                    End If
                Next i
            End If
        End If
    Next c
    If nMeses > 0 Then
        resumo = resumo & "Ocupação " & txtMeses & ": " & nGrav & " valor(es) gravado(s)" & _
                 IIf(nNovos > 0, "; " & nNovos & " cliente(s) do Power BI sem linha no BC (ver LOG)", "") & ". "
    End If
End Function

'------------------------------------------------------------------------------------------
' PRINCIPAL (tabela RESULT_novo): para cada mês depois do último que já está na tabela, até o
' mês do BC, inclui as mesmas linhas do último mês (todos os clientes, MULTILOG e OCIOSIDADE),
' copiando CLIENTE, CNPJ AGENTE, fórmulas e formatos; só a COMPETENCIA muda.
' Mês que já tem linhas não é mexido (rodar de novo não duplica).
Private Function ProcessarPrincipal(wb As Workbook, unidade As String, ByRef resumo As String) As Boolean
    Dim lo As ListObject, ws As Worksheet, cComp As Long, cCli As Long, n As Long, i As Long, j As Long, k As Long
    Dim vComp As Variant, vCli As Variant, ult As Long, mes As Long, nMes As Long, idx() As Long, nIdx As Long
    Dim hdrR As Range, rng As Range, tinhaTotais As Boolean, meses As String, emBloco As Boolean

    ProcessarPrincipal = True
    If mLimComp = 0 Then Exit Function
    Set lo = AcharTabela(wb, "RESULT_novo")
    If lo Is Nothing Then
        AddLog unidade, "PRINCIPAL", "", Empty, 0, 0, 0, 0, "Principal: tabela RESULT_novo não encontrada (clientes não incluídos)"
        Exit Function
    End If
    cComp = IdxCol(lo, "COMPETENCIA"): cCli = IdxCol(lo, "CLIENTE")
    If cComp = 0 Or cCli = 0 Then
        AddLog unidade, "PRINCIPAL", "", Empty, 0, 0, 0, 0, "Principal: colunas COMPETENCIA / CLIENTE não encontradas na RESULT_novo"
        Exit Function
    End If
    If lo.DataBodyRange Is Nothing Then Exit Function
    Set ws = lo.Parent
    n = lo.ListRows.Count
    If n = 1 Then
        ReDim vComp(1 To 1, 1 To 1): vComp(1, 1) = lo.DataBodyRange.Cells(1, cComp).Value
        ReDim vCli(1 To 1, 1 To 1): vCli(1, 1) = lo.DataBodyRange.Cells(1, cCli).Value
    Else
        vComp = lo.ListColumns(cComp).DataBodyRange.Value
        vCli = lo.ListColumns(cCli).DataBodyRange.Value
    End If
    ' último mês da tabela e as linhas dele
    For i = 1 To n
        If Not IsError(vComp(i, 1)) Then
            If PrimeiroDia(vComp(i, 1)) > ult Then ult = PrimeiroDia(vComp(i, 1))
        End If
    Next i
    If ult = 0 Then Exit Function
    ReDim idx(1 To n)
    For i = 1 To n
        If Not IsError(vComp(i, 1)) And Not IsError(vCli(i, 1)) Then
            If PrimeiroDia(vComp(i, 1)) = ult And Trim$(Txt(vCli(i, 1))) <> "" Then nIdx = nIdx + 1: idx(nIdx) = i
        End If
    Next i
    If nIdx = 0 Then Exit Function
    ' meses que faltam (até o mês do BC)
    mes = CLng(DateSerial(Year(ult), Month(ult) + 1, 1))
    Do While mes < mLimComp
        nMes = nMes + 1
        meses = meses & IIf(meses = "", "", ", ") & Format$(CDate(mes), "mm/yyyy")
        mes = CLng(DateSerial(Year(mes), Month(mes) + 1, 1))
    Loop
    If nMes = 0 Then Exit Function

    Set hdrR = lo.HeaderRowRange
    tinhaTotais = lo.ShowTotals
    If tinhaTotais Then lo.ShowTotals = False
    If Application.WorksheetFunction.CountA(hdrR.Offset(n + 1).Resize(nIdx * nMes)) > 0 Then
        If tinhaTotais Then lo.ShowTotals = True
        resumo = resumo & "Principal: ERRO, há conteúdo logo abaixo da RESULT_novo; clientes de " & meses & " não incluídos. "
        AddLog unidade, "PRINCIPAL", "", Empty, 0, 0, 0, 0, "Principal: há conteúdo logo abaixo da RESULT_novo; nada incluído"
        ProcessarPrincipal = False
        Exit Function
    End If
    LimparFiltros ws
    lo.Resize hdrR.Resize(n + nIdx * nMes + 1)
    emBloco = (idx(nIdx) - idx(1) + 1 = nIdx)          ' linhas do último mês juntas: copia de uma vez
    k = n
    mes = CLng(DateSerial(Year(ult), Month(ult) + 1, 1))
    For j = 1 To nMes
        If emBloco Then
            lo.DataBodyRange.Rows(idx(1)).Resize(nIdx).Copy Destination:=lo.DataBodyRange.Rows(k + 1).Resize(nIdx)
        Else
            For i = 1 To nIdx
                lo.DataBodyRange.Rows(idx(i)).Copy Destination:=lo.DataBodyRange.Rows(k + i)
            Next i
        End If
        Set rng = lo.ListColumns(cComp).DataBodyRange.Rows(k + 1).Resize(nIdx)
        rng.Value = CDate(mes)
        AddLog unidade, "PRINCIPAL", "", CDate(mes), 0, 0, nIdx, 0, _
               "Principal: " & nIdx & " linha(s) de cliente copiadas de " & Format$(CDate(ult), "mm/yyyy")
        k = k + nIdx
        mes = CLng(DateSerial(Year(mes), Month(mes) + 1, 1))
    Next j
    If tinhaTotais Then lo.ShowTotals = True
    resumo = resumo & "Principal: " & nIdx & " cliente(s) de " & Format$(CDate(ult), "mm/yyyy") & " copiados para " & meses & ". "
End Function

'------------------------------------------------------------------------------------------
' PECLD (tabela T_PCLD): para cada mês liberado (de "Atualizar a partir de" até o mês do BC)
' troca as linhas do mês por:
'   Provisão = linhas da unidade na consulta PECLD da Base (relatório CPC48 do mês)
'   Estorno  = as Provisões do mês anterior: as novas, se o mês anterior também foi trocado; senão as do
'              relatório CPC48 do mês anterior (a consulta lê 1 mês a mais); sem ele, as que já estão no BC.
'              Estorno zerado (nada no relatório nem no BC) = ATENÇÃO no LOG e status VER LOG.
' Mês sem nenhuma linha da unidade na Base não é mexido (relatório não saiu ou unidade fora do de-para).
' Mês em que o BC já tem o mesmo nº de linhas e o mesmo total por movimento fica como está.
' Colunas de fórmula (A, .ID, .Valor, .Cliente) recebem a fórmula da 1ª linha da tabela.
Private Function ProcessarPECLD(wb As Workbook, src As ListObject, unidade As String, ByRef resumo As String) As Boolean
    Dim lo As ListObject, ws As Worksheet, hdrR As Range, rng As Range
    Dim vB As Variant, vS As Variant, nB As Long, nS As Long, ncol As Long
    Dim i As Long, j As Long, k As Long, r As Long, cap As Long
    Dim cP As Long, cM As Long, cV As Long, sU As Long, sP As Long
    Dim mapa() As Long, ehForm() As Boolean, fCol() As String, nf() As String
    Dim saida() As Variant, nOut As Long, apagar() As Boolean, nApagar As Long
    Dim mes As Long, mesAnt As Long, ultProvIni As Long, ultProvFim As Long, ultProvMes As Long
    Dim iniProv As Long, iniEst As Long, nProv As Long, nEst As Long
    Dim totP As Double, totE As Double, antNP As Long, antNE As Long, antTP As Double, antTE As Double
    Dim nTroca As Long, nMant As Long, nSem As Long, tinhaTotais As Boolean, ehTxt As Boolean
    Dim col() As Variant, curN As Long, falta As Long, mov As String
    Dim ehUni() As Boolean, origem As String, semEst As String, bcN As Long, bcT As Double

    ProcessarPECLD = True
    If src.DataBodyRange Is Nothing Then Exit Function
    Set lo = AcharTabela(wb, "T_PCLD")
    If lo Is Nothing Then
        ' sem a tabela: só é problema se a unidade tem linhas na consulta PECLD (está na T_PECLD_UNID)
        sU = IdxCol(src, "Unidade BC")
        If sU > 0 Then
            vS = src.ListColumns(sU).DataBodyRange.Value
            If Not IsArray(vS) Then i = IIf(Norm(Txt(vS)) = Norm(unidade), 1, 0) Else i = 0
            If IsArray(vS) Then
                For r = 1 To UBound(vS, 1)
                    If Norm(Txt(vS(r, 1))) = Norm(unidade) Then i = 1: Exit For
                Next r
            End If
            If i > 0 Then
                resumo = resumo & "PECLD: BC SEM A TABELA T_PCLD (a aba PECLD precisa ser uma tabela com esse nome); nada mudou. "
                AddLog unidade, "PECLD", "", Empty, 0, 0, 0, 0, "ERRO: a unidade tem linhas na consulta PECLD mas o BC não tem a tabela T_PCLD. Na aba PECLD: selecione o cabeçalho e os dados, Ctrl+T, e dê o nome T_PCLD"
                ProcessarPECLD = False
            End If
        End If
        Exit Function
    End If
    If mIniComp = 0 Or mLimComp = 0 Then Exit Function
    Set ws = lo.Parent
    ncol = lo.ListColumns.Count
    cP = IdxCol(lo, ".Período"): cM = IdxCol(lo, ".Movimento"): cV = IdxCol(lo, "Valor x Percent")
    sU = IdxCol(src, "Unidade BC"): sP = IdxCol(src, ".Período")
    If cP * cM * cV * sU * sP = 0 Then
        resumo = resumo & "PECLD: colunas .Período/.Movimento/Valor x Percent não encontradas; nada mudou. "
        AddLog unidade, "PECLD", "", Empty, 0, 0, 0, 0, "ERRO: T_PCLD ou consulta PECLD sem as colunas .Período, .Movimento, Valor x Percent, Unidade BC"
        ProcessarPECLD = False
        Exit Function
    End If

    ' coluna do BC -> coluna da Base (pelo nome); fórmulas e formatos pela 1ª linha do BC
    ReDim mapa(1 To ncol): ReDim ehForm(1 To ncol): ReDim fCol(1 To ncol): ReDim nf(1 To ncol)
    If lo.DataBodyRange Is Nothing Then
        nB = 0
    Else
        nB = lo.ListRows.Count
        vB = lo.DataBodyRange.Value
    End If
    For j = 1 To ncol
        If j <> cP And j <> cM Then mapa(j) = IdxCol(src, lo.ListColumns(j).Name)
        If nB > 0 Then
            With lo.ListColumns(j).DataBodyRange.Cells(1, 1)
                ehForm(j) = .HasFormula
                If ehForm(j) Then fCol(j) = .FormulaR1C1
                nf(j) = .NumberFormat
            End With
        End If
    Next j
    FormulasPadrao wb, lo, mapa, ehForm, fCol, cP, cM, cV, unidade
    vS = src.DataBodyRange.Value
    nS = src.ListRows.Count
    ReDim ehUni(1 To nS)
    For i = 1 To nS: ehUni(i) = (Norm(Txt(vS(i, sU))) = Norm(unidade)): Next i
    cap = nB + 2 * nS + 10                                ' cada linha da Base pode entrar 2 vezes (Provisão e Estorno do mês seguinte)
    ReDim saida(1 To cap, 1 To ncol)
    If nB > 0 Then
        ReDim apagar(1 To nB)
    Else
        ReDim apagar(1 To 1)
    End If

    ultProvMes = 0
    mes = mIniComp
    Do While mes < mLimComp
        mesAnt = CLng(DateSerial(Year(mes), Month(mes) - 1, 1))
        ' provisões novas do mês (Base)
        iniProv = nOut + 1
        For i = 1 To nS
            If ehUni(i) And PrimeiroDia(vS(i, sP)) = mes Then
                nOut = nOut + 1
                For j = 1 To ncol
                    If mapa(j) > 0 Then saida(nOut, j) = vS(i, mapa(j))
                Next j
                saida(nOut, cP) = CDate(mes): saida(nOut, cM) = "Provisão"
            End If
        Next i
        nProv = nOut - iniProv + 1
        If nProv = 0 Then
            nSem = nSem + 1
            AddLog unidade, "PECLD", "", CDate(mes), 0, 0, 0, 0, "Sem linhas desta unidade na consulta PECLD para o mês: mês não mexido"
            ultProvMes = 0
        Else
            ' estorno = provisões do mês anterior
            iniEst = nOut + 1
            ' o que o BC tem de Provisão no mês anterior (para comparar com o relatório)
            bcN = 0: bcT = 0
            For i = 1 To nB
                If PrimeiroDia(vB(i, cP)) = mesAnt And UCase$(Left$(Trim$(Txt(vB(i, cM))), 4)) = "PROV" Then
                    bcN = bcN + 1: bcT = bcT + NumOuZero(vB(i, cV))
                End If
            Next i
            If ultProvMes = mesAnt Then
                origem = "Provisões novas de " & Format$(CDate(mesAnt), "yyyy.mm")
                For r = ultProvIni To ultProvFim
                    nOut = nOut + 1
                    For j = 1 To ncol: saida(nOut, j) = saida(r, j): Next j
                    saida(nOut, cP) = CDate(mes): saida(nOut, cM) = "Estorno"
                Next r
            Else
                ' 1º: relatório CPC48 do mês anterior (linhas da consulta com .Período = mês anterior)
                origem = "relatório CPC48 de " & Format$(CDate(mesAnt), "yyyy.mm")
                For i = 1 To nS
                    If ehUni(i) And PrimeiroDia(vS(i, sP)) = mesAnt Then
                        nOut = nOut + 1
                        For j = 1 To ncol
                            If mapa(j) > 0 Then saida(nOut, j) = vS(i, mapa(j))
                        Next j
                        saida(nOut, cP) = CDate(mes): saida(nOut, cM) = "Estorno"
                    End If
                Next i
                If nOut >= iniEst Then
                    totE = 0
                    For r = iniEst To nOut: totE = totE + NumOuZero(saida(r, cV)): Next r
                    If bcN > 0 And Abs(bcT - totE) > 1 Then
                        AddLog unidade, "PECLD", "Provisão", CDate(mesAnt), bcN, bcT, nOut - iniEst + 1, totE, _
                               "ATENÇÃO: as Provisões de " & Format$(CDate(mesAnt), "yyyy.mm") & " no BC não batem com o relatório CPC48 desse mês (mês fechado, não foi mexido). O Estorno de " & Format$(CDate(mes), "yyyy.mm") & " usa o relatório"
                    End If
                Else
                    ' 2º: sem o relatório do mês anterior na Base, usa as Provisões que já estão no BC
                    origem = "Provisões de " & Format$(CDate(mesAnt), "yyyy.mm") & " que já estavam no BC"
                    For i = 1 To nB
                        If PrimeiroDia(vB(i, cP)) = mesAnt And UCase$(Left$(Trim$(Txt(vB(i, cM))), 4)) = "PROV" Then
                            nOut = nOut + 1
                            For j = 1 To ncol
                                If Not ehForm(j) Then saida(nOut, j) = vB(i, j)
                            Next j
                            saida(nOut, cP) = CDate(mes): saida(nOut, cM) = "Estorno"
                        End If
                    Next i
                End If
            End If
            nEst = nOut - iniEst + 1
            If nEst = 0 Then
                semEst = semEst & IIf(semEst = "", "", ", ") & Format$(CDate(mes), "yyyy.mm")
                AddLog unidade, "PECLD", "Estorno", CDate(mes), 0, 0, 0, 0, _
                       "ATENÇÃO: Estorno zerado. Não há Provisões de " & Format$(CDate(mesAnt), "yyyy.mm") & " nem no relatório CPC48 (pasta do mês anterior) nem no BC: o mês vai ficar só com as Provisões"
            End If
            ' o que o BC já tem no mês
            antNP = 0: antNE = 0: antTP = 0: antTE = 0: totP = 0: totE = 0
            For i = 1 To nB
                If PrimeiroDia(vB(i, cP)) = mes Then
                    mov = UCase$(Left$(Trim$(Txt(vB(i, cM))), 4))
                    If mov = "PROV" Then
                        antNP = antNP + 1: antTP = antTP + NumOuZero(vB(i, cV))
                    Else
                        antNE = antNE + 1: antTE = antTE + NumOuZero(vB(i, cV))
                    End If
                End If
            Next i
            For r = iniProv To iniProv + nProv - 1: totP = totP + NumOuZero(saida(r, cV)): Next r
            For r = iniEst To iniEst + nEst - 1: totE = totE + NumOuZero(saida(r, cV)): Next r
            If antNP = nProv And antNE = nEst And Abs(antTP - totP) <= TOL And Abs(antTE - totE) <= TOL Then
                nMant = nMant + 1
                nOut = iniProv - 1                        ' mês igual: descarta as linhas montadas
                ultProvMes = 0                            ' o estorno do mês seguinte sai das linhas do BC (iguais)
            Else
                nTroca = nTroca + 1
                For i = 1 To nB
                    If PrimeiroDia(vB(i, cP)) = mes Then apagar(i) = True: nApagar = nApagar + 1
                Next i
                AddLog unidade, "PECLD", "Provisão", CDate(mes), antNP, antTP, nProv, totP, "Provisões do mês trocadas pelas do relatório CPC48"
                AddLog unidade, "PECLD", "Estorno", CDate(mes), antNE, antTE, nEst, totE, "Estorno = " & origem
                ultProvMes = mes: ultProvIni = iniProv: ultProvFim = iniProv + nProv - 1
            End If
        End If
        mes = CLng(DateSerial(Year(mes), Month(mes) + 1, 1))
    Loop

    If semEst <> "" Then
        resumo = resumo & "PECLD: ATENÇÃO, Estorno zerado em " & semEst & " (sem as Provisões do mês anterior). "
        ProcessarPECLD = False
    End If
    If nTroca = 0 Then
        resumo = resumo & "PECLD: " & nMant & " mês(es) já iguais" & IIf(nSem > 0, ", " & nSem & " sem linhas na Base", "") & ". "
        Exit Function
    End If
    ' espaço abaixo da tabela
    Set hdrR = lo.HeaderRowRange
    falta = nOut - nApagar
    If falta > 0 Then
        Set rng = hdrR.Offset(nB + 1).Resize(falta)
        If Application.WorksheetFunction.CountA(rng) > 0 Then
            resumo = resumo & "PECLD: ERRO, há conteúdo logo abaixo da tabela; nada mudou nesta aba. "
            AddLog unidade, "PECLD", "", Empty, 0, 0, 0, 0, "ERRO: conteúdo abaixo da T_PCLD impede incluir " & nOut & " linhas"
            ProcessarPECLD = False
            Exit Function
        End If
    End If
    tinhaTotais = lo.ShowTotals
    If tinhaTotais Then lo.ShowTotals = False
    If LimparFiltros(ws) Then resumo = resumo & "PECLD: filtros da aba foram limpos. "

    ' apaga em blocos, de baixo para cima
    i = nB
    Do While i >= 1
        If apagar(i) Then
            j = i
            Do While j > 1
                If Not apagar(j - 1) Then Exit Do
                j = j - 1
            Loop
            If i - j + 1 >= lo.ListRows.Count Then
                For k = i To j Step -1
                    lo.ListRows(k).Delete
                Next k
            Else
                lo.DataBodyRange.Rows(j).Resize(i - j + 1).Delete xlShiftUp
            End If
            i = j - 1
        Else
            i = i - 1
        End If
    Loop

    ' inclui no fim, coluna a coluna
    If nOut > 0 Then
        If lo.DataBodyRange Is Nothing Then
            curN = 0
        Else
            curN = lo.ListRows.Count
        End If
        lo.Resize hdrR.Resize(curN + nOut + 1)
        ReDim col(1 To nOut, 1 To 1)
        For j = 1 To ncol
            Set rng = lo.ListColumns(j).DataBodyRange.Rows(curN + 1).Resize(nOut)
            If ehForm(j) Then
                rng.FormulaR1C1 = fCol(j)
            Else
                ehTxt = False
                For r = 1 To nOut
                    col(r, 1) = saida(r, j)
                    If VarType(col(r, 1)) = vbString Then
                        If Len(col(r, 1)) > 0 And IsNumeric(col(r, 1)) Then ehTxt = True
                    End If
                Next r
                If ehTxt Then
                    rng.NumberFormat = "@"                ' 0008, 4401, 2026: texto, sem perder zeros
                ElseIf nf(j) <> "" Then
                    rng.NumberFormat = nf(j)
                End If
                EscreverColuna rng, col
            End If
        Next j
    End If
    If tinhaTotais Then lo.ShowTotals = True
    resumo = resumo & "PECLD: " & nTroca & " mês(es) trocados (" & nApagar & " linhas saíram, " & nOut & " entraram)" & _
             IIf(nMant > 0, ", " & nMant & " já iguais", "") & IIf(nSem > 0, ", " & nSem & " sem linhas na Base", "") & ". "
End Function

'------------------------------------------------------------------------------------------
' Conferência do PECLD depois do cálculo, mês a mês (meses liberados):
'   A01 (linha COM - PCLD, colunas B..M = jan..dez)  x  Principal (coluna COM - PCLD, é o que vai para a DRE)
'   e, para explicar a diferença: soma da aba PECLD (.Valor) e as linhas da aba PECLD que não chegam à
'   Principal (cliente com erro/"??" no NOMES ou CHAVE sem linha na Principal do mês).
' Diferença acima de R$ 1 = ATENÇÃO no LOG e status VER LOG. Não muda nada no BC.
Private Function ConferirPECLD(wb As Workbook, unidade As String, ByRef resumo As String) As Boolean
    Dim wsA As Worksheet, linA As Long, r As Long, mes As Long, vA As Variant, a As Double
    Dim loP As ListObject, loR As ListObject, vP As Variant, vR As Variant, nP As Long, nR As Long, i As Long
    Dim pPer As Long, pVal As Long, pCh As Long, pCli As Long, pNome As Long
    Dim rComp As Long, rCh As Long, rPCLD As Long, chaves As New Collection, k As String
    Dim t As Double, p As Double, fora As Double, nFora As Long, nomes As String, cli As String, nm As String
    Dim causa As String, ruins As String, temP As Boolean, vRC As Variant, vRP As Variant

    ConferirPECLD = True
    If mIniComp = 0 Or mLimComp = 0 Then Exit Function
    On Error GoTo Fim
    ' A01: linha COM - PCLD
    On Error Resume Next
    Set wsA = wb.Worksheets("A01")
    On Error GoTo Fim
    If wsA Is Nothing Then Exit Function
    For r = 1 To 400
        If UCase$(Trim$(Txt(wsA.Cells(r, 1).Value))) = "COM - PCLD" Then linA = r: Exit For
    Next r
    If linA = 0 Then Exit Function

    Set loP = AcharTabela(wb, "T_PCLD")
    If Not loP Is Nothing Then
        If Not loP.DataBodyRange Is Nothing Then
            pPer = IdxCol(loP, ".Período"): pVal = IdxCol(loP, ".Valor"): pCli = IdxCol(loP, ".Cliente")
            If pVal = 0 Then pVal = IdxCol(loP, "Valor")              ' Barueri: coluna "Valor"
            pCh = IdxCol(loP, "CHAVE"): If pCh = 0 Then pCh = IdxCol(loP, ".ID")
            pNome = IdxCol(loP, "Nome Cliente")
            If pPer > 0 And pVal > 0 Then
                temP = True
                vP = loP.DataBodyRange.Value: nP = loP.ListRows.Count
            End If
        End If
    End If
    Set loR = AcharTabela(wb, "RESULT_novo")
    If Not loR Is Nothing Then
        If Not loR.DataBodyRange Is Nothing Then
            rComp = IdxCol(loR, "COMPETENCIA"): rCh = IdxCol(loR, "CHAVE"): rPCLD = IdxCol(loR, "COM - PCLD")
            If rComp > 0 Then
                nR = loR.ListRows.Count
                vR = ColunaArr(loR, rComp)
                If rPCLD > 0 Then vRP = ColunaArr(loR, rPCLD)
                If rCh > 0 Then
                    vRC = ColunaArr(loR, rCh)
                    On Error Resume Next
                    For i = 1 To nR
                        If Not IsError(vRC(i, 1)) Then chaves.Add True, CStr(vRC(i, 1))
                    Next i
                    On Error GoTo Fim
                End If
            End If
        End If
    End If

    mes = mIniComp
    Do While mes < mLimComp
        vA = wsA.Cells(linA, 1 + Month(mes)).Value
        If IsError(vA) Then
            AddLog unidade, "PECLD", "CONFERÊNCIA", CDate(mes), 0, 0, 0, 0, "A01 COM - PCLD com erro (links do A01 não abriram?): conferência não feita"
            GoTo Proximo
        End If
        a = NumOuZero(vA): t = 0: p = 0: fora = 0: nFora = 0: nomes = ""
        If temP Then
            For i = 1 To nP
                If PrimeiroDia(vP(i, pPer)) = mes Then
                    t = t + NumOuZero(vP(i, pVal))
                    cli = "": k = ""
                    If pCli > 0 Then cli = Trim$(Txt(vP(i, pCli)))
                    If pCh > 0 Then k = Txt(vP(i, pCh))
                    If cli = "" Or cli = "??" Or Left$(cli, 1) = "#" Or (rCh > 0 And Not Existe(chaves, k)) Then
                        If Abs(NumOuZero(vP(i, pVal))) >= 0.005 Then
                            fora = fora + NumOuZero(vP(i, pVal)): nFora = nFora + 1
                            nm = "": If pNome > 0 Then nm = Trim$(Txt(vP(i, pNome)))
                            If nm <> "" And InStr(nomes, nm) = 0 And Len(nomes) < 200 Then nomes = nomes & IIf(nomes = "", "", ", ") & nm
                        End If
                    End If
                End If
            Next i
        End If
        If rComp > 0 And rPCLD > 0 Then
            For i = 1 To nR
                If PrimeiroDia(vR(i, 1)) = mes Then p = p + NumOuZero(vRP(i, 1))
            Next i
        End If
        If Abs(a) < 0.005 And Abs(t) < 0.005 And Abs(p) < 0.005 Then GoTo Proximo
        If Abs(p - a) <= 1 Then
            AddLog unidade, "PECLD", "CONFERÊNCIA", CDate(mes), 0, a, 0, p, "OK: Principal (COM - PCLD) = A01. Aba PECLD " & Format$(t, "#,##0.00")
        Else
            causa = ""
            If loP Is Nothing Then
                causa = "o BC não tem a aba PECLD (T_PCLD) ou a unidade está fora da T_PECLD_UNID da Base. "
            ElseIf Abs(t - a) > 1 Then
                causa = "a aba PECLD (" & Format$(t, "#,##0.00") & ") já não bate com a A01: confira o Estorno do mês, a T_PECLD_UNID (empresa/local de negócio) " & _
                        "e se a diferença é recuperação ou perda de crédito (contas 4.1.1.12.1.10 / .11, que não vêm no CPC48). "
            End If
            If nFora > 0 Then causa = causa & nFora & " linha(s) da aba PECLD (" & Format$(fora, "#,##0.00") & ") não chegam à Principal: cliente sem nome no NOMES ou sem linha no mês (" & nomes & "). "
            If causa = "" Then causa = "a aba PECLD bate com a A01; a diferença está na Principal (fórmula da coluna COM - PCLD ou C_Diretos com COM - PCLD). "
            AddLog unidade, "PECLD", "CONFERÊNCIA", CDate(mes), 0, a, 0, p, "ATENÇÃO: Principal (COM - PCLD) diferente da A01: " & causa
            ruins = ruins & IIf(ruins = "", "", ", ") & Format$(CDate(mes), "yyyy.mm") & " " & Format$(p - a, "#,##0")
            ConferirPECLD = False
        End If
Proximo:
        mes = CLng(DateSerial(Year(mes), Month(mes) + 1, 1))
    Loop
    If ruins <> "" Then resumo = resumo & "PECLD NÃO BATE COM A A01 (Principal - A01): " & ruins & " (ver LOG). "
    Exit Function
Fim:
    AddLog unidade, "PECLD", "CONFERÊNCIA", Empty, 0, 0, 0, 0, "Conferência do PECLD não terminou: " & Err.Description
End Function

' Colunas da T_PCLD sem fórmula na 1ª linha (aba colada como valores, ex.: Barueri) e que não vêm da
' consulta: as linhas NOVAS recebem a fórmula padrão dos outros BCs. As linhas que já existem não mudam.
'   .ID/CHAVE = .Período & .Cliente | Valor/.Valor = -Valor x Percent na Provisão, + no Estorno
'   .Cliente  = OFICIAL da NOMES_SAP pelo Nome Cliente ("??" se não achar) | 1ª coluna (0 e 1/ok) = 1 se a CHAVE não está na Principal
Private Sub FormulasPadrao(wb As Workbook, lo As ListObject, mapa() As Long, ehForm() As Boolean, fCol() As String, _
                           cP As Long, cM As Long, cV As Long, unidade As String)
    Dim j As Long, c0 As Long, cId As Long, cVal As Long, cCli As Long, cNome As Long, f As String, feitas As String
    c0 = lo.Range.Column - 1                                ' coluna da planilha = c0 + índice na tabela
    cId = IdxCol(lo, ".ID"): If cId = 0 Then cId = IdxCol(lo, "CHAVE")
    cVal = IdxCol(lo, ".Valor"): If cVal = 0 Then cVal = IdxCol(lo, "Valor")
    cCli = IdxCol(lo, ".Cliente"): cNome = IdxCol(lo, "Nome Cliente")
    For j = 1 To lo.ListColumns.Count
        If Not ehForm(j) And mapa(j) = 0 Then
            f = ""
            If j = cId And cCli > 0 Then
                f = "=RC" & (c0 + cP) & "&RC" & (c0 + cCli)
            ElseIf j = cVal And cV > 0 Then
                f = "=IF(LEFT(RC" & (c0 + cM) & ",1)=""P"",-RC" & (c0 + cV) & ",RC" & (c0 + cV) & ")"
            ElseIf j = cCli And cNome > 0 Then
                If Not AcharTabela(wb, "NOMES_SAP") Is Nothing Then f = "=IFERROR(VLOOKUP(RC" & (c0 + cNome) & ",NOMES_SAP,3,0),""??"")"
            ElseIf j = 1 And cId > 1 Then
                If Not AcharTabela(wb, "RESULT_novo") Is Nothing Then f = "=IF(ISERROR(VLOOKUP(RC" & (c0 + cId) & ",RESULT_novo[CHAVE],1,0)),1,0)"
            End If
            If f <> "" Then
                ehForm(j) = True: fCol(j) = f
                feitas = feitas & IIf(feitas = "", "", ", ") & lo.ListColumns(j).Name
            End If
        End If
    Next j
    If feitas <> "" Then AddLog unidade, "PECLD", "", Empty, 0, 0, 0, 0, "A T_PCLD não tinha fórmula na 1ª linha em " & feitas & ": as linhas novas receberam a fórmula padrão"
End Sub

' coluna de uma tabela como array (1 To n, 1 To 1), também quando a tabela tem 1 linha só
Private Function ColunaArr(lo As ListObject, j As Long) As Variant
    Dim v As Variant, a() As Variant
    v = lo.ListColumns(j).DataBodyRange.Value
    If IsArray(v) Then
        ColunaArr = v
    Else
        ReDim a(1 To 1, 1 To 1): a(1, 1) = v: ColunaArr = a
    End If
End Function

' 1º dia do mês de uma data (Long); 0 se não for data
Private Function PrimeiroDia(v As Variant) As Long
    If IsDate(v) Then
        PrimeiroDia = CLng(DateSerial(Year(CDate(v)), Month(CDate(v)), 1))
    ElseIf IsNumeric(v) Then
        If v > 0 Then PrimeiroDia = CLng(DateSerial(Year(CDate(CDbl(v))), Month(CDate(CDbl(v))), 1))
    End If
End Function

' tira filtros da aba (tabelas e autofiltro comum): o Excel não apaga linhas de tabela filtrada
Private Function LimparFiltros(ws As Worksheet) As Boolean
    Dim t As ListObject
    On Error Resume Next
    For Each t In ws.ListObjects
        If t.ShowAutoFilter Then
            If t.AutoFilter.FilterMode Then
                t.AutoFilter.ShowAllData
                LimparFiltros = True
            End If
        End If
    Next t
    If ws.FilterMode Then
        ws.ShowAllData
        LimparFiltros = True
    End If
    On Error GoTo 0
End Function

'------------------------------------------------------------------------------------------
' competência: só entra até o mês do BC (pasta 2026.10 -> até out/2026)
Private Sub DefinirLimiteComp()
    Dim ini As String
    mLimComp = 0: mIniComp = 0: mIniTxt = ""
    If Len(mMes) = 7 Then
        If IsNumeric(Left$(mMes, 4)) And IsNumeric(Right$(mMes, 2)) Then
            mLimComp = CLng(DateSerial(CInt(Left$(mMes, 4)), CInt(Right$(mMes, 2)) + 1, 1))
        End If
    End If
    ' 1º mês que pode mudar: parâmetro "Atualizar a partir de (AAAA.MM)"; vazio = só o mês do BC
    ini = NormMes(ParamValor("Atualizar a partir de (AAAA.MM)"))
    If ini = "" Then ini = mMes
    If Len(ini) = 7 Then
        If IsNumeric(Left$(ini, 4)) And IsNumeric(Right$(ini, 2)) Then
            mIniComp = CLng(DateSerial(CInt(Left$(ini, 4)), CInt(Right$(ini, 2)), 1))
            mIniTxt = ini
        End If
    End If
End Sub

' -1 = mês fechado (antes do 1º mês liberado), 0 = pode mudar, 1 = depois do mês do BC
Private Function ClasseComp(c As Variant) As Long
    Dim k As String, d As Long
    k = ChaveComp(c)
    If Not IsNumeric(k) Or k = "" Then Exit Function
    d = CLng(k)
    If mLimComp > 0 And d >= mLimComp Then
        ClasseComp = 1
    ElseIf mIniComp > 0 And d < mIniComp Then
        ClasseComp = -1
    End If
End Function

' meses fechados: não mexe, só registra no LOG onde o total do BC difere do Plano
Private Function AvisarMesesFechados(unidade As String, rotulo As String, chaves As Collection, _
                                     tBC As Collection, tPl As Collection) As Long
    Dim ch As Variant, a As Variant, d As Variant, p As Long, comp As Variant, n As Long
    For Each ch In chaves
        a = Array(0#, 0#): d = Array(0#, 0#)
        If Existe(tBC, CStr(ch)) Then a = tBC(CStr(ch))
        If Existe(tPl, CStr(ch)) Then d = tPl(CStr(ch))
        If Abs(d(1) - a(1)) >= TOL Then
            n = n + 1
            p = InStr(ch, "|")
            comp = Mid$(ch, p + 1)
            If IsNumeric(comp) Then comp = CDate(CLng(comp))
            AddLog unidade, rotulo, Left$(ch, p - 1), comp, a(0), a(1), d(0), d(1), _
                   "AVISO mês fechado: BC (antes) x Plano (depois) diferem; NÃO alterado (antes de " & mIniTxt & ")"
        End If
    Next ch
    AvisarMesesFechados = n
End Function

'------------------------------------------------------------------------------------------
' links externos do BC: abre só leitura os que não estiverem abertos; devolve os que falharam
Private Function AbrirFontes(wb As Workbook, fontes As Collection) As String
    Dim links As Variant, i As Long, nome As String, w As Workbook, falhas As String, aberto As Boolean
    On Error Resume Next
    links = wb.LinkSources(xlExcelLinks)
    On Error GoTo 0
    If IsEmpty(links) Then Exit Function
    For i = LBound(links) To UBound(links)
        nome = Mid$(links(i), InStrRev(Replace(links(i), "/", "\"), "\") + 1)
        nome = DecodificarUrl(nome)
        aberto = False
        For Each w In Application.Workbooks
            If LCase$(w.Name) = LCase$(nome) Then aberto = True: Exit For
        Next w
        If Not aberto Then
            Set w = Nothing
            On Error Resume Next
            Set w = Workbooks.Open(Filename:=links(i), UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
            On Error GoTo 0
            If w Is Nothing Then
                falhas = falhas & IIf(falhas = "", "", "; ") & nome
            Else
                fontes.Add w
            End If
        End If
    Next i
    AbrirFontes = falhas
End Function

Private Sub FecharFontes(fontes As Collection)
    Dim w As Variant
    On Error Resume Next
    For Each w In fontes
        w.Close SaveChanges:=False
    Next w
    Set fontes = New Collection
    On Error GoTo 0
End Sub

' células de fórmula com erro, por aba (as abas das tabelas atualizadas ficam de fora:
' lá o #N/D das linhas com NOME em branco é esperado e já vai para o LOG)
Private Function ContarErros(wb As Workbook) As Collection
    Dim ws As Worksheet, n As Long, c As New Collection, t As ListObject, pular As Boolean
    For Each ws In wb.Worksheets
        pular = False
        For Each t In ws.ListObjects
            If LCase$(t.Name) = "c_diretos" Or LCase$(t.Name) = "t_outrasreceitas" Then pular = True
        Next t
        If Not pular Then
            n = 0
            On Error Resume Next
            n = ws.UsedRange.SpecialCells(xlCellTypeFormulas, xlErrors).Count
            On Error GoTo 0
            c.Add Array(ws.Name, n), ws.Name
        End If
    Next ws
    Set ContarErros = c
End Function

'------------------------------------------------------------------------------------------
' Exporta a C_Diretos de cada BC marcado (Atualizar = SIM) SEM atualizar nada: abre o BC só leitura.
' Use quando os BCs já estão atualizados. No modo CÓPIA lê a cópia de trabalho <BC>_ATUALIZADO
' (sem ela, o BC original).
Public Sub ExportarCDiretos()
    Dim loBCS As ListObject, i As Long, unidade As String, caminho As String, wb As Workbook, jaAberto As Boolean
    Dim cU As Long, cArq As Long, cAtu As Long, msg As String, calcAnt As XlCalculation, n As Long

    If Not PrepararPastaBase() Then Exit Sub
    mNLog = -1                                ' sem LOG nesta rotina (só exporta)
    Set loBCS = AcharTabela(ThisWorkbook, "T_BCS")
    If loBCS Is Nothing Then MsgBox "Não achei a tabela T_BCS (aba BCS).", vbCritical: Exit Sub
    If loBCS.DataBodyRange Is Nothing Then MsgBox "A tabela T_BCS está vazia.", vbExclamation: Exit Sub
    mPastaBCs = ResolverPastaBCs()
    mPastaSaida = Absoluto(TrocarMarcadores(Trim$(ParamValor("Pasta de saída (cópias e backups)"))))
    If mPastaSaida = "" Then mPastaSaida = ThisWorkbook.Path & "\BCs_atualizados"
    If Right$(mPastaSaida, 1) <> "\" Then mPastaSaida = mPastaSaida & "\"
    mModo = UCase$(Trim$(ParamValor("Modo de gravação")))
    If mModo <> "ORIGINAL" Then mModo = "CÓPIA"
    DefinirLimiteComp
    GarantirParametros
    mExportar = True
    If Not DefinirExportacao() Then Exit Sub
    If MsgBox("Exportar a C_DIRETOS de " & IIf(mExpIniTxt = mMes, mMes, mExpIniTxt & " a " & mMes) & _
              " dos BCs com Atualizar = SIM (os BCs são abertos só leitura)?" & vbLf & vbLf & "Destino: " & mPastaExp, _
              vbOKCancel + vbQuestion, "Exportar C_DIRETOS") <> vbOK Then Exit Sub

    cU = IdxCol(loBCS, "Unidade BC"): cArq = IdxCol(loBCS, "Arquivo do BC"): cAtu = IdxCol(loBCS, "Atualizar")
    calcAnt = Application.Calculation
    Application.ScreenUpdating = False: Application.EnableEvents = False: Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual       ' sem os links abertos o recálculo daria #VALOR!
    On Error GoTo Falhou
    For i = 1 To loBCS.ListRows.Count
        If UCase$(Trim$(Txt(loBCS.DataBodyRange.Cells(i, cAtu).Value))) = "SIM" Then
            unidade = Trim$(Txt(loBCS.DataBodyRange.Cells(i, cU).Value))
            caminho = ResolverArquivo(MontarCaminho(Txt(loBCS.DataBodyRange.Cells(i, cArq).Value)))
            If mModo = "CÓPIA" And caminho <> "" Then
                If Dir$(mPastaSaida & NomeTrabalho(Mid$(caminho, InStrRev(caminho, "\") + 1))) <> "" Then caminho = mPastaSaida & NomeTrabalho(Mid$(caminho, InStrRev(caminho, "\") + 1))
            End If
            Application.StatusBar = "Exportando " & unidade & "..."
            If caminho = "" Or Dir$(caminho) = "" Then
                msg = msg & unidade & ": arquivo do BC não encontrado" & vbLf
            Else
                Set wb = ArquivoAberto(caminho): jaAberto = Not wb Is Nothing
                If Not jaAberto Then Set wb = Workbooks.Open(Filename:=caminho, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
                msg = msg & unidade & ": " & ExportarCDiretosDoBC(wb, unidade) & vbLf
                If Not jaAberto Then wb.Close SaveChanges:=False
                Set wb = Nothing: n = n + 1
            End If
        End If
    Next i
Fim:
    On Error Resume Next
    Application.Calculation = calcAnt
    Application.ScreenUpdating = True: Application.EnableEvents = True: Application.DisplayAlerts = True
    Application.StatusBar = False
    On Error GoTo 0
    MsgBox IIf(msg = "", "Nenhum BC com Atualizar = SIM.", msg & vbLf & "Arquivos em: " & mPastaExp), vbInformation, "Exportar C_DIRETOS"
    Exit Sub
Falhou:
    msg = msg & unidade & ": ERRO " & Err.Description & vbLf
    If Not wb Is Nothing And Not jaAberto Then wb.Close SaveChanges:=False
    Resume Fim
End Sub

' parâmetros da exportação para a operação (PARAMETROS):
'   "Exportar C_DIRETOS para operação" = SIM  -> a AtualizarBCs também exporta (a ExportarCDiretos sempre exporta)
'   "Exportar a partir de (AAAA.MM)"          -> vazio = só o mês do BC; ex.: 2026.10 = outubro até o mês do BC
'   "Pasta de exportação (operação)"          -> vazio = <pasta de saída>\Para_operacao; aceita {AAAA.MM}
Private Function DefinirExportacao() As Boolean
    Dim ini As String
    If Not mExportar Then mExportar = (UCase$(Trim$(ParamValor("Exportar C_DIRETOS para operação"))) = "SIM")
    DefinirExportacao = True
    If Not mExportar Then Exit Function
    mExpSoPend = (Left$(UCase$(Trim$(ParamValor("C_DIRETOS para operação: só o que falta identificar"))), 1) <> "N")   ' vazio ou SIM
    ini = NormMes(ParamValor("Exportar a partir de (AAAA.MM)"))
    If ini = "" Then ini = mMes
    If Len(ini) <> 7 Or mLimComp = 0 Then
        MsgBox "Não consegui definir o mês do BC para exportar (confira 'Mês dos BCs' e 'Exportar a partir de').", vbCritical
        DefinirExportacao = False: Exit Function
    End If
    mExpIni = CLng(DateSerial(CInt(Left$(ini, 4)), CInt(Right$(ini, 2)), 1)): mExpIniTxt = ini
    If mExpIni >= mLimComp Then
        MsgBox "'Exportar a partir de' (" & ini & ") é depois do mês do BC (" & mMes & ").", vbCritical
        DefinirExportacao = False: Exit Function
    End If
    mPastaExp = Absoluto(TrocarMarcadores(Trim$(ParamValor("Pasta de exportação (operação)"))))
    If mPastaExp = "" Then mPastaExp = mPastaSaida & "Para_operacao"
    If Right$(mPastaExp, 1) <> "\" Then mPastaExp = mPastaExp & "\"
    If Not CriarPasta(mPastaExp) Then
        MsgBox "Não consegui criar a pasta de exportação:" & vbLf & mPastaExp, vbCritical
        DefinirExportacao = False
    End If
End Function

' grava "<UNIDADE> - C_DIRETOS <AAAA.MM>[ a <AAAA.MM>].xlsx" só com valores das linhas da C_Diretos do BC
' nos meses pedidos; NOME (cliente) em branco fica amarelo para a operação preencher; totais por mês no fim.
' v16 (parâmetro "C_DIRETOS para operação: só o que falta identificar" = SIM): vão só as linhas que
'   - estão sem NOME e cujo CLIENTE a fórmula do BC não achou (nem pelo fornecedor/centro de custo) e
'   - têm categoria (CSP - VARIAVEL) que a Principal soma POR CLIENTE (lido das fórmulas da Principal)
'   + as outras linhas do mesmo documento (a volta troca o documento inteiro).
' Ficam fora (e vão para o LOG): categorias que a Principal só rateia (o cliente não muda nada),
' e o que é do FP&A: categoria sem mapeamento (#N/D), NOME que não está no NOMES, cliente fora da Principal.
Private Function ExportarCDiretosDoBC(wb As Workbook, unidade As String) As String
    Dim lo As ListObject, nb As Workbook, ws As Worksheet, v As Variant, saida() As Variant, col() As Variant
    Dim n As Long, ncol As Long, i As Long, j As Long, cComp As Long, cVal As Long, jNome As Long
    Dim m As Long, r As Long, nVazio As Long, arq As String, rng As Range, ehTxt As Boolean, x As Variant
    Dim lt As ListObject, letraV As String, letraC As String
    Dim cCli As Long, cCat As Long, cDoc As Long, cConta As Long, c01 As Long, cats As String, cat As String
    Dim pend() As Boolean, vai() As Boolean, grupos As New Collection, ch As String, cli As String
    Dim nomeVazio As Boolean, cliOk As Boolean, valor As Double, nPend As Long, vPend As Double, nJunto As Long
    Dim nRat As Long, vRat As Double, nSemCat As Long, vSemCat As Double, nForaNomes As Long, vForaNomes As Double
    Dim nForaPrinc As Long, vForaPrinc As Double, fora As String, fpa As String

    On Error GoTo FalhouExp                  ' erro aqui não derruba a atualização do BC
    Set lo = AcharTabela(wb, "C_Diretos")
    If lo Is Nothing Then ExportarCDiretosDoBC = "exportação: BC sem tabela C_Diretos. ": Exit Function
    cComp = IdxCol(lo, "Competência"): cVal = IdxCol(lo, "Valor")
    jNome = IdxCol(lo, "NOME"): If jNome = 0 Then jNome = IdxCol(lo, "NOME CLIENTE")
    If cComp * cVal = 0 Then ExportarCDiretosDoBC = "exportação: C_Diretos sem Competência/Valor. ": Exit Function
    cCli = IdxCol(lo, "CLIENTE"): cCat = IdxCol(lo, "CSP - VARIAVEL"): cDoc = IdxCol(lo, "Documento")
    cConta = IdxCol(lo, "Código Conta"): c01 = IdxCol(lo, "0 E 1")
    If mExpSoPend And cCat > 0 Then cats = CategoriasPorCliente(wb, lo)
    ncol = lo.ListColumns.Count
    arq = mPastaExp & unidade & " - C_DIRETOS " & IIf(mExpIniTxt = mMes, mMes, mExpIniTxt & " a " & mMes) & ".xlsx"

    If Not lo.DataBodyRange Is Nothing Then
        v = lo.DataBodyRange.Value
        ReDim pend(1 To UBound(v, 1)): ReDim vai(1 To UBound(v, 1))
        ' 1ª passada: o que falta identificar
        For i = 1 To UBound(v, 1)
            m = PrimeiroDia(v(i, cComp))
            If m >= mExpIni And m < mLimComp Then
                If Not mExpSoPend Then
                    pend(i) = True
                Else
                    valor = NumOuZero(v(i, cVal))
                    nomeVazio = True
                    If jNome > 0 Then nomeVazio = (Trim$(Txt(v(i, jNome))) = "")
                    cliOk = False: cli = ""
                    If cCli > 0 Then
                        If Not IsError(v(i, cCli)) Then cli = Trim$(CStr(v(i, cCli)))
                        cliOk = (cli <> "" And cli <> "??")
                    Else
                        cliOk = Not nomeVazio                 ' BC sem coluna CLIENTE: vale o NOME
                    End If
                    cat = ""
                    If cCat > 0 Then
                        If IsError(v(i, cCat)) Then cat = "#" Else cat = Norm(CStr(v(i, cCat)))
                    End If
                    If cliOk Then
                        If c01 > 0 And UCase$(cli) <> "INDIRETO" Then
                            If NumOuZero(v(i, c01)) = 1 Then nForaPrinc = nForaPrinc + 1: vForaPrinc = vForaPrinc + valor
                        End If
                    ElseIf Not nomeVazio Then
                        nForaNomes = nForaNomes + 1: vForaNomes = vForaNomes + valor
                    ElseIf cat = "#" Then
                        nSemCat = nSemCat + 1: vSemCat = vSemCat + valor
                    ElseIf cats <> "" And cat <> "" And InStr(cats, ";" & cat & ";") = 0 Then
                        nRat = nRat + 1: vRat = vRat + valor
                    Else
                        pend(i) = True: nPend = nPend + 1: vPend = vPend + valor
                    End If
                End If
                If pend(i) And cDoc > 0 Then GuardarSeNovo grupos, ChaveDocExp(v, i, cDoc, cConta, m), True
            End If
        Next i
        ' 2ª passada: as linhas pendentes e as outras do mesmo documento
        For i = 1 To UBound(v, 1)
            m = PrimeiroDia(v(i, cComp))
            If m >= mExpIni And m < mLimComp Then
                If pend(i) Then
                    vai(i) = True
                ElseIf cDoc > 0 Then
                    If Existe(grupos, ChaveDocExp(v, i, cDoc, cConta, m)) Then vai(i) = True: nJunto = nJunto + 1
                End If
            End If
            If vai(i) Then n = n + 1
        Next i
        If n > 0 Then
            ReDim saida(1 To n, 1 To ncol)
            r = 0
            For i = 1 To UBound(v, 1)
                If vai(i) Then
                    r = r + 1
                    For j = 1 To ncol
                        x = v(i, j)
                        If IsError(x) Then x = Empty      ' #N/D do CLIENTE com NOME em branco vira vazio
                        saida(r, j) = x
                    Next j
                    If jNome > 0 Then
                        If Trim$(Txt(saida(r, jNome))) = "" Then nVazio = nVazio + 1
                    End If
                End If
            Next i
        End If
    End If

    ' resumo do que ficou fora
    If nRat > 0 Then fora = nRat & " linha(s) em categorias que a Principal só rateia (" & Format$(vRat, "#,##0.00") & ")"
    If nSemCat > 0 Then fpa = fpa & "; " & nSemCat & " com CSP - VARIAVEL #N/D (" & Format$(vSemCat, "#,##0.00") & ")"
    If nForaNomes > 0 Then fpa = fpa & "; " & nForaNomes & " com NOME que não está no NOMES (" & Format$(vForaNomes, "#,##0.00") & ")"
    If nForaPrinc > 0 Then fpa = fpa & "; " & nForaPrinc & " com cliente que não está na Principal (" & Format$(vForaPrinc, "#,##0.00") & ")"
    If fpa <> "" Then fpa = Mid$(fpa, 3)
    If mExpSoPend And mNLog >= 0 Then
        If cats = "" And cCat > 0 Then AddLog unidade, "C_DIRETOS", "", Empty, 0, 0, 0, 0, "Exportação: não achei na Principal colunas que somam a C_Diretos por cliente; foram todas as linhas sem cliente"
        If fora <> "" Then AddLog unidade, "C_DIRETOS", "", Empty, 0, 0, nRat, vRat, "Não exportado (o cliente não muda a Principal): " & fora
        If fpa <> "" Then AddLog unidade, "C_DIRETOS", "", Empty, 0, 0, nSemCat + nForaNomes + nForaPrinc, vSemCat + vForaNomes + vForaPrinc, "ATENÇÃO FP&A (não vai para a operação; o valor não chega à Principal): " & fpa
    End If

    MoverAnterior arq                         ' arquivo anterior (talvez já preenchido) vai para _anteriores, nunca é apagado
    If n = 0 And mExpSoPend Then
        ExportarCDiretosDoBC = "nada a identificar pela operação" & IIf(fpa <> "", " (ATENÇÃO FP&A: " & fpa & ")", "") & ". "
        If mNLog >= 0 Then AddLog unidade, "C_DIRETOS", "", Empty, 0, 0, 0, 0, "Exportação para a operação: nada a identificar entre " & mExpIniTxt & " e " & mMes
        Exit Function
    End If

    Set nb = Workbooks.Add(xlWBATWorksheet)
    Set ws = nb.Worksheets(1)
    ws.Name = "C_DIRETOS"
    ws.Range("A1").Resize(1, ncol).Value = lo.HeaderRowRange.Value
    If n > 0 Then
        ReDim col(1 To n, 1 To 1)
        For j = 1 To ncol
            ehTxt = False
            For r = 1 To n
                col(r, 1) = saida(r, j)
                If VarType(col(r, 1)) = vbString Then
                    If Len(col(r, 1)) > 0 And IsNumeric(col(r, 1)) Then ehTxt = True
                End If
            Next r
            Set rng = ws.Cells(2, j).Resize(n)
            If ehTxt Then
                rng.NumberFormat = "@"
            Else
                rng.NumberFormat = lo.ListColumns(j).DataBodyRange.Cells(1, 1).NumberFormat
            End If
            rng.Value = col
        Next j
        Set lt = ws.ListObjects.Add(xlSrcRange, ws.Range("A1").Resize(n + 1, ncol), , xlYes)
        lt.Name = "C_DIRETOS_OPERACAO"
        lt.TableStyle = "TableStyleLight9"
        If jNome > 0 Then
            ' NOME em branco: amarelo (some quando a operação preencher)
            With lt.ListColumns(jNome).DataBodyRange.FormatConditions.Add(Type:=xlBlanksCondition)
                .Interior.Color = RGB(255, 235, 156)
            End With
            lt.HeaderRowRange.Cells(1, jNome).Interior.Color = RGB(255, 192, 0)
        End If
        ' totais por mês (fórmulas) abaixo da tabela
        letraV = Split(ws.Cells(1, cVal).Address(True, False), "$")(0)
        letraC = Split(ws.Cells(1, cComp).Address(True, False), "$")(0)
        r = n + 3: m = mExpIni
        Do While m < mLimComp
            ws.Cells(r, IIf(cVal > 1, cVal - 1, cVal + 1)).Value = "Total " & Format$(CDate(m), "yyyy.mm")
            ws.Cells(r, cVal).Formula = "=SUMIFS(" & letraV & "2:" & letraV & n + 1 & "," & letraC & "2:" & letraC & n + 1 & ",DATE(" & Year(m) & "," & Month(m) & ",1))"
            ws.Cells(r, cVal).NumberFormat = "#,##0.00;[Red]-#,##0.00"
            ws.Cells(r, cVal).Font.Bold = True
            r = r + 1: m = CLng(DateSerial(Year(m), Month(m) + 1, 1))
        Loop
        ws.Cells(r, IIf(cVal > 1, cVal - 1, cVal + 1)).Value = "Total geral"
        ws.Cells(r, cVal).Formula = "=SUM(" & letraV & "2:" & letraV & n + 1 & ")"
        ws.Cells(r, cVal).NumberFormat = "#,##0.00;[Red]-#,##0.00"
        ws.Cells(r, cVal).Font.Bold = True
        ws.Range("A1").Resize(n + 1, ncol).Columns.AutoFit
    Else
        ws.Range("A2").Value = "Sem lançamentos na C_Diretos do BC entre " & mExpIniTxt & " e " & mMes & "."
    End If
    ws.Cells.Font.Name = "Arial"
    If mExpSoPend Then
        ' instruções numa 2ª aba (a volta lê só a 1ª)
        Set ws = nb.Worksheets.Add(After:=nb.Worksheets(1))
        ws.Name = "LEIA"
        ws.Range("A1").Resize(6, 1).Value = Application.WorksheetFunction.Transpose(Array( _
            unidade & " - custos diretos de " & IIf(mExpIniTxt = mMes, mMes, mExpIniTxt & " a " & mMes), _
            "Preencha a coluna " & IIf(jNome > 0, lo.HeaderRowRange.Cells(1, IIf(jNome > 0, jNome, 1)).Value, "NOME") & " só nas linhas AMARELAS (" & nPend & " linha(s)), com o nome do cliente.", _
            "Custo que não é de um cliente só: escreva INDIRETO (ele é rateado entre os clientes).", _
            "Linha de vários clientes: copie a linha, mantenha o Documento e divida o Valor (a soma do documento não pode mudar).", _
            "As linhas já preenchidas estão aqui só porque são do mesmo documento: não precisa mexer.", _
            "Não mude Documento, Código Conta, Competência nem Valor das linhas que não dividir."))
        ws.Range("A1").Font.Bold = True
        ws.Cells.Font.Name = "Arial"
        nb.Worksheets(1).Activate
    End If
    nb.SaveAs Filename:=arq, FileFormat:=51        ' 51 = xlsx
    nb.Close SaveChanges:=False
    ExportarCDiretosDoBC = "exportados " & n & " lançamentos para a operação" & IIf(mExpSoPend, " (" & nPend & " a identificar" & IIf(nJunto > 0, " + " & nJunto & " do mesmo documento", "") & ")", IIf(nVazio > 0, " (" & nVazio & " com NOME em branco)", "")) & _
                           IIf(fpa <> "", " | ATENÇÃO FP&A: " & fpa, "") & ". "
    If mNLog >= 0 Then AddLog unidade, "C_DIRETOS", "", Empty, 0, 0, n, vPend, "Exportado para a operação: " & arq & IIf(mExpSoPend, " | a identificar: " & nPend & " linha(s), " & Format$(vPend, "#,##0.00") & IIf(nJunto > 0, " | +" & nJunto & " linha(s) já identificadas do mesmo documento", ""), "")
    Exit Function
FalhouExp:
    ExportarCDiretosDoBC = "exportação para a operação FALHOU: " & Err.Description & ". "
    If mNLog >= 0 Then AddLog unidade, "C_DIRETOS", "", Empty, 0, 0, 0, 0, "ERRO na exportação para a operação: " & Err.Description
    On Error Resume Next
    If Not nb Is Nothing Then nb.Close SaveChanges:=False
End Function

' documento + conta + mês: a volta da operação troca o grupo inteiro
Private Function ChaveDocExp(v As Variant, i As Long, cDoc As Long, cConta As Long, m As Long) As String
    ChaveDocExp = Txt(v(i, cDoc)) & "|" & m
    If cConta > 0 Then ChaveDocExp = ChaveDocExp & "|" & Txt(v(i, cConta))
End Function

' categorias (cabeçalho da coluna da Principal) que a Principal soma POR CLIENTE na C_Diretos:
' fórmula da 1ª linha com SOMASES(...;C_Diretos[CHAVE];<CHAVE desta linha>;...). Devolve ";cat1;cat2;" (Norm) ou ""
Private Function CategoriasPorCliente(wb As Workbook, loCD As ListObject) As String
    Dim lp As ListObject, j As Long, f As String, s As String, t As String
    Set lp = AcharTabela(wb, "RESULT_novo")
    If lp Is Nothing Then Exit Function
    If lp.DataBodyRange Is Nothing Then Exit Function
    t = LCase$(loCD.Name & "[CHAVE],")
    For j = 1 To lp.ListColumns.Count
        If lp.DataBodyRange.Cells(1, j).HasFormula Then
            f = LCase$(Replace(Replace(Replace(lp.DataBodyRange.Cells(1, j).Formula, " ", ""), vbLf, ""), vbCr, ""))
            If InStr(f, t & "[@chave]") > 0 Or InStr(f, t & "[@[chave]]") > 0 _
               Or InStr(f, t & LCase$(lp.Name) & "[[#thisrow],[chave]]") > 0 Or InStr(f, t & LCase$(lp.Name) & "[@chave]") > 0 Then
                s = s & ";" & Norm(CStr(lp.HeaderRowRange.Cells(1, j).Value))
            End If
        End If
    Next j
    If s <> "" Then CategoriasPorCliente = s & ";"
End Function

' arquivo para a operação que já existe: vai para <pasta>\_anteriores\<nome>_<data>.xlsx (pode estar preenchido)
Private Sub MoverAnterior(arq As String)
    Dim p As String, novo As String
    If Dir$(arq) = "" Then Exit Sub
    p = Left$(arq, InStrRev(arq, "\")) & "_anteriores\"
    If Not CriarPasta(p) Then Err.Raise vbObjectError + 513, , "não consegui criar a pasta " & p
    novo = p & SemExtensao(Mid$(arq, InStrRev(arq, "\") + 1)) & "_" & Format$(FileDateTime(arq), "yyyymmdd_hhnnss") & Extensao(arq)
    If Dir$(novo) <> "" Then Kill novo
    Name arq As novo
End Sub

'------------------------------------------------------------------------------------------
' CLIENTES NOVOS NA PRINCIPAL (v18): cliente com receita bruta (ROL, TIPO = ROB) num mês que pode mudar
' e sem linha na Principal nesse mês entra na RESULT_novo, copiando uma linha de cliente do mesmo mês
' (fórmulas e formatos). Colunas digitadas que mudam de cliente para cliente ficam em branco; as iguais
' em todas as linhas de cliente do mês (ex.: unidade) são mantidas. Receita sem cliente (?? / 0 / vazio): LOG.
Private Function ClientesNovosPrincipal(wb As Workbook, unidade As String, ByRef resumo As String) As Boolean
    Dim lo As ListObject, lr As ListObject, v As Variant, fm As Variant, vComp As Variant, vCli As Variant
    Dim cComp As Long, cCli As Long, rC As Long, rCli As Long, rT As Long, rV As Long, rG As Long
    Dim i As Long, j As Long, c As Long, m As Long, k As String, cli As String, a As Double, n As Long, kk As Long
    Dim naPrinc As New Collection, soma As New Collection, semCli As New Collection
    Dim novM() As Long, novCli() As String, nNov As Long, semK() As String, nSem As Long
    Dim addM() As Long, addCli() As String, addMod() As Long, addVal() As Double, nAdd As Long
    Dim modelo As Long, ehCli As Boolean, uniforme As Boolean, hdrR As Range, rw As Range, tinhaTotais As Boolean
    Dim txtNovos As String, vSem As Double, ws As Worksheet

    ClientesNovosPrincipal = True
    If mLimComp = 0 Or mIniComp = 0 Then Exit Function
    Set lo = AcharTabela(wb, "RESULT_novo")
    Set lr = AcharTabela(wb, "T_ROL|_RAZAO|_ROL")
    If lo Is Nothing Or lr Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Or lr.DataBodyRange Is Nothing Then Exit Function
    cComp = IdxCol(lo, "COMPETENCIA"): cCli = IdxCol(lo, "CLIENTE")
    rC = IdxCol(lr, "Competência"): rCli = IdxCol(lr, "CLIENTE"): rT = IdxCol(lr, "TIPO"): rV = IdxCol(lr, "Valor"): rG = IdxCol(lr, "Gerador")
    If cComp * cCli * rC * rCli * rV = 0 Then Exit Function

    ' CLIENTE/TIPO da ROL são fórmulas e a rodada está em cálculo manual: calcula só a tabela da ROL
    On Error Resume Next
    lr.DataBodyRange.Calculate
    lr.DataBodyRange.Calculate
    On Error GoTo 0

    vComp = ColValores(lo, cComp): vCli = ColValores(lo, cCli)
    n = lo.ListRows.Count
    For i = 1 To n
        m = PrimeiroDia(vComp(i, 1))
        If m >= mIniComp And m < mLimComp And Not IsError(vCli(i, 1)) Then GuardarSeNovo naPrinc, m & "|" & LCase$(Trim$(Txt(vCli(i, 1)))), True
    Next i

    v = lr.DataBodyRange.Value
    ReDim novM(1 To UBound(v, 1)): ReDim novCli(1 To UBound(v, 1)): ReDim semK(1 To UBound(v, 1))
    For i = 1 To UBound(v, 1)
        m = PrimeiroDia(v(i, rC))
        If m >= mIniComp And m < mLimComp Then
            If rT = 0 Then
                k = "ROB"
            Else
                k = UCase$(Trim$(Txt(v(i, rT))))
            End If
            If k = "ROB" Then
                a = NumOuZero(v(i, rV))
                If IsError(v(i, rCli)) Then cli = "??" Else cli = Trim$(Txt(v(i, rCli)))
                If cli = "" Or cli = "0" Or cli = "??" Or Left$(cli, 1) = "(" Then
                    k = m & "|" & IIf(rG > 0, Trim$(Txt(v(i, IIf(rG > 0, rG, 1)))), "")
                    If Not Existe(semCli, k) Then nSem = nSem + 1: semK(nSem) = k
                    SomarEm semCli, k, a
                ElseIf Not Existe(naPrinc, m & "|" & LCase$(cli)) Then
                    k = m & "|" & LCase$(cli)
                    If Not Existe(soma, k) Then nNov = nNov + 1: novM(nNov) = m: novCli(nNov) = cli
                    SomarEm soma, k, a
                End If
            End If
        End If
    Next i

    ' receita sem cliente: só avisa
    For i = 1 To nSem
        a = semCli(semK(i))
        If Abs(a) > TOL Then
            m = CLng(Left$(semK(i), InStr(semK(i), "|") - 1))
            vSem = vSem + a
            AddLog unidade, "PRINCIPAL", Mid$(semK(i), InStr(semK(i), "|") + 1), CDate(m), 0, 0, 0, a, _
                   "ATENÇÃO receita sem cliente na ROL (NOME vazio ou fora do NOMES_SAP): não chega à Principal"
        End If
    Next i
    If Abs(vSem) > TOL Then
        ClientesNovosPrincipal = False
        resumo = resumo & "Receita sem cliente na ROL: " & Format$(vSem, "#,##0.00") & " (ver LOG). "
    End If
    If nNov = 0 Then Exit Function

    ' linha modelo de cada mês: a última linha de cliente do mês (não MULTILOG/OCIOSIDADE/INDIRETO)
    ReDim addM(1 To nNov): ReDim addCli(1 To nNov): ReDim addMod(1 To nNov): ReDim addVal(1 To nNov)
    For j = 1 To nNov
        a = soma(novM(j) & "|" & LCase$(novCli(j)))
        If Abs(a) > TOL Then
            modelo = 0
            For i = n To 1 Step -1
                If PrimeiroDia(vComp(i, 1)) = novM(j) And Not IsError(vCli(i, 1)) Then
                    If EhLinhaCliente(Txt(vCli(i, 1))) Then modelo = i: Exit For
                End If
            Next i
            If modelo = 0 Then
                AddLog unidade, "PRINCIPAL", novCli(j), CDate(novM(j)), 0, 0, 0, a, "Principal: cliente com receita e sem linha, mas o mês não tem linha de cliente para copiar; não incluído"
                ClientesNovosPrincipal = False
            Else
                nAdd = nAdd + 1: addM(nAdd) = novM(j): addCli(nAdd) = novCli(j): addMod(nAdd) = modelo: addVal(nAdd) = a
            End If
        End If
    Next j
    If nAdd = 0 Then Exit Function

    Set hdrR = lo.HeaderRowRange
    tinhaTotais = lo.ShowTotals
    If tinhaTotais Then lo.ShowTotals = False
    If Application.WorksheetFunction.CountA(hdrR.Offset(n + 1).Resize(nAdd)) > 0 Then
        If tinhaTotais Then lo.ShowTotals = True
        resumo = resumo & "Principal: há conteúdo logo abaixo da RESULT_novo; " & nAdd & " cliente(s) novo(s) não incluído(s). "
        AddLog unidade, "PRINCIPAL", "", Empty, 0, 0, 0, 0, "Principal: há conteúdo logo abaixo da RESULT_novo; clientes novos não incluídos"
        ClientesNovosPrincipal = False
        Exit Function
    End If
    fm = lo.DataBodyRange.Formula
    Set ws = lo.Parent
    LimparFiltros ws
    lo.Resize hdrR.Resize(n + nAdd + 1)
    For j = 1 To nAdd
        kk = n + j
        lo.DataBodyRange.Rows(addMod(j)).Copy Destination:=lo.DataBodyRange.Rows(kk)
        Set rw = lo.DataBodyRange.Rows(kk)
        For c = 1 To lo.ListColumns.Count
            If c <> cComp And c <> cCli And Left$(CStr(fm(addMod(j), c)), 1) <> "=" And CStr(fm(addMod(j), c)) <> "" Then
                ' digitado: mantém só se for igual em todas as linhas de cliente do mês
                uniforme = True
                For i = 1 To n
                    If PrimeiroDia(vComp(i, 1)) = addM(j) And Not IsError(vCli(i, 1)) Then
                        If EhLinhaCliente(Txt(vCli(i, 1))) Then
                            If CStr(fm(i, c)) <> CStr(fm(addMod(j), c)) Then uniforme = False: Exit For
                        End If
                    End If
                Next i
                If Not uniforme Then rw.Cells(1, c).ClearContents
            End If
        Next c
        rw.Cells(1, cCli).Value = addCli(j)
        rw.Cells(1, cComp).Value = CDate(addM(j))
        AddLog unidade, "PRINCIPAL", addCli(j), CDate(addM(j)), 0, 0, 0, addVal(j), _
               "Principal: cliente novo incluído (tem receita no mês e não tinha linha). Conferir ocupação, % de pessoas e colunas digitadas"
        txtNovos = txtNovos & IIf(txtNovos = "", "", ", ") & addCli(j) & " (" & Format$(CDate(addM(j)), "mm/yyyy") & ")"
    Next j
    If tinhaTotais Then lo.ShowTotals = True
    resumo = resumo & "Principal: " & nAdd & " cliente(s) novo(s) com receita: " & txtNovos & ". "
End Function

Private Function EhLinhaCliente(cli As String) As Boolean
    Dim s As String
    s = Norm(cli)
    EhLinhaCliente = Not (s = "" Or s = "multilog" Or s = "ociosidade" Or s = "indireto" Or s = "0" Or s = "??" Or Left$(s, 1) = "(")
End Function

' coluna de uma tabela como matriz (1 To n, 1 To 1), também com 1 linha
Private Function ColValores(lo As ListObject, c As Long) As Variant
    Dim x As Variant
    If lo.ListRows.Count = 1 Then
        ReDim x(1 To 1, 1 To 1)
        x(1, 1) = lo.DataBodyRange.Cells(1, c).Value
    Else
        x = lo.ListColumns(c).DataBodyRange.Value
    End If
    ColValores = x
End Function

Private Sub SomarEm(col As Collection, chave As String, x As Double)
    Dim a As Double
    If Existe(col, chave) Then a = col(chave): col.Remove chave
    col.Add a + x, chave
End Sub

'------------------------------------------------------------------------------------------
' % MO UNIDADE (v17): % de pessoas por cliente = quadro (pessoas por cargo e cliente) × salário médio do cargo.
'  Base: QUADRO_MO (consulta da pasta "Pasta do quadro MO": Unidade | Competência | Cliente | Cargo | Quantidade)
'        T_SALARIO_CARGO (Unidade | Cargo | Salário médio | Fonte), aba MO_SALARIOS (v19: por unidade, uma tabela só).
'  Peso do cliente = soma de quantidade × salário médio do cargo NA UNIDADE (cargo repetido na unidade: vale a 1ª linha).
'  Cargo sem salário no mês: o mês inteiro da unidade vai só pela quantidade (e avisa no LOG).
'  Cliente INDIRETO ou vazio (supervisão, apoio): fica fora da conta = segue o % dos diretos.
'  BC: T_MOP (CHAVE | COMPETENCIA | CLIENTE | DATA | NOME | %): a macro troca as linhas dos meses que podem mudar
'  e que têm quadro; mês sem quadro e sem linhas no T_MOP repete o último mês (ATENÇÃO no LOG).
Private Sub LerQuadroMO()
    Dim lo As ListObject, v As Variant, i As Long, cU As Long, cC As Long, cCli As Long, cCar As Long, cQ As Long, cErr As Long, cArq As Long
    Dim u As String, m As Long, cli As String, car As String, q As Double, sal As Double, k As String, j As Long, jm As Long
    Dim salario As New Collection, nLin As Long, avisoSal As String

    Set mQIdx = New Collection: Set mQMIdx = New Collection: mQN = 0: mQMN = 0: mQuadroUnid = ";"
    GarantirTabelasMO
    Set lo = AcharTabela(ThisWorkbook, "QUADRO_MO")
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub
    cU = IdxCol(lo, "Unidade"): cC = IdxCol(lo, "Competência"): cCli = IdxCol(lo, "Cliente")
    cCar = IdxCol(lo, "Cargo"): cQ = IdxCol(lo, "Quantidade"): cErr = IdxCol(lo, "Erro"): cArq = IdxCol(lo, "Arquivo")
    If cU * cC * cCli * cCar * cQ = 0 Then
        AddLog "BASE", "% MO UNIDADE", "", Empty, 0, 0, 0, 0, "Quadro: a tabela QUADRO_MO precisa das colunas Unidade, Competência, Cliente, Cargo e Quantidade"
        Exit Sub
    End If
    avisoSal = LerSalarios(salario)
    If avisoSal <> "" Then AddLog "BASE", "% MO UNIDADE", "", Empty, 0, 0, 0, 0, avisoSal
    v = lo.DataBodyRange.Value
    For i = 1 To UBound(v, 1)
        If cErr > 0 Then
            If Trim$(Txt(v(i, cErr))) <> "" Then
                AddLog "BASE", "% MO UNIDADE", IIf(cArq > 0, Txt(v(i, IIf(cArq > 0, cArq, 1))), ""), Empty, 0, 0, 0, 0, "Quadro: " & Txt(v(i, cErr)) & " (ignorado)"
                GoTo Proxima
            End If
        End If
        u = Norm(Txt(v(i, cU))): m = PrimeiroDia(v(i, cC)): q = NumOuZero(v(i, cQ))
        If u = "" Or m = 0 Or q = 0 Then GoTo Proxima
        nLin = nLin + 1
        cli = Trim$(Txt(v(i, cCli))): car = Norm(Txt(v(i, cCar)))
        k = u & "|" & m
        If Not Existe(mQMIdx, k) Then
            mQMN = mQMN + 1
            ReDim Preserve mQMSemSal(1 To mQMN): ReDim Preserve mQMInd(1 To mQMN)
            mQMIdx.Add mQMN, k
        End If
        jm = mQMIdx(k)
        sal = 0
        If Existe(salario, u & "|" & car) Then sal = salario(u & "|" & car)
        If sal <= 0 And InStr(";" & mQMSemSal(jm) & ";", ";" & Txt(v(i, cCar)) & ";") = 0 Then
            mQMSemSal(jm) = mQMSemSal(jm) & IIf(mQMSemSal(jm) = "", "", ";") & Txt(v(i, cCar))
        End If
        If Norm(cli) = "" Or Norm(cli) = "indireto" Then
            mQMInd(jm) = mQMInd(jm) + q
        Else
            k = u & "|" & m & "|" & Norm(cli)
            If Not Existe(mQIdx, k) Then
                mQN = mQN + 1
                ReDim Preserve mQU(1 To mQN): ReDim Preserve mQM(1 To mQN): ReDim Preserve mQCli(1 To mQN)
                ReDim Preserve mQQtd(1 To mQN): ReDim Preserve mQCusto(1 To mQN)
                mQU(mQN) = u: mQM(mQN) = m: mQCli(mQN) = cli
                mQIdx.Add mQN, k
            End If
            j = mQIdx(k)
            mQQtd(j) = mQQtd(j) + q: mQCusto(j) = mQCusto(j) + q * sal
        End If
        If InStr(mQuadroUnid, ";" & u & ";") = 0 Then mQuadroUnid = mQuadroUnid & u & ";"
Proxima:
    Next i
    If nLin > 0 Then AddLog "BASE", "% MO UNIDADE", "", Empty, 0, 0, 0, 0, "Quadro lido: " & nLin & " linha(s), " & mQMN & " unidade(s) × mês"
End Sub

' T_SALARIO_CARGO: "unidade|cargo" -> salário médio (v19). Devolve um aviso para o LOG ("" = ok)
Private Function LerSalarios(col As Collection) As String
    Dim lo As ListObject, v As Variant, i As Long, a As Long, b As Long, c As Long
    Set lo = AcharTabela(ThisWorkbook, "T_SALARIO_CARGO")
    If lo Is Nothing Then LerSalarios = "ATENÇÃO % MO: a Base não tem a tabela T_SALARIO_CARGO (aba MO_SALARIOS); o % vai só pela quantidade": Exit Function
    a = IdxCol(lo, "Unidade"): b = IdxCol(lo, "Cargo"): c = IdxCol(lo, "Salário médio")
    If a * b * c = 0 Then
        LerSalarios = "ATENÇÃO % MO: a T_SALARIO_CARGO precisa das colunas Unidade, Cargo e Salário médio" & _
                      IIf(IdxCol(lo, "Região") > 0, " (está no layout antigo, por Região: troque a coluna Região por Unidade, com o nome da unidade como na T_BCS)", "") & _
                      "; o % vai só pela quantidade"
        Exit Function
    End If
    If lo.DataBodyRange Is Nothing Then Exit Function
    v = lo.DataBodyRange.Value
    For i = 1 To UBound(v, 1)
        If Norm(Txt(v(i, a))) <> "" And Norm(Txt(v(i, b))) <> "" And NumOuZero(v(i, c)) > 0 Then GuardarSeNovo col, Norm(Txt(v(i, a))) & "|" & Norm(Txt(v(i, b))), NumOuZero(v(i, c))
    Next i
End Function

' cria na Base (aba MO_SALARIOS) a tabela de salário médio por unidade e cargo, se não existir (v19).
' A da v17 (T_REGIAO + T_SALARIO_CARGO por Região) é trocada só se não tem nenhum salário preenchido.
Private Sub GarantirTabelasMO()
    Dim ws As Worksheet, lo As ListObject, loR As ListObject, v As Variant, i As Long, c As Long, nSal As Long
    On Error GoTo Sair
    Set lo = AcharTabela(ThisWorkbook, "T_SALARIO_CARGO")
    If Not lo Is Nothing Then
        If IdxCol(lo, "Unidade") > 0 Then Exit Sub
        c = IdxCol(lo, "Salário médio")
        If c > 0 And Not lo.DataBodyRange Is Nothing Then
            v = lo.ListColumns(c).DataBodyRange.Value
            If IsArray(v) Then
                For i = 1 To UBound(v, 1)
                    If NumOuZero(v(i, 1)) > 0 Then nSal = nSal + 1
                Next i
            ElseIf NumOuZero(v) > 0 Then
                nSal = 1
            End If
        End If
        If nSal > 0 Then Exit Sub                              ' já tem salário no layout antigo: o LOG avisa para trocar
        Set loR = AcharTabela(ThisWorkbook, "T_REGIAO")
        lo.Delete
        If Not loR Is Nothing Then loR.Delete
    End If
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("MO_SALARIOS")
    On Error GoTo Sair
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = "MO_SALARIOS"
    End If
    ws.Range("A1:H5").ClearContents
    ws.Range("A1").Value = "% MO UNIDADE: salário médio por unidade e cargo (só na Base, nunca vai para a operação nem para o repositório)."
    ws.Range("A1").Font.Bold = True
    ws.Range("A3:D3").Value = Array("Unidade", "Cargo", "Salário médio", "Fonte")
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A3:D4"), , xlYes)
    lo.Name = "T_SALARIO_CARGO": lo.TableStyle = "TableStyleLight9"
    lo.ListColumns(3).DataBodyRange.NumberFormat = "#,##0.00"
    ws.Range("F3").Value = "Unidade: como na coluna Unidade BC da T_BCS. Cargo: como no arquivo do quadro (acento, maiúscula e espaço sobrando não importam)."
    ws.Range("F4").Value = "Cargo do quadro sem salário na unidade: o mês da unidade é rateado só pela quantidade de pessoas (ATENÇÃO no LOG)."
    ws.Range("F5").Value = "Fonte: de onde veio o salário (ex.: provisório SJP 1). Só informativo."
    ws.Columns("A:D").AutoFit
Sair:
End Sub

Private Function ProcessarMO(wb As Workbook, unidade As String, ByRef resumo As String) As Boolean
    Dim lo As ListObject, u As String, m As Long, j As Long, jm As Long, i As Long, n As Long, k As String
    Dim cData As Long, cNome As Long, cPct As Long, tot As Double, porQtd As Boolean, w As Double, qd As Double
    Dim nomes As New Collection, ant As New Collection, v As Variant, a As Double, semNome As String
    Dim mAnt As Long, txtMeses As String, nRep As Long, lista() As Long, nl As Long
    Dim repN() As String, repP() As Double, nr As Long, ofic As New Collection, nomeT As String

    ProcessarMO = True
    u = Norm(unidade)
    If InStr(mQuadroUnid, ";" & u & ";") = 0 Then Exit Function          ' unidade sem quadro na Base: não mexe
    Set lo = AcharTabela(wb, "T_MOP")
    If lo Is Nothing Then
        If Not mMOCriar Then
            resumo = resumo & "% MO: BC sem T_MOP (parâmetro '% MO: criar a aba nos BCs sem T_MOP' = SIM cria). "
            AddLog unidade, "% MO UNIDADE", "", Empty, 0, 0, 0, 0, "% MO: BC sem a tabela T_MOP; não preenchido"
            ProcessarMO = False: Exit Function
        End If
        Set lo = CriarTMOP(wb)
        resumo = resumo & "% MO: aba " & lo.Parent.Name & " criada. "
        AddLog unidade, "% MO UNIDADE", "", Empty, 0, 0, 0, 0, "% MO: aba " & lo.Parent.Name & " e tabela T_MOP criadas"
    End If
    cData = IdxCol(lo, "DATA"): cNome = IdxCol(lo, "NOME"): cPct = IdxCol(lo, "%")
    If cData * cNome * cPct = 0 Then
        resumo = resumo & "% MO: T_MOP com layout diferente (precisa de DATA, NOME e %). "
        AddLog unidade, "% MO UNIDADE", "", Empty, 0, 0, 0, 0, "% MO: T_MOP sem as colunas DATA, NOME e %; não preenchido"
        ProcessarMO = False: Exit Function
    End If
    NomesDoBC wb, nomes, ofic

    m = mIniComp
    Do While m > 0 And m < mLimComp
        k = u & "|" & m
        If Existe(mQMIdx, k) Then
            jm = mQMIdx(k)
            porQtd = (mQMSemSal(jm) <> "")
            nl = 0: tot = 0: qd = 0
            ReDim lista(1 To mQN + 1)
            For j = 1 To mQN
                If mQU(j) = u And mQM(j) = m Then
                    nl = nl + 1: lista(nl) = j
                    tot = tot + IIf(porQtd, mQQtd(j), mQCusto(j)): qd = qd + mQQtd(j)
                End If
            Next j
            If tot <= 0 Then
                AddLog unidade, "% MO UNIDADE", "", CDate(m), 0, 0, 0, 0, "% MO: o quadro do mês não tem pessoas de clientes (só INDIRETO); T_MOP não alterado"
                ProcessarMO = False
            Else
                ' % que estava no T_MOP (para o LOG) e remove as linhas do mês
                Set ant = New Collection
                If Not lo.DataBodyRange Is Nothing Then
                    v = lo.DataBodyRange.Value
                    For i = 1 To UBound(v, 1)
                        If PrimeiroDia(v(i, cData)) = m Then
                            k = LCase$(Trim$(Txt(v(i, cNome))))
                            If k = "" Then k = "(vazio)"
                            a = NumOuZero(v(i, cPct))
                            If Existe(ant, k) Then a = a + ant(k): ant.Remove k
                            ant.Add a, k
                        End If
                    Next i
                End If
                ApagarMesMOP lo, cData, cNome, m
                For i = 1 To nl
                    j = lista(i)
                    w = IIf(porQtd, mQQtd(j), mQCusto(j)) / tot
                    ' cliente do quadro como no DE do NOMES_SAP ou como o OFICIAL (nome da Principal): grava um DE (v19)
                    nomeT = mQCli(j): k = LCase$(Trim$(nomeT))
                    If Not Existe(nomes, k) And Existe(ofic, Norm(nomeT)) Then nomeT = ofic(Norm(nomeT)): k = LCase$(Trim$(nomeT))
                    AddLinhaMOP lo, m, nomeT, w, cData, cNome, cPct
                    a = 0
                    If Existe(ant, k) Then a = ant(k): ant.Remove k
                    AddLog unidade, "% MO UNIDADE", mQCli(j), CDate(m), 0, a, mQQtd(j), w, "% MO pelo quadro (" & Format$(mQQtd(j), "0.##") & " pessoa(s))"
                    If Not Existe(nomes, k) Then semNome = semNome & IIf(semNome = "", "", ", ") & mQCli(j)
                Next i
                For i = 1 To ant.Count
                    AddLog unidade, "% MO UNIDADE", "", CDate(m), 0, ant(i), 0, 0, "% MO: cliente que estava no T_MOP e não está no quadro do mês (saiu)"
                Next i
                AddLog unidade, "% MO UNIDADE", "", CDate(m), 0, 0, qd + mQMInd(jm), 1, "% MO de " & Format$(CDate(m), "mm/yyyy") & ": " & nl & " cliente(s), " & _
                       Format$(qd, "0.##") & " pessoa(s) de clientes e " & Format$(mQMInd(jm), "0.##") & " INDIRETO (seguem o % dos diretos)" & _
                       IIf(porQtd, " | ATENÇÃO: rateado só pela quantidade, cargos sem salário médio na T_SALARIO_CARGO: " & mQMSemSal(jm), " | quadro × salário médio")
                txtMeses = txtMeses & IIf(txtMeses = "", "", ", ") & Format$(CDate(m), "mm/yyyy") & IIf(porQtd, " (só quantidade)", "")
            End If
        ElseIf Not MesNoMOP(lo, cData, m) Then
            ' sem quadro e sem % no mês: repete o último mês do T_MOP
            mAnt = UltimoMesMOP(lo, cData, m)
            If mAnt > 0 Then
                v = lo.DataBodyRange.Value: nr = 0
                ReDim repN(1 To UBound(v, 1)): ReDim repP(1 To UBound(v, 1))
                For i = 1 To UBound(v, 1)
                    If PrimeiroDia(v(i, cData)) = mAnt Then nr = nr + 1: repN(nr) = Txt(v(i, cNome)): repP(nr) = NumOuZero(v(i, cPct))
                Next i
                For i = 1 To nr
                    AddLinhaMOP lo, m, repN(i), repP(i), cData, cNome, cPct
                Next i
                nRep = nRep + 1
                txtMeses = txtMeses & IIf(txtMeses = "", "", ", ") & Format$(CDate(m), "mm/yyyy") & " (repetido de " & Format$(CDate(mAnt), "mm/yyyy") & ")"
                AddLog unidade, "% MO UNIDADE", "", CDate(m), 0, 0, nr, 0, "ATENÇÃO % MO: sem quadro de " & Format$(CDate(m), "mm/yyyy") & "; repetido o % de " & Format$(CDate(mAnt), "mm/yyyy") & " (" & nr & " cliente(s))"
            Else
                AddLog unidade, "% MO UNIDADE", "", CDate(m), 0, 0, 0, 0, "ATENÇÃO % MO: sem quadro de " & Format$(CDate(m), "mm/yyyy") & " e sem mês anterior no T_MOP; PESSOAS deste mês fica sem %"
                ProcessarMO = False
            End If
        End If
        m = CLng(DateSerial(Year(m), Month(m) + 1, 1))
    Loop
    If semNome <> "" Then
        ProcessarMO = False
        AddLog unidade, "% MO UNIDADE", "", Empty, 0, 0, 0, 0, "ATENÇÃO % MO: cliente(s) do quadro que não estão no NOMES_SAP, nem como DE nem como OFICIAL (CLIENTE fica ??, o % não chega à Principal): " & semNome
    End If
    If txtMeses <> "" Then resumo = resumo & "% MO " & txtMeses & IIf(semNome <> "", " (clientes fora do NOMES_SAP: ver LOG)", "") & ". "
    LigarPrincipalMO wb, unidade, lo, cData, resumo
End Function

' DE do NOMES_SAP (minúsculas) e, em ofic, Norm(OFICIAL) -> o 1º DE que leva a ele (v19)
Private Sub NomesDoBC(wb As Workbook, col As Collection, ofic As Collection)
    Dim lo As ListObject, v As Variant, i As Long, c As Long, o As Long
    Set lo = AcharTabela(wb, "NOMES_SAP")
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub
    c = IdxCol(lo, "DE"): If c = 0 Then Exit Sub
    o = IdxCol(lo, "OFICIAL")
    v = lo.DataBodyRange.Value
    If Not IsArray(v) Then Exit Sub
    For i = 1 To UBound(v, 1)
        If Trim$(Txt(v(i, c))) <> "" Then
            GuardarSeNovo col, LCase$(Trim$(Txt(v(i, c)))), True
            If o > 0 Then
                If Norm(Txt(v(i, o))) <> "" And Not IsError(v(i, o)) Then GuardarSeNovo ofic, Norm(Txt(v(i, o))), Trim$(Txt(v(i, c)))
            End If
        End If
    Next i
End Sub

Private Function MesNoMOP(lo As ListObject, cData As Long, m As Long) As Boolean
    Dim v As Variant, i As Long
    If lo.DataBodyRange Is Nothing Then Exit Function
    v = lo.ListColumns(cData).DataBodyRange.Value
    If Not IsArray(v) Then MesNoMOP = (PrimeiroDia(v) = m): Exit Function
    For i = 1 To UBound(v, 1)
        If PrimeiroDia(v(i, 1)) = m Then MesNoMOP = True: Exit Function
    Next i
End Function

Private Function UltimoMesMOP(lo As ListObject, cData As Long, m As Long) As Long
    Dim v As Variant, i As Long, x As Long
    If lo.DataBodyRange Is Nothing Then Exit Function
    v = lo.ListColumns(cData).DataBodyRange.Value
    If Not IsArray(v) Then
        x = PrimeiroDia(v): If x < m Then UltimoMesMOP = x
        Exit Function
    End If
    For i = 1 To UBound(v, 1)
        x = PrimeiroDia(v(i, 1))
        If x < m And x > UltimoMesMOP Then UltimoMesMOP = x
    Next i
End Function

' remove as linhas do mês e as linhas vazias (sem DATA e sem NOME)
Private Sub ApagarMesMOP(lo As ListObject, cData As Long, cNome As Long, m As Long)
    Dim i As Long, d As Variant
    For i = lo.ListRows.Count To 1 Step -1
        d = lo.DataBodyRange.Cells(i, cData).Value
        If PrimeiroDia(d) = m Or (Trim$(Txt(d)) = "" And Trim$(Txt(lo.DataBodyRange.Cells(i, cNome).Value)) = "") Then lo.ListRows(i).Delete
    Next i
End Sub

Private Sub AddLinhaMOP(lo As ListObject, m As Long, nome As String, pct As Double, cData As Long, cNome As Long, cPct As Long)
    Dim r As Range, c As Long, h As String, f As String, wbx As Workbook
    Set wbx = lo.Parent.Parent
    Set r = lo.ListRows.Add.Range
    r.Cells(1, cData).Value = CDate(m)
    If r.Cells(1, cData).NumberFormat = "General" Then r.Cells(1, cData).NumberFormat = "dd/mm/yyyy"
    r.Cells(1, cNome).Value = nome
    r.Cells(1, cPct).Value = pct
    If r.Cells(1, cPct).NumberFormat = "General" Then r.Cells(1, cPct).NumberFormat = "0.00%"
    ' colunas calculadas que ainda não têm fórmula (T_MOP nova ou vazia)
    For c = 1 To lo.ListColumns.Count
        If Not r.Cells(1, c).HasFormula And IsEmpty(r.Cells(1, c).Value) Then
            h = Norm(lo.ListColumns(c).Name): f = ""
            If h = "chave" Then
                f = "=" & lo.Name & "[[#This Row],[COMPETENCIA]]&" & lo.Name & "[[#This Row],[CLIENTE]]"
            ElseIf h = "competencia" Then
                f = "=EOMONTH(" & lo.Name & "[[#This Row],[DATA]],-1)+1"
                r.Cells(1, c).NumberFormat = "mm/yyyy"
            ElseIf h = "cliente" And Not AcharTabela(wbx, "NOMES_SAP") Is Nothing Then
                f = "=IFERROR(VLOOKUP(" & lo.Name & "[[#This Row],[NOME]],NOMES_SAP[[DE]:[OFICIAL]],3,0),""??"")"
            End If
            If f <> "" Then r.Cells(1, c).Formula = f
        End If
    Next c
End Sub

Private Function CriarTMOP(wb As Workbook) As ListObject
    Dim ws As Worksheet, lo As ListObject, nome As String, x As Worksheet
    nome = "% MO UNIDADE"
    On Error Resume Next
    Set x = wb.Worksheets(nome)
    On Error GoTo 0
    If Not x Is Nothing Then nome = "% MO UNIDADE (quadro)"
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = nome
    ws.Range("B1").Value = "% de pessoas por cliente: quadro (pessoas por cargo) × salário médio do cargo; INDIRETO segue o % dos diretos. Preenchido pela macro AtualizarBCs."
    ws.Range("B1").Font.Bold = True
    ws.Range("B3:G3").Value = Array("CHAVE", "COMPETENCIA", "CLIENTE", "DATA", "NOME", "%")
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("B3:G4"), , xlYes)
    lo.Name = "T_MOP"
    lo.TableStyle = "TableStyleLight9"
    ws.Cells.Font.Name = "Arial"
    Set CriarTMOP = lo
End Function

' parâmetro "% MO: Principal usa o T_MOP a partir de": PESSOAS = SE(COMPETENCIA >= mês; SOMASE(T_MOP); fórmula antiga)
' Os meses anteriores continuam com a fórmula antiga. Só liga se o T_MOP tem o mês de início.
Private Sub LigarPrincipalMO(wb As Workbook, unidade As String, lo As ListObject, cData As Long, ByRef resumo As String)
    Dim lp As ListObject, cP As Long, rg As Range, f1 As String, pre As String, i As Long, uniforme As Boolean, autoAnt As Boolean
    If mMOPrincDe = 0 Then Exit Sub
    Set lp = AcharTabela(wb, "RESULT_novo")
    If lp Is Nothing Then Exit Sub
    If lp.DataBodyRange Is Nothing Then Exit Sub
    cP = IdxCol(lp, "PESSOAS")
    If cP = 0 Or IdxCol(lp, "COMPETENCIA") = 0 Or IdxCol(lp, "CHAVE") = 0 Then
        AddLog unidade, "PRINCIPAL", "", Empty, 0, 0, 0, 0, "% MO: Principal sem as colunas PESSOAS/COMPETENCIA/CHAVE; fórmula PESSOAS não alterada"
        Exit Sub
    End If
    Set rg = lp.ListColumns(cP).DataBodyRange
    f1 = rg.Cells(1, 1).Formula
    If InStr(LCase$(Replace(f1, " ", "")), LCase$(lo.Name) & "[") > 0 Then Exit Sub    ' já lê o T_MOP
    If Not MesNoMOP(lo, cData, mMOPrincDe) Then
        resumo = resumo & "Principal NÃO ligada ao T_MOP (sem " & Format$(CDate(mMOPrincDe), "mm/yyyy") & " no T_MOP). "
        AddLog unidade, "PRINCIPAL", "", CDate(mMOPrincDe), 0, 0, 0, 0, "% MO: PESSOAS não foi ligada ao T_MOP: o T_MOP não tem o mês de início"
        Exit Sub
    End If
    pre = "=IF(" & lp.Name & "[[#This Row],[COMPETENCIA]]>=DATE(" & Year(mMOPrincDe) & "," & Month(mMOPrincDe) & ",1),SUMIF(" & lo.Name & "[CHAVE]," & lp.Name & "[[#This Row],[CHAVE]]," & lo.Name & "[%]),"
    uniforme = rg.Cells(1, 1).HasFormula
    For i = 2 To rg.Rows.Count
        If Not uniforme Then Exit For
        If rg.Cells(i, 1).Formula <> f1 Then uniforme = False
    Next i
    If uniforme Then
        rg.Formula = pre & Mid$(f1, 2) & ")"
    Else
        autoAnt = Application.AutoCorrect.AutoFillFormulasInLists
        Application.AutoCorrect.AutoFillFormulasInLists = False      ' cada linha mantém a sua fórmula antiga
        For i = 1 To rg.Rows.Count
            If rg.Cells(i, 1).HasFormula Then
                rg.Cells(i, 1).Formula = pre & Mid$(rg.Cells(i, 1).Formula, 2) & ")"
            Else
                rg.Cells(i, 1).Formula = pre & Trim$(Str$(NumOuZero(rg.Cells(i, 1).Value))) & ")"
            End If
        Next i
        Application.AutoCorrect.AutoFillFormulasInLists = autoAnt
    End If
    resumo = resumo & "Principal: PESSOAS lê o T_MOP desde " & Format$(CDate(mMOPrincDe), "mm/yyyy") & ". "
    AddLog unidade, "PRINCIPAL", "PESSOAS", CDate(mMOPrincDe), 0, 0, 0, 0, "% MO: PESSOAS passa a ler o T_MOP a partir deste mês (meses anteriores com a fórmula antiga" & _
           IIf(uniforme, ": " & Left$(f1, 180), ", linha a linha") & ")"
End Sub

' ---- cópia de trabalho do modo CÓPIA (v16) ----
' "<nome do BC com o AAMM do mês>_ATUALIZADO.xlsx": CD ITAJAÍ 1 2610.xlsx no mês 2026.11 -> CD ITAJAÍ 1 2611_ATUALIZADO.xlsx
Private Function NomeTrabalho(nomeArq As String) As String
    Dim b As String, aamm As String
    b = SemExtensao(nomeArq)
    If Len(mMes) = 7 Then
        aamm = Mid$(mMes, 3, 2) & Right$(mMes, 2)
        If Right$(b, 5) Like " ####" Then b = Left$(b, Len(b) - 4) & aamm Else b = b & " " & aamm
    End If
    NomeTrabalho = b & "_ATUALIZADO" & Extensao(nomeArq)
End Function

' move a cópia de trabalho para <pasta de saída>\_versoes\<nome>_<data>.xlsx e apaga as versões além de mVersoes
Private Function GuardarVersao(arq As String) As String
    Dim pv As String, nome As String, novo As String
    pv = mPastaSaida & "_versoes\"
    If Not CriarPasta(pv) Then Err.Raise vbObjectError + 514, , "não consegui criar a pasta " & pv
    nome = Mid$(arq, InStrRev(arq, "\") + 1)
    novo = pv & SemExtensao(nome) & "_" & Format$(Now, "yyyymmdd_hhnnss") & Extensao(nome)
    Name arq As novo
    GuardarVersao = novo
    LimparVersoes pv, SemExtensao(nome), Extensao(nome)
End Function

Private Sub LimparVersoes(pv As String, base As String, ext As String)
    Dim f As String, lista() As String, n As Long, i As Long, j As Long, t As String
    On Error Resume Next                      ' limpar versões nunca derruba a rodada
    ReDim lista(1 To 1)
    f = Dir$(pv & base & "_*" & ext)
    Do While f <> ""
        If Mid$(f, Len(base) + 2, 15) Like "########_######" Then
            n = n + 1: ReDim Preserve lista(1 To n): lista(n) = f
        End If
        f = Dir$()
    Loop
    ' nome tem a data: ordem alfabética decrescente = mais nova primeiro
    For i = 2 To n
        t = lista(i): j = i - 1
        Do While j >= 1
            If lista(j) >= t Then Exit Do
            lista(j + 1) = lista(j): j = j - 1
        Loop
        lista(j + 1) = t
    Next i
    For i = mVersoes + 1 To n
        Kill pv & lista(i)
    Next i
End Sub

Private Function LerVersoes() As Long
    Dim s As String
    s = Trim$(ParamValor("Versões guardadas (modo CÓPIA)"))
    If IsNumeric(s) And s <> "" Then LerVersoes = CLng(s)
    If LerVersoes < 1 Then LerVersoes = 3
End Function

'------------------------------------------------------------------------------------------
' VOLTA DA OPERAÇÃO: lê "<UNIDADE> - C_DIRETOS *.xlsx" preenchidos pela operação e grava NOME
' (e o rateio, se a operação dividiu linhas) na C_Diretos do BC de cada unidade com Atualizar = SIM.
' Grupo = Documento + Código Conta + Competência:
'   total do grupo igual no arquivo e no BC -> as linhas do BC são trocadas pelas do arquivo (se algo mudou)
'   total diferente ou grupo que não está no BC -> nada muda, vai para o LOG
' Onde grava: modo CÓPIA -> na cópia de trabalho <BC>_ATUALIZADO (a anterior vai para _versoes; sem ela, parte do original);
'             modo ORIGINAL -> backup na pasta de saída e salva no próprio BC.
Public Sub ImportarNomesOperacao()
    Dim loBCS As ListObject, i As Long, unidade As String, caminho As String, status As String
    Dim cU As Long, cArq As Long, cAtu As Long, cStatus As Long, cData As Long, nSel As Long
    Dim calcAnt As XlCalculation, calcSalvarAnt As Boolean, pastaRet As String

    mNomes = Split("|" & COLS_PLANO, "|")
    mAgora = Now
    mCarimbo = Format$(mAgora, "yyyymmdd_hhnn")
    If Not PrepararPastaBase() Then Exit Sub
    Set loBCS = AcharTabela(ThisWorkbook, "T_BCS")
    If loBCS Is Nothing Then MsgBox "Não achei a tabela T_BCS (aba BCS).", vbCritical: Exit Sub
    If loBCS.DataBodyRange Is Nothing Then MsgBox "A tabela T_BCS está vazia.", vbExclamation: Exit Sub
    mModo = UCase$(Trim$(ParamValor("Modo de gravação")))
    If mModo <> "ORIGINAL" Then mModo = "CÓPIA"
    mPastaBCs = ResolverPastaBCs()
    mPastaSaida = Absoluto(TrocarMarcadores(Trim$(ParamValor("Pasta de saída (cópias e backups)"))))
    If mPastaSaida = "" Then mPastaSaida = ThisWorkbook.Path & "\BCs_atualizados"
    If Right$(mPastaSaida, 1) <> "\" Then mPastaSaida = mPastaSaida & "\"
    If Not CriarPasta(mPastaSaida) Then MsgBox "Não consegui criar a pasta de saída:" & vbLf & mPastaSaida, vbCritical: Exit Sub
    DefinirLimiteComp
    GarantirParametros
    mVersoes = LerVersoes()
    mExportar = True
    If Not DefinirExportacao() Then Exit Sub
    pastaRet = Absoluto(TrocarMarcadores(Trim$(ParamValor("Pasta de retorno da operação"))))
    If pastaRet = "" Then pastaRet = mPastaExp
    If Right$(pastaRet, 1) <> "\" Then pastaRet = pastaRet & "\"

    cU = IdxCol(loBCS, "Unidade BC"): cArq = IdxCol(loBCS, "Arquivo do BC"): cAtu = IdxCol(loBCS, "Atualizar")
    cStatus = IdxCol(loBCS, "Status"): cData = IdxCol(loBCS, "Última atualização")
    For i = 1 To loBCS.ListRows.Count
        If UCase$(Trim$(Txt(loBCS.DataBodyRange.Cells(i, cAtu).Value))) = "SIM" Then nSel = nSel + 1
    Next i
    If nSel = 0 Then MsgBox "Nenhum BC com Atualizar = SIM na aba BCS.", vbExclamation: Exit Sub
    If MsgBox("Trazer o NOME preenchido pela operação para " & nSel & " BC(s)?" & vbLf & vbLf & _
              "Arquivos da operação: " & pastaRet & vbLf & _
              "Modo: " & mModo & IIf(mModo = "CÓPIA", " (grava na cópia de trabalho <BC>_ATUALIZADO; a anterior vai para _versoes)", " (backup e salva no próprio BC)"), _
              vbOKCancel + vbQuestion, "Importar nomes da operação") <> vbOK Then Exit Sub

    ReDim mLog(1 To 11, 1 To 1): mNLog = 0
    IniciarConferencia
    Set mFontes = New Collection
    calcAnt = Application.Calculation: calcSalvarAnt = Application.CalculateBeforeSave
    Application.Calculation = xlCalculationManual: Application.CalculateBeforeSave = False
    Application.ScreenUpdating = False: Application.EnableEvents = False: Application.DisplayAlerts = False
    On Error GoTo Falhou
    For i = 1 To loBCS.ListRows.Count
        If UCase$(Trim$(Txt(loBCS.DataBodyRange.Cells(i, cAtu).Value))) = "SIM" Then
            unidade = Trim$(Txt(loBCS.DataBodyRange.Cells(i, cU).Value))
            caminho = ResolverArquivo(MontarCaminho(Txt(loBCS.DataBodyRange.Cells(i, cArq).Value)))
            Application.StatusBar = "Trazendo nomes da operação: " & unidade & "..."
            status = ImportarNomesUmBC(unidade, caminho, pastaRet)
            If cStatus > 0 Then loBCS.DataBodyRange.Cells(i, cStatus).Value = "NOMES: " & status
            If cData > 0 Then loBCS.DataBodyRange.Cells(i, cData).Value = mAgora
        End If
    Next i
Limpeza:
    On Error Resume Next
    FecharFontes mFontes
    Application.CalculateBeforeSave = calcSalvarAnt
    Application.Calculation = calcAnt
    Application.ScreenUpdating = True: Application.EnableEvents = True: Application.DisplayAlerts = True
    Application.StatusBar = False
    GravarLog
    GravarConferencia
    On Error GoTo 0
    MsgBox "Pronto. Veja a coluna Status na aba BCS, o detalhe na aba LOG_BC e a conferência DRE × A01 na aba CONFERENCIA.", vbInformation, "Importar nomes da operação"
    Exit Sub
Falhou:
    MsgBox "Erro inesperado: " & Err.Description, vbCritical
    Resume Limpeza
End Sub

Private Function ImportarNomesUmBC(unidade As String, caminho As String, pastaRet As String) As String
    Dim arqOp As String, f As String, dt As Date, dtMax As Date, nomeArq As String, base As String, destino As String
    Dim wbOp As Workbook, wb As Workbook, vOp As Variant, hOp As Variant, resumo As String, msgErro As String
    Dim usarAberto As Boolean, wbAberto As Workbook, ok As Boolean, lt As ListObject, versao As String

    ' arquivo da operação mais recente desta unidade
    f = Dir$(pastaRet & unidade & " - C_DIRETOS *.xlsx")
    Do While f <> ""
        If Left$(f, 2) <> "~$" Then
            dt = FileDateTime(pastaRet & f)
            If arqOp = "" Or dt > dtMax Then arqOp = pastaRet & f: dtMax = dt
        End If
        f = Dir$()
    Loop
    If arqOp = "" Then
        ImportarNomesUmBC = "sem arquivo da operação em " & pastaRet
        AddLog unidade, "C_DIRETOS", "", Empty, 0, 0, 0, 0, "Volta da operação: nenhum arquivo '" & unidade & " - C_DIRETOS *.xlsx'"
        Exit Function
    End If
    If caminho = "" Or Dir$(caminho) = "" Then ImportarNomesUmBC = "ARQUIVO DO BC NÃO ENCONTRADO": Exit Function

    On Error GoTo Erro
    ' lê o arquivo da operação (tabela C_DIRETOS_OPERACAO ou a 1ª tabela; sem tabela: região de A1)
    Set wbOp = Workbooks.Open(Filename:=arqOp, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    If wbOp.Worksheets(1).ListObjects.Count > 0 Then
        Set lt = wbOp.Worksheets(1).ListObjects(1)
        hOp = lt.HeaderRowRange.Value
        If Not lt.DataBodyRange Is Nothing Then vOp = lt.DataBodyRange.Value
    Else
        With wbOp.Worksheets(1).Range("A1").CurrentRegion
            hOp = .Rows(1).Value
            If .Rows.Count > 1 Then vOp = .Offset(1).Resize(.Rows.Count - 1).Value
        End With
    End If
    wbOp.Close SaveChanges:=False: Set wbOp = Nothing
    If IsEmpty(vOp) Then ImportarNomesUmBC = "arquivo da operação vazio": Exit Function

    ' BC de destino
    nomeArq = Mid$(caminho, InStrRev(caminho, "\") + 1)
    Set wbAberto = ArquivoAberto(caminho)
    If mModo = "CÓPIA" Then
        destino = mPastaSaida & NomeTrabalho(nomeArq)
        If Not ArquivoAberto(destino) Is Nothing Then ImportarNomesUmBC = "A CÓPIA DE TRABALHO ESTÁ ABERTA: salve, feche e rode de novo": Exit Function
        If Dir$(destino) <> "" Then
            versao = GuardarVersao(destino): base = versao
        Else
            base = UltimoAtualizado(nomeArq)           ' cópias antigas (até a v15)
            If base = "" Then base = caminho
        End If
        If ArquivoAberto(base) Is Nothing Then
            FileCopy base, destino
        Else
            ArquivoAberto(base).SaveCopyAs destino
        End If
        Set wb = Workbooks.Open(Filename:=destino, UpdateLinks:=0)
    Else
        If Not wbAberto Is Nothing Then
            If wbAberto.ReadOnly Or Not wbAberto.Saved Then ImportarNomesUmBC = "O BC ESTÁ ABERTO (somente leitura ou com alterações): feche e rode de novo": Exit Function
            wbAberto.SaveCopyAs mPastaSaida & SemExtensao(nomeArq) & "_BACKUP_" & mCarimbo & Extensao(nomeArq)
            Set wb = wbAberto: usarAberto = True
        Else
            FileCopy caminho, mPastaSaida & SemExtensao(nomeArq) & "_BACKUP_" & mCarimbo & Extensao(nomeArq)
            Set wb = Workbooks.Open(Filename:=caminho, UpdateLinks:=0)
        End If
    End If

    AbrirFontes wb, mFontes
    ok = AplicarNomes(wb, hOp, vOp, unidade, resumo)
    RecalcularBC wb
    resumo = resumo & " | " & ConferirDRE(wb, unidade, IIf(mModo = "CÓPIA", destino, caminho))
    If usarAberto Then
        wb.Save
    Else
        wb.Close SaveChanges:=True
    End If
    Set wb = Nothing
    ImportarNomesUmBC = IIf(ok, "OK", "VER LOG") & " | " & resumo & " | arquivo da operação: " & Mid$(arqOp, InStrRev(arqOp, "\") + 1) & _
                        IIf(mModo = "CÓPIA", " | salvo em " & destino, "")
    Exit Function
Erro:
    msgErro = Err.Description
    On Error Resume Next
    If Not wbOp Is Nothing Then wbOp.Close SaveChanges:=False
    If Not wb Is Nothing And Not usarAberto Then wb.Close SaveChanges:=False
    If mModo = "CÓPIA" And destino <> "" Then
        Kill destino
        If versao <> "" Then Name versao As destino         ' a cópia de trabalho anterior volta
    End If
    ImportarNomesUmBC = "ERRO: " & msgErro & IIf(usarAberto, " (feche o BC SEM salvar; o backup está na pasta de saída)", " (nada foi salvo neste BC)")
    AddLog unidade, "C_DIRETOS", "", Empty, 0, 0, 0, 0, "ERRO na volta da operação: " & msgErro
End Function

' _ATUALIZADO_ mais recente deste BC na pasta de saída ("" se não houver)
Private Function UltimoAtualizado(nomeArq As String) As String
    Dim f As String, dt As Date, dtMax As Date
    f = Dir$(mPastaSaida & SemExtensao(nomeArq) & "_ATUALIZADO_*" & Extensao(nomeArq))
    Do While f <> ""
        dt = FileDateTime(mPastaSaida & f)
        If UltimoAtualizado = "" Or dt > dtMax Then UltimoAtualizado = mPastaSaida & f: dtMax = dt
        f = Dir$()
    Loop
End Function

' troca, grupo a grupo (Documento + Conta + Competência), as linhas da C_Diretos pelas do arquivo da operação
Private Function AplicarNomes(wb As Workbook, hOp As Variant, vOp As Variant, unidade As String, ByRef resumo As String) As Boolean
    Dim lo As ListObject, ws As Worksheet, hdrR As Range, rng As Range, vB As Variant, nB As Long, ncol As Long
    Dim i As Long, j As Long, k As Long, r As Long, g As Long, nG As Long, nOp As Long
    Dim cD As Long, cC As Long, cM As Long, cV As Long, cN As Long, oD As Long, oC As Long, oM As Long, oV As Long, oN As Long
    Dim mapa() As Long, ehForm() As Boolean, fCol() As String, nf() As String
    Dim grp As New Collection, ch As String, gOpSum() As Double, gOpN() As Long, gBSum() As Double, gBN() As Long
    Dim gOpSig() As String, gBSig() As String, gTroca() As Boolean, gTemB() As Boolean
    Dim apagar() As Boolean, nApagar As Long, saida() As Variant, nOut As Long, col() As Variant
    Dim nTroca As Long, nIgual As Long, nDifTot As Long, nSemBC As Long, nNomes As Long, nRateio As Long
    Dim tinhaTotais As Boolean, curN As Long, falta As Long, ehTxt As Boolean, x As Variant

    AplicarNomes = True
    Set lo = AcharTabela(wb, "C_Diretos")
    If lo Is Nothing Then resumo = "BC sem tabela C_Diretos": AplicarNomes = False: Exit Function
    Set ws = lo.Parent
    ncol = lo.ListColumns.Count
    cD = IdxCol(lo, "Documento"): cC = IdxCol(lo, "Código Conta"): cM = IdxCol(lo, "Competência"): cV = IdxCol(lo, "Valor")
    cN = IdxCol(lo, "NOME"): If cN = 0 Then cN = IdxCol(lo, "NOME CLIENTE")
    oD = IdxHdr(hOp, "Documento"): oC = IdxHdr(hOp, "Código Conta"): oM = IdxHdr(hOp, "Competência"): oV = IdxHdr(hOp, "Valor")
    oN = IdxHdr(hOp, "NOME"): If oN = 0 Then oN = IdxHdr(hOp, "NOME CLIENTE")
    If cD * cC * cM * cV * cN = 0 Or oD * oC * oM * oV * oN = 0 Then
        resumo = "colunas Documento / Código Conta / Competência / Valor / NOME não encontradas no BC ou no arquivo da operação"
        AddLog unidade, "C_DIRETOS", "", Empty, 0, 0, 0, 0, "Volta da operação: " & resumo
        AplicarNomes = False: Exit Function
    End If
    If lo.DataBodyRange Is Nothing Then resumo = "C_Diretos vazia": AplicarNomes = False: Exit Function
    nB = lo.ListRows.Count: vB = lo.DataBodyRange.Value
    nOp = UBound(vOp, 1)
    ReDim mapa(1 To ncol): ReDim ehForm(1 To ncol): ReDim fCol(1 To ncol): ReDim nf(1 To ncol)
    For j = 1 To ncol
        mapa(j) = IdxHdr(hOp, lo.ListColumns(j).Name)
        With lo.ListColumns(j).DataBodyRange.Cells(1, 1)
            ehForm(j) = .HasFormula
            If ehForm(j) Then fCol(j) = .FormulaR1C1
            nf(j) = .NumberFormat
        End With
    Next j

    ' grupos do arquivo da operação (linhas sem documento, como totais, ficam de fora)
    ReDim gOpSum(1 To nOp): ReDim gOpN(1 To nOp): ReDim gOpSig(1 To nOp)
    ReDim gBSum(1 To nOp): ReDim gBN(1 To nOp): ReDim gBSig(1 To nOp): ReDim gTroca(1 To nOp): ReDim gTemB(1 To nOp)
    Dim gOp() As Long: ReDim gOp(1 To nOp)
    Dim gKey() As String: ReDim gKey(1 To nOp)
    For i = 1 To nOp
        If Trim$(Txt(vOp(i, oD))) <> "" And PrimeiroDia(vOp(i, oM)) > 0 Then
            ch = Trim$(Txt(vOp(i, oD))) & "|" & Trim$(Txt(vOp(i, oC))) & "|" & PrimeiroDia(vOp(i, oM))
            g = IdGrupo(grp, ch, nG): gOp(i) = g: gKey(g) = ch
            gOpSum(g) = gOpSum(g) + NumOuZero(vOp(i, oV)): gOpN(g) = gOpN(g) + 1
            gOpSig(g) = gOpSig(g) & ";" & Format$(NumOuZero(vOp(i, oV)), "0.00") & "=" & Norm(Txt(vOp(i, oN)))
        End If
    Next i
    ' as mesmas chaves no BC
    Dim gB() As Long: ReDim gB(1 To nB)
    For i = 1 To nB
        ch = Trim$(Txt(vB(i, cD))) & "|" & Trim$(Txt(vB(i, cC))) & "|" & PrimeiroDia(vB(i, cM))
        If Existe(grp, ch) Then
            g = grp(ch): gB(i) = g: gTemB(g) = True
            gBSum(g) = gBSum(g) + NumOuZero(vB(i, cV)): gBN(g) = gBN(g) + 1
            x = vB(i, cN): If IsError(x) Then x = ""
            gBSig(g) = gBSig(g) & ";" & Format$(NumOuZero(vB(i, cV)), "0.00") & "=" & Norm(Txt(x))
        End If
    Next i
    ' decide por grupo
    For g = 1 To nG
        If Not gTemB(g) Then
            nSemBC = nSemBC + 1
        ElseIf Abs(gOpSum(g) - gBSum(g)) > TOL Then
            nDifTot = nDifTot + 1
            AddLog unidade, "C_DIRETOS", ChaveParte(gKey(g), 2), CDate(CLng(ChaveParte(gKey(g), 3))), gBN(g), gBSum(g), gOpN(g), gOpSum(g), _
                   "Volta da operação: doc " & ChaveParte(gKey(g), 1) & " com total diferente do BC; NOME não aplicado"
        ElseIf OrdenarSig(gOpSig(g)) = OrdenarSig(gBSig(g)) Then
            nIgual = nIgual + 1
        Else
            gTroca(g) = True: nTroca = nTroca + 1
            If gOpN(g) <> gBN(g) Then nRateio = nRateio + 1
        End If
    Next g
    If nSemBC > 0 Then AddLog unidade, "C_DIRETOS", "", Empty, 0, 0, nSemBC, 0, "Volta da operação: " & nSemBC & " doc(s) do arquivo não estão na C_Diretos do BC (ignorados)"
    If nTroca = 0 Then
        resumo = "nada a trazer (" & nIgual & " doc(s) já iguais" & IIf(nDifTot > 0, ", " & nDifTot & " com total diferente", "") & ")"
        Exit Function
    End If

    ' monta as linhas novas e marca as antigas
    ReDim apagar(1 To nB)
    For i = 1 To nB
        If gB(i) > 0 Then
            If gTroca(gB(i)) Then apagar(i) = True: nApagar = nApagar + 1
        End If
    Next i
    ReDim saida(1 To nOp, 1 To ncol)
    For i = 1 To nOp
        If gOp(i) > 0 Then
            If gTroca(gOp(i)) Then
                nOut = nOut + 1
                For j = 1 To ncol
                    If mapa(j) > 0 And Not ehForm(j) Then
                        x = vOp(i, mapa(j)): If IsError(x) Then x = Empty
                        saida(nOut, j) = x
                    End If
                Next j
                If Trim$(Txt(vOp(i, oN))) <> "" Then nNomes = nNomes + 1
            End If
        End If
    Next i

    ' espaço abaixo da tabela
    Set hdrR = lo.HeaderRowRange
    falta = nOut - nApagar
    If falta > 0 Then
        Set rng = hdrR.Offset(nB + 1).Resize(falta)
        If Application.WorksheetFunction.CountA(rng) > 0 Then
            resumo = "ERRO: há conteúdo logo abaixo da C_Diretos; nada mudou"
            AplicarNomes = False: Exit Function
        End If
    End If
    tinhaTotais = lo.ShowTotals
    If tinhaTotais Then lo.ShowTotals = False
    LimparFiltros ws
    ' apaga em blocos, de baixo para cima
    i = nB
    Do While i >= 1
        If apagar(i) Then
            j = i
            Do While j > 1
                If Not apagar(j - 1) Then Exit Do
                j = j - 1
            Loop
            If i - j + 1 >= lo.ListRows.Count Then
                For k = i To j Step -1
                    lo.ListRows(k).Delete
                Next k
            Else
                lo.DataBodyRange.Rows(j).Resize(i - j + 1).Delete xlShiftUp
            End If
            i = j - 1
        Else
            i = i - 1
        End If
    Loop
    ' inclui no fim
    If lo.DataBodyRange Is Nothing Then
        curN = 0
    Else
        curN = lo.ListRows.Count
    End If
    lo.Resize hdrR.Resize(curN + nOut + 1)
    ReDim col(1 To nOut, 1 To 1)
    For j = 1 To ncol
        Set rng = lo.ListColumns(j).DataBodyRange.Rows(curN + 1).Resize(nOut)
        If ehForm(j) Then
            rng.FormulaR1C1 = fCol(j)
        Else
            ehTxt = False
            For r = 1 To nOut
                col(r, 1) = saida(r, j)
                If VarType(col(r, 1)) = vbString Then
                    If Len(col(r, 1)) > 0 And IsNumeric(col(r, 1)) Then ehTxt = True
                End If
            Next r
            If ehTxt Then
                rng.NumberFormat = "@"
            ElseIf nf(j) <> "" Then
                rng.NumberFormat = nf(j)
            End If
            EscreverColuna rng, col
        End If
    Next j
    If tinhaTotais Then lo.ShowTotals = True
    resumo = nTroca & " doc(s) atualizados (" & nOut & " linhas, " & nNomes & " com NOME" & IIf(nRateio > 0, ", " & nRateio & " rateados pela operação", "") & "); " & _
             nIgual & " já iguais" & IIf(nDifTot > 0, "; " & nDifTot & " com total diferente (ver LOG)", "") & IIf(nSemBC > 0, "; " & nSemBC & " fora do BC", "")
    AddLog unidade, "C_DIRETOS", "", Empty, nApagar, 0, nOut, 0, "Volta da operação: " & resumo
End Function

' posição de um nome de coluna numa linha de cabeçalho (1 x n), comparando sem acento/maiúscula
Private Function IdxHdr(h As Variant, nome As String) As Long
    Dim j As Long
    For j = LBound(h, 2) To UBound(h, 2)
        If Norm(Txt(h(1, j))) = Norm(nome) Then IdxHdr = j: Exit Function
    Next j
End Function

' parte n (1 doc, 2 conta, 3 competência) da chave "doc|conta|competência"
Private Function ChaveParte(chave As String, n As Long) As String
    Dim a() As String
    a = Split(chave, "|")
    If UBound(a) >= n - 1 Then ChaveParte = a(n - 1)
End Function

' ";1.00=ana;2.00=beto" em ordem, para comparar grupos sem depender da ordem das linhas
Private Function OrdenarSig(s As String) As String
    Dim a() As String, i As Long, j As Long, t As String
    If s = "" Then Exit Function
    a = Split(Mid$(s, 2), ";")
    For i = 1 To UBound(a)
        t = a(i): j = i - 1
        Do While j >= 0
            If a(j) <= t Then Exit Do
            a(j + 1) = a(j): j = j - 1
        Loop
        a(j + 1) = t
    Next i
    OrdenarSig = Join(a, ";")
End Function

' marca as fórmulas do BC como pendentes e calcula: só o BC e o que depende dele
Private Sub RecalcularBC(wb As Workbook)
    Dim ws As Worksheet
    On Error Resume Next
    For Each ws In wb.Worksheets
        ws.UsedRange.Dirty
    Next ws
    On Error GoTo 0
    Application.Calculate
End Sub

' acrescenta "etapa X" (segundos) em tempos e reinicia o cronômetro
Private Sub Marcar(ByRef tempos As String, etapa As String, ByRef t As Single)
    tempos = tempos & IIf(tempos = "", "", " | ") & etapa & " " & Format$(Timer - t, "0")
    t = Timer
End Sub

Private Function CompararErros(antes As Collection, depois As Collection) As String
    Dim it As Variant, s As String, a As Long, d As Long, ant As Variant
    For Each it In depois
        d = it(1)
        a = 0
        If Existe(antes, CStr(it(0))) Then
            ant = Pegar(antes, CStr(it(0)))
            a = ant(1)
        End If
        If d > a Then s = s & IIf(s = "", "", ", ") & it(0) & " +" & (d - a)
    Next it
    CompararErros = s
End Function

Private Function IdGrupo(col As Collection, chave As String, ByRef nG As Long) As Long
    If Existe(col, chave) Then
        IdGrupo = col(chave)
    Else
        nG = nG + 1: col.Add nG, chave: IdGrupo = nG
    End If
End Function

Private Function ChaveGrupo(v As Variant, i As Long, idx() As Long, conta As String) As String
    ChaveGrupo = ChaveDoc(v, i, idx, conta) & "|" & ChaveComp(v(i, idx(P_COMP)))
End Function

'------------------------------------------------------------------------------------------
' log por conta x competência
Private Sub Somar(tot As Collection, chaves As Collection, ByVal chave As String, ByVal valor As Double)
    Dim a As Variant
    If Not Existe(chaves, chave) Then chaves.Add chave, chave
    If Existe(tot, chave) Then
        a = tot(chave): tot.Remove chave
    Else
        a = Array(0#, 0#)
    End If
    a(0) = a(0) + 1: a(1) = a(1) + valor
    tot.Add a, chave
End Sub

Private Sub LogTotais(unidade As String, rotulo As String, chaves As Collection, totAnt As Collection, totDep As Collection)
    Dim ch As Variant, a As Variant, d As Variant, p As Long, comp As Variant
    For Each ch In chaves
        a = Array(0#, 0#): d = Array(0#, 0#)
        If Existe(totAnt, CStr(ch)) Then a = totAnt(CStr(ch))
        If Existe(totDep, CStr(ch)) Then d = totDep(CStr(ch))
        p = InStr(ch, "|")
        comp = Mid$(ch, p + 1)
        If IsNumeric(comp) Then comp = CDate(CLng(comp))
        AddLog unidade, rotulo, Left$(ch, p - 1), comp, a(0), a(1), d(0), d(1), IIf(Abs(d(1) - a(1)) < 0.005, "", "mudou")
    Next ch
End Sub

Private Sub AddLog(ByVal unidade As String, ByVal aba As String, ByVal conta As String, ByVal comp As Variant, _
                   ByVal linA As Double, ByVal valA As Double, ByVal linD As Double, ByVal valD As Double, ByVal obs As String)
    mNLog = mNLog + 1
    ReDim Preserve mLog(1 To 11, 1 To mNLog)
    mLog(1, mNLog) = mAgora: mLog(2, mNLog) = unidade: mLog(3, mNLog) = aba: mLog(4, mNLog) = conta
    mLog(5, mNLog) = comp: mLog(6, mNLog) = linA: mLog(7, mNLog) = valA: mLog(8, mNLog) = linD
    mLog(9, mNLog) = valD: mLog(10, mNLog) = valD - valA: mLog(11, mNLog) = obs
End Sub

Private Sub GravarLog()
    Dim lo As ListObject, ws As Worksheet, i As Long, j As Long, n0 As Long, arr() As Variant
    If mNLog = 0 Then Exit Sub
    Set lo = AcharTabela(ThisWorkbook, "T_LOG")
    If lo Is Nothing Then Exit Sub
    Set ws = lo.Parent
    LimparFiltroTab lo
    ' substitui o log anterior
    If Not lo.DataBodyRange Is Nothing Then n0 = lo.ListRows.Count
    lo.Resize lo.HeaderRowRange.Resize(mNLog + 1)
    If n0 > mNLog Then lo.HeaderRowRange.Offset(mNLog + 1).Resize(n0 - mNLog).Clear
    ReDim arr(1 To mNLog, 1 To 11)
    For i = 1 To mNLog
        For j = 1 To 11: arr(i, j) = mLog(j, i): Next j
    Next i
    lo.DataBodyRange.Columns(4).NumberFormat = "@"
    lo.DataBodyRange.Value = arr
    FormatarLog lo
End Sub

'------------------------------------------------------------------------------------------
' chaves e leitura de linhas
Private Function ContaDaLinha(v As Variant, i As Long, idx() As Long) As String
    Dim s As String
    s = Trim$(Txt(v(i, idx(P_CONTA))))
    If Len(s) = 8 And IsNumeric(s) Then ContaDaLinha = s: Exit Function
    ' linha colada fora de ordem: usa a estrutura da conta gerencial (4.1.1.02.1.06 -> 41102106)
    s = Replace(Trim$(Txt(v(i, idx(P_ESTR)))), ".", "")
    If Len(s) = 8 And IsNumeric(s) Then ContaDaLinha = s: Exit Function
    ContaDaLinha = Trim$(Txt(v(i, idx(P_CONTA))))
End Function

Private Function ChaveComp(c As Variant) As String
    If IsDate(c) Then
        ChaveComp = CStr(CLng(DateSerial(Year(CDate(c)), Month(CDate(c)), 1)))
    ElseIf IsError(c) Then
        ChaveComp = "#ERRO"
    ElseIf IsNumeric(c) And CStr(c) <> "" Then
        ChaveComp = CStr(CLng(c))
    Else
        ChaveComp = Trim$(CStr(c))
    End If
End Function

Private Function ChaveDoc(v As Variant, i As Long, idx() As Long, conta As String) As String
    ChaveDoc = UCase$(Application.WorksheetFunction.Trim(Txt(v(i, idx(P_DOC))))) & "|" & conta
End Function

Private Function ChaveCompleta(v As Variant, i As Long, idx() As Long, conta As String) As String
    ChaveCompleta = ChaveDoc(v, i, idx, conta) & "|" & Format$(Round(NumOuZero(v(i, idx(P_VALOR))), 2), "0.00") & "|" & ChaveComp(v(i, idx(P_COMP)))
End Function

Private Function LinhaVazia(v As Variant, i As Long, idx() As Long) As Boolean
    Dim k As Long
    For k = 1 To 15
        If Trim$(Txt(v(i, idx(k)))) <> "" Then Exit Function
    Next k
    LinhaVazia = True
End Function

Private Function Txt(x As Variant) As String
    If IsError(x) Then Txt = "#ERRO" Else Txt = CStr(x)
End Function

Private Function NumOuZero(x As Variant) As Double
    If IsError(x) Then Exit Function
    If IsNumeric(x) And CStr(x) <> "" Then NumOuZero = CDbl(x)
End Function

'------------------------------------------------------------------------------------------
' escrita segura (texto que começa com = ou - não vira fórmula)
Private Sub EscreverColuna(rng As Range, saida() As Variant)
    Dim i As Long
    On Error GoTo UmaAUma
    rng.Value = saida
    Exit Sub
UmaAUma:
    Resume Continua
Continua:
    On Error GoTo 0
    For i = 1 To rng.Rows.Count
        PorValor rng.Cells(i, 1), saida(i, 1)
    Next i
End Sub

Private Sub PorValor(c As Range, v As Variant)
    On Error Resume Next
    c.Value = v
    If Err.Number <> 0 Then Err.Clear: c.Value = "'" & CStr(v)
    On Error GoTo 0
End Sub

'------------------------------------------------------------------------------------------
' Collection como dicionário
Private Function Existe(col As Collection, chave As String) As Boolean
    Dim x As Variant
    On Error Resume Next
    x = col(chave)
    If Err.Number = 0 Then
        Existe = True
    Else
        Err.Clear
        Set x = col(chave)     ' objetos
        Existe = (Err.Number = 0)
    End If
    On Error GoTo 0
End Function

Private Function Pegar(col As Collection, chave As String) As Variant
    Pegar = col(chave)
End Function

Private Sub GuardarSeNovo(col As Collection, chave As String, v As Variant)
    On Error Resume Next
    col.Add v, chave
    On Error GoTo 0
End Sub

'------------------------------------------------------------------------------------------
' utilidades
' nome pode ser uma lista "T_ROL|_RAZAO|_ROL": vale o primeiro que existir
Private Function AcharTabela(wb As Workbook, nome As String) As ListObject
    Dim ws As Worksheet, lo As ListObject, nomes() As String, k As Long
    nomes = Split(nome, "|")
    For k = LBound(nomes) To UBound(nomes)
        For Each ws In wb.Worksheets
            For Each lo In ws.ListObjects
                If LCase$(lo.Name) = LCase$(nomes(k)) Then
                    Set AcharTabela = lo
                    Exit Function
                End If
            Next lo
        Next ws
    Next k
End Function

' conta está na lista "|41102106|3*|"? (item terminado em * = todas as contas que começam assim)
Private Function ContaNaLista(conta As String, contas As String) As Boolean
    Dim p() As String, i As Long, pre As String
    If conta = "" Then Exit Function
    If InStr(contas, "|" & conta & "|") > 0 Then
        ContaNaLista = True
        Exit Function
    End If
    If InStr(contas, "*") = 0 Then Exit Function
    p = Split(contas, "|")
    For i = LBound(p) To UBound(p)
        If Len(p(i)) > 1 And Right$(p(i), 1) = "*" Then
            pre = Left$(p(i), Len(p(i)) - 1)
            If Left$(conta, Len(pre)) = pre Then
                ContaNaLista = True
                Exit Function
            End If
        End If
    Next i
End Function

' tabela de consulta desta Base: pelo nome da tabela (C_DIRETOS, C_DIRETOS_1...), pela consulta
' que a carrega ("Consulta - C_DIRETOS" / "Query - C_DIRETOS") ou pela aba de mesmo nome
Private Function AcharTabelaBase(nome As String) As ListObject
    Dim ws As Worksheet, lo As ListObject, cx As String
    Set AcharTabelaBase = AcharTabela(ThisWorkbook, nome)
    If Not AcharTabelaBase Is Nothing Then Exit Function
    For Each ws In ThisWorkbook.Worksheets
        For Each lo In ws.ListObjects
            cx = ""
            On Error Resume Next
            cx = lo.QueryTable.WorkbookConnection.Name
            On Error GoTo 0
            If LCase$(lo.Name) Like LCase$(nome) & "_#*" Or LCase$(cx) Like "* - " & LCase$(nome) Then
                Set AcharTabelaBase = lo: Exit Function
            End If
        Next lo
    Next ws
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nome)
    On Error GoTo 0
    If Not ws Is Nothing Then
        If ws.ListObjects.Count = 1 Then Set AcharTabelaBase = ws.ListObjects(1)
    End If
End Function

Private Function IdxCol(lo As ListObject, nome As String) As Long
    Dim i As Long, alvo As String
    alvo = Norm(nome)
    For i = 1 To lo.ListColumns.Count
        If Norm(lo.ListColumns(i).Name) = alvo Then IdxCol = i: Exit Function
    Next i
End Function

' minúsculas, sem acento, espaços simples; "Cód Conta" = "Código Conta"
Private Function Norm(ByVal s As String) As String
    Const COM As String = "áàâãäéèêëíìîïóòôõöúùûüç"
    Const SEM As String = "aaaaaeeeeiiiiooooouuuuc"
    Dim i As Long
    s = LCase$(s)
    For i = 1 To Len(COM)
        s = Replace(s, Mid$(COM, i, 1), Mid$(SEM, i, 1))
    Next i
    s = Application.WorksheetFunction.Trim(s)
    If Left$(s, 4) = "cod " Then s = "codigo " & Mid$(s, 5)
    Norm = s
End Function

Private Sub DefinirParam(nome As String, valor As String)
    Dim lo As ListObject, i As Long, cP As Long, cV As Long
    Set lo = AcharTabela(ThisWorkbook, "T_PARAM")
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub
    cP = IdxCol(lo, "Parâmetro"): cV = IdxCol(lo, "Valor")
    For i = 1 To lo.ListRows.Count
        If Norm(CStr(lo.DataBodyRange.Cells(i, cP).Value)) = Norm(nome) Then
            If CStr(lo.DataBodyRange.Cells(i, cV).Value) <> valor Then
                lo.DataBodyRange.Cells(i, cV).NumberFormat = "@"     ' 2026.10 não vira o número 2026,1
                lo.DataBodyRange.Cells(i, cV).Value = valor
            End If
            Exit Sub
        End If
    Next i
    ' não existe: cria a linha no fim da tabela
    With lo.ListRows.Add
        .Range.Cells(1, cP).Value = nome
        .Range.Cells(1, cV).NumberFormat = "@"
        .Range.Cells(1, cV).Value = valor
    End With
End Sub

' mês do BC e 1º mês liberado, para as consultas (PECLD lê só esses meses da pasta de rede)
Private Sub PublicarMeses()
    DefinirParam "Mês do BC (automático)", mMes
    DefinirParam "Atualizar a partir de (automático)", mIniTxt
    GarantirParametros
End Sub

' cria na T_PARAM as linhas de escolha que ainda não existem (nunca muda o valor de uma linha que já existe)
Private Sub GarantirParametros()
    GarantirTabelasMO                                        ' aba MO_SALARIOS com a T_SALARIO_CARGO (v19)
    CriarParamSeFaltar "Atualizar a partir de (AAAA.MM)", "", "1º mês que a macro pode mudar no BC; vazio = só o mês do BC (os anteriores ficam como estão)"
    CriarParamSeFaltar "Contas liberadas sem histórico", "", "UNIDADE|conta; ... entram no BC mesmo sem histórico na aba (ex.: CD SALVADOR|41102111). *|conta = todas as unidades"
    CriarParamSeFaltar "Abas que a macro atualiza", "TODAS", "TODAS ou só algumas, separadas por ; (OUTRAS RECEITAS; C_DIRETOS; ROL; PECLD; PRINCIPAL; OCUPAÇÃO; % MO UNIDADE). As outras abas do BC ficam como estão"
    CriarParamSeFaltar "BC de partida (modo CÓPIA)", "ORIGINAL", "ORIGINAL = parte do BC da pasta do mês. ÚLTIMA CÓPIA = parte da cópia de trabalho <BC>_ATUALIZADO da pasta de saída, com o que já foi preenchido nela"
    CriarParamSeFaltar "PECLD: só Exercício do ano do BC", "NÃO", "NÃO = traz também documentos de anos anteriores ainda provisionados (como o contábil). SIM = só documentos do ano"
    CriarParamSeFaltar "Preencher clientes na Principal", "SIM", "SIM = inclui na Principal os meses que faltam, com os clientes do último mês"
    CriarParamSeFaltar "Preencher meses anteriores que faltam no BC", "NÃO", "NÃO = meses antes de 'Atualizar a partir de' nunca mudam (conta/mês que o Plano tem e o BC não tem só vai para o LOG). SIM = preenche, exceto em mês com linhas sem Código Conta"
    CriarParamSeFaltar "Principal: incluir clientes novos com receita", "SIM", "SIM = cliente com receita bruta (ROL) num mês que pode mudar e sem linha na Principal ganha uma linha (cópia de outro cliente do mês). Receita sem cliente vai para o LOG"
    CriarParamSeFaltar "Pasta da ocupação (Power BI)", "", "exports do Power BI (1 por unidade e mês); aceita {AAAA.MM}; vazio = não preenche a OCUPAÇÃO"
    CriarParamSeFaltar "Exportar C_DIRETOS para operação", "NÃO", "SIM = gera um arquivo da C_Diretos por BC para a operação identificar os clientes"
    CriarParamSeFaltar "Exportar a partir de (AAAA.MM)", "", "1º mês do arquivo da operação; vazio = só o mês do BC"
    CriarParamSeFaltar "Pasta de exportação (operação)", "", "vazio = pasta de saída\Para_operacao; aceita {AAAA.MM}"
    CriarParamSeFaltar "Pasta de retorno da operação", "", "arquivos devolvidos pela operação (ImportarNomesOperacao); vazio = a mesma da exportação"
    CriarParamSeFaltar "C_DIRETOS para operação: só o que falta identificar", "SIM", "SIM = só linhas sem cliente em categorias que a Principal soma por cliente (+ as outras linhas do mesmo documento). NÃO = todas as linhas do período"
    CriarParamSeFaltar "Pasta do quadro MO", "", "arquivos de pessoas por cargo e cliente (consulta QUADRO_MO: Unidade | Competência | Cliente | Cargo | Quantidade); vazio = não mexe no % MO UNIDADE"
    CriarParamSeFaltar "% MO: criar a aba nos BCs sem T_MOP", "NÃO", "SIM = cria a aba % MO UNIDADE (tabela T_MOP) nos BCs com quadro que ainda não têm"
    CriarParamSeFaltar "% MO: Principal usa o T_MOP a partir de (AAAA.MM)", "", "vazio = não mexe na fórmula PESSOAS. Com um mês: nos BCs com quadro, PESSOAS lê o T_MOP desse mês em diante (meses anteriores ficam com a fórmula antiga)"
    CriarParamSeFaltar "Conferência DRE × A01: tolerância (R$)", "1", "diferença por linha da DRE e mês acima deste valor aparece nas abas CONFERENCIA e CONFERENCIA_DETALHE"
    CriarParamSeFaltar "Versões guardadas (modo CÓPIA)", "3", "quantas versões anteriores da cópia de trabalho de cada BC ficam em <pasta de saída>\_versoes (as mais antigas são apagadas)"
End Sub

Private Sub CriarParamSeFaltar(nome As String, valor As String, descricao As String)
    Dim lo As ListObject, i As Long, cP As Long, cV As Long, cD As Long, cA As Long, cE As Long
    Set lo = AcharTabela(ThisWorkbook, "T_PARAM")
    If lo Is Nothing Then Exit Sub
    cP = IdxCol(lo, "Parâmetro"): cV = IdxCol(lo, "Valor")
    If cP = 0 Or cV = 0 Then Exit Sub
    cA = IdxCol(lo, "Assunto"): cE = IdxCol(lo, "Exemplos")
    For i = 1 To lo.ListColumns.Count                  ' 1ª coluna que não é nenhuma dessas = descrição
        If i <> cP And i <> cV And i <> cA And i <> cE Then cD = i: Exit For
    Next i
    If Not lo.DataBodyRange Is Nothing Then
        For i = 1 To lo.ListRows.Count
            If Norm(CStr(lo.DataBodyRange.Cells(i, cP).Value)) = Norm(nome) Then
                If cD > 0 Then                         ' descrição vazia: preenche (o valor nunca muda)
                    If Trim$(Txt(lo.DataBodyRange.Cells(i, cD).Value)) = "" Then lo.DataBodyRange.Cells(i, cD).Value = descricao
                End If
                Exit Sub
            End If
        Next i
    End If
    With lo.ListRows.Add
        .Range.Cells(1, cP).Value = nome
        .Range.Cells(1, cV).NumberFormat = "@"
        .Range.Cells(1, cV).Value = valor
        If cD > 0 Then .Range.Cells(1, cD).Value = descricao
        If cA > 0 Then .Range.Cells(1, cA).Value = AssuntoParam(nome)
        If cE > 0 Then
            .Range.Cells(1, cE).Value = ExemploParam(nome)
            PorDica .Range.Cells(1, cV), nome, ExemploParam(nome), OpcoesParam(nome)
        End If
    End With
End Sub

' caminho relativo (sem C:\ nem \\servidor) = relativo à pasta deste arquivo; aceita ..\
Private Function Absoluto(ByVal p As String) As String
    Dim pastaRaiz As String
    p = Trim$(p)
    If p = "" Then Exit Function
    If Mid$(p, 2, 1) = ":" Or Left$(p, 2) = "\\" Then Absoluto = p: Exit Function
    pastaRaiz = mPastaBase
    If Left$(p, 2) = ".\" Then p = Mid$(p, 3)
    Do While Left$(p, 3) = "..\"
        pastaRaiz = Left$(pastaRaiz, InStrRev(pastaRaiz, "\") - 1): p = Mid$(p, 4)
    Loop
    Absoluto = pastaRaiz & "\" & p
End Function

Private Function PastaDaBase() As String
    Dim p As String
    p = ThisWorkbook.Path
    If LCase$(Left$(p, 4)) = "http" Then p = UrlParaLocal(p)
    If Right$(p, 1) = "\" Then p = Left$(p, Len(p) - 1)
    PastaDaBase = p
End Function

' https://empresa.sharepoint.com/sites/X/Biblioteca/02_Business Control -> pasta sincronizada no PC.
' Procura em %USERPROFILE%\<pasta>\ e %USERPROFILE%\<pasta>\<pasta> a maior "cauda" do endereço que existir.
Private Function UrlParaLocal(ByVal url As String) As String
    Dim s As String, partes() As String, i As Long, k As Long, cauda As String, raiz As String, f As String
    Dim n1() As String, c1 As Long, cands() As String, nC As Long
    s = Replace(DecodificarUrl(url), "/", "\")
    i = InStr(s, ":\\")
    If i > 0 Then s = Mid$(s, i + 3)
    partes = Split(s, "\")
    raiz = Environ$("USERPROFILE")
    ReDim n1(1 To 200): ReDim cands(1 To 2000)
    f = Dir$(raiz & "\*", vbDirectory)
    Do While f <> "" And c1 < 200
        If f <> "." And f <> ".." And LCase$(f) <> "appdata" Then
            If EhPasta(raiz & "\" & f) Then c1 = c1 + 1: n1(c1) = raiz & "\" & f
        End If
        f = Dir$()
    Loop
    For i = 1 To c1
        If nC < 2000 Then nC = nC + 1: cands(nC) = n1(i)
        f = Dir$(n1(i) & "\*", vbDirectory)
        Do While f <> "" And nC < 2000
            If f <> "." And f <> ".." Then
                If EhPasta(n1(i) & "\" & f) Then nC = nC + 1: cands(nC) = n1(i) & "\" & f
            End If
            f = Dir$()
        Loop
    Next i
    For k = 1 To UBound(partes)
        cauda = ""
        For i = k To UBound(partes)
            If partes(i) <> "" Then cauda = cauda & "\" & partes(i)
        Next i
        If cauda <> "" Then
            For i = 1 To nC
                ' só aceita a pasta se o próprio arquivo da Base estiver nela (evita casar com outra pasta de mesmo nome)
                If EhPasta(cands(i) & cauda) Then
                    If Dir$(cands(i) & cauda & "\" & ThisWorkbook.Name) <> "" Then UrlParaLocal = cands(i) & cauda: Exit Function
                End If
            Next i
        End If
    Next k
End Function

Private Function EhPasta(p As String) As Boolean
    On Error Resume Next
    EhPasta = ((GetAttr(p) And vbDirectory) = vbDirectory)
    On Error GoTo 0
End Function

Private Function DecodificarUrl(ByVal s As String) As String
    Dim i As Long, r As String, b As Long, b2 As Long, b3 As Long
    i = 1
    Do While i <= Len(s)
        If Mid$(s, i, 1) = "%" And Mid$(s, i + 1, 2) Like "[0-9A-Fa-f][0-9A-Fa-f]" Then
            b = CLng("&H" & Mid$(s, i + 1, 2))
            If b < &H80 Then
                r = r & Chr$(b): i = i + 3
            ElseIf b >= &HC0 And b < &HE0 And Mid$(s, i + 3, 1) = "%" And Mid$(s, i + 4, 2) Like "[0-9A-Fa-f][0-9A-Fa-f]" Then
                b2 = CLng("&H" & Mid$(s, i + 4, 2))
                r = r & ChrW$(((b And &H1F) * 64) Or (b2 And &H3F)): i = i + 6
            ElseIf b >= &HE0 And Mid$(s, i + 3, 1) = "%" And Mid$(s, i + 6, 1) = "%" And Mid$(s, i + 4, 2) Like "[0-9A-Fa-f][0-9A-Fa-f]" And Mid$(s, i + 7, 2) Like "[0-9A-Fa-f][0-9A-Fa-f]" Then
                b2 = CLng("&H" & Mid$(s, i + 4, 2)): b3 = CLng("&H" & Mid$(s, i + 7, 2))
                r = r & ChrW$(((b And &HF) * 4096) Or ((b2 And &H3F) * 64) Or (b3 And &H3F)): i = i + 9
            Else
                r = r & "%": i = i + 1
            End If
        Else
            r = r & Mid$(s, i, 1): i = i + 1
        End If
    Loop
    DecodificarUrl = r
End Function

' PARAMETROS > "Contas liberadas sem histórico": UNIDADE|conta separados por ; (ex.: CD SALVADOR|41102111; CD CURITIBA|41102111)
' a conta entra no BC da unidade mesmo que nunca tenha aparecido na tabela dele
Private Function LerLiberadas() As String
    Dim itens() As String, i As Long, p As Long, u As String, c As String, s As String
    s = Replace(Replace(ParamValor("Contas liberadas sem histórico"), vbLf, ";"), vbCr, ";")
    If Trim$(s) = "" Then Exit Function
    itens = Split(s, ";")
    LerLiberadas = ";"
    For i = LBound(itens) To UBound(itens)
        p = InStr(itens(i), "|")
        If p > 0 Then
            u = Norm(Left$(itens(i), p - 1)): c = Trim$(Mid$(itens(i), p + 1))
            If u <> "" And c <> "" Then LerLiberadas = LerLiberadas & u & "|" & c & ";"
        End If
    Next i
End Function

' PARAMETROS > "Abas que a macro atualiza": TODAS (ou vazio) ou lista separada por ; ou ,
Private Function LerAbas() As String
    Dim s As String, itens() As String, i As Long, a As String
    s = Replace(Replace(ParamValor("Abas que a macro atualiza"), ",", ";"), vbLf, ";")
    If Trim$(s) = "" Or Norm(s) = "todas" Then Exit Function
    itens = Split(s, ";")
    For i = LBound(itens) To UBound(itens)
        a = Norm(itens(i))
        If a <> "" Then LerAbas = LerAbas & IIf(LerAbas = "", ";", "") & a & ";"
    Next i
End Function

Private Function AbasTxt() As String
    If mAbas = "" Then AbasTxt = "TODAS" Else AbasTxt = UCase$(Replace(Mid$(mAbas, 2, Len(mAbas) - 2), ";", ", "))
End Function

Private Function AbaLigada(nome As String) As Boolean
    AbaLigada = (mAbas = "") Or InStr(mAbas, ";" & Norm(nome) & ";") > 0
End Function

' cópia "<BC>_ATUALIZADO_*" mais recente (data de gravação) na pasta de saída; "" se não houver
Private Function UltimaCopia(nomeArq As String) As String
    Dim f As String, melhor As String, dMelhor As Date, d As Date
    f = Dir$(mPastaSaida & SemExtensao(nomeArq) & "_ATUALIZADO_*" & Extensao(nomeArq))
    Do While f <> ""
        If Left$(f, 2) <> "~$" Then
            d = FileDateTime(mPastaSaida & f)
            If melhor = "" Or d > dMelhor Then melhor = f: dMelhor = d
        End If
        f = Dir$()
    Loop
    If melhor <> "" Then UltimaCopia = mPastaSaida & melhor
End Function

Private Function ContaLiberada(unidade As String, conta As String) As Boolean
    If mLiberadas = "" Then Exit Function
    ContaLiberada = InStr(mLiberadas, ";" & Norm(unidade) & "|" & conta & ";") > 0 _
                 Or InStr(mLiberadas, ";*|" & conta & ";") > 0         ' *|conta = todas as unidades
End Function

Private Function ParamValor(nome As String) As String
    Dim lo As ListObject, i As Long, cP As Long, cV As Long
    Set lo = AcharTabela(ThisWorkbook, "T_PARAM")
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function
    cP = IdxCol(lo, "Parâmetro"): cV = IdxCol(lo, "Valor")
    For i = 1 To lo.ListRows.Count
        If Norm(CStr(lo.DataBodyRange.Cells(i, cP).Value)) = Norm(nome) Then ParamValor = CStr(lo.DataBodyRange.Cells(i, cV).Value): Exit Function
    Next i
End Function

Private Function ContasDoDestino(destino As String) As String
    Dim lo As ListObject, i As Long, cC As Long, cD As Long, s As String
    Set lo = AcharTabela(ThisWorkbook, "T_CONTAS")
    s = "|"
    If Not lo Is Nothing Then
        If Not lo.DataBodyRange Is Nothing Then
            cC = IdxCol(lo, "Código Conta"): cD = IdxCol(lo, "Destino")
            For i = 1 To lo.ListRows.Count
                If Norm(CStr(lo.DataBodyRange.Cells(i, cD).Value)) = Norm(destino) Then s = s & Trim$(CStr(lo.DataBodyRange.Cells(i, cC).Value)) & "|"
            Next i
        End If
    End If
    ContasDoDestino = s
End Function

Private Function ContarLinhas(nomeTab As String) As Long
    Dim lo As ListObject
    Set lo = AcharTabelaBase(nomeTab)
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function
    ContarLinhas = Application.WorksheetFunction.CountA(lo.ListColumns(1).DataBodyRange)
End Function

' pasta dos BCs: modelo da aba PARAMETROS com o mês informado ou o mais recente que existir
Private Function ResolverPastaBCs() As String
    Dim modelo As String, mes As String
    modelo = Absoluto(ParamValor("Pasta dos BCs"))
    If modelo = "" Then Exit Function
    mes = NormMes(ParamValor("Mês dos BCs (AAAA.MM)"))
    mMesAuto = (mes = "")
    If mMesAuto And InStr(modelo, "{") > 0 Then mes = MesMaisRecente(modelo)
    mMes = mes
    ResolverPastaBCs = TrocarMarcadores(modelo)
    If Right$(ResolverPastaBCs, 1) <> "\" Then ResolverPastaBCs = ResolverPastaBCs & "\"
End Function

' "2026.10" / "2026-10" / 2026,1 (número) -> "2026.10"; vazio ou AUTOMÁTICO -> ""
Private Function NormMes(ByVal s As String) As String
    s = Trim$(Replace(Replace(s, ",", "."), "-", "."))
    If s = "" Or UCase$(Left$(s, 4)) = "AUTO" Then Exit Function
    If Len(s) = 6 And InStr(s, ".") = 5 Then s = s & "0"     ' 2026.10 digitado como número vira 2026,1
    If Len(s) = 6 And InStr(s, ".") = 0 Then s = Left$(s, 4) & "." & Right$(s, 2)
    NormMes = s
End Function

Private Function TrocarMarcadores(ByVal s As String) As String
    If mMes <> "" Then
        s = Replace(s, "{AAAA.MM}", mMes, , , vbTextCompare)
        s = Replace(s, "{AAAA}", Left$(mMes, 4), , , vbTextCompare)
        s = Replace(s, "{AAMM}", Mid$(mMes, 3, 2) & Right$(mMes, 2), , , vbTextCompare)
    End If
    TrocarMarcadores = s
End Function

' arquivo do BC: só o nome (fica na pasta do mês) ou caminho completo; aceita os marcadores
Private Function MontarCaminho(ByVal s As String) As String
    s = TrocarMarcadores(Trim$(s))
    If s = "" Then Exit Function
    If InStr(s, "\") = 0 And mPastaBCs <> "" Then s = mPastaBCs & s
    MontarCaminho = s
End Function

' procura o mês mais recente (AAAA.MM) cuja pasta resolvida existe
Private Function MesMaisRecente(modelo As String) As String
    Dim pastaRaiz As String, f As String, anos() As String, nA As Long, meses() As String, nM As Long
    Dim i As Long, j As Long, t As String, pasta As String, guardaMes As String
    pastaRaiz = Left$(modelo, InStr(modelo, "{") - 1)
    If Right$(pastaRaiz, 1) <> "\" Then pastaRaiz = Left$(pastaRaiz, InStrRev(pastaRaiz, "\"))
    ReDim anos(1 To 50): ReDim meses(1 To 1000)
    f = Dir$(pastaRaiz & "*", vbDirectory)
    Do While f <> ""
        If f Like "####" And nA < 50 Then nA = nA + 1: anos(nA) = f
        f = Dir$()
    Loop
    For i = 1 To nA
        f = Dir$(pastaRaiz & anos(i) & "\" & anos(i) & ".*", vbDirectory)
        Do While f <> ""
            If f Like "####.##" And nM < 1000 Then nM = nM + 1: meses(nM) = f
            f = Dir$()
        Loop
    Next i
    ' ordena decrescente e devolve o primeiro cuja pasta existe
    For i = 1 To nM - 1
        For j = i + 1 To nM
            If meses(j) > meses(i) Then t = meses(i): meses(i) = meses(j): meses(j) = t
        Next j
    Next i
    guardaMes = mMes
    For i = 1 To nM
        mMes = meses(i)
        pasta = TrocarMarcadores(modelo)
        If Dir$(pasta, vbDirectory) <> "" Then MesMaisRecente = meses(i): Exit For
    Next i
    mMes = guardaMes
End Function

' aceita caminho com * (ex.: C:\BC\CD ITAJAÍ 1 *.xlsx): usa o arquivo mais recente que combinar
Private Function ResolverArquivo(caminho As String) As String
    Dim pasta As String, f As String, melhor As String, dtMelhor As Date
    If InStr(caminho, "*") = 0 Then ResolverArquivo = caminho: Exit Function
    pasta = Left$(caminho, InStrRev(caminho, "\"))
    f = Dir$(caminho)
    Do While f <> ""
        If Left$(f, 2) <> "~$" And InStr(UCase$(f), "_ATUALIZADO") = 0 And InStr(UCase$(f), "_BACKUP_") = 0 Then
            If melhor = "" Or FileDateTime(pasta & f) > dtMelhor Then melhor = pasta & f: dtMelhor = FileDateTime(pasta & f)
        End If
        f = Dir$()
    Loop
    ResolverArquivo = melhor
End Function

Private Function ArquivoAberto(caminho As String) As Workbook
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If LCase$(wb.Name) = LCase$(Mid$(caminho, InStrRev(caminho, "\") + 1)) Then
            Set ArquivoAberto = wb
            Exit Function
        End If
    Next wb
End Function

Private Function CriarPasta(ByVal p As String) As Boolean
    Dim partes() As String, i As Long, atual As String, ini As Long
    On Error Resume Next
    If Right$(p, 1) = "\" Then p = Left$(p, Len(p) - 1)
    If Dir$(p, vbDirectory) <> "" Then CriarPasta = True: Exit Function
    partes = Split(p, "\")
    If Left$(p, 2) = "\\" Then
        atual = "\\" & partes(2) & "\" & partes(3): ini = 4
    Else
        atual = partes(0): ini = 1
    End If
    For i = ini To UBound(partes)
        atual = atual & "\" & partes(i)
        If Dir$(atual, vbDirectory) = "" Then MkDir atual
    Next i
    CriarPasta = (Dir$(p, vbDirectory) <> "")
End Function

Private Function SemExtensao(nome As String) As String
    If InStrRev(nome, ".") > 0 Then SemExtensao = Left$(nome, InStrRev(nome, ".") - 1) Else SemExtensao = nome
End Function

Private Function Extensao(nome As String) As String
    If InStrRev(nome, ".") > 0 Then Extensao = Mid$(nome, InStrRev(nome, ".")) Else Extensao = ""
End Function

' "2026.11" -> 1º dia do mês (Long); "" -> 0
Private Function MesParaData(t As String) As Long
    If Len(t) = 7 Then
        If IsNumeric(Left$(t, 4)) And IsNumeric(Right$(t, 2)) Then MesParaData = CLng(DateSerial(CInt(Left$(t, 4)), CInt(Right$(t, 2)), 1))
    End If
End Function
