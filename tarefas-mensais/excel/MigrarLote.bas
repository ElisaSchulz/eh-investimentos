Attribute VB_Name = "MigrarLote"
'==============================================================================
' MigrarLote: passa varias planilhas de clientes para o modelo 2027 lendo a
' nova base (Proposta), de uma vez, e cortando o historico no fechamento.
'
' Precisa dos modulos ConverterModelo2027, NovaBaseClientes e ConferenciaExtrato no mesmo arquivo
' de macros (Gerador Relatorio EH.xlsm).
'
' Deixe abertos (com "Nao atualizar"):
'   - Modelo2027.xlsx
'   - EH Base Unica.xlsx (a base atual, da pasta Clientes)
'   - a Proposta (nova base, com a aba Series)
' As planilhas dos clientes ficam FECHADAS: a macro abre uma por vez.
'
' Para cada planilha escolhida:
'   1. Le o saldo TOTAL da COTA na data do corte (ex.: 30/11/2026).
'   2. Modelo antigo: salva uma copia <cliente>_2027.xlsx e converte essa
'      copia (o arquivo original nao muda). Ja no modelo 2027: guarda antes
'      uma copia "<nome> - antes do lote <data>".
'   3. Corta o historico: tudo ate o corte vira valor (COTA, COTA USD e as
'      linhas da Performance ate o corte). Se escolhido, apaga as colunas
'      diarias antigas e deixa so o corte e os 12 fins de mes anteriores
'      (a Base Relatorio usa fim do ano anterior, 6 e 12 meses).
'   4. Formulas de depois do corte passam a ler a Proposta
'      (MigrarClienteNovaBase sem perguntas).
'   4b. Ordena os fundos de cada secao de fundos da COTA pela ordem das classes
'      (COTA!B3:B12: RF, POS, INF, PRE, MM, RV, FII, ME...). OrdenarAtivosCOTA
'      faz o mesmo na planilha ativa, para quem ja foi migrado.
'   4c. Aba Extrato: IR/IOF e Transf. externas (H5:I10) passam a vir da
'      Movimentacoes da nova base (AplicarImpostosExtrato, modulo ConferenciaExtrato).
'   5. Confere o saldo do corte (tolerancia R$ 1) e procura #REF!; salva e fecha.
' No fim salva um log "Log migracao lote ...xlsx" na pasta da primeira planilha.
'
' Fonte so com ASCII de proposito; acentos via ChrW.
'==============================================================================
Option Explicit

Private Const TOLERANCIA As Double = 1
Private Const MESES_GUARDADOS As Long = 12

Private Enum ColLog
    lgCliente = 1
    lgOrigem
    lgNovo
    lgStatus
    lgSaldoAntes
    lgSaldoDepois
    lgDif
    lgCong
    lgTroca
    lgColApagadas
    lgRef
    lgMin
    lgObs
End Enum

Private Function sBaseRel() As String: sBaseRel = "Base Relat" & ChrW(243) & "rio": End Function
Private Function sExportacao() As String: sExportacao = "Exporta" & ChrW(231) & ChrW(227) & "o": End Function

Public Sub MigrarLote()
    Dim tpl As Workbook, prop As Workbook, velha As Workbook, w As Workbook
    Dim arqs As Variant, corte As Variant, resp As VbMsgBoxResult, apagar As Boolean
    Dim wbLog As Workbook, lg As Worksheet, k As Long, n As Long, nOk As Long, nVer As Long
    Dim cab As Variant, pastaLog As String, nomeLog As String

    For Each w In Workbooks
        If TemAba(w, sBaseRel()) And TemAba(w, sExportacao()) And TemAba(w, "COTA") Then
            If InStr(1, w.Name, "Modelo", vbTextCompare) > 0 Then Set tpl = w
        End If
        If TemTabela(w, "tbl_Movimentacoes") And TemTabela(w, "tbl_Cotacoes") Then Set prop = w
        If TemAba(w, "Mapa") And TemAba(w, "Fluxos") And Not TemTabela(w, "tbl_Cotacoes") Then Set velha = w
    Next w
    If tpl Is Nothing Or prop Is Nothing Or velha Is Nothing Then
        MsgBox "Antes de rodar, deixe abertos:" & vbLf & _
               IIf(tpl Is Nothing, "  - FALTA ", "  - ok ") & "Modelo2027.xlsx" & vbLf & _
               IIf(velha Is Nothing, "  - FALTA ", "  - ok ") & "EH Base Unica.xlsx (base atual)" & vbLf & _
               IIf(prop Is Nothing, "  - FALTA ", "  - ok ") & "Proposta (nova base)" & vbLf & vbLf & _
               "As planilhas dos clientes ficam fechadas.", vbExclamation, "Migrar lote"
        Exit Sub
    End If

    arqs = Application.GetOpenFilename("Planilhas Excel (*.xlsx;*.xlsm),*.xlsx;*.xlsm", , _
                                       "Escolha as planilhas dos clientes deste lote", , True)
    If Not IsArray(arqs) Then Exit Sub
    n = UBound(arqs) - LBound(arqs) + 1

    corte = InputBox("Data do corte (saldo de fechamento que fica na planilha):", "Migrar lote", "30/11/2026")
    If Not IsDate(corte) Then Exit Sub
    corte = CDate(corte)

    resp = MsgBox("Apagar as colunas diarias antigas da COTA?" & vbLf & vbLf & _
                  "Sim: ficam so " & Format(corte, "dd/mm/yyyy") & " e os " & MESES_GUARDADOS & " fins de mes anteriores (planilha mais leve)." & vbLf & _
                  "Nao: as colunas antigas ficam, so que em valores.", vbYesNoCancel + vbQuestion, "Migrar lote")
    If resp = vbCancel Then Exit Sub
    apagar = (resp = vbYes)

    If MsgBox(n & " planilha(s)." & vbLf & "Corte: " & Format(corte, "dd/mm/yyyy") & vbLf & _
              "Modelo: " & tpl.Name & vbLf & "Base atual: " & velha.Name & vbLf & "Nova base: " & prop.Name & vbLf & vbLf & _
              "Desligue o Salvamento Automatico do OneDrive se puder. Continuar?", vbOKCancel + vbQuestion, "Migrar lote") <> vbOK Then Exit Sub

    Set wbLog = Workbooks.Add(xlWBATWorksheet)
    Set lg = wbLog.Worksheets(1)
    lg.Name = "Log"
    cab = Array("Cliente", "Arquivo de origem", "Arquivo final", "Status", "Saldo antes", "Saldo depois", "Diferen" & ChrW(231) & "a", _
                "F" & ChrW(243) & "rmulas congeladas", "F" & ChrW(243) & "rmulas trocadas", "Colunas apagadas", "#REF!", "Minutos", "Observa" & ChrW(231) & ChrW(227) & "o")
    lg.Range("A1").Resize(1, UBound(cab) + 1).Value = cab
    lg.Rows(1).Font.Bold = True

    Application.AskToUpdateLinks = False
    For k = LBound(arqs) To UBound(arqs)
        Application.StatusBar = "Migrar lote: " & (k - LBound(arqs) + 1) & " de " & n & " - " & NomeArq(CStr(arqs(k)))
        ProcessarCliente CStr(arqs(k)), tpl, CDate(corte), apagar, lg, k - LBound(arqs) + 2
        If lg.Cells(k - LBound(arqs) + 2, lgStatus).Value = "OK" Then nOk = nOk + 1 Else nVer = nVer + 1
        DoEvents
    Next k
    Application.AskToUpdateLinks = True
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.Calculation = xlCalculationAutomatic

    lg.Range("E:G").NumberFormat = "#,##0.00"
    lg.Range("L:L").NumberFormat = "0.0"
    lg.Columns("A:M").AutoFit
    lg.Columns("B:C").ColumnWidth = 45
    lg.Columns("M").ColumnWidth = 80

    pastaLog = CStr(arqs(LBound(arqs)))
    pastaLog = Left(pastaLog, InStrRev(pastaLog, Application.PathSeparator))
    nomeLog = pastaLog & "Log migracao lote " & Format(Now, "yyyy-mm-dd hh""h""nn") & ".xlsx"
    On Error Resume Next
    wbLog.SaveAs Filename:=nomeLog, FileFormat:=xlOpenXMLWorkbook
    If Err.Number <> 0 Then nomeLog = "(log nao salvo: salve voce mesma)"
    On Error GoTo 0

    MsgBox "Lote terminado." & vbLf & vbLf & "OK: " & nOk & vbLf & "Para olhar: " & nVer & vbLf & vbLf & _
           "Log: " & nomeLog, vbInformation, "Migrar lote"
End Sub

Private Sub ProcessarCliente(arq As String, tpl As Workbook, corte As Date, apagar As Boolean, lg As Worksheet, r As Long)
    Dim wb As Workbook, nome As String, base As String, ext As String, cliente As String, novo As String
    Dim saldoAntes As Variant, saldoDepois As Variant, etapa As String, obs As String, sep As String, pasta As String
    Dim nCong As Long, nTroca As Long, nResto As Long, resto As String, linkVelho As String, erro As String
    Dim nCol As Long, nOrd As Long, nRef As Long, t0 As Single, resumo As String, i As Long, nomeBase As String

    t0 = Timer
    nome = NomeArq(arq)
    sep = Application.PathSeparator
    lg.Cells(r, lgOrigem).Value = arq
    ' pasta local do arquivo escolhido: wb.Path de arquivo do OneDrive vem como https://..., onde Dir e SaveAs falham
    pasta = Left(arq, InStrRev(arq, sep))
    base = nome: ext = ""
    If InStrRev(base, ".") > 0 Then ext = Mid(base, InStrRev(base, ".")): base = Left(base, InStrRev(base, ".") - 1)
    base = TirarSufixo(TirarSufixo(base, "_Nova"), "_2027")
    lg.Cells(r, lgCliente).Value = base

    If WbAberto(nome) Then Marcar lg, r, "PULADO", "A planilha ja estava aberta: feche e rode de novo.", t0: Exit Sub

    On Error GoTo Falha
    etapa = "abrir"
    Application.DisplayAlerts = False
    Set wb = Workbooks.Open(Filename:=arq, UpdateLinks:=0)
    On Error Resume Next
    wb.AutoSaveOn = False
    On Error GoTo Falha
    If Not TemAba(wb, "COTA") Then Marcar lg, r, "PULADO", "Sem aba COTA.", t0: wb.Close SaveChanges:=False: Exit Sub

    saldoAntes = SaldoTotal(wb.Worksheets("COTA"), corte)
    lg.Cells(r, lgSaldoAntes).Value = saldoAntes

    If Not TemAba(wb, sBaseRel()) Then
        ' ---- modelo antigo: converter ----
        If TemAba(wb, "COTA USD") Then
            Marcar lg, r, "PULADO", "Tem COTA USD (offshore): a conversao automatica ainda nao cobre. Fazer a mao.", t0
            wb.Close SaveChanges:=False: Exit Sub
        End If
        If Trim(CStr(wb.Worksheets("COTA").Range("B3").Value)) <> "RF" Or Trim(CStr(wb.Worksheets("COTA").Range("E39").Value)) <> "TOTAL" Then
            Marcar lg, r, "PULADO", "COTA fora do layout antigo esperado (RF em B3, TOTAL em E39).", t0
            wb.Close SaveChanges:=False: Exit Sub
        End If
        nomeBase = NomeBaseNoVinculo(wb)
        If nomeBase <> "" And Not WbAberto(nomeBase) Then
            Marcar lg, r, "PULADO", "O vinculo aponta para " & nomeBase & ", que nao esta aberta.", t0
            wb.Close SaveChanges:=False: Exit Sub
        End If
        novo = pasta & base & "_2027.xlsx"
        If ArquivoExiste(novo) Then
            Marcar lg, r, "PULADO", "Ja existe " & base & "_2027.xlsx. Para refazer, apague ou renomeie esse arquivo.", t0
            wb.Close SaveChanges:=False: Exit Sub
        End If
        For i = Len(base) To 2 Step -1
            If Mid(base, i, 1) Like "[a-z]" Then Exit For
        Next i
        cliente = Left(base, i)
        etapa = "converter para o modelo 2027"
        ConverterCliente wb, tpl, cliente, corte, novo, resumo
        obs = "Convertida (nome no relatorio: " & cliente & ")."
    Else
        etapa = "guardar copia de seguranca"
        wb.SaveCopyAs pasta & base & " - antes do lote " & Format(Date, "yyyy-mm-dd") & ext
        obs = "Ja estava no modelo 2027; copia de seguranca salva."
    End If
    lg.Cells(r, lgNovo).Value = wb.FullName

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    etapa = "cortar o historico"
    CortarHistorico wb, corte, apagar, nCol
    lg.Cells(r, lgColApagadas).Value = nCol

    etapa = "ordenar os ativos por classe"
    nOrd = OrdenarCOTA(wb.Worksheets("COTA"))
    If nOrd > 0 Then obs = obs & " " & nOrd & " ativo(s) mudaram de lugar (ordem por classe)."

    etapa = "tirar blocos vazios"
    Dim nVaz As Long
    nVaz = LimparBlocosVazios(wb.Worksheets("COTA"))
    If nVaz > 0 Then obs = obs & " " & nVaz & " bloco(s) vazio(s) (sem codigo, com #N/D) apagado(s) da COTA."

    etapa = "ligar na nova base"
    If PrepararMigracao(wb, linkVelho, erro) Then
        If Not ExecutarMigracao(wb, linkVelho, nCong, nTroca, nResto, resto) Then
            lg.Cells(r, lgCong).Value = nCong: lg.Cells(r, lgTroca).Value = nTroca
            Marcar lg, r, "NAO MIGRADA", nResto & " formula(s) ainda leem a base atual de um jeito que a macro nao converte: " & _
                   Replace(resto, vbCrLf, " | ") & " A planilha ficou como estava depois da conversao.", t0
            wb.Close SaveChanges:=False: Exit Sub
        End If
    ElseIf LeProposta(wb) Then
        obs = obs & " Ja lia a nova base."
    Else
        Marcar lg, r, "NAO MIGRADA", erro & " A planilha ficou como estava depois da conversao.", t0
        wb.Close SaveChanges:=False: Exit Sub
    End If
    lg.Cells(r, lgCong).Value = nCong: lg.Cells(r, lgTroca).Value = nTroca

    etapa = "IR/IOF e transferencias na aba Extrato"
    Dim cliMov As String, erroExt As String
    cliMov = AplicarImpostosExtratoAuto(wb, erroExt)
    If cliMov <> "" Then
        obs = obs & " Extrato: IR/IOF e Transf. externas automaticos (cliente " & cliMov & " na Movimentacoes)."
    Else
        obs = obs & " Extrato: nao pus IR/IOF automatico (" & erroExt & "); rode PreencherImpostosExtrato."
    End If

    etapa = "conferir"
    Application.Calculation = xlCalculationAutomatic
    Application.Calculate
    saldoDepois = SaldoTotal(wb.Worksheets("COTA"), corte)
    lg.Cells(r, lgSaldoDepois).Value = saldoDepois
    If IsNumeric(saldoAntes) And IsNumeric(saldoDepois) Then lg.Cells(r, lgDif).Value = saldoDepois - saldoAntes
    nRef = ContarRef(wb)
    lg.Cells(r, lgRef).Value = nRef

    etapa = "salvar"
    wb.Save
    wb.Close SaveChanges:=False
    Set wb = Nothing

    If Not IsNumeric(saldoAntes) Or Not IsNumeric(saldoDepois) Then
        Marcar lg, r, "VERIFICAR", obs & " Nao achei o saldo TOTAL na data do corte.", t0
    ElseIf Abs(saldoDepois - saldoAntes) > TOLERANCIA Then
        Marcar lg, r, "VERIFICAR", obs & " O saldo do corte mudou.", t0
    ElseIf nRef > 0 Then
        Marcar lg, r, "VERIFICAR", obs & " Ha formulas com #REF! (provavelmente liam uma coluna apagada).", t0
    Else
        Marcar lg, r, "OK", obs, t0
    End If
    Exit Sub

Falha:
    erro = "Erro " & Err.Number & " ao " & etapa & ": " & Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    Application.StatusBar = False
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Marcar lg, r, "ERRO", erro & IIf(etapa = "converter para o modelo 2027", "", " Se a conversao ja tinha sido salva, o _2027 ficou so convertido."), t0
End Sub

' ---------- ordem dos ativos na COTA ----------
' Roda na planilha de cliente ATIVA (modelo 2027). Nao salva.
Public Sub OrdenarAtivosCOTA()
    Dim wb As Workbook, n As Long, calcAntes As XlCalculation
    Set wb = ActiveWorkbook
    If Not TemAba(wb, "COTA") Then MsgBox "Deixe a planilha do cliente ativa (ela precisa ter a aba COTA).", vbExclamation: Exit Sub
    calcAntes = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    On Error GoTo Falha
    n = OrdenarCOTA(wb.Worksheets("COTA"))
    Application.Calculation = calcAntes
    Application.Calculate
    Application.ScreenUpdating = True
    MsgBox n & " ativo(s) mudaram de lugar." & vbLf & "Confira o TOTAL da COTA e salve.", vbInformation, "Ordenar ativos"
    Exit Sub
Falha:
    Application.CutCopyMode = False
    Application.Calculation = calcAntes
    Application.ScreenUpdating = True
    MsgBox "Erro ao ordenar: " & Err.Description & vbLf & "Feche sem salvar.", vbCritical, "Ordenar ativos"
End Sub

' Planilha ja migrada: apaga da COTA os blocos vazios (sem codigo, Classe com #N/D e tudo zerado) que
' viravam #N/D na Base Relatorio e no Fechamento, e limpa #N/D que sobrou em Ref plan Cotas / Ref plan fluxo.
Public Sub LimparBlocosVaziosCOTA()
    Dim wb As Workbook, n As Long
    Set wb = ActiveWorkbook
    If Not TemAba(wb, "COTA") Then MsgBox "Deixe a planilha do cliente ativa (ela precisa ter a aba COTA).", vbExclamation: Exit Sub
    Application.ScreenUpdating = False
    On Error GoTo Falha
    n = LimparBlocosVazios(wb.Worksheets("COTA"))
    Application.Calculate
    Application.ScreenUpdating = True
    MsgBox n & " bloco(s) vazio(s) apagado(s)." & vbLf & "Confira o TOTAL da COTA e salve.", vbInformation, "Blocos vazios"
    Exit Sub
Falha:
    Application.ScreenUpdating = True
    MsgBox "Erro: " & Err.Description & vbLf & "Feche sem salvar.", vbCritical, "Blocos vazios"
End Sub

Public Function LimparBlocosVazios(ws As Worksheet) As Long
    Dim r As Long, lastRow As Long, lastCol As Long, k As Long, c As Long, v As Variant, vazio As Boolean, n As Long, lab As String
    lastRow = ws.Cells(ws.Rows.Count, 4).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For r = lastRow To 47 Step -1
        lab = ws.Cells(r, 4).Text
        If lab = "Ref plan Cotas" Or lab = "Ref plan fluxo" Then
            If IsError(ws.Cells(r, 5).Value) Then ws.Cells(r, 5).ClearContents
        ElseIf lab = "Classe" And ws.Cells(r + 2, 4).Text = "C" & ChrW(243) & "digo" Then
            If Trim(ws.Cells(r + 2, 5).Text) = "" And IsError(ws.Cells(r, 5).Value) Then
                vazio = True
                For k = 0 To 8
                    For c = 7 To lastCol
                        v = ws.Cells(r + k, c).Value
                        If IsError(v) Then
                        ElseIf IsNumeric(v) And Not IsEmpty(v) And VarType(v) <> vbString Then
                            If Abs(v) > 0.005 Then vazio = False: Exit For
                        End If
                    Next c
                    If Not vazio Then Exit For
                Next k
                If vazio Then
                    ws.Rows(r & ":" & r + 8).Delete: n = n + 1
                    ' contador da coluna A (=A(r-1)+1) da linha que subiu apontava para a linha apagada
                    If ws.Cells(r, 1).HasFormula Then ws.Cells(r, 1).Formula = "=A" & (r - 1) & "+1"
                End If
            End If
        End If
    Next r
    LimparBlocosVazios = n
End Function

' Dentro de cada secao de fundos (FUNDOS, FUNDOS INCENTIVADOS...), ordena os blocos de ativo (9 linhas, comecando
' na linha com "Classe" na coluna D) pela ordem das classes em B3:B12. Mantem a ordem atual
' entre ativos da mesma classe. Recorta e insere linhas inteiras, entao o Excel ajusta as
' referencias. Devolve quantos blocos mudaram de lugar.
Public Function OrdenarCOTA(ws As Worksheet) As Long
    Const TAM As Long = 9, LIN0 As Long = 51
    Dim ordem As Object, i As Long, j As Long, k As String, ult As Long, r As Long
    Dim ini() As Long, nb As Long, movidos As Long
    Set ordem = CreateObject("Scripting.Dictionary")
    For i = 3 To 12
        k = UCase(Trim(CStr(ws.Cells(i, 2).Value)))
        If k <> "" And Not ordem.Exists(k) Then ordem(k) = i
    Next i
    ult = Application.WorksheetFunction.Max(ws.Cells(ws.Rows.Count, 4).End(xlUp).Row, ws.Cells(ws.Rows.Count, 5).End(xlUp).Row)
    ReDim ini(1 To 1)
    For r = LIN0 To ult
        If Trim(CStr(ws.Cells(r, 4).Value)) = "Classe" Then
            If BlocoOk(ws, r, TAM) Then
                nb = nb + 1: ReDim Preserve ini(1 To nb): ini(nb) = r
            End If
        End If
    Next r
    ' trechos de blocos colados (uma secao); cabecalho de secao interrompe
    i = 1
    Do While i <= nb
        j = i
        Do While j < nb
            If ini(j + 1) <> ini(j) + TAM Then Exit Do
            j = j + 1
        Loop
        ' so secoes de fundos (FUNDOS, FUNDOS PREVIDENCIA, FUNDOS INCENTIVADOS...); papeis ficam como estao
        If j > i And InStr(1, CStr(ws.Cells(ini(i) - 1, 5).Value), "FUNDO", vbTextCompare) > 0 Then
            movidos = movidos + OrdenarTrecho(ws, ini(i), j - i + 1, TAM, ordem)
        End If
        i = j + 1
    Loop
    If movidos > 0 Then
        ' coluna A: contador =A(linha de cima)+1
        For r = LIN0 + 1 To ult + TAM
            If ws.Cells(r, 1).HasFormula Then
                If ws.Cells(r, 1).Formula Like "=A#*+1" Then ws.Cells(r, 1).Formula = "=A" & (r - 1) & "+1"
            End If
        Next r
    End If
    OrdenarCOTA = movidos
End Function

Private Function BlocoOk(ws As Worksheet, r As Long, TAM As Long) As Boolean
    Dim d As String
    If Trim(CStr(ws.Cells(r + 1, 4).Value)) <> "Nome" Then Exit Function
    If Trim(CStr(ws.Cells(r + 3, 4).Value)) <> "Tx" Then Exit Function
    If Trim(CStr(ws.Cells(r + 7, 4).Value)) <> "" Or Trim(CStr(ws.Cells(r + 8, 4).Value)) <> "" Then Exit Function
    d = Trim(CStr(ws.Cells(r + TAM, 4).Value))
    BlocoOk = (d = "" Or d = "Classe")
End Function

Private Function OrdenarTrecho(ws As Worksheet, r0 As Long, nb As Long, TAM As Long, ordem As Object) As Long
    Dim rk() As Long, alvo() As Long, cur() As Long, b As Long, p As Long, q As Long, t As Long, k As String, n As Long
    ReDim rk(0 To nb - 1): ReDim alvo(0 To nb - 1): ReDim cur(0 To nb - 1)
    For b = 0 To nb - 1
        k = UCase(Trim(CStr(ws.Cells(r0 + b * TAM, 5).Value)))
        If ordem.Exists(k) Then rk(b) = ordem(k) Else rk(b) = 99
        alvo(b) = b: cur(b) = b
    Next b
    ' insercao estavel por classe
    For p = 1 To nb - 1
        t = alvo(p): q = p - 1
        Do While q >= 0
            If rk(alvo(q)) <= rk(t) Then Exit Do
            alvo(q + 1) = alvo(q): q = q - 1
        Loop
        alvo(q + 1) = t
    Next p
    For p = 0 To nb - 1
        q = p
        Do While cur(q) <> alvo(p): q = q + 1: Loop
        If q <> p Then
            ws.Rows(r0 + q * TAM).Resize(TAM).Cut
            ws.Rows(r0 + p * TAM).Insert Shift:=xlDown
            Application.CutCopyMode = False
            t = cur(q)
            For b = q To p + 1 Step -1: cur(b) = cur(b - 1): Next b
            cur(p) = t
            n = n + 1
        End If
    Next p
    OrdenarTrecho = n
End Function

' ---------- corte do historico ----------
Private Sub CortarHistorico(wb As Workbook, corte As Date, apagar As Boolean, nCol As Long)
    Dim nm As Variant, ws As Worksheet, colCorte As Long, lastCol As Long, ultLin As Long
    Dim c As Long, fim As Long, m As Long, cm As Long, manter As Object, r As Long, v As Variant

    nCol = 0
    For Each nm In Array("COTA", "COTA USD")
        If TemAba(wb, CStr(nm)) Then
            Set ws = wb.Worksheets(CStr(nm))
            colCorte = ColunaAte(ws, corte)
            If colCorte >= 8 Then
                ultLin = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
                Congelar ws.Range(ws.Cells(1, 8), ws.Cells(ultLin, colCorte))
                If apagar Then
                    Set manter = CreateObject("Scripting.Dictionary")
                    manter(colCorte) = True
                    For m = 1 To MESES_GUARDADOS
                        cm = ColunaAte(ws, DateSerial(Year(corte), Month(corte) - m + 1, 0))
                        If cm > 0 Then manter(cm) = True
                    Next m
                    c = colCorte - 1
                    Do While c >= 8
                        If Apagavel(ws, c, manter) Then
                            fim = c
                            Do While c - 1 >= 8
                                If Not Apagavel(ws, c - 1, manter) Then Exit Do
                                c = c - 1
                            Loop
                            ws.Range(ws.Cells(1, c), ws.Cells(1, fim)).EntireColumn.Delete
                            nCol = nCol + fim - c + 1
                        End If
                        c = c - 1
                    Loop
                End If
            End If
        End If
    Next nm

    ' Performance: linhas ate o corte viram valor (a acumulada continua da cota do corte)
    For Each nm In Array("Performance", "Performance USD")
        If TemAba(wb, CStr(nm)) Then
            Set ws = wb.Worksheets(CStr(nm))
            For r = 7 To 2006
                v = ws.Cells(r, 1).Value
                If IsDate(v) Then
                    If CDate(v) <= corte Then Congelar ws.Range(ws.Cells(r, 1), ws.Cells(r, 5))
                End If
            Next r
        End If
    Next nm
End Sub

Private Function Apagavel(ws As Worksheet, c As Long, manter As Object) As Boolean
    If manter.Exists(c) Then Exit Function
    Apagavel = IsDate(ws.Cells(1, c).Value)
End Function

' Ultima coluna (a partir da H) com data na linha 1 menor ou igual a d
Private Function ColunaAte(ws As Worksheet, d As Date) As Long
    Dim c As Long, lastCol As Long, v As Variant
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = 8 To lastCol
        v = ws.Cells(1, c).Value
        If IsDate(v) Then
            If CDate(v) <= d Then ColunaAte = c
        End If
    Next c
End Function

Private Sub Congelar(rng As Range)
    Dim fr As Range, ar As Range, cel As Range
    On Error Resume Next
    Set fr = rng.SpecialCells(xlCellTypeFormulas)
    On Error GoTo 0
    If fr Is Nothing Then Exit Sub
    For Each ar In fr.Areas
        On Error Resume Next
        ar.Value = ar.Value
        If Err.Number <> 0 Then
            Err.Clear
            For Each cel In ar.Cells
                If cel.HasArray Then cel.CurrentArray.Value = cel.CurrentArray.Value Else cel.Value = cel.Value
            Next cel
        End If
        On Error GoTo 0
    Next ar
End Sub

' ---------- conferencia ----------
' Saldo final da linha TOTAL da COTA na ultima coluna ate a data
Private Function SaldoTotal(ws As Worksheet, d As Date) As Variant
    Dim r As Long, c As Long
    SaldoTotal = Empty
    c = ColunaAte(ws, d)
    If c = 0 Then Exit Function
    For r = 30 To 80
        If Trim(CStr(ws.Cells(r, 5).Value)) = "TOTAL" Then
            If IsNumeric(ws.Cells(r + 2, c).Value) And Not IsError(ws.Cells(r + 2, c).Value) Then SaldoTotal = CDbl(ws.Cells(r + 2, c).Value)
            Exit Function
        End If
    Next r
End Function

Private Function ContarRef(wb As Workbook) As Long
    Dim ws As Worksheet, f As Range, primeiro As String
    For Each ws In wb.Worksheets
        Set f = ws.UsedRange.Find(What:="#REF!", LookIn:=xlFormulas, LookAt:=xlPart, MatchCase:=False)
        If Not f Is Nothing Then
            primeiro = f.Address
            Do
                ContarRef = ContarRef + 1
                Set f = ws.UsedRange.FindNext(f)
                If f Is Nothing Then Exit Do
                If f.Address = primeiro Or ContarRef >= 100000 Then Exit Do
            Loop
        End If
    Next ws
End Function

Private Sub Marcar(lg As Worksheet, r As Long, status As String, obs As String, t0 As Single)
    lg.Cells(r, lgStatus).Value = status
    lg.Cells(r, lgObs).Value = obs
    lg.Cells(r, lgMin).Value = (Timer - t0) / 60
    Select Case status
        Case "OK": lg.Cells(r, lgStatus).Interior.Color = RGB(198, 239, 206)
        Case "VERIFICAR", "PULADO": lg.Cells(r, lgStatus).Interior.Color = RGB(255, 235, 156)
        Case Else: lg.Cells(r, lgStatus).Interior.Color = RGB(255, 199, 206)
    End Select
End Sub

' ---------- auxiliares ----------
Private Function NomeBaseNoVinculo(wb As Workbook) As String
    Dim ls As Variant, i As Long
    ls = wb.LinkSources(xlExcelLinks)
    If IsEmpty(ls) Then Exit Function
    For i = LBound(ls) To UBound(ls)
        If InStr(1, NomeArq(CStr(ls(i))), "EH Base Unica", vbTextCompare) > 0 Then NomeBaseNoVinculo = Replace(NomeArq(CStr(ls(i))), "%20", " ")
    Next i
End Function

Private Function LeProposta(wb As Workbook) As Boolean
    Dim ls As Variant, i As Long, w As Workbook
    ls = wb.LinkSources(xlExcelLinks)
    If IsEmpty(ls) Then Exit Function
    For Each w In Workbooks
        If TemTabela(w, "tbl_Cotacoes") Then
            For i = LBound(ls) To UBound(ls)
                If InStr(1, ls(i), w.Name, vbTextCompare) > 0 Then LeProposta = True
            Next i
        End If
    Next w
End Function

Private Function TirarSufixo(s As String, suf As String) As String
    If LCase(Right(s, Len(suf))) = LCase(suf) Then TirarSufixo = Left(s, Len(s) - Len(suf)) Else TirarSufixo = s
End Function

Private Function ArquivoExiste(p As String) As Boolean
    On Error Resume Next
    ArquivoExiste = (Len(Dir(p)) > 0)
End Function

Private Function NomeArq(s As String) As String
    Dim i As Long
    i = InStrRev(s, "\")
    If InStrRev(s, "/") > i Then i = InStrRev(s, "/")
    NomeArq = Mid(s, i + 1)
End Function

Private Function WbAberto(nome As String) As Boolean
    Dim w As Workbook
    For Each w In Workbooks
        If LCase(w.Name) = LCase(nome) Then WbAberto = True: Exit Function
    Next w
End Function

Private Function TemAba(wb As Workbook, nome As String) As Boolean
    Dim ws As Object
    For Each ws In wb.Sheets
        If ws.Name = nome Then TemAba = True: Exit Function
    Next ws
End Function

Private Function TemTabela(wb As Workbook, nome As String) As Boolean
    Dim ws As Worksheet, lo As ListObject
    For Each ws In wb.Worksheets
        For Each lo In ws.ListObjects
            If lo.Name = nome Then TemTabela = True: Exit Function
        Next lo
    Next ws
End Function
