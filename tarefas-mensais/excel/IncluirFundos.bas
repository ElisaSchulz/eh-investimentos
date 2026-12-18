Attribute VB_Name = "IncluirFundos"
'==============================================================================
' IncluirFundosNovos: poe na COTA do cliente os fundos novos que aparecem na
' aba Movimentacoes da nova base (EH Base Unica 2027) e ainda nao estao na COTA.
'
' Rode com a planilha do CLIENTE ativa (modelo 2027, ja ligada na nova base) e
' a EH Base Unica 2027 aberta. Nao salva.
'
' Fase 1: so fundos (codigo no formato de CNPJ).
'   - Procura na Movimentacoes as linhas do cliente com codigo de CNPJ, a partir
'     da primeira data com formula na COTA, cujo par (corretora, codigo) nao
'     esta na COTA.
'   - Classe e nome: Tabela produtos da base (classe da COTA: RF, MM, RV...);
'     se nao achar, Cadastro (classe traduzida).
'   - Secao: FUNDOS da corretora; fundo de previdencia vai para FUNDOS
'     PREVIDENCIA. Fundo com amortizacao na aba Eventos fica de fora (a formula
'     e outra): incluir a mao.
'   - Mostra a lista e so insere se voce confirmar.
'   - Copia as 9 linhas do primeiro fundo da mesma secao (formulas iguais),
'     insere na posicao da classe (ordem de COTA!B3:B12), troca Classe, Nome e
'     Codigo, limpa Tx, Ref plan Cotas, Ref plan fluxo, Vencimento e os valores
'     do historico, e poe Rendimento = 1 na ultima coluna antes das formulas.
'
' Fonte so com ASCII de proposito; acentos via ChrW.
'==============================================================================
Option Explicit

Private Const ALTURA As Long = 9

Private Function sMov() As String: sMov = "Movimenta" & ChrW(231) & ChrW(245) & "es": End Function

Public Sub IncluirFundosNovos()
    Dim wb As Workbook, ws As Worksheet, base As Workbook, cli As String
    Set wb = ActiveWorkbook
    If Not TemAba(wb, "COTA") Then MsgBox "Deixe a planilha do cliente ativa (aba COTA).", vbExclamation: Exit Sub
    Set ws = wb.Worksheets("COTA")
    Set base = AcharBase()
    If base Is Nothing Then MsgBox "Abra a EH Base Unica 2027 (com as abas " & sMov() & " e Cadastro).", vbExclamation: Exit Sub
    cli = ClienteDaCOTA(ws)
    If cli = "" Then MsgBox "Nao achei o nome do cliente nas formulas da COTA (EHm_Cliente). A planilha ja foi migrada?", vbExclamation: Exit Sub

    Dim colF As Long, dataIni As Date
    colF = PrimeiraColunaFormula(ws)
    If colF = 0 Then MsgBox "Nao achei a primeira coluna com formula na linha 1 da COTA.", vbExclamation: Exit Sub
    dataIni = ws.Cells(1, colF).Value

    ' (corretora|codigo) que ja estao na COTA
    Dim naCota As Object, r As Long, lastRow As Long, banco As String
    Set naCota = CreateObject("Scripting.Dictionary")
    lastRow = ws.Cells(ws.Rows.Count, 4).End(xlUp).Row
    For r = 1 To lastRow
        If Trim(CStr(ws.Cells(r, 4).Value)) = "" And Not ws.Cells(r, 5).HasFormula Then
            If EhBanco(CStr(ws.Cells(r, 5).Value)) Then banco = UCase(Trim(CStr(ws.Cells(r, 5).Value)))
        ElseIf CStr(ws.Cells(r, 4).Value) = "C" & ChrW(243) & "digo" Then
            naCota(banco & "|" & Trim(CStr(ws.Cells(r, 5).Value))) = True
        End If
    Next r

    ' fundos novos na Movimentacoes
    Dim mv As Variant, i As Long, cod As String, k As String, novos As Object, bancoMov As String
    Set novos = CreateObject("Scripting.Dictionary")
    mv = base.Worksheets(sMov()).UsedRange.Value
    For i = 2 To UBound(mv, 1)
        If S(mv(i, 3)) = cli Then
            cod = Trim(S(mv(i, 6)))
            If cod Like "##.###.###/####-##" And IsDate(mv(i, 1)) Then
                If CDate(mv(i, 1)) >= dataIni Then
                    bancoMov = UCase(Trim(S(mv(i, 5))))
                    k = bancoMov & "|" & cod
                    If Not naCota.Exists(k) And Not novos.Exists(k) Then novos(k) = Format(CDate(mv(i, 1)), "dd/mm/yyyy")
                End If
            End If
        End If
    Next i
    If novos.Count = 0 Then MsgBox "Nenhum fundo novo para " & cli & " desde " & Format(dataIni, "dd/mm/yyyy") & ".", vbInformation: Exit Sub

    ' classe, nome, secao de cada um
    Dim tab As Object, cad As Object, evt As Object
    Set tab = LerTabelaProdutos(base)
    Set cad = LerCadastro(base)
    Set evt = LerEventos(base)
    Dim itens() As Variant, n As Long, kk As Variant, partes() As String, classe As String, nome As String
    Dim prev As Boolean, secao As String, motivo As String, txtOk As String, txtFora As String
    ReDim itens(1 To novos.Count, 1 To 5)
    For Each kk In novos.Keys
        partes = Split(kk, "|")
        bancoMov = partes(0): cod = partes(1)
        classe = "": nome = "": prev = False: motivo = ""
        If tab.Exists(cod) Then
            classe = tab(cod)(0): nome = tab(cod)(1): prev = (Left(UCase(tab(cod)(2)), 4) = "PREV")
        End If
        If cad.Exists(cod) Then
            If classe = "" Then classe = TraduzirClasse(CStr(cad(cod)(0)))
            If nome = "" Then nome = cad(cod)(1)
            If Left(UCase(CStr(cad(cod)(0))), 4) = "PREV" Or InStr(1, cad(cod)(2), "previd", vbTextCompare) > 0 Then prev = True
        End If
        If nome = "" Then nome = cod
        If prev Then secao = "FUNDOS PREVIDENCIA" Else secao = "FUNDOS"
        If classe = "" Or RankClasse(ws, classe) = 0 Then
            motivo = "sem classe no Cadastro/Tabela produtos"
        ElseIf evt.Exists(cod) Then
            motivo = "tem amortizacao na aba Eventos (formula diferente)"
        ElseIf LinhaSecao(ws, bancoMov, secao) = 0 Then
            motivo = "a COTA nao tem a secao " & secao & " na " & bancoMov
        ElseIf PrimeiroBloco(ws, LinhaSecao(ws, bancoMov, secao), colF) = 0 Then
            motivo = "a secao " & secao & " da " & bancoMov & " nao tem um fundo para copiar"
        End If
        If motivo = "" Then
            n = n + 1
            itens(n, 1) = bancoMov: itens(n, 2) = cod: itens(n, 3) = classe: itens(n, 4) = nome: itens(n, 5) = secao
            txtOk = txtOk & "  " & bancoMov & " / " & secao & ": " & classe & " - " & nome & " (" & cod & ", 1a mov. " & novos(kk) & ")" & vbLf
        Else
            txtFora = txtFora & "  " & bancoMov & ": " & nome & " (" & cod & "): " & motivo & vbLf
        End If
    Next kk

    Dim msg As String
    If n > 0 Then msg = "Vou incluir na COTA de " & cli & ":" & vbLf & txtOk
    If txtFora <> "" Then msg = msg & vbLf & "Ficam de fora (incluir a mao):" & vbLf & txtFora
    If n = 0 Then MsgBox msg, vbInformation, "Fundos novos": Exit Sub
    If MsgBox(msg & vbLf & "Incluir?", vbYesNo + vbQuestion, "Fundos novos") <> vbYes Then Exit Sub

    Application.ScreenUpdating = False
    On Error GoTo Falha
    For i = 1 To n
        InserirFundo ws, CStr(itens(i, 1)), CStr(itens(i, 5)), CStr(itens(i, 2)), CStr(itens(i, 3)), CStr(itens(i, 4)), colF
    Next i
    Application.ScreenUpdating = True
    Application.Calculate
    MsgBox n & " fundo(s) inclu" & ChrW(237) & "do(s) e marcados em amarelo na coluna E. Confira e salve.", vbInformation, "Fundos novos"
    Exit Sub
Falha:
    Application.ScreenUpdating = True
    MsgBox "Erro: " & Err.Description & vbLf & "Feche sem salvar.", vbCritical, "Fundos novos"
End Sub

Private Sub InserirFundo(ws As Worksheet, banco As String, secao As String, cod As String, classe As String, nome As String, colF As Long)
    Dim h As Long, fim As Long, tpl As Long, dest As Long, r As Long, rk As Long, c As Long
    h = LinhaSecao(ws, banco, secao)
    fim = FimSecao(ws, h)
    tpl = PrimeiroBloco(ws, h, colF)
    rk = RankClasse(ws, classe)
    dest = fim + 1
    For r = h + 1 To fim
        If CStr(ws.Cells(r, 4).Value) = "Classe" Then
            If RankClasse(ws, CStr(ws.Cells(r, 5).Value)) > rk Then dest = r: Exit For
        End If
    Next r
    ws.Rows(dest & ":" & dest + ALTURA - 1).Insert Shift:=xlDown
    If tpl >= dest Then tpl = tpl + ALTURA
    ws.Rows(tpl & ":" & tpl + ALTURA - 1).Copy Destination:=ws.Rows(dest)
    Application.CutCopyMode = False

    ws.Cells(dest, 5).Value = classe
    ws.Cells(dest + 1, 5).Value = nome
    ws.Cells(dest + 2, 5).NumberFormat = "@"
    ws.Cells(dest + 2, 5).Value = cod
    ws.Cells(dest + 3, 5).ClearContents
    ws.Cells(dest + 4, 5).ClearContents
    ws.Cells(dest + 5, 5).ClearContents
    ws.Cells(dest + 6, 5).Value = 0
    ws.Range(ws.Cells(dest, 5), ws.Cells(dest + 2, 5)).Interior.Color = RGB(255, 255, 0)
    ' historico (valores antes das formulas) zerado; Rendimento comeca em 1
    If colF > 7 Then
        For r = dest To dest + ALTURA - 1
            For c = 7 To colF - 1
                If Not ws.Cells(r, c).HasFormula Then ws.Cells(r, c).ClearContents
            Next c
            If Trim(CStr(ws.Cells(r, 6).Value)) = "Rendimento" Then ws.Cells(r, colF - 1).Value = 1
        Next r
    End If
End Sub

' linha do cabecalho da secao (ex.: FUNDOS) dentro do bloco da corretora
Private Function LinhaSecao(ws As Worksheet, banco As String, secao As String) As Long
    Dim r As Long, lastRow As Long, v As String, noBanco As Boolean
    lastRow = ws.Cells(ws.Rows.Count, 4).End(xlUp).Row
    For r = 47 To lastRow
        If Trim(CStr(ws.Cells(r, 4).Value)) = "" And Not ws.Cells(r, 5).HasFormula Then
            v = UCase(Trim(CStr(ws.Cells(r, 5).Value)))
            If EhBanco(v) Then
                noBanco = (v = banco)
            ElseIf noBanco And SemAcento(v) = secao Then
                LinhaSecao = r: Exit Function
            End If
        End If
    Next r
End Function

' ultima linha da secao que comeca em h (antes do proximo cabecalho)
Private Function FimSecao(ws As Worksheet, h As Long) As Long
    Dim r As Long, lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 4).End(xlUp).Row
    r = h + 1
    Do While r <= lastRow
        If CStr(ws.Cells(r, 4).Value) = "Classe" Then
            r = r + ALTURA
        ElseIf Trim(CStr(ws.Cells(r, 4).Value)) = "" And Trim(CStr(ws.Cells(r, 5).Value)) <> "" And Not ws.Cells(r, 5).HasFormula Then
            Exit Do
        Else
            r = r + 1
        End If
    Loop
    FimSecao = r - 1
End Function

' primeiro fundo da secao com a formula normal de cota (Saldo Inicial = saldo anterior * cota/cota)
Private Function PrimeiroBloco(ws As Worksheet, h As Long, colF As Long) As Long
    Dim r As Long, f As String, fim As Long
    If h = 0 Then Exit Function
    fim = FimSecao(ws, h)
    For r = h + 1 To fim
        If CStr(ws.Cells(r, 4).Value) = "Classe" And CStr(ws.Cells(r + 2, 4).Value) = "C" & ChrW(243) & "digo" Then
            f = ws.Cells(r, colF).Formula
            If InStr(f, "EH_COTA(") > 0 And Left(f, 2) <> "=(" Then PrimeiroBloco = r: Exit Function
        End If
    Next r
End Function

Private Function RankClasse(ws As Worksheet, classe As String) As Long
    Dim r As Long
    For r = 3 To 12
        If StrComp(Trim(CStr(ws.Cells(r, 2).Value)), Trim(classe), vbTextCompare) = 0 Then RankClasse = r - 2: Exit Function
    Next r
End Function

' Cadastro!Classe -> classe da COTA
Private Function TraduzirClasse(v As String) As String
    Dim s As String
    s = UCase(SemAcento(Trim(v)))
    If Left(s, 7) = "PREV - " Then s = Mid(s, 8)
    Select Case s
        Case "RENDA FIXA", "RF", "CREDITO ESTRUTURADO": TraduzirClasse = "RF"
        Case "INFLACAO": TraduzirClasse = "INF"
        Case "PRE", "RF - PRE FIXADO": TraduzirClasse = "PR" & ChrW(201)
        Case "MULTIMERCADO": TraduzirClasse = "MM"
        Case "ACOES", "RV": TraduzirClasse = "RV"
        Case "FUNDO IMOBILIARIO", "FII": TraduzirClasse = "FII"
        Case "M. EXTERNO": TraduzirClasse = "ME"
        Case "ALTERNATIVO", "CRIPTOMOEDA": TraduzirClasse = "Alternativo"
    End Select
End Function

Private Function LerTabelaProdutos(base As Workbook) As Object
    Dim d As Object, v As Variant, i As Long, k As String
    Set d = CreateObject("Scripting.Dictionary")
    Set LerTabelaProdutos = d
    If Not TemAba(base, "Tabela produtos") Then Exit Function
    v = base.Worksheets("Tabela produtos").UsedRange.Value
    For i = 2 To UBound(v, 1)
        k = Trim(S(v(i, 2)))
        If k <> "" And Not d.Exists(k) Then d(k) = Array(Trim(S(v(i, 4))), Trim(S(v(i, 3))), Trim(S(v(i, 5))))
    Next i
End Function

Private Function LerCadastro(base As Workbook) As Object
    Dim d As Object, v As Variant, i As Long, k As String
    Set d = CreateObject("Scripting.Dictionary")
    Set LerCadastro = d
    v = base.Worksheets("Cadastro").UsedRange.Value
    For i = 2 To UBound(v, 1)
        k = Trim(S(v(i, 1)))
        If k <> "" And Not d.Exists(k) Then d(k) = Array(Trim(S(v(i, 4))), Trim(S(v(i, 2))), Trim(S(v(i, 3))))
    Next i
End Function

' codigos com amortizacao na aba Eventos
Private Function LerEventos(base As Workbook) As Object
    Dim d As Object, v As Variant, i As Long
    Set d = CreateObject("Scripting.Dictionary")
    Set LerEventos = d
    If Not TemAba(base, "Eventos") Then Exit Function
    v = base.Worksheets("Eventos").UsedRange.Value
    For i = 2 To UBound(v, 1)
        If InStr(1, SemAcento(S(v(i, 3))), "Amortiza", vbTextCompare) > 0 Then d(Trim(S(v(i, 1)))) = True
    Next i
End Function

Private Function AcharBase() As Workbook
    Dim w As Workbook
    For Each w In Workbooks
        If TemAba(w, sMov()) And TemAba(w, "Cadastro") Then Set AcharBase = w: Exit Function
    Next w
End Function

' ...EHm_Cliente,"HenriqueFMO",...
Private Function ClienteDaCOTA(ws As Worksheet) As String
    Dim c As Range, t As String, i As Long, j As Long, fs As Range
    On Error Resume Next
    Set fs = ws.UsedRange.SpecialCells(xlCellTypeFormulas)
    On Error GoTo 0
    If fs Is Nothing Then Exit Function
    For Each c In fs.Cells
        t = c.Formula
        i = InStr(1, t, "EHm_Cliente,""", vbTextCompare)
        If i > 0 Then
            i = i + Len("EHm_Cliente,""")
            j = InStr(i, t, """")
            If j > i Then ClienteDaCOTA = Mid(t, i, j - i): Exit Function
        End If
    Next c
End Function

Private Function PrimeiraColunaFormula(ws As Worksheet) As Long
    Dim c As Long, ult As Long
    ult = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = 7 To ult
        If ws.Cells(1, c).HasFormula And IsDate(ws.Cells(1, c).Value) Then PrimeiraColunaFormula = c: Exit Function
    Next c
End Function

Private Function EhBanco(v As String) As Boolean
    Select Case UCase(Trim(v))
        Case "XP", "EQI", "BTG", "INTER", "BANCO INTER", "MONTE BRAVO", "AVENUE", "ITAU", "ITA" & ChrW(218), "SAFRA", "WARREN", "GENIAL", "NU", "NUINVEST"
            EhBanco = True
    End Select
End Function

Private Function SemAcento(ByVal s As String) As String
    Dim a As Variant, b As Variant, i As Long
    a = Array(ChrW(193), ChrW(192), ChrW(194), ChrW(195), ChrW(201), ChrW(202), ChrW(205), ChrW(211), ChrW(212), ChrW(213), ChrW(218), ChrW(199), _
              ChrW(225), ChrW(224), ChrW(226), ChrW(227), ChrW(233), ChrW(234), ChrW(237), ChrW(243), ChrW(244), ChrW(245), ChrW(250), ChrW(231))
    b = Array("A", "A", "A", "A", "E", "E", "I", "O", "O", "O", "U", "C", "a", "a", "a", "a", "e", "e", "i", "o", "o", "o", "u", "c")
    For i = 0 To UBound(a)
        s = Replace(s, a(i), b(i))
    Next i
    SemAcento = s
End Function

Private Function S(v As Variant) As String
    If Not IsError(v) Then S = CStr(v)
End Function

Private Function TemAba(wb As Workbook, nome As String) As Boolean
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If StrComp(ws.Name, nome, vbTextCompare) = 0 Then TemAba = True: Exit Function
    Next ws
End Function
