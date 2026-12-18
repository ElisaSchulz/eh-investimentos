Attribute VB_Name = "ConferenciaExtrato"
'==============================================================================
' ConferenciaExtrato: IR/IOF e transferencias automaticos na conferencia da aba Extrato
'
' PreencherImpostosExtrato  (rode com a planilha do CLIENTE ativa, ja ligada
'   na nova base "EH Base Unica 2027", que precisa estar aberta)
'   Troca a coluna "IR / impostos" (H5:H10) da conferencia por corretora da
'   aba Extrato por uma formula que soma, na aba Movimentacoes da base, para o
'   cliente, a corretora da coluna F e o periodo de B7 a B8:
'     - IR e IOF lancados sem codigo (Tipo IRRF e IOF; ex.: "IRRF S/RESGATE
'       FUNDOS", "IOF S/ RESGATE", "DEBITO IOF ... FIDC");
'     - IR/IOF descontado nos resgates (Valor Liquido - Valor das linhas com
'       codigo, que na EQI/BTG vem bruto na coluna Valor). Come-cotas fica de
'       fora: nao mexe no caixa.
'   E a coluna "Transf. externas" (I5:I10): todos os lancamentos SEM codigo
'   (nao vao para a COTA) menos IR, IOF e come-cotas: TED, PIX,
'   transferencias e tambem taxas, cambio, bolsa e conta remunerada.
'   E a mesma conta da aba Conferencia do Extratos -> Movimentacoes do site.
'   Cria na planilha os nomes EHm_Tipo e EHm_Liq (colunas H e J da
'   Movimentacoes, ao lado dos EHm_* que a migracao ja criou) e EH_CliMov
'   (nome do cliente na coluna Cliente da Movimentacoes, lido das formulas da
'   COTA ou, se nao achar, do nome do arquivo antes do "_").
'   Nao salva.
'
' Fonte so com ASCII de proposito; acentos via ChrW.
'==============================================================================
Option Explicit

Private Const ABA As String = "Extrato"
Private Const LIN1 As Long = 5
Private Const LIN2 As Long = 10

Public Sub PreencherImpostosExtrato()
    Dim wb As Workbook, ref As String, cli As String
    Set wb = ActiveWorkbook
    If Not TemAba(wb, ABA) Or Not TemAba(wb, "COTA") Then
        MsgBox "Deixe a planilha do cliente ativa (ela precisa ter as abas COTA e Extrato).", vbExclamation: Exit Sub
    End If
    ref = RefersToDe(wb, "EHm_Valor")
    If InStr(ref, "$I:$I") = 0 Then
        MsgBox "A planilha ainda nao le a nova base (falta o nome EHm_Valor). Migre o cliente antes.", vbExclamation: Exit Sub
    End If
    cli = ClienteDaCOTA(wb)
    If cli = "" Then cli = ClienteDoArquivo(wb.Name)
    cli = InputBox("Nome do cliente na coluna Cliente da aba Movimenta" & ChrW(231) & ChrW(245) & "es da base:", _
                   "IR/IOF na aba Extrato", cli)
    If Trim(cli) = "" Then Exit Sub

    On Error GoTo Falha
    AplicarImpostosExtrato wb, Trim(cli)
    Application.Calculate
    MsgBox "Pronto: as colunas IR / impostos e Transf. externas da conferencia (H5:I10) agora vem da Movimenta" & ChrW(231) & ChrW(245) & "es da base." & vbLf & _
           "Cliente: " & Trim(cli) & vbLf & "Confira e salve.", vbInformation, "IR/IOF na aba Extrato"
    Exit Sub
Falha:
    MsgBox "Erro: " & Err.Description & vbLf & "Feche sem salvar.", vbCritical, "IR/IOF na aba Extrato"
End Sub

' Sem perguntas, para a MigrarLote chamar depois de ligar o cliente na nova base:
'   AplicarImpostosExtrato wb, cliente   (cliente = nome usado em EHm_Cliente)
' Precisa do nome EHm_Valor (criado pela NovaBaseClientes). Erros sobem para quem chamou.
Public Sub AplicarImpostosExtrato(wb As Workbook, cli As String)
    Dim ws As Worksheet, ref As String, r As Long, f As String, crit As String
    ref = RefersToDe(wb, "EHm_Valor")
    If InStr(ref, "$I:$I") = 0 Then Err.Raise vbObjectError + 1, , "falta o nome EHm_Valor"
    DefinirNome wb, "EHm_Tipo", Replace(ref, "$I:$I", "$H:$H")
    DefinirNome wb, "EHm_Liq", Replace(ref, "$I:$I", "$J:$J")
    DefinirNome wb, "EH_CliMov", "=""" & cli & """"

    Set ws = wb.Worksheets(ABA)
    For r = LIN1 To LIN2
        crit = "EHm_Cliente,EH_CliMov,EHm_Banco,$F" & r & ",EHm_Data,"">=""&$B$7,EHm_Data,""<=""&$B$8"
        f = "=IF($F" & r & "="""","""",ROUND(" & _
            "SUMIFS(EHm_Liq," & crit & ",EHm_Cod,"""",EHm_Tipo,""IRRF"")" & _
            "+SUMIFS(EHm_Liq," & crit & ",EHm_Cod,"""",EHm_Tipo,""IOF"")" & _
            "+SUMIFS(EHm_Liq," & crit & ",EHm_Cod,""<>"",EHm_Tipo,""<>Come-Cotas"")" & _
            "-SUMIFS(EHm_Valor," & crit & ",EHm_Cod,""<>"",EHm_Tipo,""<>Come-Cotas""),2))"
        ws.Range("H" & r).Formula = f
        ' Transf. externas: tudo o que nao tem codigo (nao vai para a COTA), menos IR, IOF e come-cotas:
        ' TED, PIX, transferencias, e tambem taxas, cambio, bolsa e conta remunerada, para a conta bater
        ws.Range("I" & r).Formula = "=IF($F" & r & "="""","""",ROUND(SUMIFS(EHm_Liq," & crit & ",EHm_Cod,""""," & _
            "EHm_Tipo,""<>IRRF"",EHm_Tipo,""<>IOF"",EHm_Tipo,""<>Come-Cotas""),2))"
        With ws.Range("H" & r & ":I" & r)
            .Font.Color = RGB(0, 0, 0)          ' preto = formula
            .NumberFormat = "#,##0.00;-#,##0.00;-"
        End With
    Next r
    ws.Range("H4").Value = "IR / IOF (auto)"
    If Not ws.Range("H4").Comment Is Nothing Then ws.Range("H4").Comment.Delete
    ws.Range("H4").AddComment
    ws.Range("H4").Comment.Text "Automatico (macro PreencherImpostosExtrato): IR e IOF lancados sem codigo + IR/IOF descontado " & _
        "nos resgates (Valor Liquido - Valor), da aba Movimentacoes da base, para " & cli & ", a corretora da coluna F e o periodo B7:B8."
    ws.Range("I4").Value = "Transf. externas (auto)"
    If Not ws.Range("I4").Comment Is Nothing Then ws.Range("I4").Comment.Delete
    ws.Range("I4").AddComment
    ws.Range("I4").Comment.Text "Automatico: lancamentos sem codigo da aba Movimentacoes (TED, PIX, transferencias, taxas, cambio, " & _
        "bolsa, conta remunerada), menos IR, IOF e come-cotas, para " & cli & ", a corretora da coluna F e o periodo B7:B8."
End Sub

' Para a MigrarLote: acha sozinho o nome do cliente na Movimentacoes (formulas da COTA,
' senao o nome do arquivo) e aplica. Devolve o nome usado, ou "" com o motivo em erro.
Public Function AplicarImpostosExtratoAuto(wb As Workbook, ByRef erro As String) As String
    Dim cli As String
    erro = ""
    If Not TemAba(wb, ABA) Then erro = "sem aba Extrato": Exit Function
    cli = ClienteDaCOTA(wb)
    If cli = "" Then cli = ClienteDoArquivo(wb.Name)
    On Error GoTo Falha
    AplicarImpostosExtrato wb, cli
    AplicarImpostosExtratoAuto = cli
    Exit Function
Falha:
    erro = Err.Description
End Function

' Nome do cliente usado pelas SOMASES das movimentacoes na COTA: ...EHm_Cliente,"HenriqueFMO",...
Private Function ClienteDaCOTA(wb As Workbook) As String
    Dim c As Range, t As String, i As Long, j As Long, fs As Range
    On Error Resume Next
    Set fs = wb.Worksheets("COTA").UsedRange.SpecialCells(xlCellTypeFormulas)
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

' "HenriqueFMO_2027.xlsx" -> "HenriqueFMO"
Private Function ClienteDoArquivo(nome As String) As String
    Dim i As Long
    i = InStr(nome, "_")
    If i = 0 Then i = InStrRev(nome, ".")
    If i > 1 Then ClienteDoArquivo = Left(nome, i - 1) Else ClienteDoArquivo = nome
End Function

Private Function RefersToDe(wb As Workbook, nome As String) As String
    Dim n As Name
    On Error Resume Next
    Set n = wb.Names(nome)
    On Error GoTo 0
    If Not n Is Nothing Then RefersToDe = n.RefersTo
End Function

Private Sub DefinirNome(wb As Workbook, nome As String, refersTo As String)
    On Error Resume Next
    wb.Names(nome).Delete
    On Error GoTo 0
    wb.Names.Add Name:=nome, RefersTo:=refersTo
End Sub

Private Function TemAba(wb As Workbook, nome As String) As Boolean
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If StrComp(ws.Name, nome, vbTextCompare) = 0 Then TemAba = True: Exit Function
    Next ws
End Function
