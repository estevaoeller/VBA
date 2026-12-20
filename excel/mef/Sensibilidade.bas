Attribute VB_Name = "Sensibilidade"
Option Explicit
Rem ====================================================================
Rem  RodarSensibilidade  |  versão 3 (20/12/2026)
Rem  Como usar: Alt+F8 > RodarSensibilidade.
Rem  1. Acha os blocos da aba Sensibilidade: procura "Calculado em:" na
Rem     coluna F. Nome do bloco = coluna C da mesma linha; resultado lido
Rem     = coluna D da mesma linha (canto do bloco).
Rem  2. Você escolhe os blocos (ex.: 1,3 ou T para todos).
Rem  3. Para cada bloco, confirma ou muda os passos (coluna S) e a
Rem     variação por passo (coluna U). Os valores escolhidos ficam gravados.
Rem  4. Estima o tempo e avisa quando forem 2 ou mais blocos.
Rem  5. Ao terminar cada bloco, grava a data e hora em G e o tempo em H.
Rem  6. Os resultados de um bloco só são gravados quando ele termina.
Rem  Eixos (leiaute de 20/12/2026):
Rem     coluna D (linhas)              = choque de Opex  (D90 -> Premissas!H51)
Rem     linha do canto + 3 (cols E:U)  = choque de Capex (D91 -> Premissas!H49)
Rem  Bloco cujo nome (coluna C) é "VCPM": em cada célula a VCPM
Rem     (Resultados!H41) é resolvida por secante até o VPL
Rem     (Resultados!D13) ficar nulo, com a TJMAF (Resultados!G41) fixa.
Rem  Esc cancela com segurança: D90, D91 e H41 voltam ao estado original
Rem  (fórmula ou valor) e o cálculo volta ao modo anterior.
Rem  Mudanças da versão 2 (30/09/2026): células do choque D8/D9 -> D90/D91,
Rem  eixos trocados, restauração por fórmula, resolução da VCPM.
Rem ====================================================================

Private Const COL_INI As Long = 5        'coluna E
Private Const COL_FIM As Long = 21       'coluna U
Private Const MAX_PASSOS As Long = 8     'grade de 17 x 17
Private Const COL_PASSOS As Long = 19    'coluna S (Steps)
Private Const COL_VARIA As Long = 21     'coluna U (variação por passo)
Private Const END_OPEX As String = "D90"
Private Const END_CAPEX As String = "D91"
Private Const TOL_VPL As Double = 1      'R$

Public Sub RodarSensibilidade()
    Dim ws As Worksheet, wr As Worksheet, celOpex As Range, celCapex As Range
    Dim celVCPM As Range, celVPL As Range
    Dim blocos() As Long, nomes() As String, nBlocos As Long
    Dim esc() As Long, nEsc As Long, pas() As Long, vari() As Double
    Dim resp As String, lista As String, listaEsc As String, partes() As String
    Dim k As Long, b As Long, i As Long, j As Long, m As Long, r0 As Long
    Dim x As Double, ok As Boolean, jaTem As Boolean, ehVCPM As Boolean
    Dim nRod As Long, nRodPeso As Long, feito As Long, feitoBloco As Long
    Dim opexOrig As String, capexOrig As String, vcpmOrig As String, vcpmBase As Double, vcpmFormula As Boolean
    Dim tIni As Double, tBloco As Double, tt As Double, tCalc As Double
    Dim res() As Variant, msg As String, resumo As String, emAndamento As String
    Dim cancelado As Boolean, errNum As Long, errDesc As String, modoCalc As Long

    Set ws = ThisWorkbook.Worksheets("Sensibilidade")
    Set wr = ThisWorkbook.Worksheets("Resultados")
    Set celOpex = ws.Range(END_OPEX)
    Set celCapex = ws.Range(END_CAPEX)
    Set celVCPM = wr.Range("H41")
    Set celVPL = wr.Range("D13")

    '--- 0. Conferir o leiaute ---
    If LCase$(Trim$(ws.Range("C90").Text)) <> "opex" Or LCase$(Trim$(ws.Range("C91").Text)) <> "capex" Then
        MsgBox "Leiaute inesperado: C90 deveria ser ""Opex"" e C91 ""Capex"". Nada foi alterado.", vbCritical, "Sensibilidade"
        Exit Sub
    End If
    If celOpex.HasFormula Or celCapex.HasFormula Or Val(celOpex.Value2) <> 0 Or Val(celCapex.Value2) <> 0 Then
        MsgBox "D90 e D91 devem estar em zero (caso-base) antes de rodar. Nada foi alterado.", vbCritical, "Sensibilidade"
        Exit Sub
    End If

    '--- 1. Detectar os blocos ---
    nBlocos = DetectarBlocos(ws, blocos, nomes)
    If nBlocos = 0 Then
        MsgBox "Nenhum bloco encontrado. Procuro ""Calculado em:"" na coluna F.", vbExclamation, "Sensibilidade"
        Exit Sub
    End If

    '--- 2. Escolher os blocos ---
    For k = 1 To nBlocos
        lista = lista & "   " & k & " = " & nomes(k) & "   (linha " & blocos(k) & ")" & vbCrLf
    Next k
    resp = InputBox("Quais blocos rodar?" & vbCrLf & vbCrLf & lista & vbCrLf & _
                    "Digite os números separados por vírgula (ex.: 1,3) ou T para todos.", _
                    "Sensibilidade", "1")
    resp = UCase$(Trim$(resp))
    If Len(resp) = 0 Then Exit Sub

    ReDim esc(1 To nBlocos)
    If resp = "T" Then
        For k = 1 To nBlocos
            esc(k) = k
        Next k
        nEsc = nBlocos
    Else
        partes = Split(Replace(Replace(resp, ";", ","), " ", ","), ",")
        For k = LBound(partes) To UBound(partes)
            If Len(partes(k)) > 0 Then
                If Not IsNumeric(partes(k)) Then
                    MsgBox "Opção inválida: " & partes(k), vbExclamation, "Sensibilidade"
                    Exit Sub
                End If
                b = CLng(partes(k))
                If b < 1 Or b > nBlocos Then
                    MsgBox "Não existe o bloco " & b & ".", vbExclamation, "Sensibilidade"
                    Exit Sub
                End If
                jaTem = False
                For m = 1 To nEsc
                    If esc(m) = b Then jaTem = True
                Next m
                If Not jaTem Then
                    nEsc = nEsc + 1
                    esc(nEsc) = b
                End If
            End If
        Next k
    End If
    If nEsc = 0 Then Exit Sub

    '--- 3. Variações de cada bloco ---
    ReDim pas(1 To nEsc)
    ReDim vari(1 To nEsc)
    For k = 1 To nEsc
        r0 = blocos(esc(k))
        resp = InputBox(nomes(esc(k)) & ": quantos passos para cada lado do centro? (1 a " & MAX_PASSOS & ")", _
                        "Sensibilidade", CStr(ws.Cells(r0, COL_PASSOS).Value))
        If Len(Trim$(resp)) = 0 Then Exit Sub
        x = LerNumero(resp, ok)
        If Not ok Then x = -1
        If x <> Int(x) Or x < 1 Or x > MAX_PASSOS Then
            MsgBox "Passos deve ser um número inteiro de 1 a " & MAX_PASSOS & ".", vbExclamation, "Sensibilidade"
            Exit Sub
        End If
        pas(k) = CLng(x)

        resp = InputBox(nomes(esc(k)) & ": variação por passo, em % (ex.: 2,5 para 2,5%)", _
                        "Sensibilidade", CStr(Round(Val(ws.Cells(r0, COL_VARIA).Value2) * 100, 4)))
        If Len(Trim$(resp)) = 0 Then Exit Sub
        x = LerNumero(resp, ok)
        If Not ok Or x <= 0 Or x * pas(k) >= 100 Then
            MsgBox "Variação inválida: deve ser maior que 0 e passos x variação menor que 100%.", vbExclamation, "Sensibilidade"
            Exit Sub
        End If
        vari(k) = x / 100
        If k > 1 Then listaEsc = listaEsc & ", "
        listaEsc = listaEsc & nomes(esc(k)) & " ±" & Round(pas(k) * x, 4) & "%"
    Next k

    '--- 4. Preparar ---
    opexOrig = celOpex.Formula
    capexOrig = celCapex.Formula
    vcpmFormula = celVCPM.HasFormula
    vcpmOrig = celVCPM.Formula
    vcpmBase = celVCPM.Value2
    modoCalc = Application.Calculation
    On Error GoTo Limpar
    Application.EnableCancelKey = xlErrorHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    For k = 1 To nEsc
        r0 = blocos(esc(k))
        ws.Cells(r0, COL_PASSOS).Value = pas(k)
        ws.Cells(r0, COL_VARIA).Value = vari(k)
    Next k
    Application.Calculate     'atualiza os eixos com os passos escolhidos

    For k = 1 To nEsc
        m = ContarCelulas(ws, blocos(esc(k)), pas(k))
        nRod = nRod + m
        nRodPeso = nRodPeso + m * IIf(EhBlocoVCPM(nomes(esc(k))), 6, 1)   'secante: cerca de 6 recálculos por célula
    Next k
    If nRod = 0 Then
        MsgBox "Nada a calcular: os eixos estão vazios.", vbExclamation, "Sensibilidade"
        cancelado = True
        GoTo Limpar
    End If

    '--- 5. Estimar o tempo e confirmar ---
    tt = Timer
    Application.Calculate
    tCalc = Decorrido(tt)
    msg = nRod & " células (" & listaEsc & ")." & vbCrLf & _
          "Tempo estimado: cerca de " & FormatarTempo(tCalc * nRodPeso) & "." & vbCrLf & vbCrLf
    If nEsc > 1 Then
        msg = "ATENÇÃO: você escolheu " & nEsc & " blocos. Isso pode demorar." & vbCrLf & vbCrLf & msg
    End If
    msg = msg & "Não use o Excel enquanto a macro roda. Esc cancela com segurança." & vbCrLf & vbCrLf & "Confirma?"
    If MsgBox(msg, vbOKCancel + IIf(nEsc > 1, vbExclamation, vbQuestion), "Sensibilidade") = vbCancel Then
        cancelado = True
        GoTo Limpar
    End If

    '--- 6. Rodar ---
    tIni = Timer
    For k = 1 To nEsc
        r0 = blocos(esc(k))
        emAndamento = nomes(esc(k))
        ehVCPM = EhBlocoVCPM(emAndamento)
        ReDim res(1 To 2 * MAX_PASSOS + 1, 1 To COL_FIM - COL_INI + 1)
        tBloco = Timer
        feitoBloco = 0
        For i = r0 + 4 To r0 + 4 + 2 * MAX_PASSOS
            If Abs(i - (r0 + 4 + MAX_PASSOS)) <= pas(k) And EhNumero(ws.Cells(i, 4)) Then
                celOpex.Value = ws.Cells(i, 4).Value               'linhas: Opex
                For j = COL_INI To COL_FIM
                    If Abs(j - (COL_INI + MAX_PASSOS)) <= pas(k) And EhNumero(ws.Cells(r0 + 3, j)) Then
                        celCapex.Value = ws.Cells(r0 + 3, j).Value 'colunas: Capex
                        If ehVCPM Then
                            ResolverVCPM celVCPM, celVPL, vcpmBase
                        Else
                            celVCPM.Value = vcpmBase
                            Application.Calculate
                        End If
                        res(i - r0 - 3, j - COL_INI + 1) = ws.Cells(r0, 4).Value
                        feito = feito + 1
                        feitoBloco = feitoBloco + 1
                    End If
                Next j
                If feito > 0 Then
                    Application.StatusBar = emAndamento & ": " & feito & " de " & nRod & _
                        "   |   decorrido " & FormatarTempo(Decorrido(tIni)) & _
                        "   |   faltam cerca de " & FormatarTempo(Decorrido(tIni) / feito * (nRod - feito)) & _
                        "   |   Esc cancela"
                End If
                DoEvents
            End If
        Next i
        ws.Range(ws.Cells(r0 + 4, COL_INI), ws.Cells(r0 + 4 + 2 * MAX_PASSOS, COL_FIM)).Value = res
        ws.Cells(r0, 7).Value = Now
        ws.Cells(r0, 8).Value = "Tempo: " & FormatarTempo(Decorrido(tBloco))
        resumo = resumo & "   " & emAndamento & ": " & feitoBloco & " células em " & FormatarTempo(Decorrido(tBloco)) & vbCrLf
        emAndamento = ""
    Next k

Limpar:
    errNum = Err.Number
    errDesc = Err.Description
    On Error GoTo -1
    On Error Resume Next
    celOpex.Formula = opexOrig
    celCapex.Formula = capexOrig
    If vcpmFormula Then celVCPM.Formula = vcpmOrig Else celVCPM.Value2 = vcpmBase
    Application.Calculation = IIf(modoCalc = 0, xlCalculationAutomatic, modoCalc)
    Application.Calculate
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
    Application.EnableCancelKey = xlInterrupt
    On Error GoTo 0

    If cancelado Then Exit Sub
    If errNum = 18 Then
        msg = "Cancelado com Esc." & vbCrLf & vbCrLf
        If Len(resumo) > 0 Then msg = msg & "Concluídos:" & vbCrLf & resumo & vbCrLf
        If Len(emAndamento) > 0 Then msg = msg & emAndamento & ": interrompido, manteve os valores anteriores." & vbCrLf
        MsgBox msg & "D90, D91, a VCPM e o cálculo foram restaurados.", vbExclamation, "Sensibilidade"
    ElseIf errNum <> 0 Then
        msg = "Erro " & errNum & ": " & errDesc & vbCrLf & vbCrLf
        If Len(resumo) > 0 Then msg = msg & "Concluídos:" & vbCrLf & resumo & vbCrLf
        If Len(emAndamento) > 0 Then msg = msg & emAndamento & ": manteve os valores anteriores." & vbCrLf
        MsgBox msg & "D90, D91, a VCPM e o cálculo foram restaurados.", vbCritical, "Sensibilidade"
    Else
        MsgBox "Concluído em " & FormatarTempo(Decorrido(tIni)) & "." & vbCrLf & vbCrLf & resumo, vbInformation, "Sensibilidade"
    End If
End Sub

' VCPM (H41) que zera o VPL (D13) por secante, a partir da VCPM da base; TJMAF fica fixa.
Private Sub ResolverVCPM(cp As Range, vpl As Range, ByVal base As Double)
    Dim x0 As Double, x1 As Double, x2 As Double, y0 As Double, y1 As Double, n As Long
    x0 = base: y0 = AvaliarVPL(cp, x0, vpl)
    If Abs(y0) < TOL_VPL Then Exit Sub
    x1 = x0 * 1.01: y1 = AvaliarVPL(cp, x1, vpl)
    For n = 1 To 15
        If Abs(y1) < TOL_VPL Or y1 = y0 Then Exit For
        x2 = x1 - y1 * (x1 - x0) / (y1 - y0)
        If x2 <= 0 Then x2 = x1 / 2
        x0 = x1: y0 = y1: x1 = x2: y1 = AvaliarVPL(cp, x1, vpl)
    Next n
    If Abs(y1) >= TOL_VPL Then Err.Raise vbObjectError + 513, , "VCPM não convergiu (VPL " & Format(y1, "0.00") & ")."
End Sub

' Grava o valor, recalcula até estabilizar e devolve o VPL
Private Function AvaliarVPL(cel As Range, ByVal valor As Double, alvo As Range) As Double
    Dim k As Integer, anterior As Double
    cel.Value = valor
    Application.Calculate: anterior = alvo.Value
    For k = 1 To 4
        Application.Calculate
        If Abs(alvo.Value - anterior) < 0.5 Then Exit For
        anterior = alvo.Value
    Next k
    AvaliarVPL = alvo.Value
End Function

Private Function EhBlocoVCPM(ByVal nome As String) As Boolean
    EhBlocoVCPM = (UCase$(Trim$(nome)) = "VCPM")
End Function

Private Function DetectarBlocos(ws As Worksheet, blocos() As Long, nomes() As String) As Long
    Dim r As Long, ultima As Long, n As Long, v As Variant
    ReDim blocos(1 To 50)
    ReDim nomes(1 To 50)
    ultima = ws.Cells(ws.Rows.Count, 6).End(xlUp).Row
    For r = 1 To ultima
        v = ws.Cells(r, 6).Value2
        If Not IsError(v) Then
            If InStr(1, CStr(v), "Calculado em", vbTextCompare) > 0 Then
                n = n + 1
                blocos(n) = r
                nomes(n) = Trim$(ws.Cells(r, 3).Text)
                If Len(nomes(n)) = 0 Then nomes(n) = "Bloco da linha " & r
                If n = 50 Then Exit For
            End If
        End If
    Next r
    DetectarBlocos = n
End Function

Private Function ContarCelulas(ws As Worksheet, ByVal r0 As Long, ByVal passos As Long) As Long
    Dim i As Long, j As Long, nl As Long, nc As Long
    For i = r0 + 4 To r0 + 4 + 2 * MAX_PASSOS
        If Abs(i - (r0 + 4 + MAX_PASSOS)) <= passos And EhNumero(ws.Cells(i, 4)) Then nl = nl + 1
    Next i
    For j = COL_INI To COL_FIM
        If Abs(j - (COL_INI + MAX_PASSOS)) <= passos And EhNumero(ws.Cells(r0 + 3, j)) Then nc = nc + 1
    Next j
    ContarCelulas = nl * nc
End Function

Private Function EhNumero(c As Range) As Boolean
    Dim v As Variant
    v = c.Value2
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then Exit Function
    EhNumero = IsNumeric(v)
End Function

Private Function LerNumero(ByVal s As String, ByRef ok As Boolean) As Double
    Dim sep As String
    sep = Application.International(xlDecimalSeparator)
    s = Trim$(Replace(s, "%", ""))
    s = Replace(Replace(s, ".", sep), ",", sep)
    ok = (Len(s) > 0 And IsNumeric(s))
    If ok Then LerNumero = CDbl(s)
End Function

Private Function Decorrido(ByVal t0 As Double) As Double
    Decorrido = Timer - t0
    If Decorrido < 0 Then Decorrido = Decorrido + 86400    'passou da meia-noite
End Function

Private Function FormatarTempo(ByVal s As Double) As String
    Dim h As Long, m As Long, x As Long
    x = CLng(s)
    h = x \ 3600
    m = (x Mod 3600) \ 60
    x = x Mod 60
    If h > 0 Then
        FormatarTempo = h & " h " & m & " min"
    ElseIf m > 0 Then
        FormatarTempo = m & " min " & x & " s"
    Else
        FormatarTempo = x & " s"
    End If
End Function
