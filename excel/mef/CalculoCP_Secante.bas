Attribute VB_Name = "CalculoCP_Secante"
Sub CALC_CP_GS___()

    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("Resultados")
    Dim vpl As Range: Set vpl = ws.Range("D45")
    Dim ativo As Range: Set ativo = ws.Range("D46")
    Dim cp As Range: Set cp = ws.Range("H41")
    Dim tj As Range: Set tj = ws.Range("G41")
    Dim t0 As Double, rodada As Integer, i As Integer, modoCalc As Long
    Dim x0 As Double, x1 As Double, x2 As Double, y0 As Double, y1 As Double
    Dim a As Double, b As Double, fa As Double, fb As Double, c As Double, fc As Double, lado As Integer

    ws.Range("H37").Value = ws.Range("F59").Value
    t0 = Timer
    modoCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    On Error GoTo Fim

    For rodada = 1 To 2
        ' 1) Contraprestação (H41) para VPL = 0: secante
        x0 = cp.Value: If x0 <= 0 Or x0 > 100000000 Then x0 = 1000000
        y0 = Avaliar(cp, x0, vpl)
        x1 = x0 * 1.01: y1 = Avaliar(cp, x1, vpl)
        For i = 1 To 10
            If Abs(y1) < 1 Or y1 = y0 Then Exit For
            x2 = x1 - y1 * (x1 - x0) / (y1 - y0)
            If x2 <= 0 Then x2 = x1 / 2
            x0 = x1: y0 = y1: x1 = x2: y1 = Avaliar(cp, x1, vpl)
        Next i

        ' 2) Taxa do ativo financeiro (G41) para saldo final = 0: falsa posição
        a = tj.Value: If a <= 0 Or a > 0.05 Then a = 0.015
        b = a * 1.1: a = a * 0.9
        fa = Avaliar(tj, a, ativo): fb = Avaliar(tj, b, ativo)
        For i = 1 To 6
            If fa * fb < 0 Then Exit For
            If Abs(fa) < Abs(fb) Then a = a - (b - a): fa = Avaliar(tj, a, ativo) _
            Else b = b + (b - a): fb = Avaliar(tj, b, ativo)
        Next i
        lado = 0
        For i = 1 To 15
            c = b - fb * (b - a) / (fb - fa): fc = Avaliar(tj, c, ativo)
            If Abs(fc) < 1 Then Exit For
            If fc * fb < 0 Then
                a = b: fa = fb: b = c: fb = fc: lado = 0
            Else
                b = c: fb = fc
                If lado = 1 Then fa = fa / 2
                lado = 1
            End If
        Next i
    Next rodada

    ws.Range("B60:B73").Value = ws.Range("B59:B72").Value
    ws.Range("B74").ClearContents
    ws.Range("B59").Value = "CP+TJ: Resultado em " & Format((Timer - t0) / 86400, "hh:mm:ss") & _
        " - " & Format(Now, "dd/mm/yyyy hh:mm:ss") & " | VPL " & Format(vpl.Value, "0.00") & _
        " | Ativo final " & Format(ativo.Value, "0.00")
Fim:
    Application.Calculation = modoCalc
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then MsgBox "Ocorreu um erro: " & Err.Description, vbExclamation Else Beep
End Sub

' Grava o valor, recalcula até estabilizar (em geral 2 vezes) e devolve o alvo
Private Function Avaliar(cel As Range, valor As Double, alvo As Range) As Double
    Dim k As Integer, anterior As Double
    cel.Value = valor
    Application.Calculate: anterior = alvo.Value
    For k = 1 To 4
        Application.Calculate
        If Abs(alvo.Value - anterior) < 0.5 Then Exit For
        anterior = alvo.Value
    Next k
    Avaliar = alvo.Value
End Function
