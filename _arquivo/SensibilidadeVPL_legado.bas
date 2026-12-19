Attribute VB_Name = "SensibilidadeVPL_legado"
Sub Rodar_Sensibilidade_VPL()

    Dim ws As Worksheet
    Dim rngOpex As Range, rngCapex As Range, rngSaida As Range
    Dim i As Long, j As Long
    Dim calcMode As XlCalculation
    Dim baseOpex As Variant, baseCapex As Variant

    Set ws = ThisWorkbook.Worksheets("Sensibilidade")

    ' Colunas = Opex; Linhas = Capex
    Set rngOpex = ws.Range("E7:U7")
    Set rngCapex = ws.Range("D8:D24")
    Set rngSaida = ws.Range("E8:U24")

    baseOpex = ws.Range("K31").Value
    baseCapex = ws.Range("K32").Value
    calcMode = Application.Calculation

    On Error GoTo TratarErro

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    For i = 1 To rngCapex.Rows.Count
        ws.Range("K32").Value = rngCapex.Cells(i, 1).Value   ' Capex

        For j = 1 To rngOpex.Columns.Count
            ws.Range("K31").Value = rngOpex.Cells(1, j).Value ' Opex

            Application.CalculateFull
            rngSaida.Cells(i, j).Value = ws.Range("K30").Value ' VPL
        Next j
    Next i

Finalizar:
    ws.Range("K31").Value = baseOpex
    ws.Range("K32").Value = baseCapex
    Application.CalculateFull

    Application.Calculation = calcMode
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    MsgBox "Sensibilidade de VPL concluída.", vbInformation
    Exit Sub

TratarErro:
    MsgBox "Erro ao rodar sensibilidade: " & Err.Description, vbExclamation
    Resume Finalizar

End Sub
