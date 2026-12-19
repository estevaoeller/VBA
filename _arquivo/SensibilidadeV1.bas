Attribute VB_Name = "SensibilidadeV1"
Option Explicit

Sub RodarSensibilidade()

    Dim ws As Worksheet
    Dim linhas As Variant, flags As Variant, nomes As Variant
    Dim b As Long, i As Long, j As Long
    Dim r0 As Long, lOpex As Long, l1 As Long, l2 As Long
    Dim nRod As Long, feito As Long
    Dim opexOrig As Double, capexOrig As Double
    Dim calcAnt As XlCalculation
    Dim t As Double
    Dim celOpex As Range, celCapex As Range

    Const COL_INI As Long = 5     'coluna E
    Const COL_FIM As Long = 21    'coluna U

    Set ws = ThisWorkbook.Worksheets("Sensibilidade")
    Set celOpex = ws.Range("D8")      'choque de Opex
    Set celCapex = ws.Range("D9")     'choque de Capex

    linhas = Array(17, 43, 69)        'linha do canto de cada bloco
    flags = Array("B5", "B6", "B7")
    nomes = Array("VPL", "TIR", "VCPM")

    '--- conta so os cruzamentos que tem percentual nos DOIS eixos
    nRod = 0
    For b = 0 To 2
        If ws.Range(flags(b)).Value = True Then
            r0 = linhas(b)
            For i = r0 + 4 To r0 + 20
                If EhEixo(ws.Cells(i, 4)) Then
                    For j = COL_INI To COL_FIM
                        If EhEixo(ws.Cells(r0 + 3, j)) Then nRod = nRod + 1
                    Next j
                End If
            Next i
        End If
    Next b

    If nRod = 0 Then
        MsgBox "Nada a calcular." & vbCrLf & vbCrLf & _
               "Marque ao menos um bloco (B5 VPL, B6 TIR, B7 VCPM) " & _
               "e deixe percentuais nos eixos.", vbExclamation
        Exit Sub
    End If

    If MsgBox(nRod & " recalculos do modelo. Confirma?", _
              vbOKCancel + vbQuestion, "Sensibilidade") = vbCancel Then Exit Sub

    opexOrig = celOpex.Value
    capexOrig = celCapex.Value
    calcAnt = Application.Calculation

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    t = Timer
    feito = 0

    On Error GoTo Limpar

    For b = 0 To 2
        If ws.Range(flags(b)).Value = True Then

            r0 = linhas(b)          'canto D{r0}, carimbo G{r0}
            lOpex = r0 + 3          'eixo Opex
            l1 = r0 + 4             'primeira linha do corpo
            l2 = r0 + 20            'ultima linha do corpo

            ws.Range(ws.Cells(l1, COL_INI), ws.Cells(l2, COL_FIM)).ClearContents

            For i = l1 To l2
                If EhEixo(ws.Cells(i, 4)) Then

                    celCapex.Value = ws.Cells(i, 4).Value

                    For j = COL_INI To COL_FIM
                        If EhEixo(ws.Cells(lOpex, j)) Then
                            celOpex.Value = ws.Cells(lOpex, j).Value
                            Application.Calculate
                            ws.Cells(i, j).Value = ws.Cells(r0, 4).Value
                            feito = feito + 1
                        End If
                    Next j

                    Application.StatusBar = nomes(b) & ": " & feito & " de " & nRod & _
                                            "   (" & Format(Timer - t, "0") & "s)"
                    DoEvents
                End If
            Next i

            ws.Cells(r0, 7).Value = Now      'carimbo
        End If
    Next b

Limpar:
    celOpex.Value = opexOrig
    celCapex.Value = capexOrig
    Application.Calculation = xlCalculationAutomatic
    Application.Calculate
    Application.Calculation = calcAnt
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.StatusBar = False

    If Err.Number <> 0 Then
        MsgBox "Interrompido: " & Err.Description, vbExclamation
    Else
        MsgBox "Concluido em " & Format(Timer - t, "0") & " segundos." & vbCrLf & _
               feito & " celulas calculadas.", vbInformation
    End If
End Sub


Private Function EhEixo(c As Range) As Boolean
    'eixo valido = celula nao vazia e numerica
    If Len(Trim$(CStr(c.Value2))) = 0 Then Exit Function
    EhEixo = IsNumeric(c.Value2)
End Function
