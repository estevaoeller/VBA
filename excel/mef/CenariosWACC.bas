Attribute VB_Name = "CenariosWACC"
Option Explicit
'====================================================================
' Roda os cenarios de WACC na aba ATIVA.
'   Para cada cenario i (1 a N):
'     1. grava i em Y60 (seletor de cenario)
'     2. recalibra CP e TJ (CalculoCP_TJ.ZerarVPLeTJ, na aba Resultados)
'     3. copia os resultados de AB60:AD60 para a linha 60 + i
'     4. grava o tempo e a hora do cenario em AE (60 + i)
'   O tempo total fica em AE60.
'
' As celulas de CP e TJ vem do modulo CalculoCP_TJ (um unico lugar para
' ajustar quando o layout mudar). Os enderecos do bloco de cenarios
' (Y60, AB60:AD60, AE) ficam nas constantes abaixo: CONFIRA se ainda
' valem, pois esta macro depende do modulo CalculoCP_TJ.
'
' Esc interrompe: o que ja foi gravado fica, e o calculo volta ao modo anterior.
'====================================================================

Private Const ABA_RESULTADOS As String = "Resultados"
Private Const LINHA_BASE As Long = 60              'linha do seletor e da base dos resultados
Private Const COL_SELETOR As Long = 25             'Y
Private Const COL_RES_INI As Long = 28             'AB
Private Const COL_RES_FIM As Long = 30             'AD
Private Const COL_TEMPO As Long = 31               'AE

Public Sub ExecutarCenariosWACC()
    Dim wsCen As Worksheet, wsRes As Worksheet
    Dim texto As String, n As Long, i As Long
    Dim t0 As Double, tTotal As Double, tCen As Double
    Dim calcAnt As Long, tela As Boolean, ok As Boolean, algumFalhou As Boolean
    Dim errNum As Long, errDesc As String

    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    Set wsCen = ActiveSheet
    On Error Resume Next
    Set wsRes = ThisWorkbook.Worksheets(ABA_RESULTADOS)
    On Error GoTo 0
    If wsRes Is Nothing Then
        MsgBox "Nao achei a aba """ & ABA_RESULTADOS & """.", vbExclamation, "Cenarios WACC"
        Exit Sub
    End If

    texto = InputBox("Quantos cenarios rodar? (a partir do 1)" & vbCrLf & vbCrLf & _
                     "Aba dos cenarios: " & wsCen.Name & vbCrLf & _
                     "Seletor: " & wsCen.Cells(LINHA_BASE, COL_SELETOR).Address(False, False) & _
                     "   Resultados: " & wsCen.Range(wsCen.Cells(LINHA_BASE, COL_RES_INI), wsCen.Cells(LINHA_BASE, COL_RES_FIM)).Address(False, False), _
                     "Cenarios WACC", "1")
    If Len(Trim$(texto)) = 0 Then Exit Sub
    If Not IsNumeric(texto) Then
        MsgBox "Informe um numero inteiro maior que zero.", vbExclamation, "Cenarios WACC"
        Exit Sub
    End If
    n = CLng(Val(texto))
    If n < 1 Then
        MsgBox "Informe um numero inteiro maior que zero.", vbExclamation, "Cenarios WACC"
        Exit Sub
    End If

    calcAnt = Application.Calculation
    tela = Application.ScreenUpdating
    On Error GoTo Falha
    Application.EnableCancelKey = xlErrorHandler
    Application.ScreenUpdating = False
    t0 = Timer

    For i = 1 To n
        wsCen.Cells(LINHA_BASE, COL_SELETOR).Value = i
        Application.Calculate
        tCen = Timer
        ok = ZerarVPLeTJ(wsRes)
        If Not ok Then algumFalhou = True
        Application.Calculate

        wsCen.Range(wsCen.Cells(LINHA_BASE + i, COL_RES_INI), wsCen.Cells(LINHA_BASE + i, COL_RES_FIM)).Value = _
            wsCen.Range(wsCen.Cells(LINHA_BASE, COL_RES_INI), wsCen.Cells(LINHA_BASE, COL_RES_FIM)).Value
        wsCen.Cells(LINHA_BASE + i, COL_TEMPO).Value = Hms(Decorrido(tCen)) & " - " & Format(Now, "dd/mm/yyyy hh:mm:ss") & _
                                                       IIf(ok, "", " - NAO CONVERGIU")
        Application.StatusBar = "Cenario " & i & " de " & n & "   |   decorrido " & Hms(Decorrido(t0)) & "   |   Esc cancela"
        DoEvents
    Next i
    tTotal = Decorrido(t0)
    wsCen.Cells(LINHA_BASE, COL_TEMPO).Value = "Tempo total: " & Hms(tTotal) & " - " & Format(Now, "dd/mm/yyyy hh:mm:ss")

Saida:
    Application.StatusBar = False
    Application.EnableCancelKey = xlInterrupt
    Application.ScreenUpdating = tela
    Application.Calculation = calcAnt
    If errNum = 18 Then
        MsgBox "Cancelado com Esc. Os cenarios ja calculados foram mantidos.", vbExclamation, "Cenarios WACC"
    ElseIf errNum <> 0 Then
        MsgBox "Erro " & errNum & ": " & errDesc, vbExclamation, "Cenarios WACC"
    ElseIf algumFalhou Then
        MsgBox "Concluido em " & Hms(tTotal) & ", mas algum cenario nao convergiu (veja a coluna AE).", vbExclamation, "Cenarios WACC"
    Else
        MsgBox "Concluido em " & Hms(tTotal) & ".", vbInformation, "Cenarios WACC"
    End If
    Exit Sub

Falha:
    errNum = Err.Number
    errDesc = Err.Description
    Resume Saida
End Sub

Private Function Decorrido(ByVal t0 As Double) As Double
    Decorrido = Timer - t0
    If Decorrido < 0 Then Decorrido = Decorrido + 86400
End Function

Private Function Hms(ByVal segundos As Double) As String
    Dim s As Long
    s = CLng(segundos)
    Hms = Format(s \ 3600, "00") & ":" & Format((s Mod 3600) \ 60, "00") & ":" & Format(s Mod 60, "00")
End Function
