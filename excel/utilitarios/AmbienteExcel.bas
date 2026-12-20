Attribute VB_Name = "AmbienteExcel"
Option Explicit
'====================================================================
' Controle do ambiente do Excel.
'
'   RestaurarAmbiente       desfaz o que uma macro interrompida deixa para
'                           tras: tela congelada, eventos desligados, calculo
'                           manual, barra de status presa, cursor de espera
'   AlternarCalculo         troca Automatico <-> Manual e avisa na barra de status
'   CalcularTudoAgora       recalcula tudo e mostra quanto demorou
'====================================================================

Public Sub RestaurarAmbiente()
    On Error Resume Next
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Application.Interactive = True
    Application.Cursor = xlDefault
    Application.EnableCancelKey = xlInterrupt
    Application.StatusBar = False
    Application.Calculation = xlCalculationAutomatic
    On Error GoTo 0
    MsgBox "Ambiente restaurado: tela, eventos, alertas, cursor, barra de status e calculo automatico.", vbInformation, "Ambiente do Excel"
End Sub

Public Sub AlternarCalculo()
    If Application.Calculation = xlCalculationAutomatic Then
        Application.Calculation = xlCalculationManual
        Application.StatusBar = "Calculo MANUAL: F9 recalcula tudo. Rode AlternarCalculo para voltar ao automatico."
    Else
        Application.Calculation = xlCalculationAutomatic
        Application.StatusBar = False
    End If
End Sub

Public Sub CalcularTudoAgora()
    Dim t0 As Double, s As Double
    t0 = Timer
    Application.CalculateFull
    s = Timer - t0
    If s < 0 Then s = s + 86400
    Application.StatusBar = "Recalculo completo em " & Format(s, "0.0") & " s"
    Beep
End Sub
