Attribute VB_Name = "ConvergenciaCP_TJ"
Public PararConvergencia As Boolean

'--- ligue este botao a esta macro para interromper CALC_CP_TJ_CONVERGE de forma controlada
Sub PararConvergenciaCPTJ()
    PararConvergencia = True
End Sub

Sub CALC_CP_TJ_CONVERGE()

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Resultados")

    Dim modoDaPlanilha As Range:    Set modoDaPlanilha = ws.Range("H37")
    Dim modoPlanilhaOpcao As Range: Set modoPlanilhaOpcao = ws.Range("F59")
    Dim vplAlvo As Range:           Set vplAlvo = ws.Range("D45")
    Dim tjAlvo As Range:            Set tjAlvo = ws.Range("D46")
    Dim celCP As Range:             Set celCP = ws.Range("H41")
    Dim celTJ As Range:             Set celTJ = ws.Range("G41")
    Dim resultadoMacro As Range:    Set resultadoMacro = ws.Range("B59")

    '--- tolerancias (ajuste aqui se precisar)
    Const TOL_VPL As Double = 0.01
    Const TOL_TJ As Double = 0.01
    Const MAX_CICLOS_PADRAO As Long = 3

    '--- pergunta ao usuario o metodo e o limite de ciclos
    Dim usarSolver As Boolean
    Dim resposta As VbMsgBoxResult
    resposta = MsgBox("Usar Solver para os calculos?" & vbCrLf & vbCrLf & _
                       "Sim = Solver" & vbCrLf & "Nao = Atingir Meta (GoalSeek)", _
                       vbYesNoCancel + vbQuestion, "CP+TJ Convergencia")
    If resposta = vbCancel Then Exit Sub
    usarSolver = (resposta = vbYes)

    Dim maxCiclosTexto As String
    maxCiclosTexto = InputBox("Numero maximo de ciclos:", "CP+TJ Convergencia", MAX_CICLOS_PADRAO)
    If maxCiclosTexto = "" Then Exit Sub
    If Not IsNumeric(maxCiclosTexto) Or CLng(maxCiclosTexto) <= 0 Then
        MsgBox "Numero de ciclos invalido.", vbExclamation
        Exit Sub
    End If

    Dim maxCiclos As Long
    maxCiclos = CLng(maxCiclosTexto)

    Dim i As Long, ciclos As Long
    Dim rVPL As Double, rTJ As Double
    Dim rVPLant As Double, rTJant As Double
    Dim startTime As Double, tempo As String
    Dim maxChangeAnt As Double, maxIterAnt As Long
    Dim convergiu As Boolean, estagnou As Boolean, interrompido As Boolean

    PararConvergencia = False

    modoDaPlanilha.Value = modoPlanilhaOpcao.Value

    startTime = Timer
    maxChangeAnt = Application.MaxChange
    maxIterAnt = Application.MaxIterations

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.MaxChange = 0.000000001
    Application.MaxIterations = 1000

    On Error GoTo ErrorHandler

    rVPLant = 1E+30
    rTJant = 1E+30

    For i = 1 To maxCiclos

        ciclos = i

        If usarSolver Then
            '--- 1. resolve a contraprestacao para zerar o VPL
            Application.Run "Solver.xlam!SolverReset"
            Application.Run "Solver.xlam!SolverOk", vplAlvo.Address, 3, 0, celCP.Address
            Application.Run "Solver.xlam!SolverSolve", True
            Application.Calculate

            '--- 2. resolve a taxa de juros para zerar o ativo financeiro
            Application.Run "Solver.xlam!SolverReset"
            Application.Run "Solver.xlam!SolverOk", tjAlvo.Address, 3, 0, celTJ.Address
            Application.Run "Solver.xlam!SolverSolve", True
            Application.Calculate
        Else
            '--- 1. resolve a contraprestacao para zerar o VPL
            vplAlvo.GoalSeek Goal:=0, ChangingCell:=celCP
            Application.Calculate

            '--- 2. resolve a taxa de juros para zerar o ativo financeiro
            tjAlvo.GoalSeek Goal:=0, ChangingCell:=celTJ
            Application.Calculate
        End If

        rVPL = Abs(vplAlvo.Value)
        rTJ = Abs(tjAlvo.Value)

        Application.StatusBar = "Ciclo " & i & "   VPL: " & Format(rVPL, "0.0000") & _
                                "   TJ: " & Format(rTJ, "0.0000") & "   (Esc ou botao para parar)"
        DoEvents

        '--- usuario pediu para parar?
        If PararConvergencia Then
            interrompido = True
            Exit For
        End If

        '--- convergiu?
        If rVPL <= TOL_VPL And rTJ <= TOL_TJ Then
            convergiu = True
            Exit For
        End If

        '--- parou de melhorar? evita girar a toa
        If rVPL >= rVPLant And rTJ >= rTJant Then
            estagnou = True
            Exit For
        End If

        rVPLant = rVPL
        rTJant = rTJ
    Next i

    tempo = Format((Timer - startTime) / 86400, "hh:mm:ss")

    '--- historico
    ws.Range("B60:B73").Value = ws.Range("B59:B72").Value
    ws.Range("B74").ClearContents

    Dim status As String
    If convergiu Then
        status = "CONVERGIU"
    ElseIf estagnou Then
        status = "ESTAGNOU"
    ElseIf interrompido Then
        status = "INTERROMPIDO PELO USUARIO"
    Else
        status = "MANUAL (limite " & maxCiclos & " ciclos)"
    End If

    Dim metodo As String
    metodo = IIf(usarSolver, "Solver", "GoalSeek")

    resultadoMacro.Value = "CPTJCV: " & status & " em " & ciclos & " ciclos (" & metodo & "), " & tempo & _
                           " | VPL " & Format(rVPL, "0.000000") & _
                           " | TJ " & Format(rTJ, "0.000000") & _
                           " - " & Format(Now, "dd/mm/yyyy hh:mm:ss")

Finalizar:
    Application.MaxChange = maxChangeAnt
    Application.MaxIterations = maxIterAnt
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
    Application.Calculate
    Beep

    If Not convergiu And Not interrompido And Err.Number = 0 Then
        MsgBox "Nao convergiu dentro da tolerancia." & vbCrLf & vbCrLf & _
               "Residuo VPL: " & rVPL & vbCrLf & _
               "Residuo TJ:  " & rTJ & vbCrLf & vbCrLf & _
               "Veja o historico em B59.", vbExclamation
    End If
    Exit Sub

ErrorHandler:
    Application.MaxChange = maxChangeAnt
    Application.MaxIterations = maxIterAnt
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
    MsgBox "Ocorreu um erro: " & Err.Description, vbExclamation
End Sub
