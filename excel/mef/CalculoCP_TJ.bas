Attribute VB_Name = "CalculoCP_TJ"
Sub VPLZERO()
Attribute VPLZERO.VB_ProcData.VB_Invoke_Func = " \n14"
'

    Range("D45").GoalSeek Goal:=0, ChangingCell:=Range("h41")

    Range("D37").GoalSeek Goal:=0, ChangingCell:=Range("g41")

End Sub



Sub CALC_CP_GS()
    ' Definir a planilha de trabalho
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Resultados")

    ' Definir as células de trabalho como variáveis
    Dim modoDaPlanilha As Range:         Set modoDaPlanilha = ws.Range("H37")
    Dim modoPlanilhaOpcao As Range:      Set modoPlanilhaOpcao = ws.Range("F59")
    
    Dim vplAlvo As Range:                Set vplAlvo = ws.Range("D45")
    Dim contraprestacaoCenario As Range: Set contraprestacaoCenario = ws.Range("H41")
    
    Dim tjAlvo As Range:                 Set tjAlvo = ws.Range("D46")
    Dim txjurosatvfinCenario As Range:   Set txjurosatvfinCenario = ws.Range("G41")
    
    Dim resultadoMacro As Range:         Set resultadoMacro = ws.Range("B59")

    ' Mudar a planilha para o modo de cálculo
    modoDaPlanilha.Value = modoPlanilhaOpcao.Value

    ' Definir variáveis para apresentar o tempo e a data do cálculo
    Dim startTime As Double
    Dim MinutesElapsed As String
    Dim currentDateTime As Date
    Dim i As Integer

    ' Iniciar o temporizador
    startTime = Timer

    Application.ScreenUpdating = False
    On Error GoTo ErrorHandler

    ' Executar o Atingir Meta (Goal Seek) de forma iterativa para estabilizar os dois valores
    For i = 1 To 1
        vplAlvo.GoalSeek Goal:=0, ChangingCell:=contraprestacaoCenario
'       tjAlvo.GoalSeek Goal:=0, ChangingCell:=txjurosatvfinCenario
    Next i

    ' Determinar quanto tempo o código levou para ser executado
    MinutesElapsed = Format((Timer - startTime) / 86400, "hh:mm:ss")

    ' Obter a data e hora atual
    currentDateTime = Now

    ' Deslocar o histórico de resultados para baixo (mantendo 15 registros: de B59 até B73)
    ws.Range("B60:B73").Value = ws.Range("B59:B72").Value
    
    ' Limpa a 16ª posição (B74) caso algum dado tenha escapado
    ws.Range("B74").ClearContents

    ' Escrever o novo tempo de execução e a data na primeira célula de resultado (B59)
    resultadoMacro.Value = "CP-GS: Resultado em " & MinutesElapsed & " - " & Format(currentDateTime, "dd/mm/yyyy hh:mm:ss")

    ' Notificar o usuário com uma caixa de mensagem
    ' MsgBox "This code ran successfully on " & CurrentDate & " in " & MinutesElapsed & " minutes", vbInformation

    ws.Calculate
    Beep
    Application.Wait Now + TimeValue("00:00:01")

    Application.ScreenUpdating = True
    Exit Sub

ErrorHandler:
    ' Lidar com erros e garantir que a tela volte a atualizar
    Application.ScreenUpdating = True
    MsgBox "Ocorreu um erro: " & Err.Description, vbExclamation
End Sub




Sub CALC_TJ_GS()
    ' Definir a planilha de trabalho
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Resultados")

    ' Definir as células de trabalho como variáveis
    Dim modoDaPlanilha As Range:         Set modoDaPlanilha = ws.Range("H37")
    Dim modoPlanilhaOpcao As Range:      Set modoPlanilhaOpcao = ws.Range("F59")
    
    Dim vplAlvo As Range:                Set vplAlvo = ws.Range("D45")
    Dim contraprestacaoCenario As Range: Set contraprestacaoCenario = ws.Range("H41")
    
    Dim tjAlvo As Range:                 Set tjAlvo = ws.Range("D46")
    Dim txjurosatvfinCenario As Range:   Set txjurosatvfinCenario = ws.Range("G41")
    
    Dim resultadoMacro As Range:         Set resultadoMacro = ws.Range("B59")

    ' Mudar a planilha para o modo de cálculo
    modoDaPlanilha.Value = modoPlanilhaOpcao.Value

    ' Definir variáveis para apresentar o tempo e a data do cálculo
    Dim startTime As Double
    Dim MinutesElapsed As String
    Dim currentDateTime As Date
    Dim i As Integer

    ' Iniciar o temporizador
    startTime = Timer

    Application.ScreenUpdating = False
    On Error GoTo ErrorHandler

    ' Executar o Atingir Meta (Goal Seek) de forma iterativa para estabilizar os dois valores
    For i = 1 To 1
'        vplAlvo.GoalSeek Goal:=0, ChangingCell:=contraprestacaoCenario
       tjAlvo.GoalSeek Goal:=0, ChangingCell:=txjurosatvfinCenario
    Next i

    ' Determinar quanto tempo o código levou para ser executado
    MinutesElapsed = Format((Timer - startTime) / 86400, "hh:mm:ss")

    ' Obter a data e hora atual
    currentDateTime = Now

    ' Deslocar o histórico de resultados para baixo (mantendo 15 registros: de B59 até B73)
    ws.Range("B60:B73").Value = ws.Range("B59:B72").Value
    
    ' Limpa a 16ª posição (B74) caso algum dado tenha escapado
    ws.Range("B74").ClearContents

    ' Escrever o novo tempo de execução e a data na primeira célula de resultado (B59)
    resultadoMacro.Value = "TJ-GS: Resultado em " & MinutesElapsed & " - " & Format(currentDateTime, "dd/mm/yyyy hh:mm:ss")

    ' Notificar o usuário com uma caixa de mensagem
    ' MsgBox "This code ran successfully on " & CurrentDate & " in " & MinutesElapsed & " minutes", vbInformation

    ws.Calculate
    Beep
    Application.Wait Now + TimeValue("00:00:01")

    Application.ScreenUpdating = True
    Exit Sub

ErrorHandler:
    ' Lidar com erros e garantir que a tela volte a atualizar
    Application.ScreenUpdating = True
    MsgBox "Ocorreu um erro: " & Err.Description, vbExclamation
End Sub

Sub VPLZERO_SOLVER()


    ' Primeiro problema:
    ' Faz D45 = 0 alterando H41
    Application.Run "Solver.xlam!SolverReset"
    Application.Run "Solver.xlam!SolverOk", Range("D45"), 3, 0, Range("H41")
    Application.Run "Solver.xlam!SolverSolve", True

    ' Segundo problema:
    ' Faz D37 = 0 alterando G41
    Application.Run "Solver.xlam!SolverReset"
    Application.Run "Solver.xlam!SolverOk", Range("D37"), 3, 0, Range("G41")
    Application.Run "Solver.xlam!SolverSolve", True

End Sub


Sub CALC_CPeTJ_GS()
    ' Definir a planilha de trabalho
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Resultados")

    ' Definir as células de trabalho como variáveis
    Dim modoDaPlanilha As Range:         Set modoDaPlanilha = ws.Range("H37")
    Dim modoPlanilhaOpcao As Range:      Set modoPlanilhaOpcao = ws.Range("F59")
    
    Dim vplAlvo As Range:                Set vplAlvo = ws.Range("D45")
    Dim contraprestacaoCenario As Range: Set contraprestacaoCenario = ws.Range("H41")
    
    Dim tjAlvo As Range:                 Set tjAlvo = ws.Range("D46")
    Dim txjurosatvfinCenario As Range:   Set txjurosatvfinCenario = ws.Range("G41")
    
    Dim resultadoMacro As Range:         Set resultadoMacro = ws.Range("B59")

    ' Mudar a planilha para o modo de cálculo
    modoDaPlanilha.Value = modoPlanilhaOpcao.Value

    ' Definir variáveis para apresentar o tempo e a data do cálculo
    Dim startTime As Double
    Dim MinutesElapsed As String
    Dim currentDateTime As Date
    Dim i As Integer

    ' Iniciar o temporizador
    startTime = Timer

    Application.ScreenUpdating = False
    On Error GoTo ErrorHandler

    ' Executar o Atingir Meta (Goal Seek) de forma iterativa para estabilizar os dois valores
    For i = 1 To 5
        vplAlvo.GoalSeek Goal:=0, ChangingCell:=contraprestacaoCenario
        tjAlvo.GoalSeek Goal:=0, ChangingCell:=txjurosatvfinCenario
    Next i

    ' Determinar quanto tempo o código levou para ser executado
    MinutesElapsed = Format((Timer - startTime) / 86400, "hh:mm:ss")

    ' Obter a data e hora atual
    currentDateTime = Now

    ' Deslocar o histórico de resultados para baixo (mantendo 15 registros: de B59 até B73)
    ws.Range("B60:B73").Value = ws.Range("B59:B72").Value
    
    ' Limpa a 16ª posição (B74) caso algum dado tenha escapado
    ws.Range("B74").ClearContents

    ' Escrever o novo tempo de execução e a data na primeira célula de resultado (B59)
    resultadoMacro.Value = "CP+TJ-GS: Resultado em " & MinutesElapsed & " - " & Format(currentDateTime, "dd/mm/yyyy hh:mm:ss")

    ' Notificar o usuário com uma caixa de mensagem
    ' MsgBox "This code ran successfully on " & CurrentDate & " in " & MinutesElapsed & " minutes", vbInformation

    ws.Calculate
    Beep
    Application.Wait Now + TimeValue("00:00:01")

    Application.ScreenUpdating = True
    Exit Sub

ErrorHandler:
    ' Lidar com erros e garantir que a tela volte a atualizar
    Application.ScreenUpdating = True
    MsgBox "Ocorreu um erro: " & Err.Description, vbExclamation
End Sub






Sub CALC_CPeTJ_SV()
    ' Calcula a contraprestação e a taxa de juros simultaneamente usando o Solver, buscando um VPL de zero e uma TJ de zero. O resultado é registrado com o tempo de execução e a data.
    ' USa o Solver para encontrar a solução ótima, considerando as interdependências entre as variáveis, o que pode levar a um resultado mais preciso e eficiente em comparação com o Goal Seek iterativo.
    'Definir a planilha de trabalho
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Resultados")

    ' Definir as células de trabalho como variáveis
    Dim modoDaPlanilha As Range:         Set modoDaPlanilha = ws.Range("H37")
    Dim modoPlanilhaOpcao As Range:      Set modoPlanilhaOpcao = ws.Range("F59")
    
    Dim vplAlvo As Range:                Set vplAlvo = ws.Range("D45")
    Dim contraprestacaoCenario As Range: Set contraprestacaoCenario = ws.Range("H41")
    
    Dim tjAlvo As Range:                 Set tjAlvo = ws.Range("D46")
    Dim txjurosatvfinCenario As Range:   Set txjurosatvfinCenario = ws.Range("G41")
    
    Dim resultadoMacro As Range:         Set resultadoMacro = ws.Range("B59")

    ' Mudar a planilha para o modo de cálculo
    modoDaPlanilha.Value = modoPlanilhaOpcao.Value

    ' Definir variáveis para apresentar o tempo e a data do cálculo
    Dim startTime As Double
    Dim MinutesElapsed As String
    Dim currentDateTime As Date

    ' Iniciar o temporizador
    startTime = Timer

    Application.ScreenUpdating = False
    On Error GoTo ErrorHandler

    ' O Solver funciona de forma mais confiável na planilha ativa
    ws.Activate
    
    ' Executar o Solver para encontrar as duas variáveis simultaneamente
    SolverReset
    ' Define o objetivo principal: vplAlvo = 0, mudando as duas células de cenário
    SolverOk SetCell:=vplAlvo.Address, MaxMinVal:=3, ValueOf:=0, ByChange:=contraprestacaoCenario.Address & "," & txjurosatvfinCenario.Address
    ' Adiciona a restrição: tjAlvo = 0
    SolverAdd CellRef:=tjAlvo.Address, Relation:=2, FormulaText:="0"
    ' Resolve sem exibir a caixa de diálogo do Solver
    SolverSolve UserFinish:=True

    ' Determinar quanto tempo o código levou para ser executado
    MinutesElapsed = Format((Timer - startTime) / 86400, "hh:mm:ss")

    ' Obter a data e hora atual
    currentDateTime = Now

    ' Deslocar o histórico de resultados para baixo (mantendo 15 registros: de B59 até B73)
    ws.Range("B60:B73").Value = ws.Range("B59:B72").Value
    
    ' Limpa a 16ª posição (B74) caso algum dado tenha escapado
    ws.Range("B74").ClearContents

    ' Escrever o novo tempo de execução e a data na primeira célula de resultado (B59)
    resultadoMacro.Value = "CP+TJ-SV: Resultado em " & MinutesElapsed & " - " & Format(currentDateTime, "dd/mm/yyyy hh:mm:ss")

    ' Notificar o usuário com uma caixa de mensagem
    ' MsgBox "This code ran successfully on " & CurrentDate & " in " & MinutesElapsed & " minutes", vbInformation

    ws.Calculate
    Beep
    Application.Wait Now + TimeValue("00:00:01")

    Application.ScreenUpdating = True
    Exit Sub

ErrorHandler:
    ' Lidar com erros e garantir que a tela volte a atualizar
    Application.ScreenUpdating = True
    MsgBox "Ocorreu um erro: " & Err.Description, vbExclamation
End Sub




Sub CALC_CP_SV()
    ' Definir a planilha de trabalho
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Resultados")

    ' Definir as células de trabalho como variáveis
    Dim modoDaPlanilha As Range:         Set modoDaPlanilha = ws.Range("H37")
    Dim modoPlanilhaOpcao As Range:      Set modoPlanilhaOpcao = ws.Range("F59")
    Dim vplAlvo As Range:                Set vplAlvo = ws.Range("D45")
    Dim contraprestacaoCenario As Range: Set contraprestacaoCenario = ws.Range("H41")
    Dim resultadoMacro As Range:         Set resultadoMacro = ws.Range("B59")

    ' Mudar a planilha para o modo de cálculo
    modoDaPlanilha.Value = modoPlanilhaOpcao.Value

    ' Definir variáveis para apresentar o tempo e a data do cálculo
    Dim startTime As Double
    Dim MinutesElapsed As String
    Dim currentDateTime As Date

    ' Iniciar o temporizador
    startTime = Timer

    Application.ScreenUpdating = False
    On Error GoTo ErrorHandler

    ' O Solver funciona de forma mais confiável na planilha ativa
    ws.Activate

    ' Executar o Solver para encontrar a contraprestação que zera o VPL
    SolverReset
    SolverOk SetCell:=vplAlvo.Address, MaxMinVal:=3, ValueOf:=0, ByChange:=contraprestacaoCenario.Address
    SolverSolve UserFinish:=True


    ' Determinar quanto tempo o código levou para ser executado
    MinutesElapsed = Format((Timer - startTime) / 86400, "hh:mm:ss")

    ' Obter a data e hora atual
    currentDateTime = Now

    ' Deslocar o histórico de resultados para baixo (mantendo 15 registros: de B59 até B73)
    ws.Range("B60:B73").Value = ws.Range("B59:B72").Value
    
    ' Limpa a 16ª posição (B74) caso algum dado tenha escapado
    ws.Range("B74").ClearContents

    ' Escrever o novo tempo de execução e a data na primeira célula de resultado (B59)
    resultadoMacro.Value = "CP-SV: Resultado em " & MinutesElapsed & " - " & Format(currentDateTime, "dd/mm/yyyy hh:mm:ss")

    ' Notificar o usuário com uma caixa de mensagem
    ' MsgBox "This code ran successfully on " & CurrentDate & " in " & MinutesElapsed & " minutes", vbInformation

    ws.Calculate
    Beep
    Application.Wait Now + TimeValue("00:00:01")

    Application.ScreenUpdating = True
    Exit Sub

ErrorHandler:
    ' Lidar com erros e garantir que a tela volte a atualizar
    Application.ScreenUpdating = True
    MsgBox "Ocorreu um erro: " & Err.Description, vbExclamation
End Sub



Sub CALC_TJ_SV()
    ' Definir a planilha de trabalho
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Resultados")

    ' Definir as células de trabalho como variáveis
    Dim modoDaPlanilha As Range:         Set modoDaPlanilha = ws.Range("H37")
    Dim modoPlanilhaOpcao As Range:      Set modoPlanilhaOpcao = ws.Range("F59")
    Dim tjAlvo As Range:                 Set tjAlvo = ws.Range("D46")
    Dim txjurosatvfinCenario As Range:   Set txjurosatvfinCenario = ws.Range("G41")
    Dim resultadoMacro As Range:         Set resultadoMacro = ws.Range("B59")

    ' Mudar a planilha para o modo de cálculo
    modoDaPlanilha.Value = modoPlanilhaOpcao.Value

    ' Definir variáveis para apresentar o tempo e a data do cálculo
    Dim startTime As Double
    Dim MinutesElapsed As String
    Dim currentDateTime As Date

    ' Iniciar o temporizador
    startTime = Timer

    Application.ScreenUpdating = False
    On Error GoTo ErrorHandler

    ' O Solver funciona de forma mais confiável na planilha ativa
    ws.Activate

    ' Executar o Solver para encontrar a TJ que zera o Ativo Financeiro
    SolverReset
    SolverOk SetCell:=tjAlvo.Address, MaxMinVal:=3, ValueOf:=0, ByChange:=txjurosatvfinCenario.Address
    SolverSolve UserFinish:=True


    ' Determinar quanto tempo o código levou para ser executado
    MinutesElapsed = Format((Timer - startTime) / 86400, "hh:mm:ss")

    ' Obter a data e hora atual
    currentDateTime = Now

    ' Deslocar o histórico de resultados para baixo (mantendo 15 registros: de B59 até B73)
    ws.Range("B60:B73").Value = ws.Range("B59:B72").Value
    
    ' Limpa a 16ª posição (B74) caso algum dado tenha escapado
    ws.Range("B74").ClearContents

    ' Escrever o novo tempo de execução e a data na primeira célula de resultado (B59)
    resultadoMacro.Value = "TJ-SV: Resultado em " & MinutesElapsed & " - " & Format(currentDateTime, "dd/mm/yyyy hh:mm:ss")

    ' Notificar o usuário com uma caixa de mensagem
    ' MsgBox "This code ran successfully on " & CurrentDate & " in " & MinutesElapsed & " minutes", vbInformation

    ws.Calculate
    Beep
    Application.Wait Now + TimeValue("00:00:01")

    Application.ScreenUpdating = True
    Exit Sub

ErrorHandler:
    ' Lidar com erros e garantir que a tela volte a atualizar
    Application.ScreenUpdating = True
    MsgBox "Ocorreu um erro: " & Err.Description, vbExclamation
End Sub
