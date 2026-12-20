Attribute VB_Name = "CalculoCP_TJ"
Option Explicit
'====================================================================
' Calibracao da contraprestacao (CP) e da taxa de juros do ativo
' financeiro (TJ) na aba Resultados.
'
'   CP: ajusta H41 ate o VPL (D45) ser zero.
'   TJ: ajusta G41 ate o saldo final do ativo (D46) ser zero.
'   CP e TJ dependem uma da outra, por isso o metodo "e" alterna os dois.
'
' Se o layout mudar, ajuste SOMENTE as constantes abaixo.
' Cada rodada grava uma linha no historico (B59, o mais novo em cima).
'
' Macros (Alt+F8):
'   CALC_CPeTJ_GS  CP e TJ por Atingir Meta, ate 5 ciclos (a mais usada)
'   CALC_CP_GS     so CP por Atingir Meta
'   CALC_TJ_GS     so TJ por Atingir Meta
'   CALC_CPeTJ_SV  CP e TJ juntas por Solver
'   CALC_CP_SV     so CP por Solver
'   CALC_TJ_SV     so TJ por Solver
'
' O Solver e chamado por Application.Run, entao o projeto compila mesmo
' sem a referencia ao SOLVER.XLAM. Basta o suplemento Solver estar ativo.
'====================================================================

Private Const ABA_RESULTADOS As String = "Resultados"
Private Const CEL_MODO As String = "H37"           'modo da planilha (recebe o valor de CEL_MODO_OPCAO)
Private Const CEL_MODO_OPCAO As String = "F59"     'opcao "Calculo"
Private Const CEL_VPL As String = "D45"            'VPL alvo
Private Const CEL_CP As String = "H41"             'contraprestacao do cenario
Private Const CEL_SALDO As String = "D46"          'saldo final do ativo financeiro (TJ alvo)
Private Const CEL_TJ As String = "G41"             'taxa de juros do ativo financeiro
Private Const HIST_COL As String = "B"             'coluna do historico
Private Const HIST_PRIMEIRA As Long = 59           'linha do registro mais novo
Private Const HIST_ULTIMA As Long = 73             'linha do registro mais antigo (15 registros)
Private Const TOLERANCIA As Double = 0.01          'residuo aceito em VPL e saldo
Private Const CICLOS_PADRAO As Long = 5

Private Enum Metodo
    mGoalSeek = 1
    mSolver = 2
    mSolverConjunto = 3
End Enum

'--- Macros publicas ------------------------------------------------

Public Sub CALC_CPeTJ_GS()
    Calibrar "CP+TJ-GS", True, True, mGoalSeek, CICLOS_PADRAO
End Sub

Public Sub CALC_CP_GS()
    Calibrar "CP-GS", True, False, mGoalSeek, 1
End Sub

Public Sub CALC_TJ_GS()
    Calibrar "TJ-GS", False, True, mGoalSeek, 1
End Sub

Public Sub CALC_CPeTJ_SV()
    Calibrar "CP+TJ-SV", True, True, mSolverConjunto, 1
End Sub

Public Sub CALC_CP_SV()
    Calibrar "CP-SV", True, False, mSolver, 1
End Sub

Public Sub CALC_TJ_SV()
    Calibrar "TJ-SV", False, True, mSolver, 1
End Sub

'--- Para uso de outras macros (ex.: CenariosWACC) -------------------
' Calibra CP e TJ por Atingir Meta na aba informada, sem mexer no
' historico nem no modo da planilha. Devolve False se algum ajuste
' nao convergiu.
Public Function ZerarVPLeTJ(ws As Worksheet, Optional ByVal ciclos As Long = CICLOS_PADRAO) As Boolean
    Dim i As Long
    ZerarVPLeTJ = True
    For i = 1 To ciclos
        If Not ws.Range(CEL_VPL).GoalSeek(Goal:=0, ChangingCell:=ws.Range(CEL_CP)) Then ZerarVPLeTJ = False
        If Not ws.Range(CEL_SALDO).GoalSeek(Goal:=0, ChangingCell:=ws.Range(CEL_TJ)) Then ZerarVPLeTJ = False
        If Abs(ws.Range(CEL_VPL).Value2) <= TOLERANCIA And Abs(ws.Range(CEL_SALDO).Value2) <= TOLERANCIA Then Exit For
    Next i
End Function

'--- Motor ----------------------------------------------------------

Private Sub Calibrar(ByVal rotulo As String, ByVal resolverCP As Boolean, ByVal resolverTJ As Boolean, _
                     ByVal how As Metodo, ByVal ciclos As Long)
    Dim ws As Worksheet, wsAtiva As Object
    Dim t0 As Double, i As Long, usados As Long
    Dim ok As Boolean, tela As Boolean
    Dim msg As String, tx As String, errNum As Long, errDesc As String

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(ABA_RESULTADOS)
    On Error GoTo 0
    If ws Is Nothing Then
        MsgBox "Nao achei a aba """ & ABA_RESULTADOS & """.", vbExclamation, rotulo
        Exit Sub
    End If

    tela = Application.ScreenUpdating
    Set wsAtiva = ActiveSheet
    On Error GoTo Falha

    ws.Range(CEL_MODO).Value = ws.Range(CEL_MODO_OPCAO).Value
    Application.ScreenUpdating = False
    If how <> mGoalSeek Then ws.Activate      'o Solver trabalha melhor na aba ativa
    t0 = Timer
    ok = True

    If how = mSolverConjunto Then
        usados = 1
        SolverReset
        SolverOk ws.Range(CEL_VPL).Address, 3, 0, ws.Range(CEL_CP).Address & "," & ws.Range(CEL_TJ).Address
        SolverAdd ws.Range(CEL_SALDO).Address, 2, "0"
        ok = SolverOkResultado(SolverSolve())
    Else
        For i = 1 To ciclos
            usados = i
            If resolverCP Then ok = Resolver(ws, CEL_VPL, CEL_CP, how) And ok
            If resolverTJ Then ok = Resolver(ws, CEL_SALDO, CEL_TJ, how) And ok
            Application.Calculate
            If ciclos > 1 And Convergiu(ws, resolverCP, resolverTJ) Then Exit For
        Next i
    End If

    Application.Calculate
    tx = "Resultado em " & Format(Decorrido(t0) / 86400, "hh:mm:ss") & " (" & usados & IIf(usados = 1, " ciclo", " ciclos") & ")"
    If resolverCP Then tx = tx & " | VPL " & Format(ws.Range(CEL_VPL).Value2, "0.000000")
    If resolverTJ Then tx = tx & " | Saldo " & Format(ws.Range(CEL_SALDO).Value2, "0.000000")
    If Not ok Then tx = tx & " | NAO CONVERGIU"
    GravarHistorico ws, rotulo & ": " & tx & " - " & Format(Now, "dd/mm/yyyy hh:mm:ss")

Saida:
    Application.ScreenUpdating = tela
    On Error Resume Next
    If how <> mGoalSeek Then wsAtiva.Activate
    On Error GoTo 0
    If errNum <> 0 Then
        MsgBox "Erro " & errNum & ": " & errDesc & IIf(how <> mGoalSeek, vbCrLf & vbCrLf & _
               "Se o Solver nao esta carregado: Arquivo > Opcoes > Suplementos > Gerenciar Suplementos do Excel > Solver.", ""), _
               vbExclamation, rotulo
    ElseIf Not ok Then
        MsgBox "O ajuste nao convergiu. Veja o historico em " & HIST_COL & HIST_PRIMEIRA & ".", vbExclamation, rotulo
    Else
        Beep
    End If
    Exit Sub

Falha:
    errNum = Err.Number
    errDesc = Err.Description
    ok = True
    Resume Saida
End Sub

Private Function Resolver(ws As Worksheet, ByVal celAlvo As String, ByVal celMuda As String, ByVal how As Metodo) As Boolean
    If how = mSolver Then
        SolverReset
        SolverOk ws.Range(celAlvo).Address, 3, 0, ws.Range(celMuda).Address
        Resolver = SolverOkResultado(SolverSolve())
    Else
        Resolver = ws.Range(celAlvo).GoalSeek(Goal:=0, ChangingCell:=ws.Range(celMuda))
    End If
End Function

Private Function Convergiu(ws As Worksheet, ByVal comCP As Boolean, ByVal comTJ As Boolean) As Boolean
    Convergiu = (Not comCP Or Abs(ws.Range(CEL_VPL).Value2) <= TOLERANCIA) And _
                (Not comTJ Or Abs(ws.Range(CEL_SALDO).Value2) <= TOLERANCIA)
End Function

'--- Solver via Application.Run (sem referencia ao suplemento) ------

Private Sub SolverReset()
    Application.Run "Solver.xlam!SolverReset"
End Sub

Private Sub SolverOk(ByVal setCell As String, ByVal tipo As Long, ByVal valorDe As Double, ByVal mudando As String)
    Application.Run "Solver.xlam!SolverOk", setCell, tipo, valorDe, mudando
End Sub

Private Sub SolverAdd(ByVal celula As String, ByVal relacao As Long, ByVal formula As String)
    Application.Run "Solver.xlam!SolverAdd", celula, relacao, formula
End Sub

Private Function SolverSolve() As Long
    SolverSolve = CLng(Application.Run("Solver.xlam!SolverSolve", True))
End Function

'Codigos do Solver: 0 a 2 = achou solucao; acima disso, falhou.
Private Function SolverOkResultado(ByVal codigo As Long) As Boolean
    SolverOkResultado = (codigo >= 0 And codigo <= 2)
End Function

'--- Apoio ----------------------------------------------------------

Private Sub GravarHistorico(ws As Worksheet, ByVal texto As String)
    ws.Range(HIST_COL & HIST_PRIMEIRA + 1 & ":" & HIST_COL & HIST_ULTIMA).Value = _
        ws.Range(HIST_COL & HIST_PRIMEIRA & ":" & HIST_COL & HIST_ULTIMA - 1).Value
    ws.Range(HIST_COL & HIST_ULTIMA + 1).ClearContents
    ws.Range(HIST_COL & HIST_PRIMEIRA).Value = texto
End Sub

Private Function Decorrido(ByVal t0 As Double) As Double
    Decorrido = Timer - t0
    If Decorrido < 0 Then Decorrido = Decorrido + 86400    'passou da meia-noite
End Function
