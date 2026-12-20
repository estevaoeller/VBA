Attribute VB_Name = "FerramentasSelecao"
Option Explicit
'====================================================================
' Atalhos para a selecao atual. Pense em colocar as de uso diario na
' Barra de Ferramentas de Acesso Rapido (Alt+1, Alt+2...).
'
'   ConverterEmValores     troca formulas da selecao pelos valores (pede confirmacao,
'                          porque o Excel nao desfaz macro)
'   CopiarEnderecoCompleto copia para a area de transferencia  Resultados!H41
'                          (com aspas simples se o nome da aba tiver espaco)
'   EscalaUnidade / EscalaMil / EscalaMilhoes / EscalaCiclar
'                          formato de numero em R$, R$ mil ou R$ milhoes SEM mudar o
'                          valor da celula (so a exibicao). Negativo entre parenteses,
'                          zero como "-".
'====================================================================

Private Const FMT_UNIDADE As String = "#,##0_);(#,##0);""-""_)"
Private Const FMT_MIL As String = "#,##0,_);(#,##0,);""-""_)"
Private Const FMT_MILHOES As String = "#,##0.0,,_);(#,##0.0,,);""-""_)"

Public Sub ConverterEmValores()
    Dim rng As Range
    If TypeName(Selection) <> "Range" Then
        MsgBox "Selecione celulas.", vbExclamation, "Converter em valores"
        Exit Sub
    End If
    Set rng = Selection
    If MsgBox("Trocar as formulas de " & rng.Address(False, False) & " (" & rng.CountLarge & " celulas) pelos valores?" & _
              vbCrLf & vbCrLf & "Isso nao pode ser desfeito com Ctrl+Z.", vbYesNo + vbExclamation, "Converter em valores") = vbNo Then Exit Sub
    On Error GoTo Falha
    rng.Value2 = rng.Value2
    Exit Sub
Falha:
    MsgBox "Nao consegui converter: " & Err.Description & vbCrLf & "(formula matricial ou celula mesclada na selecao?)", vbExclamation, "Converter em valores"
End Sub

Public Sub CopiarEnderecoCompleto()
    Dim rng As Range, ender As String, aba As String, dados As Object
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set rng = Selection
    aba = rng.Worksheet.Name
    If aba Like "*[!A-Za-z0-9_]*" Or aba Like "[0-9]*" Then aba = "'" & Replace(aba, "'", "''") & "'"
    ender = aba & "!" & rng.Address(False, False)
    On Error Resume Next
    Set dados = CreateObject("new:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")      'MSForms.DataObject
    dados.SetText ender
    dados.PutInClipboard
    If Err.Number <> 0 Then
        Err.Clear
        CreateObject("WScript.Shell").Run "cmd /c <nul set /p=""" & ender & """| clip", 0, True   'alternativa
        If Err.Number <> 0 Then
            On Error GoTo 0
            InputBox "Nao consegui usar a area de transferencia. Copie daqui:", "Endereco", ender
            Exit Sub
        End If
    End If
    On Error GoTo 0
    Application.StatusBar = "Copiado: " & ender
End Sub

Public Sub EscalaUnidade()
    AplicarEscala FMT_UNIDADE
End Sub

Public Sub EscalaMil()
    AplicarEscala FMT_MIL
End Sub

Public Sub EscalaMilhoes()
    AplicarEscala FMT_MILHOES
End Sub

'Alterna Unidade > Mil > Milhoes > Unidade, a partir do formato da primeira celula.
Public Sub EscalaCiclar()
    If TypeName(Selection) <> "Range" Then Exit Sub
    Select Case Selection.Cells(1).NumberFormat
        Case FMT_UNIDADE: AplicarEscala FMT_MIL
        Case FMT_MIL: AplicarEscala FMT_MILHOES
        Case Else: AplicarEscala FMT_UNIDADE
    End Select
End Sub

Private Sub AplicarEscala(ByVal formato As String)
    If TypeName(Selection) <> "Range" Then
        MsgBox "Selecione celulas.", vbExclamation, "Escala"
        Exit Sub
    End If
    Selection.NumberFormat = formato
    Application.StatusBar = "Formato: " & IIf(formato = FMT_UNIDADE, "unidade", IIf(formato = FMT_MIL, "em mil", "em milhoes"))
End Sub
