Attribute VB_Name = "PreparoParaEnvio"
Option Explicit
'====================================================================
' Deixa a pasta de trabalho pronta para enviar ou guardar.
'
'   TudoNoA1_Zoom100                 cada aba: A1 selecionada, rolagem no
'                                    topo, zoom 100%; termina na 1a aba
'   TudoNoA1_Zoom100_MantemAbaAtiva  o mesmo, mas volta para a aba em que voce estava
'   ChecklistEnvioExcel              relatorio rapido (abas ocultas, vinculos,
'                                    erros, calculo manual, autor); oferece TudoNoA1
'   SalvarCopiaDatada                grava uma copia com data e hora no nome,
'                                    sem trocar o arquivo aberto
'
' Funcionam em qualquer pasta de trabalho (ActiveWorkbook), inclusive a
' partir de um suplemento (.xlam).
'====================================================================

Public Sub TudoNoA1_Zoom100()
    PrepararAbas True
End Sub

Public Sub TudoNoA1_Zoom100_MantemAbaAtiva()
    PrepararAbas False
End Sub

Private Sub PrepararAbas(ByVal irParaPrimeira As Boolean)
    Dim wb As Workbook, sh As Object, wsOriginal As Object, primeira As Object
    Dim feitas As Long, ocultas As Long, falhas As Long, lista As String
    Dim tela As Boolean, eventos As Boolean

    If ActiveWorkbook Is Nothing Then Exit Sub
    Set wb = ActiveWorkbook
    Set wsOriginal = wb.ActiveSheet
    tela = Application.ScreenUpdating
    eventos = Application.EnableEvents
    On Error GoTo Falha
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    For Each sh In wb.Sheets
        If sh.Visible <> xlSheetVisible Then
            ocultas = ocultas + 1
        Else
            If primeira Is Nothing Then Set primeira = sh
            If Not AjustarAba(sh) Then
                falhas = falhas + 1
                lista = lista & "   " & sh.Name & vbCrLf
            Else
                feitas = feitas + 1
            End If
        End If
    Next sh

    If irParaPrimeira Then
        If Not primeira Is Nothing Then primeira.Select
    Else
        wsOriginal.Select
    End If

Saida:
    Application.EnableEvents = eventos
    Application.ScreenUpdating = tela
    Dim msg As String
    msg = feitas & " aba(s) ajustada(s): A1 e zoom 100%."
    If ocultas > 0 Then msg = msg & vbCrLf & ocultas & " aba(s) oculta(s) nao foram tocadas."
    If falhas > 0 Then msg = msg & vbCrLf & vbCrLf & "Nao consegui ajustar:" & vbCrLf & lista
    Application.StatusBar = msg
    MsgBox msg, IIf(falhas > 0, vbExclamation, vbInformation), "Tudo no A1"
    Application.StatusBar = False
    Exit Sub

Falha:
    MsgBox "Erro " & Err.Number & ": " & Err.Description, vbExclamation, "Tudo no A1"
    Resume Saida
End Sub

'Devolve False quando a aba nao aceitou (ex.: protegida sem permitir selecionar).
Private Function AjustarAba(sh As Object) As Boolean
    On Error GoTo Falha
    sh.Select                                  'Select (nao Activate) desagrupa abas agrupadas
    ActiveWindow.Zoom = 100
    If TypeName(sh) = "Worksheet" Then
        Application.Goto sh.Range("A1"), True  'seleciona A1 e rola para o topo
        With ActiveWindow
            If .FreezePanes Then
                .ScrollRow = .SplitRow + 1
                .ScrollColumn = .SplitColumn + 1
            Else
                .ScrollRow = 1
                .ScrollColumn = 1
            End If
        End With
        sh.Range("A1").Select
    End If
    AjustarAba = True
    Exit Function
Falha:
    AjustarAba = False
End Function

'--- Relatorio rapido antes de enviar -------------------------------

Public Sub ChecklistEnvioExcel()
    Dim wb As Workbook, sh As Object, ws As Worksheet
    Dim ocultas As String, muitoOcultas As String, nErros As Long, nLinks As Long
    Dim v As Variant, msg As String, autor As String, ultimo As String
    Dim rng As Range

    If ActiveWorkbook Is Nothing Then Exit Sub
    Set wb = ActiveWorkbook
    For Each sh In wb.Sheets
        If sh.Visible = xlSheetHidden Then ocultas = ocultas & "   " & sh.Name & vbCrLf
        If sh.Visible = xlSheetVeryHidden Then muitoOcultas = muitoOcultas & "   " & sh.Name & vbCrLf
    Next sh
    For Each ws In wb.Worksheets
        Set rng = Nothing
        On Error Resume Next
        Set rng = ws.UsedRange.SpecialCells(xlCellTypeFormulas, xlErrors)
        If Not rng Is Nothing Then nErros = nErros + rng.CountLarge
        Set rng = Nothing
        Set rng = ws.UsedRange.SpecialCells(xlCellTypeConstants, xlErrors)
        If Not rng Is Nothing Then nErros = nErros + rng.CountLarge
        On Error GoTo 0
    Next ws
    On Error Resume Next
    v = wb.LinkSources(xlExcelLinks)
    If Not IsEmpty(v) Then nLinks = UBound(v) - LBound(v) + 1
    autor = wb.BuiltinDocumentProperties("Author").Value
    ultimo = wb.BuiltinDocumentProperties("Last Author").Value
    On Error GoTo 0

    msg = "Arquivo: " & wb.Name & vbCrLf & vbCrLf
    msg = msg & "Calculo: " & IIf(Application.Calculation = xlCalculationAutomatic, "automatico", "MANUAL (confira se os numeros estao atualizados)") & vbCrLf
    msg = msg & "Celulas com erro (#REF!, #DIV/0! etc.): " & nErros & vbCrLf
    msg = msg & "Vinculos externos: " & nLinks & vbCrLf
    msg = msg & "Autor: " & IIf(Len(autor) = 0, "(vazio)", autor) & "   Ultimo a salvar: " & IIf(Len(ultimo) = 0, "(vazio)", ultimo) & vbCrLf
    If Len(ocultas) > 0 Then msg = msg & vbCrLf & "Abas ocultas:" & vbCrLf & ocultas
    If Len(muitoOcultas) > 0 Then msg = msg & vbCrLf & "Abas MUITO ocultas:" & vbCrLf & muitoOcultas
    msg = msg & vbCrLf & "Rodar 'Tudo no A1, zoom 100%' agora?"

    If MsgBox(msg, vbYesNo + IIf(nErros > 0 Or nLinks > 0, vbExclamation, vbQuestion), "Checklist de envio") = vbYes Then
        PrepararAbas True
    End If
End Sub

'--- Copia datada ---------------------------------------------------

Public Sub SalvarCopiaDatada()
    Dim wb As Workbook, base As String, ext As String, pasta As String
    Dim sugestao As Variant, destino As Variant, p As Long

    If ActiveWorkbook Is Nothing Then Exit Sub
    Set wb = ActiveWorkbook
    If Len(wb.Path) = 0 Then
        MsgBox "Salve o arquivo uma vez antes de fazer a copia.", vbExclamation, "Copia datada"
        Exit Sub
    End If
    p = InStrRev(wb.Name, ".")
    If p > 0 Then
        base = Left$(wb.Name, p - 1)
        ext = Mid$(wb.Name, p)
    Else
        base = wb.Name
    End If
    pasta = wb.Path
    If Left$(pasta, 4) = "http" Then pasta = Application.DefaultFilePath     'nuvem: sugere a pasta padrao

    sugestao = pasta & "\" & base & "_" & Format(Now, "yymmdd_hhnn") & ext
    destino = Application.GetSaveAsFilename(InitialFileName:=sugestao, _
              FileFilter:="Mesmo formato (*" & ext & "),*" & ext, Title:="Salvar copia datada")
    If VarType(destino) = vbBoolean Then Exit Sub                       'cancelou
    On Error GoTo Falha
    wb.SaveCopyAs CStr(destino)
    MsgBox "Copia gravada (o arquivo aberto continua o mesmo):" & vbCrLf & vbCrLf & destino, vbInformation, "Copia datada"
    Exit Sub
Falha:
    MsgBox "Nao consegui gravar a copia: " & Err.Description, vbExclamation, "Copia datada"
End Sub
