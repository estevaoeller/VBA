Attribute VB_Name = "FerramentasVBA"
Option Explicit
'====================================================================
' Guarda e restaura as macros de uma pasta de trabalho.
'
'   ExportarModulosVBA  grava cada modulo (.bas/.cls/.frm) da pasta de trabalho
'                       ativa em uma pasta que voce escolhe. O Excel ja grava
'                       em ANSI (cp1252) com CRLF, o formato que o repositorio
'                       usa. Rode antes de qualquer coisa arriscada, e depois
'                       de mexer nas macros, para versionar no GitHub.
'   ImportarModulosVBA  traz para a pasta de trabalho ativa todos os .bas/.cls
'                       de uma pasta; modulo com o mesmo nome e SUBSTITUIDO
'                       (a macro que estiver rodando nao pode ser substituida).
'
' Exige, no Excel: Arquivo > Opcoes > Central de Confiabilidade > Configuracoes
' da Central de Confiabilidade > Configuracoes de Macro > "Confiar no acesso ao
' modelo de objeto do projeto do VBA". O codigo usa ligacao tardia: nao precisa
' de referencia a "Microsoft Visual Basic for Applications Extensibility".
'====================================================================

Private Const VBEXT_STD As Long = 1
Private Const VBEXT_CLASS As Long = 2
Private Const VBEXT_FORM As Long = 3
Private Const VBEXT_DOC As Long = 100

Public Sub ExportarModulosVBA()
    Dim wb As Workbook, proj As Object, comp As Object
    Dim pasta As String, caminho As String, ext As String
    Dim n As Long, lista As String

    If ActiveWorkbook Is Nothing Then Exit Sub
    Set wb = ActiveWorkbook
    If Not AbrirProjeto(wb, proj) Then Exit Sub

    pasta = EscolherPasta("Pasta para gravar os modulos de " & wb.Name)
    If Len(pasta) = 0 Then Exit Sub

    For Each comp In proj.VBComponents
        ext = ""
        Select Case comp.Type
            Case VBEXT_STD: ext = ".bas"
            Case VBEXT_CLASS: ext = ".cls"
            Case VBEXT_FORM: ext = ".frm"
            Case VBEXT_DOC
                If comp.CodeModule.CountOfLines > 0 Then ext = ".cls"      'aba/ThisWorkbook com codigo
        End Select
        If Len(ext) > 0 Then
            caminho = pasta & "\" & comp.Name & ext
            If Len(Dir(caminho)) > 0 Then
                If MsgBox("Ja existe " & comp.Name & ext & " na pasta. Substituir?", vbYesNo + vbQuestion, "Exportar modulos") = vbNo Then GoTo Proximo
            End If
            comp.Export caminho
            n = n + 1
            lista = lista & "   " & comp.Name & ext & "  (" & comp.CodeModule.CountOfLines & " linhas)" & vbCrLf
        End If
Proximo:
    Next comp
    MsgBox n & " modulo(s) gravado(s) em:" & vbCrLf & pasta & vbCrLf & vbCrLf & lista, vbInformation, "Exportar modulos"
End Sub

Public Sub ImportarModulosVBA()
    Dim wb As Workbook, proj As Object, pasta As String, arq As String
    Dim nomes As Collection, nome As Variant, nomeMod As String
    Dim existente As Object, msg As String, n As Long

    If ActiveWorkbook Is Nothing Then Exit Sub
    Set wb = ActiveWorkbook
    If Not AbrirProjeto(wb, proj) Then Exit Sub

    pasta = EscolherPasta("Pasta com os modulos (.bas/.cls) para importar em " & wb.Name)
    If Len(pasta) = 0 Then Exit Sub

    Set nomes = New Collection
    arq = Dir(pasta & "\*.bas")
    Do While Len(arq) > 0
        nomes.Add arq
        arq = Dir()
    Loop
    arq = Dir(pasta & "\*.cls")
    Do While Len(arq) > 0
        nomes.Add arq
        arq = Dir()
    Loop
    If nomes.Count = 0 Then
        MsgBox "Nao ha arquivos .bas ou .cls nessa pasta.", vbExclamation, "Importar modulos"
        Exit Sub
    End If

    For Each nome In nomes
        msg = msg & "   " & nome & IIf(ExisteModulo(proj, ModuloDe(CStr(nome))), "   (substitui o atual)", "") & vbCrLf
    Next nome
    If MsgBox("Importar em " & wb.Name & ":" & vbCrLf & vbCrLf & msg & vbCrLf & "Continuar?", vbYesNo + vbQuestion, "Importar modulos") = vbNo Then Exit Sub

    On Error GoTo Falha
    For Each nome In nomes
        nomeMod = ModuloDe(CStr(nome))
        If ExisteModulo(proj, nomeMod) Then
            Set existente = proj.VBComponents(nomeMod)
            proj.VBComponents.Remove existente
        End If
        proj.VBComponents.Import pasta & "\" & nome
        n = n + 1
    Next nome
    MsgBox n & " modulo(s) importado(s). Salve o arquivo como .xlsm/.xlam para guardar.", vbInformation, "Importar modulos"
    Exit Sub
Falha:
    MsgBox "Parou em " & nome & ": " & Err.Description & vbCrLf & vbCrLf & "Importados antes do erro: " & n, vbExclamation, "Importar modulos"
End Sub

'--- Apoio ----------------------------------------------------------

Private Function AbrirProjeto(wb As Workbook, ByRef proj As Object) As Boolean
    On Error Resume Next
    Set proj = wb.VBProject
    If Err.Number <> 0 Or proj Is Nothing Then
        MsgBox "O Excel nao deixou acessar o projeto VBA." & vbCrLf & vbCrLf & _
               "Ligue: Arquivo > Opcoes > Central de Confiabilidade > Configuracoes da Central de " & _
               "Confiabilidade > Configuracoes de Macro > Confiar no acesso ao modelo de objeto do projeto do VBA.", _
               vbExclamation, "Modulos VBA"
        Exit Function
    End If
    On Error GoTo 0
    If proj.Protection = 1 Then
        MsgBox "O projeto VBA esta protegido por senha. Desproteja antes.", vbExclamation, "Modulos VBA"
        Exit Function
    End If
    AbrirProjeto = True
End Function

Private Function EscolherPasta(ByVal titulo As String) As String
    With Application.FileDialog(4)          '4 = msoFileDialogFolderPicker
        .Title = titulo
        If .Show = -1 Then EscolherPasta = .SelectedItems(1)
    End With
End Function

Private Function ModuloDe(ByVal arquivo As String) As String
    ModuloDe = Left$(arquivo, InStrRev(arquivo, ".") - 1)
End Function

Private Function ExisteModulo(proj As Object, ByVal nome As String) As Boolean
    Dim comp As Object
    For Each comp In proj.VBComponents
        If StrComp(comp.Name, nome, vbTextCompare) = 0 Then
            ExisteModulo = True
            Exit Function
        End If
    Next comp
End Function
