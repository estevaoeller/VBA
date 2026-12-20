Attribute VB_Name = "PreparoParaEnvioWord"
Option Explicit
'====================================================================
' Antes de enviar um documento do Word.
'
'   AtualizarTodosOsCampos    atualiza sumario, listas de tabelas e figuras,
'                             referencias cruzadas, numeracao, cabecalhos e
'                             rodapes; avisa se sobrou "Erro! ..." no texto
'   ChecklistEnvioWord        relatorio rapido: alteracoes registradas,
'                             comentarios, autor, campos com erro; oferece
'                             atualizar os campos e ir para o inicio
'   InicioDoDocumento_Zoom100 cursor no inicio do documento e zoom 100%
'
' Nenhuma remove comentario nem aceita alteracao: so informa.
'====================================================================

Public Sub AtualizarTodosOsCampos()
    Dim n As Long, erros As Long
    n = AtualizarCampos()
    erros = ContarErrosDeCampo()
    MsgBox n & " campo(s) atualizado(s), incluindo sumarios, cabecalhos e rodapes." & _
           IIf(erros > 0, vbCrLf & vbCrLf & "ATENCAO: " & erros & " ocorrencia(s) de ""Erro!"" no texto (referencia perdida).", ""), _
           IIf(erros > 0, vbExclamation, vbInformation), "Campos"
End Sub

Public Sub ChecklistEnvioWord()
    Dim doc As Document, msg As String, autor As String, ultimo As String
    Dim nRev As Long, nCom As Long, erros As Long, resp As VbMsgBoxResult
    Set doc = ActiveDocument
    nRev = doc.Revisions.Count
    nCom = doc.Comments.Count
    erros = ContarErrosDeCampo()
    On Error Resume Next
    autor = doc.BuiltInDocumentProperties("Author").Value
    ultimo = doc.BuiltInDocumentProperties("Last Author").Value
    On Error GoTo 0

    msg = "Documento: " & doc.Name & vbCrLf & vbCrLf
    msg = msg & "Alteracoes registradas: " & nRev & IIf(nRev > 0, "   (ainda ha pendentes)", "") & vbCrLf
    msg = msg & "Comentarios: " & nCom & IIf(nCom > 0, "   (ainda ha comentarios)", "") & vbCrLf
    msg = msg & "Controle de alteracoes: " & IIf(doc.TrackRevisions, "LIGADO", "desligado") & vbCrLf
    msg = msg & "Campos com ""Erro!"": " & erros & vbCrLf
    msg = msg & "Autor: " & IIf(Len(autor) = 0, "(vazio)", autor) & "   Ultimo a salvar: " & IIf(Len(ultimo) = 0, "(vazio)", ultimo) & vbCrLf
    If InStr(1, autor & "|" & ultimo, "claude", vbTextCompare) > 0 Then
        msg = msg & vbCrLf & "ATENCAO: o autor do arquivo contem ""Claude"". Troque em Arquivo > Informacoes." & vbCrLf
    End If
    msg = msg & vbCrLf & "Atualizar todos os campos e ir para o inicio com zoom 100%?"
    resp = MsgBox(msg, vbYesNo + IIf(nRev + nCom + erros > 0, vbExclamation, vbQuestion), "Checklist de envio")
    If resp = vbYes Then
        AtualizarCampos
        InicioDoDocumento_Zoom100
    End If
End Sub

Public Sub InicioDoDocumento_Zoom100()
    Selection.HomeKey Unit:=wdStory
    On Error Resume Next
    ActiveWindow.View.Zoom.Percentage = 100
    ActiveWindow.ActivePane.View.Zoom.Percentage = 100
    On Error GoTo 0
End Sub

'--- Apoio ----------------------------------------------------------

Private Function AtualizarCampos() As Long
    Dim doc As Document, sr As Range, r As Range, toc As Object, n As Long
    Set doc = ActiveDocument
    For Each sr In doc.StoryRanges
        Set r = sr
        Do While Not r Is Nothing
            n = n + r.Fields.Count
            r.Fields.Update
            Set r = r.NextStoryRange
        Loop
    Next sr
    For Each toc In doc.TablesOfContents
        toc.Update
    Next toc
    For Each toc In doc.TablesOfFigures
        toc.Update
    Next toc
    AtualizarCampos = n
End Function

Private Function ContarErrosDeCampo() As Long
    Dim r As Range, rotulo As Variant
    For Each rotulo In Array("Erro! ", "Error! ")
        Set r = ActiveDocument.Content
        With r.Find
            .ClearFormatting
            .Text = rotulo
            .Forward = True
            .Wrap = wdFindStop
            .MatchWildcards = False
            .MatchCase = True
            Do While .Execute
                ContarErrosDeCampo = ContarErrosDeCampo + 1
                r.Collapse wdCollapseEnd
            Loop
        End With
    Next rotulo
End Function
