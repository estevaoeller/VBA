Attribute VB_Name = "RevisaoTexto"
Option Explicit
'====================================================================
' Revisao de texto no corpo do documento ativo.
'
'   LocalizarTravessoes    vai ao proximo travessao (longo ou curto) a partir do
'                          cursor e mostra quantos existem; rode de novo para o
'                          seguinte. Nao troca nada: cada caso pede uma decisao
'                          (virgula, dois-pontos, parenteses ou ponto final).
'   IntervaloNumericoComA  troca "10-20" escrito com travessao curto por
'                          "10 a 20", depois de contar e pedir confirmacao.
'   LimparEspacos          tira espacos duplicados e espacos no fim do paragrafo.
'
' As trocas formam um unico passo de desfazer (Ctrl+Z desfaz tudo de uma vez).
' Codigos de busca do Word: ^+ = travessao longo, ^= = travessao curto.
'====================================================================

Private Const TRAV_LONGO As String = "^+"
Private Const TRAV_CURTO As String = "^="

Public Sub LocalizarTravessoes()
    Dim n As Long, r As Range
    n = Contar(TRAV_LONGO, False) + Contar(TRAV_CURTO, False)
    If n = 0 Then
        MsgBox "Nenhum travessao no corpo do texto.", vbInformation, "Travessoes"
        Exit Sub
    End If
    Set r = ProximoTravessao(Selection.End)
    If r Is Nothing Then Set r = ProximoTravessao(0)       'volta ao comeco do documento
    If Not r Is Nothing Then r.Select
    Application.StatusBar = "Travessoes no texto: " & n & ". Rode de novo para o proximo."
End Sub

Public Sub IntervaloNumericoComA()
    Dim posicoes() As Long, n As Long, i As Long, r As Range
    n = AcharIntervalos(posicoes)
    If n = 0 Then
        MsgBox "Nenhum intervalo numerico com travessao curto (ex.: 10" & ChrW(8211) & "20).", vbInformation, "Intervalos"
        Exit Sub
    End If
    If MsgBox(n & " intervalo(s) como 10" & ChrW(8211) & "20 viram ""10 a 20"". Trocar?", vbYesNo + vbQuestion, "Intervalos") = vbNo Then Exit Sub
    IniciarDesfazer "Intervalos numericos com ""a"""
    For i = n To 1 Step -1                                  'de tras para frente: as posicoes anteriores nao mudam
        Set r = ActiveDocument.Range(posicoes(i), posicoes(i) + 1)
        r.Text = " a "
    Next i
    EncerrarDesfazer
    MsgBox n & " intervalo(s) trocado(s).", vbInformation, "Intervalos"
End Sub

Public Sub LimparEspacos()
    Dim n2 As Long, nP As Long, volta As Long
    n2 = Contar("  ", False)
    nP = Contar(" ^p", False)
    If n2 + nP = 0 Then
        MsgBox "Nenhum espaco duplicado nem espaco antes do fim do paragrafo.", vbInformation, "Espacos"
        Exit Sub
    End If
    If MsgBox("Ha espacos duplicados (" & n2 & " trecho(s)) e " & nP & " espaco(s) no fim de paragrafo. Limpar?", vbYesNo + vbQuestion, "Espacos") = vbNo Then Exit Sub
    IniciarDesfazer "Limpar espacos"
    On Error GoTo Falha
    Do While Contar("  ", False) > 0 And volta < 50        'repete: tres espacos viram dois, depois um
        Trocar "  ", " ", False
        volta = volta + 1
    Loop
    Trocar " ^p", "^p", False
    EncerrarDesfazer
    Exit Sub
Falha:
    EncerrarDesfazer
    MsgBox "Erro " & Err.Number & ": " & Err.Description, vbExclamation, "Espacos"
End Sub

'--- Apoio ----------------------------------------------------------

'Primeiro travessao (longo ou curto) a partir da posicao "desde"; Nothing se nao houver.
Private Function ProximoTravessao(ByVal desde As Long) As Range
    Dim a As Range, b As Range
    Set a = Achar(TRAV_LONGO, desde)
    Set b = Achar(TRAV_CURTO, desde)
    If a Is Nothing Then
        Set ProximoTravessao = b
    ElseIf b Is Nothing Then
        Set ProximoTravessao = a
    ElseIf a.Start <= b.Start Then
        Set ProximoTravessao = a
    Else
        Set ProximoTravessao = b
    End If
End Function

Private Function Achar(ByVal padrao As String, ByVal desde As Long) As Range
    Dim r As Range
    If desde >= ActiveDocument.Content.End Then Exit Function
    Set r = ActiveDocument.Range(desde, ActiveDocument.Content.End)
    With r.Find
        .ClearFormatting
        .Text = padrao
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = False
        .Format = False
        If .Execute Then Set Achar = r
    End With
End Function

'Posicoes dos travessoes curtos com digito de cada lado. Devolve a quantidade.
Private Function AcharIntervalos(posicoes() As Long) As Long
    Dim r As Range, n As Long, antes As String, depois As String
    ReDim posicoes(1 To 1000)
    Set r = ActiveDocument.Content
    With r.Find
        .ClearFormatting
        .Text = TRAV_CURTO
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = False
        .Format = False
        Do While .Execute
            If r.Start > 0 And r.End < ActiveDocument.Content.End Then
                antes = ActiveDocument.Range(r.Start - 1, r.Start).Text
                depois = ActiveDocument.Range(r.End, r.End + 1).Text
                If antes Like "#" And depois Like "#" Then
                    n = n + 1
                    If n > UBound(posicoes) Then ReDim Preserve posicoes(1 To n * 2)
                    posicoes(n) = r.Start
                End If
            End If
            r.Collapse wdCollapseEnd
        Loop
    End With
    AcharIntervalos = n
End Function

Private Function Contar(ByVal padrao As String, ByVal curinga As Boolean) As Long
    Dim r As Range
    Set r = ActiveDocument.Content
    With r.Find
        .ClearFormatting
        .Text = padrao
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = curinga
        .Format = False
        Do While .Execute
            Contar = Contar + 1
            r.Collapse wdCollapseEnd
            If Contar > 100000 Then Exit Do
        Loop
    End With
End Function

Private Sub Trocar(ByVal padrao As String, ByVal novo As String, ByVal curinga As Boolean)
    Dim r As Range
    Set r = ActiveDocument.Content
    With r.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .Text = padrao
        .Replacement.Text = novo
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = curinga
        .Format = False
        .Execute Replace:=wdReplaceAll
    End With
End Sub

Private Sub IniciarDesfazer(ByVal nome As String)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord nome
    On Error GoTo 0
End Sub

Private Sub EncerrarDesfazer()
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub
