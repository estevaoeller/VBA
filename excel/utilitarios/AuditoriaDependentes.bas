Attribute VB_Name = "AuditoriaDependentes"
Option Explicit
'====================================================================
' Objetivo:
'   Para a SELECAO atual, listar quem usa cada celula: dependentes diretos
'   na mesma aba e fórmulas de OUTRAS abas que referenciam a celula.
'
' Como usar:
'   1. Selecione o intervalo (ex.: Opex_UE!B28:N71) e rode AuditarDependentes.
'   2. O relatorio sai em uma pasta de trabalho NOVA (nao salva), com
'      auto-filtro. O arquivo auditado nao recebe aba nem formatacao e
'      nenhuma aba e ativada.
'
' Como funciona (outras abas):
'   le as formulas de cada aba em bloco e procura referencias do tipo
'   Aba!B2, 'Nome da Aba'!B2:C9, Aba!B:B ou Aba!3:3 que encostem na
'   selecao. Por celula, lista ate MAX_LISTADOS dependentes e informa o total.
'
' O que NAO enxerga (confira a mao se importar):
'   - dependencia por nome definido (ex.: =Taxa*2 onde Taxa aponta para a selecao)
'   - INDIRECT/OFFSET que montam o endereco em texto
'   - graficos, formatacao condicional e validacao de dados
'   - vinculos de OUTRAS pastas de trabalho
'
' Esc interrompe e entrega o que ja foi lido.
'====================================================================

Private Const MAX_LISTADOS As Long = 25

Public Sub AuditarDependentes()
    Dim wsOrigem As Worksheet, wbOrigem As Workbook, wsAudit As Worksheet, wbRel As Workbook
    Dim rngAudit As Range, cell As Range
    Dim dLista As Object, dQtd As Object
    Dim linha As Long, internas As String, ext As String, qtd As Long, chave As String
    Dim depRange As Range, depCell As Range
    Dim tela As Boolean, errNum As Long, errDesc As String

    If TypeName(Selection) <> "Range" Then
        MsgBox "Selecione o intervalo de celulas a auditar.", vbExclamation, "Auditar dependentes"
        Exit Sub
    End If
    Set rngAudit = Selection
    Set wsOrigem = rngAudit.Worksheet
    Set wbOrigem = wsOrigem.Parent
    Set dLista = CreateObject("Scripting.Dictionary")
    Set dQtd = CreateObject("Scripting.Dictionary")

    tela = Application.ScreenUpdating
    On Error GoTo Falha
    Application.EnableCancelKey = xlErrorHandler
    Application.ScreenUpdating = False

    ColetarOutrasAbas wbOrigem, wsOrigem, rngAudit, dLista, dQtd

    Set wbRel = Workbooks.Add
    Set wsAudit = wbRel.Worksheets(1)
    wsAudit.Name = "Auditoria"
    wsAudit.Range("A1:E1").Value = Array("Celula", "Aba", "Formula / Valor", "Dependentes (mesma aba)", "Dependentes (outras abas)")
    wsAudit.Range("G1").Value = "Nao detecta: nomes definidos, INDIRECT/OFFSET, graficos, formatacao condicional, outras pastas de trabalho."
    wsAudit.Range("C:E").NumberFormat = "@"

    linha = 2
    For Each cell In rngAudit.Cells
        If cell.HasFormula Or Not IsEmpty(cell.Value2) Then
            '--- mesma aba: dependentes diretos ---
            internas = ""
            Set depRange = Nothing
            On Error Resume Next
            Set depRange = cell.DirectDependents
            On Error GoTo Falha
            If Not depRange Is Nothing Then
                qtd = 0
                For Each depCell In depRange.Cells
                    qtd = qtd + 1
                    If qtd <= MAX_LISTADOS Then internas = internas & depCell.Address(False, False) & " "
                Next depCell
                If qtd > MAX_LISTADOS Then internas = internas & "(+" & (qtd - MAX_LISTADOS) & " no total de " & qtd & ")"
            End If

            '--- outras abas ---
            chave = cell.Address(False, False)
            ext = ""
            If dLista.Exists(chave) Then
                ext = Trim$(dLista(chave))
                If dQtd(chave) > MAX_LISTADOS Then ext = ext & " (+" & (dQtd(chave) - MAX_LISTADOS) & " no total de " & dQtd(chave) & ")"
            End If

            If cell.HasFormula Or Len(internas) > 0 Or Len(ext) > 0 Then
                wsAudit.Cells(linha, 1).Value = chave
                wsAudit.Cells(linha, 2).Value = wsOrigem.Name
                wsAudit.Cells(linha, 3).Value = IIf(cell.HasFormula, cell.Formula, CStr(cell.Value2))
                wsAudit.Cells(linha, 4).Value = Trim$(internas)
                wsAudit.Cells(linha, 5).Value = ext
                linha = linha + 1
            End If
        End If
    Next cell

Saida:
    On Error Resume Next
    Application.StatusBar = False
    Application.EnableCancelKey = xlInterrupt
    Application.ScreenUpdating = tela
    If Not wsAudit Is Nothing Then
        wsAudit.Columns("A:B").ColumnWidth = 16
        wsAudit.Columns("C:E").ColumnWidth = 50
        wsAudit.Range("A1:E1").Font.Bold = True
        wsAudit.Range("A1:E1").Interior.Color = RGB(31, 56, 100)
        wsAudit.Range("A1:E1").Font.Color = RGB(255, 255, 255)
        wsAudit.Range("A1:E1").AutoFilter
        wbRel.Activate
        wsAudit.Range("A2").Select
    End If
    On Error GoTo 0
    If errNum = 18 Then
        MsgBox "Interrompido com Esc. " & (linha - 2) & " celulas registradas ate aqui.", vbExclamation, "Auditar dependentes"
    ElseIf errNum <> 0 Then
        MsgBox "Erro " & errNum & ": " & errDesc, vbExclamation, "Auditar dependentes"
    Else
        MsgBox "Auditoria concluida: " & (linha - 2) & " celulas registradas, em pasta de trabalho nova (nao salva).", vbInformation, "Auditar dependentes"
    End If
    Exit Sub

Falha:
    errNum = Err.Number
    errDesc = Err.Description
    Resume Saida
End Sub

'Percorre as outras abas e preenche dLista(celula) = "Aba!A1 Aba!B7 ..." e dQtd(celula) = total.
Private Sub ColetarOutrasAbas(wb As Workbook, wsOrigem As Worksheet, rngAudit As Range, dLista As Object, dQtd As Object)
    Dim re As Object, ws As Worksheet, ur As Range, f As Variant
    Dim i As Long, j As Long, nl As Long, nc As Long, texto As String
    Dim mc As Object, m As Object, nomeRef As String, alvo As Range, inter As Range, c As Range
    Dim dep As String, chave As String

    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.IgnoreCase = True
    re.Pattern = "(?:'((?:[^']|'')+)'|([A-Za-z0-9_.]+))!(\$?[A-Za-z]{1,3}\$?[0-9]+(?::\$?[A-Za-z]{1,3}\$?[0-9]+)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?[0-9]+:\$?[0-9]+)"

    For Each ws In wb.Worksheets
        If ws.Name <> wsOrigem.Name Then
            Application.StatusBar = "Lendo formulas de " & ws.Name & "   (Esc interrompe)"
            DoEvents
            Set ur = ws.UsedRange
            nl = ur.Rows.Count
            nc = ur.Columns.Count
            ReDim f(1 To nl, 1 To nc)
            If nl * nc = 1 Then
                f(1, 1) = ur.Formula
            Else
                f = ur.Formula
            End If
            For i = 1 To nl
                For j = 1 To nc
                    texto = CStr(f(i, j))
                    If Left$(texto, 1) = "=" Then
                        If InStr(1, texto, wsOrigem.Name, vbTextCompare) > 0 Then
                            For Each m In re.Execute(texto)
                                If Len(m.SubMatches(0)) > 0 Then
                                    nomeRef = Replace(m.SubMatches(0), "''", "'")
                                Else
                                    nomeRef = m.SubMatches(1)
                                End If
                                If StrComp(nomeRef, wsOrigem.Name, vbTextCompare) = 0 Then
                                    Set alvo = Nothing
                                    On Error Resume Next
                                    Set alvo = wsOrigem.Range(Replace(m.SubMatches(2), "$", ""))
                                    On Error GoTo 0
                                    If Not alvo Is Nothing Then
                                        Set inter = Application.Intersect(rngAudit, alvo)
                                        If Not inter Is Nothing Then
                                            dep = ws.Name & "!" & ws.Cells(ur.Row + i - 1, ur.Column + j - 1).Address(False, False)
                                            For Each c In inter.Cells
                                                chave = c.Address(False, False)
                                                If Not dQtd.Exists(chave) Then
                                                    dQtd.Add chave, 0
                                                    dLista.Add chave, ""
                                                End If
                                                If InStr(" " & dLista(chave), " " & dep & " ") = 0 Then
                                                    dQtd(chave) = dQtd(chave) + 1
                                                    If dQtd(chave) <= MAX_LISTADOS Then dLista(chave) = dLista(chave) & dep & " "
                                                End If
                                            Next c
                                        End If
                                    End If
                                End If
                            Next m
                        End If
                    End If
                Next j
            Next i
        End If
    Next ws
End Sub
