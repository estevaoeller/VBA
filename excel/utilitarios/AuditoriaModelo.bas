Attribute VB_Name = "AuditoriaModelo"
Option Explicit
'====================================================================
' Auditoria de modelo financeiro. SOMENTE LEITURA: nenhuma macro altera a
' pasta de trabalho auditada. Cada uma gera um relatorio em UMA PASTA DE
' TRABALHO NOVA (nao salva), para nao mexer em arquivo sincronizado.
'
'   ProcurarErros           celulas com #REF!, #DIV/0!, #N/D etc., por aba
'   FormulasInconsistentes  celula cuja formula (em R1C1) difere dos dois
'                           vizinhos, que sao iguais entre si, na linha ou na
'                           coluna; tambem valor digitado no meio de formulas
'   ConstantesEmFormulas    numeros "soltos" dentro de formulas (ex.: =A1*1,05)
'   ListarVinculosExternos  fontes, celulas e nomes que apontam para outros arquivos
'   InventarioAbas          uma linha por aba: visibilidade, tamanho, formulas,
'                           constantes, erros, protecao
'====================================================================

Private Const MAX_LINHAS As Long = 50000
Private Const TOLERADOS As String = "|0|1|2|12|100|1000|"   'numeros que nao contam em ConstantesEmFormulas

Private mBuf() As Variant       'mBuf(coluna, linha)
Private mN As Long
Private mCols As Long
Private mTruncou As Boolean

'--- 1. Erros -------------------------------------------------------

Public Sub ProcurarErros()
    Dim wb As Workbook, ws As Worksheet, rng As Range, c As Range, tipo As Variant
    Dim t As Long
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    IniciarLote 4
    For Each ws In wb.Worksheets
        For t = 1 To 2
            Set rng = Nothing
            On Error Resume Next
            If t = 1 Then
                Set rng = ws.UsedRange.SpecialCells(xlCellTypeFormulas, xlErrors)
            Else
                Set rng = ws.UsedRange.SpecialCells(xlCellTypeConstants, xlErrors)
            End If
            On Error GoTo 0
            If Not rng Is Nothing Then
                For Each c In rng.Cells
                    AddLinha ws.Name, c.Address(False, False), c.Text, IIf(c.HasFormula, c.Formula, "(valor digitado)")
                    If mTruncou Then GoTo Fim
                Next c
            End If
        Next t
    Next ws
Fim:
    Relatorio wb, "Erros", Array("Aba", "Celula", "Erro", "Formula")
End Sub

'--- 2. Formulas inconsistentes ------------------------------------

Public Sub FormulasInconsistentes()
    Dim wb As Workbook, ws As Worksheet, ur As Range, f As Variant
    Dim nl As Long, nc As Long, i As Long, j As Long
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    IniciarLote 5
    For Each ws In wb.Worksheets
        Set ur = ws.UsedRange
        nl = ur.Rows.Count: nc = ur.Columns.Count
        If nl * nc > 1 And nl * nc <= 4000000 Then
            f = ur.FormulaR1C1
            If IsArray(f) Then
                For i = 1 To nl
                    For j = 2 To nc - 1
                        Compara ws, ur, f(i, j - 1), f(i, j), f(i, j + 1), i, j, "linha"
                        If mTruncou Then GoTo Fim
                    Next j
                Next i
                For j = 1 To nc
                    For i = 2 To nl - 1
                        Compara ws, ur, f(i - 1, j), f(i, j), f(i + 1, j), i, j, "coluna"
                        If mTruncou Then GoTo Fim
                    Next i
                Next j
            End If
        End If
    Next ws
Fim:
    Relatorio wb, "Formulas inconsistentes", Array("Aba", "Celula", "Direcao", "Problema", "Formula (R1C1)")
End Sub

Private Sub Compara(ws As Worksheet, ur As Range, ByVal ant As Variant, ByVal atual As Variant, ByVal prox As Variant, _
                    ByVal i As Long, ByVal j As Long, ByVal direcao As String)
    Dim problema As String
    If Not EhFormula(ant) Or Not EhFormula(prox) Then Exit Sub
    If ant <> prox Then Exit Sub                       'os vizinhos nao concordam: nao ha referencia
    If EhFormula(atual) Then
        If atual <> ant Then problema = "formula diferente dos vizinhos"
    Else
        problema = "valor digitado entre formulas iguais"
    End If
    If Len(problema) > 0 Then
        AddLinha ws.Name, ws.Cells(ur.Row + i - 1, ur.Column + j - 1).Address(False, False), direcao, problema, atual
    End If
End Sub

Private Function EhFormula(ByVal v As Variant) As Boolean
    If VarType(v) = vbString Then EhFormula = (Left$(v, 1) = "=")
End Function

'--- 3. Constantes dentro de formulas -----------------------------

Public Sub ConstantesEmFormulas()
    Dim wb As Workbook, ws As Worksheet, rng As Range, c As Range
    Dim re As Object, mc As Object, m As Object, s As String, achados As String, f As String
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    IniciarLote 4
    For Each ws In wb.Worksheets
        Set rng = Nothing
        On Error Resume Next
        Set rng = ws.UsedRange.SpecialCells(xlCellTypeFormulas)
        On Error GoTo 0
        If Not rng Is Nothing Then
            For Each c In rng.Cells
                f = c.Formula
                s = LimparFormula(f, re)
                re.Pattern = "[0-9]+(\.[0-9]+)?([eE][+-]?[0-9]+)?"
                Set mc = re.Execute(s)
                achados = ""
                For Each m In mc
                    If InStr(TOLERADOS, "|" & m.Value & "|") = 0 Then achados = achados & IIf(Len(achados) > 0, "; ", "") & m.Value
                Next m
                If Len(achados) > 0 Then AddLinha ws.Name, c.Address(False, False), achados, f
                If mTruncou Then GoTo Fim
            Next c
        End If
    Next ws
Fim:
    Relatorio wb, "Constantes em formulas", Array("Aba", "Celula", "Numeros soltos", "Formula")
End Sub

'Tira textos, aspas de aba, cifroes e nomes (referencias e funcoes), sobrando so numeros literais.
Private Function LimparFormula(ByVal f As String, re As Object) As String
    re.Pattern = """[^""]*"""
    f = re.Replace(f, " ")
    re.Pattern = "'[^']*'!"
    f = re.Replace(f, " ")
    f = Replace(f, "$", "")
    re.Pattern = "[A-Za-z_\\][A-Za-z0-9_.]*"
    f = re.Replace(f, " ")
    LimparFormula = f
End Function

'--- 4. Vinculos externos ------------------------------------------

Public Sub ListarVinculosExternos()
    Dim wb As Workbook, ws As Worksheet, rng As Range, c As Range, nm As Name
    Dim v As Variant, i As Long, st As String
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    IniciarLote 4
    v = Empty
    On Error Resume Next
    v = wb.LinkSources(xlExcelLinks)
    On Error GoTo 0
    If Not IsEmpty(v) Then
        For i = LBound(v) To UBound(v)
            st = ""
            On Error Resume Next
            st = CStr(wb.LinkInfo(v(i), xlLinkInfoStatus))
            On Error GoTo 0
            AddLinha "Fonte", "", CStr(v(i)), "status " & st
        Next i
    End If
    For Each nm In wb.Names
        If InStr(nm.RefersTo, "[") > 0 Or InStr(nm.RefersTo, ".xl") > 0 Then AddLinha "Nome", nm.Name, "", nm.RefersTo
    Next nm
    For Each ws In wb.Worksheets
        Set rng = Nothing
        On Error Resume Next
        Set rng = ws.UsedRange.SpecialCells(xlCellTypeFormulas)
        On Error GoTo 0
        If Not rng Is Nothing Then
            For Each c In rng.Cells
                If InStr(c.Formula, "[") > 0 And InStr(c.Formula, "]") > 0 Then
                    AddLinha "Celula", ws.Name, c.Address(False, False), c.Formula
                    If mTruncou Then GoTo Fim
                End If
            Next c
        End If
    Next ws
Fim:
    Relatorio wb, "Vinculos externos", Array("Tipo", "Aba / nome", "Celula / fonte", "Formula / detalhe")
End Sub

'--- 5. Inventario de abas -----------------------------------------

Public Sub InventarioAbas()
    Dim wb As Workbook, sh As Object, ws As Worksheet, rng As Range
    Dim nf As Long, nk As Long, ne As Long, vis As String
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    IniciarLote 9
    For Each sh In wb.Sheets
        Select Case sh.Visible
            Case xlSheetVisible: vis = "visivel"
            Case xlSheetHidden: vis = "oculta"
            Case Else: vis = "MUITO oculta"
        End Select
        If TypeName(sh) = "Worksheet" Then
            Set ws = sh
            nf = Contar(ws, xlCellTypeFormulas, 0)
            nk = Contar(ws, xlCellTypeConstants, 7)
            ne = Contar(ws, xlCellTypeFormulas, xlErrors) + Contar(ws, xlCellTypeConstants, xlErrors)
            AddLinha ws.Name, vis, ws.UsedRange.Address(False, False), ws.UsedRange.Rows.Count & " x " & ws.UsedRange.Columns.Count, _
                     nf, nk, ne, IIf(ws.ProtectContents, "sim", "nao"), IIf(ws.Tab.ColorIndex = xlColorIndexNone, "", "sim")
        Else
            AddLinha sh.Name, vis, "(grafico)", "", "", "", "", "", ""
        End If
    Next sh
    Relatorio wb, "Inventario de abas", Array("Aba", "Visibilidade", "Area usada", "Linhas x colunas", "Formulas", "Constantes", "Erros", "Protegida", "Cor na aba")
End Sub

Private Function Contar(ws As Worksheet, ByVal tipo As XlCellType, ByVal valor As Long) As Long
    Dim rng As Range
    On Error Resume Next
    If valor = 0 Then
        Set rng = ws.UsedRange.SpecialCells(tipo)
    Else
        Set rng = ws.UsedRange.SpecialCells(tipo, valor)
    End If
    On Error GoTo 0
    If Not rng Is Nothing Then Contar = rng.CountLarge
End Function

'--- Apoio: lote em memoria e relatorio ----------------------------

Private Sub IniciarLote(ByVal colunas As Long)
    mCols = colunas
    mN = 0
    mTruncou = False
    ReDim mBuf(1 To colunas, 1 To 500)
End Sub

Private Sub AddLinha(ParamArray valores() As Variant)
    Dim k As Long
    If mN >= MAX_LINHAS Then
        mTruncou = True
        Exit Sub
    End If
    mN = mN + 1
    If mN > UBound(mBuf, 2) Then ReDim Preserve mBuf(1 To mCols, 1 To UBound(mBuf, 2) * 2)
    For k = 0 To UBound(valores)
        If k + 1 <= mCols Then mBuf(k + 1, mN) = valores(k)
    Next k
End Sub

Private Sub Relatorio(wbOrigem As Workbook, ByVal titulo As String, cabecalhos As Variant)
    Dim wbNovo As Workbook, ws As Worksheet, saida() As Variant, i As Long, k As Long, tela As Boolean
    If mN = 0 Then
        MsgBox titulo & ": nada encontrado em " & wbOrigem.Name & ".", vbInformation, "Auditoria"
        Exit Sub
    End If
    tela = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Set wbNovo = Workbooks.Add
    Set ws = wbNovo.Worksheets(1)
    ws.Name = Left$(titulo, 31)
    ReDim saida(1 To mN, 1 To mCols)
    For i = 1 To mN
        For k = 1 To mCols
            saida(i, k) = mBuf(k, i)
        Next k
    Next i
    For k = 0 To UBound(cabecalhos)
        ws.Cells(3, k + 1).Value = cabecalhos(k)
    Next k
    ws.Cells(1, 1).Value = titulo & " | " & wbOrigem.Name & " | " & Format(Now, "dd/mm/yyyy hh:mm") & _
                           IIf(mTruncou, " | LIMITADO a " & MAX_LINHAS & " linhas", "")
    ws.Cells(1, 1).Font.Bold = True
    ws.Range(ws.Cells(4, 1), ws.Cells(3 + mN, mCols)).NumberFormat = "@"
    ws.Range(ws.Cells(4, 1), ws.Cells(3 + mN, mCols)).Value = saida
    With ws.Range(ws.Cells(3, 1), ws.Cells(3, mCols))
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 56, 100)
    End With
    ws.Range(ws.Cells(3, 1), ws.Cells(3 + mN, mCols)).AutoFilter
    ws.Columns.ColumnWidth = 18
    ws.Cells(1, 1).EntireColumn.ColumnWidth = 24
    ws.Cells(1, mCols).EntireColumn.ColumnWidth = 60
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A4").Select
    ActiveWindow.FreezePanes = True
    ws.Range("A4").Select
    Application.ScreenUpdating = tela
    MsgBox titulo & ": " & mN & " linha(s) em uma pasta de trabalho nova (nao salva)." & _
           IIf(mTruncou, vbCrLf & "Atingiu o limite de " & MAX_LINHAS & " linhas.", ""), vbInformation, "Auditoria"
End Sub
