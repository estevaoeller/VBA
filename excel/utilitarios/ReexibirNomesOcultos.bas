Attribute VB_Name = "ReexibirNomesOcultos"
Sub ReexibirNomesOcultos()
    Dim n As Name
    For Each n In ThisWorkbook.Names
        If Not n.Visible Then n.Visible = True
    Next n
    MsgBox ThisWorkbook.Names.Count & " nomes agora visíveis."
End Sub
