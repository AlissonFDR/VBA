'Arquivo da Planilha
Private Sub Worksheet_SelectionChange(ByVal Target As Range)

    ' Coluna F = Etiqueta
    If Target.Column <> 6 Then Exit Sub

    ' Ignora o cabeçalho
    If Target.Row < 2 Then Exit Sub

    ' Verifica se existe um SKU na linha
    If Me.Cells(Target.Row, 2).Value = "" Then Exit Sub

    ' Gera a etiqueta daquela linha
    ImprimirEtiqueta Target.Row

End Sub
