' Arquivo model    
Sub ImprimirEtiqueta(ByVal linha As Long)

    'Planilha de trabalho
    Dim wsProdutos As Worksheet
    Dim wsEtiqueta As Worksheet

    'Variaveis
    Dim sku As String
    Dim nome As String
    Dim preco As Variant
    Dim codigoBarras As String

    Dim caminhoLogo As String
    Dim logo As Shape

    Set wsProdutos = ThisWorkbook.Worksheets("Produtos")
    Set wsEtiqueta = ThisWorkbook.Worksheets("Modelo_Etiqueta")

    ' =========================
    ' PEGAR DADOS DO PRODUTO
    ' =========================

    sku = wsProdutos.Cells(linha, 2).Value
    nome = wsProdutos.Cells(linha, 3).Value
    preco = wsProdutos.Cells(linha, 4).Value

    codigoBarras = "*" & sku & "*"


    ' =========================
    ' LIMPAR MODELO ANTERIOR
    ' =========================

    wsEtiqueta.Range("A1:D12").Clear


    ' Remove logo anterior
    On Error Resume Next
    wsEtiqueta.Shapes("LogoEtiqueta").Delete
    On Error GoTo 0


    ' =========================
    ' MONTAR ETIQUETA
    ' =========================

    wsEtiqueta.Range("A1:D1").Merge

    wsEtiqueta.Range("A3:D3").Merge
    wsEtiqueta.Range("A3").Value = nome

    wsEtiqueta.Range("A4:D4").Merge
    wsEtiqueta.Range("A4").Value = "SKU: " & sku

    wsEtiqueta.Range("A5:D5").Merge
    wsEtiqueta.Range("A5").Value = "Preço: R$ " & Format(preco, "0.00")
    
    ' =========================
    ' CÓDIGO DE BARRAS
    ' =========================

    wsEtiqueta.Range("A7:D10").Merge

    wsEtiqueta.Range("A7").Value = codigoBarras

    ' =========================
    ' FORMATAÇÃO GERAL
    ' =========================

    With wsEtiqueta.Range("A1:D12")

        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
        .Font.Name = "Arial"

    End With


    ' =========================
    ' INFORMAÇÕES
    ' =========================

    With wsEtiqueta.Range("A3:A5")

        .Font.Name = "Arial"
        .Font.Size = 11

    End With


    ' =========================
    ' SKU
    ' =========================

    With wsEtiqueta.Range("A11")

        .Font.Name = "Arial"
        .Font.Size = 12
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter

    End With


    ' =========================
    ' CÓDIGO DE BARRAS
    ' =========================

    With wsEtiqueta.Range("A7")

        .Value = codigoBarras
        .Font.Name = "Libre Barcode 39"
        .Font.Size = 42
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter

    End With


    ' =========================
    ' INSERIR LOGO
    ' =========================

    caminhoLogo = ThisWorkbook.Path & "\logo.png"

    If Dir(caminhoLogo) <> "" Then

        Set logo = wsEtiqueta.Shapes.AddPicture( _
            Filename:=caminhoLogo, _
            LinkToFile:=msoFalse, _
            SaveWithDocument:=msoTrue, _
            Left:=wsEtiqueta.Range("A1").Left, _
            Top:=wsEtiqueta.Range("A1").Top, _
            Width:=-1, _
            Height:=-1)

        logo.Name = "LogoEtiqueta"

        ' Mantém proporção da imagem
        logo.LockAspectRatio = msoTrue

        ' Tamanho máximo da logo
        logo.Height = 35

        ' Centralizar horizontalmente
        logo.Left = _
            wsEtiqueta.Range("A1:D1").Left + _
            (wsEtiqueta.Range("A1:D1").Width - logo.Width) / 2

        ' Centralizar verticalmente
        logo.Top = _
            wsEtiqueta.Range("A1:D1").Top + _
            (wsEtiqueta.Range("A1:D1").Height - logo.Height) / 2

        ' Faz a logo acompanhar a célula
        logo.Placement = xlMoveAndSize

    Else

        MsgBox "Não encontrei o arquivo:" & vbCrLf & _
               caminhoLogo, _
               vbExclamation, _
               "Logo não encontrada"

    End If


    ' =========================
    ' BORDA EXTERNA
    ' =========================

    With wsEtiqueta.Range("A1:D12")

        .Borders.LineStyle = xlNone

        .Borders(xlEdgeLeft).LineStyle = xlContinuous
        .Borders(xlEdgeLeft).Weight = xlThin

        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlThin

        .Borders(xlEdgeRight).LineStyle = xlContinuous
        .Borders(xlEdgeRight).Weight = xlThin

        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlThin

    End With


    ' =========================
    ' ALTURA DAS LINHAS
    ' =========================

    With wsEtiqueta

        .Rows("1").RowHeight = 40
        .Rows("2").RowHeight = 6
        .Rows("3").RowHeight = 35
        .Rows("4").RowHeight = 20
        .Rows("5").RowHeight = 20
        .Rows("6").RowHeight = 6
        .Rows("7:10").RowHeight = 10
        .Rows("11").RowHeight = 6
        .Rows("12").RowHeight = 6

    End With


    ' =========================
    ' CONFIGURAÇÃO DE IMPRESSÃO
    ' =========================

    With wsEtiqueta.PageSetup

        .PrintArea = "$A$1:$D$12"

        .Orientation = xlPortrait

        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1

        .CenterHorizontally = True
        .CenterVertically = True

    End With


    ' =========================
    ' ABRIR VISUALIZAÇÃO
    ' =========================

    wsEtiqueta.Activate

    wsEtiqueta.PrintPreview

End Sub
