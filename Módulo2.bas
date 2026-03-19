Attribute VB_Name = "Módulo2"
Sub layout_unico()
   
    
    Dim linha As Range, coluna As Range, similaridade As Range, layout As Worksheet, abasimilar As Worksheet, princi As Worksheet
    Dim contlinha As Integer, contcoluna As Integer, linhainicial As Integer, colunainicial As Integer, linhasalvar As Integer, colunasalvar As Integer
    
    
    aba_LayoutChamado 'Vai para a briação e formatação da aba do layout
   
    
    Set layout = Sheets("Layout_chamado")
    Set abasimilar = ThisWorkbook.Sheets("SIMILAR")
    Set princi = ThisWorkbook.Sheets("EXEMPLO")

    contlinha = abasimilar.Range("A1").End(xlDown).Row
    contcoluna = abasimilar.Range("A1").End(xlToRight).Column
    linhasalvar = 3
        
    'Busca e cola o CSA
    Set intervaloCopia = abasimilar.Range("A2", abasimilar.Range("A1").End(xlDown))
    intervaloCopia.Copy
    layout.Range("C3").PasteSpecial
    
    'Busca e cola a Marca
    Set intervaloCopia = abasimilar.Range("E2", abasimilar.Range("E1").End(xlDown))
    intervaloCopia.Copy
    layout.Range("E3").PasteSpecial
    
    'Busca e cola Código
    Set intervaloCopia = abasimilar.Range("F2", abasimilar.Range("F1").End(xlDown))
    intervaloCopia.Copy
    layout.Range("F3").PasteSpecial

        
        layout.Range("D3") = "=XLOOKUP(RC[-1],SIMILAR!C[-3],SIMILAR!C[-2],""-"")"
        layout.Range("D3").Copy
        layout.Range("C3", Range("C2").End(xlDown)).Offset(0, 1).PasteSpecial
        layout.Range("C3", Range("C2").End(xlDown)).Offset(0, 1).Copy
        layout.Range("C3", Range("C2").End(xlDown)).Offset(0, 1).PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
        
        layout.Range("K3") = "=XLOOKUP(RC[-8],SIMILAR!C[-10],SIMILAR!C[-1],""-"")"
        layout.Range("K3").Copy
        layout.Range("C3", Range("C2").End(xlDown)).Offset(0, 8).PasteSpecial
        layout.Range("C3", Range("C2").End(xlDown)).Offset(0, 8).Copy
        layout.Range("C3", Range("C2").End(xlDown)).Offset(0, 8).PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
        
        layout.Range("L3") = "=XLOOKUP(RC[-9],SIMILAR!C[-11],SIMILAR!C[-1],""-"")"
        layout.Range("L3").Copy
        layout.Range("C3", Range("C2").End(xlDown)).Offset(0, 9).PasteSpecial
        layout.Range("C3", Range("C2").End(xlDown)).Offset(0, 9).Copy
        layout.Range("C3", Range("C2").End(xlDown)).Offset(0, 9).PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
        
        Range("M3") = "=RC[-8]&RC[-7]"
        Range("M3").Copy
        Range("L3", Range("L2").End(xlDown)).Offset(0, 1).PasteSpecial
        
        'Busca e cola Numero do chamado
        layout.Range("B3") = "=XLOOKUP(RC[11],EXEMPLO!C[2],EXEMPLO!C[-1],""-"")"
        layout.Range("B3").Copy
        layout.Range("C3", Range("C2").End(xlDown)).Offset(0, -1).PasteSpecial
        layout.Range("C3", Range("C2").End(xlDown)).Offset(0, -1).Copy
        layout.Range("C3", Range("C2").End(xlDown)).Offset(0, -1).PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
        
        
        layout.Range("G3") = "=XLOOKUP(RC[6],SIMILAR!C[6],SIMILAR!C[0],""-"")"
        layout.Range("G3").Copy
        layout.Range("F3", Range("F2").End(xlDown)).Offset(0, 1).PasteSpecial
        layout.Range("F3", Range("F2").End(xlDown)).Offset(0, 1).Copy
        layout.Range("F3", Range("F2").End(xlDown)).Offset(0, 1).PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False

        
        Application.CutCopyMode = False
        
        layout.Range("$B$2:$L$6").AutoFilter Field:=6, Criteria1:=Array("-", _
        "NULL", "="), Operator:=xlFilterValues
        Range("G2", Range("G2").End(xlDown)).ClearContents
        layout.Range("$B$2:$L$6").AutoFilter Field:=6
        
        layout.Range("G2") = "Cna"
        
        layout.AutoFilter.Sort.SortFields.Clear
        layout.AutoFilter.Sort.SortFields.Add2 _
        Key:=Range("E3", Range("E2").End(xlDown)), SortOn:=xlSortOnValues, Order:=xlAscending, _
        DataOption:=xlSortNormal
        With layout.AutoFilter.Sort
            .Header = xlYes
            .MatchCase = False
            .Orientation = xlTopToBottom
            .SortMethod = xlPinYin
            .Apply
        End With
        
        arrumar_Planilha
       
        
End Sub

Private Sub aba_LayoutChamado()
'Cria a nova planilha com o cabeçalho
    
    Sheets.Add.Name = "Layout_chamado"
    
    ActiveWindow.Zoom = 85
    
    Range("B2") = "Chamado"
    Range("C2") = "Csa"
    Range("D2") = "ProdutoNome"
    Range("E2") = "Marca"
    Range("F2") = "CodReferencia"
    Range("G2") = "Cna"
    Range("H2") = "Marca"
    Range("I2") = "CodReferencia"
    Range("J2") = "CodCna"
    Range("K2") = "Aplicacao"
    Range("L2") = "Linha"
    
    Columns("B").ColumnWidth = 15#
    Columns("E").ColumnWidth = 15#
    Columns("H").ColumnWidth = 15#
    Columns("J").ColumnWidth = 10#
    Columns("I").ColumnWidth = 18#
    Columns("F").ColumnWidth = 18#
    Columns("D").ColumnWidth = 55#
    Columns("K").ColumnWidth = 55#

    
End Sub
Private Sub arrumar_Planilha()
    'Insere as bordas e colore a linha do cabeçalho
    
    Dim teste_ind As Range, teste_graf As Range
    
    'Set teste_ind = Cells(linha_conv - 1, 11)
    Set teste_graf = Range("B2:l2", Range("c2:l2").End(xlDown))
    
    With Range("B2:L2")
        .HorizontalAlignment = xlCenter
        .Interior.ThemeColor = xlThemeColorDark1
        .Interior.TintAndShade = -0.24997711111789
    End With
        
    With teste_graf.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With teste_graf.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With teste_graf.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With teste_graf.Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With teste_graf.Borders(xlInsideVertical)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With teste_graf.Borders(xlInsideHorizontal)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    
    Removendo_Duplicados_Colunas
    
    Application.EnableEvents = True
    Application.ScreenUpdating = True

End Sub

Sub Removendo_Duplicados_Colunas()
       
    Range("G:G").Replace What:="-", Replacement:="", LookAt:=xlPart, _
        SearchOrder:=xlByRows, MatchCase:=False, SearchFormat:=False, _
        ReplaceFormat:=False, FormulaVersion:=xlReplaceFormula2
    
    Range("M3").FormulaR1C1 = "=if(rc[-8]&rc[-7]=rc[-5]&rc[-4],)"
    Range("M3").Copy
    Range("C3", Range("c2").End(xlDown)).Offset(0, 10).PasteSpecial
    
    Range("B2:M2").AutoFilter
    
    Range("C:C").FormatConditions.AddUniqueValues
    Range("C:C").FormatConditions(Range("C:C").FormatConditions.Count).SetFirstPriority
    Range("C:C").FormatConditions(1).DupeUnique = xlDuplicate
    With Range("C:C").FormatConditions(1).Font
        .Color = -16383844
        .TintAndShade = 0
    End With
    With Range("C:C").FormatConditions(1).Interior
        .PatternColorIndex = xlAutomatic
        .Color = 13551615
        .TintAndShade = 0
    End With
    Range("C:C").FormatConditions(1).StopIfTrue = False
    ActiveSheet.Range("$B$2:$M$22").AutoFilter Field:=12, Criteria1:="0"
    ActiveSheet.Range("$B$2:$M$22").AutoFilter Field:=2, Operator:=xlFilterNoFill
    Range("h3", Range("h2").End(xlDown)).ClearContents
    Range("I3", Range("I2").End(xlDown)).ClearContents
    Range("J3", Range("J2").End(xlDown)).ClearContents
    
    ActiveSheet.Range("$B$2:$M$22").AutoFilter Field:=2
    Range("F3", Range("F2").End(xlDown)).Delete Shift:=xlUp
    ActiveSheet.ShowAllData
    
    Range("M:N").Delete Shift:=xlToLeft
    
    Range("K:L").Replace What:="NULL", Replacement:="", LookAt:=xlPart, _
        SearchOrder:=xlByRows, MatchCase:=False, SearchFormat:=False, _
        ReplaceFormat:=False, FormulaVersion:=xlReplaceFormula2
    
    Cells.FormatConditions.Delete
    Salvando_Aba
    
End Sub
Sub Salvando_Aba()
    
    Dim Salvando As String
    Dim PlanPrinc As Worksheet
    Dim Nomear As String
    
    Set PlanPrinc = ThisWorkbook.Sheets("EXEMPLO")
    
    If PlanPrinc.Range("A2") <> "" Then
        Nomear = PlanPrinc.Range("A2").Value
    Else
        Nomear = "NovoChamado"
    End If
    
   Salvando = ThisWorkbook.Path & "/" & Nomear & ".xlsx"
    
    Sheets("Layout_chamado").Select
    Sheets("Layout_chamado").Copy
    
    ' Desativa as mensagens de confirmação
    Application.DisplayAlerts = False
    
    If Dir(Salvando) <> "" Then
        ' Se o arquivo existir, substitua-o
        ActiveWorkbook.SaveAs Salvando, FileFormat:=xlOpenXMLWorkbook, CreateBackup:=False
        ActiveWorkbook.Close
    Else
        ' Se o arquivo não existir, simplesmente salve-o
       ActiveWorkbook.SaveAs Salvando
       ActiveWorkbook.Close
    End If

    Dim wsBaseAtual As Worksheet
    Dim wsBaseSimilar As Worksheet
    'Deleta a "aba" BASECSA
    Set wsBaseAtual = ThisWorkbook.Sheets("Layout_chamado")
    Set wsBaseSimilar = ThisWorkbook.Sheets("SIMILAR")
    wsBaseAtual.Delete
    wsBaseSimilar.Delete
    'Ativa novamente as mensagens de confirmação
    Application.DisplayAlerts = True
    
End Sub

