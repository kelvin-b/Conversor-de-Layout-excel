Attribute VB_Name = "Módulo1"
Dim endereco As String, cont As Long, nomearquivo As String
Dim final As Long
Dim maiornum As Long
Dim mapeando, cell_inicial, cell_final, organizar_csa As Range
Dim inicio As Long
Dim linha As Long, cell_group As Range, princ As Worksheet, row_counter As Long, column_counter As Long, linha_conv As Long

Public Sub Gerar_layout_unico()

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    
    
  Dim respMens As Long
  Dim Select_plan As String
  'Acionado apartir do botão de Gerar layout unico
  
    'Essa função abre a janela para escolha do arquivo
    
    '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    respMens = MsgBox("Tem certeza que deseja gerar novo Layout?", vbYesNo, "Converter Layout")
    
    If respMens = 6 Then
        Set EndArq = Application.FileDialog(msoFileDialogOpen)
        EndArq.AllowMultiSelect = True
        EndArq.Title = "Selecione os dois arquivos do Relatório"
        
        If EndArq.Show = -1 Then
            Enderecopas = EndArq.SelectedItems(1)
            Select_plan = Left(Enderecopas, InStrRev(Enderecopas, "\") - 1)
            ThisWorkbook.Sheets("Importante").Range("B2").Value = Select_plan
            
        Else
            Exit Sub
        End If
        
        Conexao_Base
        Selecionando_Marcas
        endereco = ThisWorkbook.Sheets("Importante").Range("B7")
    Else
        Exit Sub
    End If
    
  '  respMens = MsgBox("Tem certeza que deseja Converter Layout Simples?", vbYesNo, "Converter Layout")
    
    'If respMens = 6 Then
        hometst
        layout_unico
  '  End If
    
End Sub

Public Sub Gerar_layout_porchamado()
    
  If endereco = "" Then
    endereco = Select_plan
  End If
    MsgBox ("por chamado")

End Sub

Public Sub Gerar_layout_pormarca()
  
  If endereco = "" Then
    endereco = Select_plan
  End If

MsgBox ("por marca")
End Sub

Private Function Select_plan() As String
    
    'Essa função abre a janela para escolha do arquivo
    
    '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    
    Set EndArq = Application.FileDialog(msoFileDialogOpen)
    EndArq.AllowMultiSelect = True
    EndArq.Title = "Selecione os dois arquivos do Relatório"
    
    If EndArq.Show = -1 Then
        Enderecopas = EndArq.SelectedItems(1)
        Select_plan = Left(Enderecopas, InStrRev(Enderecopas, "\") - 1)
        ThisWorkbook.Sheets("Importante").Range("B2").Value = Select_plan
    Else
        Exit Function
    End If
    
    
    Conexao_Base
    
   ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    
End Function

Private Sub hometst()
    Dim princarquivo As String, listcods As Range, listcodscsa As Range, line As Range, linecsa As Range
    

    ThisWorkbook.Sheets("EXEMPLO").Select
    Set listcods = ThisWorkbook.Sheets("EXEMPLO").Range("b2", Range("b1").End(xlDown))
     
'------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
    
    'Abre arquivo selecionado
    'Atribui o nome dos arquivos usados para a variavel
    
    Workbooks.Open (endereco), , ReadOnly:=False
    nomearquivo = ActiveWorkbook.Name
    princarquivo = ThisWorkbook.Name
    '----------------------------------------------------------------------------------------------------
            Dim linFinal As Long
            Dim wsCsa As Worksheet
            
    
    'Cria o ID e Procura o CSA correspondente e o salva na planilha principal
    
    
    Set listcodscsa = Workbooks(nomearquivo).Sheets(1).Range("A2", Range("A1").End(xlDown))
    Set wsCsa = Workbooks(nomearquivo).Sheets(1)
    linFinal = wsCsa.Range("B1").End(xlDown).Row
    ActiveSheet.ListObjects("BUSCACSA").Resize Range(Cells(1, 1), Cells(linFinal, 14))
    

        ThisWorkbook.Sheets(1).Range("d1") = "ID"
        ThisWorkbook.Sheets(1).Range("e1") = "CSA"
    
        cont = 2
            
            For Each line In listcods
           
                line.Offset(0, 2) = WorksheetFunction.Concat(ThisWorkbook.Sheets(1).Cells(cont, 2), ThisWorkbook.Sheets(1).Cells(cont, 3))
                line.Offset(0, 3) = WorksheetFunction.XLookup(ThisWorkbook.Sheets(1).Cells(cont, 4), Workbooks(nomearquivo).Sheets(1).Range("M:M"), Workbooks(nomearquivo).Sheets(1).Range("A:A"), "-")
                cont = cont + 1
                
            Next
                 
'------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
        
        Select_range
        Workbooks(nomearquivo).Close SeveChanges = False
        organizar_Similar
 
End Sub

Private Sub Select_range()
' "Seleciona" a area a ser copiada, copia e cola em nova aba
Dim linha As Long, coluna As Long, rangenew As Range

Workbooks(nomearquivo).Sheets(1).Activate
linha = Range("a1").End(xlDown).Row
coluna = Range("a1").End(xlToRight).Column


Set rangenew = Workbooks(nomearquivo).Sheets(1).Range("a1", Cells(linha, coluna))
ThisWorkbook.Sheets.Add After:=ActiveSheet
ThisWorkbook.Sheets(2).Name = "SIMILAR"
rangenew.Copy
ThisWorkbook.Worksheets("SIMILAR").Range("a1").PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
Application.CutCopyMode = False
End Sub

Private Sub organizar_Similar()
    Dim colorg As Range, colfun As Range
    '-----------------------------------------------------------------------------
    ' Unifica os nomes dos Produtos
        
        Range("B:D").Replace What:="NULL", Replacement:="", LookAt:=xlPart, _
            SearchOrder:=xlByRows, MatchCase:=False, SearchFormat:=False, _
            ReplaceFormat:=False, FormulaVersion:=xlReplaceFormula2
        
        
        Cells(2, 19).FormulaR1C1 = "=RC[-17] & "" "" & RC[-16] & "" "" & RC[-15]"
        Range("S2").Copy
        Range("K2", Range("K1").End(xlDown)).Offset(0, 8).PasteSpecial
        Range("K2", Range("K1").End(xlDown)).Offset(0, 8).Copy
        Range("K2", Range("K1").End(xlDown)).Offset(0, 8).PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
        Application.CutCopyMode = False
        
        Cells(2, 2) = "=TRIM(RC[17])"
        Range("B2").Copy
        Range("A2", Range("A1").End(xlDown)).Offset(0, 1).PasteSpecial
        Range("A2", Range("A1").End(xlDown)).Offset(0, 1).Copy
        Range("A2", Range("A1").End(xlDown)).Offset(0, 1).PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
    
        
    Application.CutCopyMode = False
    
End Sub
