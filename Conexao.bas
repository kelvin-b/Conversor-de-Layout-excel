Attribute VB_Name = "Conexao"
Sub Conexao_Base()
    
    Dim caminho As String
    
    caminho = ThisWorkbook.Sheets("Importante").Range("B2").Value
    ActiveWorkbook.Connections("Consulta - caminho").Refresh
    
   ExcluirConsultaRelatorio
    '-------------------------------------------------------------------------------------------------------------------
    Application.CutCopyMode = False
    
    ActiveWorkbook.Queries.Add Name:="BASE_ATUAL", Formula:= _
        "let" & Chr(13) & "" & Chr(10) & "    Fonte = Folder.Files(caminho)," & Chr(13) & "" & Chr(10) & "    #""Arquivos Ocultos Filtrados1"" = Table.SelectRows(Fonte, each [Attributes]?[Hidden]? <> true)," & Chr(13) & "" & Chr(10) & "    #""Invocar Função Personalizada1"" = Table.AddColumn(#""Arquivos Ocultos Filtrados1"", ""TRANSFORMARARQUIVO"", each #""TRANSFORMARARQUIVO""([Content]))," & Chr(13) & "" & Chr(10) & "    #""Coluna" & _
        "s Renomeadas1"" = Table.RenameColumns(#""Invocar Função Personalizada1"", {""Name"", ""Nome da Origem""})," & Chr(13) & "" & Chr(10) & "    #""Outras Colunas Removidas1"" = Table.SelectColumns(#""Colunas Renomeadas1"", {""Nome da Origem"", ""TRANSFORMARARQUIVO""})," & Chr(13) & "" & Chr(10) & "    #""Coluna de Tabela Expandida1"" = Table.ExpandTableColumn(#""Outras Colunas Removidas1"", ""TRANSFORMARARQUIVO"", Table.Co" & _
        "lumnNames(#""TRANSFORMARARQUIVO""(#""AMOSTRA"")))," & Chr(13) & "" & Chr(10) & "    #""Colunas Removidas"" = Table.RemoveColumns(#""Coluna de Tabela Expandida1"",{""Nome da Origem"", ""Cnl"", ""DataModificacao""})," & Chr(13) & "" & Chr(10) & "    #""Coluna Mesclada Inserida"" = Table.AddColumn(#""Colunas Removidas"", ""ID"", each Text.Combine({[FabricanteSimilar], [ReferenciaFabricante]}, """"), type text)" & Chr(13) & "" & Chr(10) & "in" & Chr(13) & "" & Chr(10) & "    #""Coluna Mesclada Ins" & _
        "erida"""
    
    ActiveWorkbook.Queries.Add Name:="AMOSTRA", Formula:= _
        "let" & Chr(13) & "" & Chr(10) & "    Fonte = Folder.Files(caminho)," & Chr(13) & "" & Chr(10) & "    Navegação1 = Fonte{0}[Content]" & Chr(13) & "" & Chr(10) & "in" & Chr(13) & "" & Chr(10) & "    Navegação1"
    
    ActiveWorkbook.Queries.Add Name:="PARAMETRO", Formula:= _
        "#""AMOSTRA"" meta [IsParameterQuery=true, BinaryIdentifier=#""AMOSTRA"", Type=""Binary"", IsParameterQueryRequired=true]"
    
    ActiveWorkbook.Queries.Add Name:="TRANSFORMAR", Formula _
        := _
        "let" & Chr(13) & "" & Chr(10) & "    Fonte = Csv.Document(PARAMETRO,[Delimiter="";"", Columns=14, Encoding=1252, QuoteStyle=QuoteStyle.None])," & Chr(13) & "" & Chr(10) & "    #""Cabeçalhos Promovidos"" = Table.PromoteHeaders(Fonte, [PromoteAllScalars=true])" & Chr(13) & "" & Chr(10) & "in" & Chr(13) & "" & Chr(10) & "    #""Cabeçalhos Promovidos"""
    
    ActiveWorkbook.Queries.Add Name:="TRANSFORMARARQUIVO", Formula:= _
        "let" & Chr(13) & "" & Chr(10) & "    Fonte = (PARAMETRO) => let" & Chr(13) & "" & Chr(10) & "        Fonte = Csv.Document(PARAMETRO,[Delimiter="";"", Columns=14, Encoding=1252, QuoteStyle=QuoteStyle.None])," & Chr(13) & "" & Chr(10) & "        #""Cabeçalhos Promovidos"" = Table.PromoteHeaders(Fonte, [PromoteAllScalars=true])" & Chr(13) & "" & Chr(10) & "    in" & Chr(13) & "" & Chr(10) & "        #""Cabeçalhos Promovidos""" & Chr(13) & "" & Chr(10) & "in" & Chr(13) & "" & Chr(10) & "    Fonte"
    
    ThisWorkbook.Connections.Add2 _
        "Consulta - BASE_ATUAL", _
        "Conexão com a consulta 'BASE_ATUAL' na pasta de trabalho.", _
        "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=""BASE_ATUAL"";Extended Properties=""""" _
        , "SELECT * FROM [BASE_ATUAL]", 2
    
    ThisWorkbook.Connections.Add2 _
        "Consulta - AMOSTRA", _
        "Conexão com a consulta 'AMOSTRA' na pasta de trabalho.", _
        "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=""AMOSTRA"";Extended Properties=""""" _
        , "SELECT * FROM [AMOSTRA]", 2
    
    ThisWorkbook.Connections.Add2 "Consulta - PARAMETRO" _
        , "Conexão com a consulta 'PARAMETRO' na pasta de trabalho.", _
        "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=PARAMETRO;Extended Properties=""""" _
        , "SELECT * FROM [PARAMETRO]", 2
    
    ThisWorkbook.Connections.Add2 _
        "Consulta - TRANSFORMAR", _
        "Conexão com a consulta 'TRANSFORMAR' na pasta de trabalho." _
        , _
        "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=""TRANSFORMAR"";Extended Properties=""""" _
        , "SELECT * FROM [TRANSFORMAR]", 2
    
    ThisWorkbook.Connections.Add2 _
        "Consulta - TRANSFORMARARQUIVO", _
        "Conexão com a consulta 'TRANSFORMARARQUIVO' na pasta de trabalho.", _
        "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=""TRANSFORMARARQUIVO"";Extended Properties=""""" _
        , "SELECT * FROM [TRANSFORMARARQUIVO]", 2
        
End Sub

Sub Nova_PlanilhaP()

   Application.CutCopyMode = False
   
    ActiveWorkbook.Queries.Add Name:="BUSCAMARCA", Formula:= _
        "let" & Chr(13) & "" & Chr(10) & "    Fonte = Table.NestedJoin(BASE_ATUAL, {""ID""}, Marcas, {""ID""}, ""Marcas"", JoinKind.Inner)" & Chr(13) & "" & Chr(10) & "in" & Chr(13) & "" & Chr(10) & "    Fonte"
    
    ThisWorkbook.Connections.Add2 "Consulta - BUSCAMARCA", _
        "Conexão com a consulta 'BUSCAMARCA' na pasta de trabalho.", _
        "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=BUSCAMARCA;Extended Properties=""""" _
        , "SELECT * FROM [BUSCAMARCA]", 2
    
    ActiveWorkbook.Queries.Add Name:="BUSCACSA", Formula:= _
        "let" & Chr(13) & "" & Chr(10) & "    Fonte = Table.NestedJoin(BASE_ATUAL, {""ID""}, BUSCAMARCA, {""ID""}, ""BUSCAMARCA"", JoinKind.Inner)" & Chr(13) & "" & Chr(10) & "in" & Chr(13) & "" & Chr(10) & "    Fonte"
    ActiveWorkbook.Worksheets.Add
    ActiveSheet.Name = "BASECSA"
    
    With ActiveSheet.ListObjects.Add(SourceType:=0, Source:= _
        "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=BUSCACSA;Extended Properties=""""" _
        , Destination:=Range("$A$1")).QueryTable
        .CommandType = xlCmdSql
        .CommandText = Array("SELECT * FROM [BUSCACSA]")
        .RowNumbers = False
        .FillAdjacentFormulas = False
        .PreserveFormatting = True
        .RefreshOnFileOpen = False
        .BackgroundQuery = True
        .RefreshStyle = xlInsertDeleteCells
        .SavePassword = False
        .SaveData = True
        .AdjustColumnWidth = True
        .RefreshPeriod = 0
        .PreserveColumnInfo = True
        .ListObject.DisplayName = "BUSCACSA"
        .Refresh BackgroundQuery:=False
    End With
    
End Sub

Sub Salvando_AbaP()
    
    Dim Salvando As String
    Salvando = ThisWorkbook.Path & "/BUSCACSA.xlsx"
    
    Sheets("BASECSA").Select
    Sheets("BASECSA").Copy
    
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
    
    'Deleta a "aba" BASECSA
    Set wsBaseAtual = ThisWorkbook.Sheets("BASECSA")
    wsBaseAtual.Delete
    
    ' Ativa novamente as mensagens de confirmação
    Application.DisplayAlerts = True
    
End Sub

Sub ExcluirConsultaBase()
    
    Dim consulta As WorkbookQuery
    Dim consulta1 As WorkbookQuery
    
    Set consulta = ThisWorkbook.Queries("BUSCACSA")
    Set consulta1 = ThisWorkbook.Queries("BUSCAMARCA")
    
    consulta.Delete
    consulta1.Delete
    
End Sub
Sub ExcluirConsultaRelatorio()

    Dim consulta1 As WorkbookQuery
    Dim consulta2 As WorkbookQuery
    Dim consulta3 As WorkbookQuery
    Dim consulta4 As WorkbookQuery
    Dim consulta5 As WorkbookQuery
    
    ' Substitua "NomeDaConsulta" pelo nome da consulta que você quer excluir
    Set consulta1 = ThisWorkbook.Queries("BASE_ATUAL")
    Set consulta2 = ThisWorkbook.Queries("TRANSFORMAR")
    Set consulta3 = ThisWorkbook.Queries("TRANSFORMARARQUIVO")
    Set consulta4 = ThisWorkbook.Queries("PARAMETRO")
    Set consulta5 = ThisWorkbook.Queries("AMOSTRA")
    
    consulta1.Delete
    consulta2.Delete
    consulta3.Delete
    consulta4.Delete
    consulta5.Delete
    
End Sub

Sub Selecionando_Marcas()
    
    Dim linInicial As Long
    Dim linFinal As Long
    
    
    
    Set wsConfig = ThisWorkbook.Sheets("Importante")
    Set wsSim = ThisWorkbook.Sheets("EXEMPLO")
    
    wsSim.Activate
    linInicial = 2
    linFinal = wsSim.Range("B1").End(xlDown).Row
    wsSim.Range(Cells(linInicial, 2), Cells(linFinal, 3)).Copy
    
    wsConfig.Activate
    wsConfig.Range("D2").PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:= _
        False, Transpose:=False
    
    ActiveWorkbook.Connections("Consulta - Marcas").Refresh
    
    Nova_PlanilhaP
    Salvando_AbaP
    ExcluirConsultaBase
    
    wsConfig.Range("B7") = ThisWorkbook.Path & "/BUSCACSA.xlsx"
    
    wsConfig.Range("D2", "E100003").ClearContents
    
End Sub
