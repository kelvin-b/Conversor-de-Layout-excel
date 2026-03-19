Attribute VB_Name = "Módulo3"
Sub Macro1()
Attribute Macro1.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Macro1 Macro
'

'
    ActiveWorkbook.Queries.Add Name:="BASE_ATUAL", Formula:= _
        "let" & Chr(13) & "" & Chr(10) & "    Fonte = Folder.Files(caminho)," & Chr(13) & "" & Chr(10) & "    #""Arquivos Ocultos Filtrados1"" = Table.SelectRows(Fonte, each [Attributes]?[Hidden]? <> true)," & Chr(13) & "" & Chr(10) & "    #""Invocar Função Personalizada1"" = Table.AddColumn(#""Arquivos Ocultos Filtrados1"", ""TRANSFORMARARQUIVO"", each #""TRANSFORMARARQUIVO""([Content]))," & Chr(13) & "" & Chr(10) & "    #""Coluna" & _
        "s Renomeadas1"" = Table.RenameColumns(#""Invocar Função Personalizada1"", {""Name"", ""Nome da Origem""})," & Chr(13) & "" & Chr(10) & "    #""Outras Colunas Removidas1"" = Table.SelectColumns(#""Colunas Renomeadas1"", {""Nome da Origem"", ""TRANSFORMARARQUIVO""})," & Chr(13) & "" & Chr(10) & "    #""Coluna de Tabela Expandida1"" = Table.ExpandTableColumn(#""Outras Colunas Removidas1"", ""TRANSFORMARARQUIVO"", Table.Co" & _
        "lumnNames(#""TRANSFORMARARQUIVO""(#""AMOSTRA"")))," & Chr(13) & "" & Chr(10) & "    #""Colunas Removidas"" = Table.RemoveColumns(#""Coluna de Tabela Expandida1"",{""Nome da Origem""})," & Chr(13) & "" & Chr(10) & "    #""Coluna Mesclada Inserida"" = Table.AddColumn(#""Colunas Removidas"", ""ID"", each Text.Combine({[FabricanteSimilar], [ReferenciaFabricante]}, """"), type text)" & Chr(13) & "" & Chr(10) & "in" & Chr(13) & "" & Chr(10) & "    #""Coluna Mesclada Ins" & _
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
