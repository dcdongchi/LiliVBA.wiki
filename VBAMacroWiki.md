Welcome to the LiliVBA wiki!

Here is the Marco VBA

Sub Macro1()
'
' Macro1 Macro
'
' Keyboard Shortcut: Ctrl+u
'

    Dim mainworkBook As Workbook

    Set mainworkBook = ActiveWorkbook
    
    Dim currentName As String
    currentName = ActiveSheet.Name
    
    Dim sheetExists As Boolean
    
    Dim i As Integer
    
    sheetExists = False
    
    With mainworkBook
        For i = 1 To .Sheets.Count
        If .Sheets(i).Name = "SheetT" Then
        sheetExists = True
        
        Exit For
        End If
        Next i
        
        Application.DisplayAlerts = False 'switching off the alert button

        If (sheetExists) Then .Sheets("SheetT").Delete
        
        Application.DisplayAlerts = True 'switching on the alert button
        
    End With
    
    mainworkBook.Sheets.Add.Name = "SheetT"
    
    Sheets(currentName).Select
    ActiveWindow.SmallScroll Down:=-18
    Range("A1:G13").Select
    
    ActiveWorkbook.Worksheets(currentName).PivotTables("PivotTable2").PivotCache. _
        CreatePivotTable TableDestination:="SheetT!R3C1", TableName:="PivotTable3" _
        , DefaultVersion:=7
    Sheets("SheetT").Select
    Cells(3, 1).Select
    With ActiveSheet.PivotTables("PivotTable3")
        .ColumnGrand = True
        .HasAutoFormat = True
        .DisplayErrorString = False
        .DisplayNullString = True
        .EnableDrilldown = True
        .ErrorString = ""
        .MergeLabels = False
        .NullString = ""
        .PageFieldOrder = 2
        .PageFieldWrapCount = 0
        .PreserveFormatting = True
        .RowGrand = True
        .SaveData = True
        .PrintTitles = False
        .RepeatItemsOnEachPrintedPage = True
        .TotalsAnnotation = False
        .CompactRowIndent = 1
        .InGridDropZones = False
        .DisplayFieldCaptions = True
        .DisplayMemberPropertyTooltips = False
        .DisplayContextTooltips = True
        .ShowDrillIndicators = True
        .PrintDrillIndicators = False
        .AllowMultipleFilters = False
        .SortUsingCustomLists = True
        .FieldListSortAscending = False
        .ShowValuesRow = False
        .CalculatedMembersInFilters = False
        .RowAxisLayout xlCompactRow
    End With
    With ActiveSheet.PivotTables("PivotTable3").PivotCache
        .RefreshOnFileOpen = False
        .MissingItemsLimit = xlMissingItemsDefault
    End With
    ActiveSheet.PivotTables("PivotTable3").RepeatAllLabels xlRepeatLabels
    With ActiveSheet.PivotTables("PivotTable3").PivotFields("credit/debit")
        .Orientation = xlRowField
        .Position = 1
    End With
    With ActiveSheet.PivotTables("PivotTable3").PivotFields("secondary")
        .Orientation = xlRowField
        .Position = 2
    End With
    With ActiveSheet.PivotTables("PivotTable3").PivotFields("counter party")
        .Orientation = xlRowField
        .Position = 3
    End With
    ActiveSheet.PivotTables("PivotTable3").AddDataField ActiveSheet.PivotTables( _
        "PivotTable3").PivotFields("currency amount"), "Sum of currency amount", xlSum
    With ActiveSheet.PivotTables("PivotTable3").PivotFields( _
        "Sum of currency amount")
        .Caption = "Count of currency amount"
        .Function = xlCount
    End With
    ActiveSheet.PivotTables("PivotTable3").AddDataField ActiveSheet.PivotTables( _
        "PivotTable3").PivotFields("currency amount"), "Sum of currency amount", xlSum
    ActiveSheet.PivotTables("PivotTable3").AddDataField ActiveSheet.PivotTables( _
        "PivotTable3").PivotFields("currency amount"), "Sum of currency amount2", xlSum
    With ActiveSheet.PivotTables("PivotTable3").PivotFields( _
        "Sum of currency amount2")
        .Calculation = xlPercentOfParent
        .BaseField = "credit/debit"
        .NumberFormat = "0.00%"
    End With
    Range("C3:C4").Select
    ActiveSheet.PivotTables("PivotTable3").PivotSelect "'Sum of currency amount'", _
        xlDataAndLabel, True
    Columns("C:C").Select
    ActiveWorkbook.Worksheets("Sheet4").Sort.SortFields.Clear
    ActiveWorkbook.Worksheets("Sheet4").Sort.SortFields.Add2 Key:=Range("C1:C24") _
        , SortOn:=xlSortOnValues, Order:=xlDescending, DataOption:=xlSortNormal
    Range("C3").Select
    ActiveSheet.Range("$C$3").Sort Order1:=xlDescending, Type:=xlSortLabels, _
        OrderCustom:=1, Orientation:=xlLeftToRight
    Range("F13").Select
End Sub
