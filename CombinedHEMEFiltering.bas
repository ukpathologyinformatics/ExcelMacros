Attribute VB_Name = "ModuleUniversalHemeFiltering"
Public Sub UniversalHemeFiltering()
Attribute UniversalHemeFiltering.VB_ProcData.VB_Invoke_Func = "C\n14"
'
' UniversalHemeFiltering Macro
'
' Keyboard Shortcut: Ctrl+Shift+C
'
    Dim RowsBetweenInfoCells as Integer
    Rows("1:1").Select
    Selection.AutoFilter
    IF Range("A1").Value = "#CHROM" THEN
        Columns("F:L").Select
        Selection.EntireColumn.Hidden = True
        Columns("N:R").Select
        Selection.EntireColumn.Hidden = True
        Columns("T:V").Select
        Selection.EntireColumn.Hidden = True
        Columns("X").Select
        Selection.EntireColumn.Hidden = True
        Columns("AJ:AS").Select
        Selection.EntireColumn.Hidden = True
        Columns("BC").Select
        Range(Selection, Selection.End(xlToRight)).Select
        Selection.EntireColumn.Hidden = True
        Range("RW1").Select
        ActiveCell.FormulaR1C1 = "Notes"
        Range("RW2").Select
        Columns("RW:RW").ColumnWidth = 16.89
        ActiveWindow.ScrollColumn = 4
        ActiveWindow.ScrollColumn = 3
        ActiveWindow.ScrollColumn = 1
        Columns("RW:RW").ColumnWidth = 20
        Columns("RW:RW").ColumnWidth = 28.78
        Columns("RW:RW").ColumnWidth = 31.56
        ActiveSheet.Range("$A$1:$RV$708").AutoFilter Field:=25, Criteria1:="<=0.03" _
            , Operator:=xlOr, Criteria2:="=-"
        ActiveSheet.Range("$A$1:$RV$708").AutoFilter Field:=28, Criteria1:=Array( _
            "frameshift_variant", "inframe_insertion", "inframe_deletion", "stop_gained", "protein_altering_variant", "missense_variant", "splice_acceptor_variant", "coding_sequence_variant&5_prime_UTR_variant", "missense_variant&splice_region_variant", "inframe_insertion"), Operator _
            :=xlFilterValues
        Range("K1").Select
        Range(Selection, Selection.End(xlDown)).Select
        Selection.FormatConditions.AddColorScale ColorScaleType:=3
        Selection.FormatConditions(Selection.FormatConditions.Count).SetFirstPriority
        Selection.FormatConditions(1).ColorScaleCriteria(1).Type = _
            xlConditionValueLowestValue
        With Selection.FormatConditions(1).ColorScaleCriteria(1).FormatColor
            .Color = 8109667
            .TintAndShade = 0
        End With
        Selection.FormatConditions(1).ColorScaleCriteria(2).Type = _
            xlConditionValuePercentile
        Selection.FormatConditions(1).ColorScaleCriteria(2).Value = 50
        With Selection.FormatConditions(1).ColorScaleCriteria(2).FormatColor
            .Color = 8711167
            .TintAndShade = 0
        End With
        Selection.FormatConditions(1).ColorScaleCriteria(3).Type = _
            xlConditionValueHighestValue
        With Selection.FormatConditions(1).ColorScaleCriteria(3).FormatColor
            .Color = 7039480
            .TintAndShade = 0
        End With
        Selection.FormatConditions(1).ColorScaleCriteria(1).Type = _
            xlConditionValueLowestValue
        With Selection.FormatConditions(1).ColorScaleCriteria(1).FormatColor
            .Color = 7039480
            .TintAndShade = 0
        End With
        Selection.FormatConditions(1).ColorScaleCriteria(2).Type = _
            xlConditionValuePercentile
        Selection.FormatConditions(1).ColorScaleCriteria(2).Value = 50
        With Selection.FormatConditions(1).ColorScaleCriteria(2).FormatColor
            .Color = 8711167
            .TintAndShade = 0
        End With
        Selection.FormatConditions(1).ColorScaleCriteria(3).Type = _
            xlConditionValueHighestValue
        With Selection.FormatConditions(1).ColorScaleCriteria(3).FormatColor
            .Color = 8109667
            .TintAndShade = 0
        End With
        Rows("1:1").Select
        Range("RW1").Select
        Columns("L:L").ColumnWidth = 13.11
        Columns("L:L").ColumnWidth = 13.67
        Columns("L:L").ColumnWidth = 14.22
        
        RowsBetweenInfoCells = 13
        ActiveWindow.ScrollRow = 1
        Range("L1").Select
    Else
        ' Add Notes Column
        AfterLastColumn = Cells(1, Columns.Count).End(xlToLeft).Column + 1
        Cells(1, AfterLastColumn).FormulaR1C1 = "Notes"
        Cells(1, AfterLastColumn).Font.Bold = True
        Columns(AfterLastColumn).ColumnWidth = 32

        ' Find Filter Columns (MAF and Consequence)
        Dim c as Integer
        Dim MAFColumn as Long
        Dim MostSevereConsquenceColumn as Long
        For c = 1 to Columns.Count
            If Cells(1, c).Value = "Max MAF" Then 
                MAFColumn = c
            ElseIf Cells(1, c).Value = "Most Severe Consequence" Then
                MostSevereConsquenceColumn = c
            End If
        Next c

        ' Add filters to Columns
        ActiveSheet.Range("$A$1:$RV$10000").AutoFilter Field:=MAFColumn, Criteria1:="<=0.03"
        ActiveSheet.Range("$A$1:$RV$10000").AutoFilter Field:=MostSevereConsquenceColumn, Criteria1:=Array( _
            "frameshift_variant", "inframe_insertion", "inframe_deletion", "stop_gained", "protein_altering_variant", "missense_variant", "splice_acceptor_variant", "coding_sequence_variant&5_prime_UTR_variant", "missense_variant&splice_region_variant", "inframe_insertion"), Operator _
            :=xlFilterValues
        
        RowsBetweenInfoCells = 4
        ActiveWindow.ScrollRow = 1
        Columns(6).ColumnWidth = 15
        Columns(6 + RowsBetweenInfoCells).ColumnWidth = 15
        Range("F1").Select
    End If

    Range(Selection, Selection.End(xlDown)).Select
    Selection.End(xlDown).Select
    Do
        ActiveCell.Offset(1, 0).Select
    Loop While ActiveCell.EntireRow.Hidden = True
    
    ActiveCell.Offset(3, 0).Select
    ActiveCell.FormulaR1C1 = "Avg Coverage"
    
    ActiveCell.Offset(3, RowsBetweenInfoCells).Select
    ActiveCell.FormulaR1C1 = "MRD INFO HERE"
    Range("A1").Select
End Sub