Attribute VB_Name = "Module11"
Sub FinalHemeFiltering()
Attribute FinalHemeFiltering.VB_ProcData.VB_Invoke_Func = "C\n14"
'
' HemeFiltering Macro
'
' Keyboard Shortcut: Ctrl+Shift+C
'
    Rows("1:1").Select
    Selection.AutoFilter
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
    
        ActiveWindow.ScrollRow = 1
    Range("L1").Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.End(xlDown).Select
    Do
        ActiveCell.Offset(1, 0).Select
    Loop While ActiveCell.EntireRow.Hidden = True
    
    ActiveCell.Offset(3, 0).Select
    ActiveCell.FormulaR1C1 = "Avg Coverage"
    
    ActiveCell.Offset(3, 13).Select
    ActiveCell.FormulaR1C1 = "MRD INFO HERE"
    
    
End Sub
Sub undertable()
Attribute undertable.VB_ProcData.VB_Invoke_Func = " \n14"
'
' undertable Macro
'

    ActiveWindow.ScrollRow = 1
    Range("L1").Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.End(xlDown).Select
    Do
        ActiveCell.Offset(1, 0).Select
    Loop While ActiveCell.EntireRow.Hidden = True
    
    ActiveCell.Offset(3, 0).Select
    ActiveCell.FormulaR1C1 = "Avg Coverage"
End Sub
