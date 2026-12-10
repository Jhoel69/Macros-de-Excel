Attribute VB_Name = "Module2"
Sub AutoAjustarTodo()
    With ActiveSheet
        .Cells.EntireColumn.AutoFit
        .Cells.EntireRow.AutoFit
    End With
End Sub

