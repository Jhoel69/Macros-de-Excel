Attribute VB_Name = "Module6"
Sub LimpiarTextoSeleccion()
    Dim c As Range
    For Each c In Selection
        If VarType(c.Value) = vbString Then
            c.Value = Application.WorksheetFunction.Trim(Replace(c.Value, Chr(160), " "))
        End If
    Next c
End Sub

