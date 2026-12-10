Attribute VB_Name = "Module3"
Sub LimpiarFiltros()
    With ActiveSheet
        If .FilterMode Then .ShowAllData
    End With
End Sub

