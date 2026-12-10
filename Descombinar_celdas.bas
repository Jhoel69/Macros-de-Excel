Attribute VB_Name = "Module4"
Sub DescombinarYRellenar()
    Dim c As Range, area As Range, v As Variant
    For Each c In Selection
        If c.MergeCells Then
            Set area = c.MergeArea
            v = area.Cells(1, 1).Value
            area.UnMerge
            area.Value = v
        End If
    Next c
End Sub

