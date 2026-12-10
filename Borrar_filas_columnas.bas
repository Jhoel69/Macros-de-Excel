Attribute VB_Name = "Module1"
Sub BorrarVacias()
    Dim ws As Worksheet, r As Long, c As Long
    Set ws = ActiveSheet
    Application.ScreenUpdating = False

    For r = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1 To ws.UsedRange.Row Step -1
        If Application.WorksheetFunction.CountA(ws.Rows(r)) = 0 Then ws.Rows(r).Delete
    Next r

    For c = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1 To ws.UsedRange.Column Step -1
        If Application.WorksheetFunction.CountA(ws.Columns(c)) = 0 Then ws.Columns(c).Delete
    Next c

    Application.ScreenUpdating = True
End Sub

