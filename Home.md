Private Sub SortDatabase(ws As Worksheet, headerRow As Long, dateCol As Long, shiftCol As Long, lastCol As Long)
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, dateCol).End(xlUp).Row
    If lastRow <= headerRow Then Exit Sub

    Dim helperCol As Long
    helperCol = lastCol + 2
    Dim r As Long

    For r = headerRow + 1 To lastRow
        Select Case ws.Cells(r, shiftCol).Value
            Case "White": ws.Cells(r, helperCol).Value = 1
            Case "Yellow": ws.Cells(r, helperCol).Value = 2
            Case "Orange": ws.Cells(r, helperCol).Value = 3
            Case Else: ws.Cells(r, helperCol).Value = 4
        End Select
    Next r

    With ws.Sort
        .SortFields.Clear
        .SortFields.Add Key:=ws.Range(ws.Cells(headerRow + 1, dateCol), ws.Cells(lastRow, dateCol)), Order:=xlAscending
        .SortFields.Add Key:=ws.Range(ws.Cells(headerRow + 1, helperCol), ws.Cells(lastRow, helperCol)), Order:=xlAscending
        .SetRange ws.Range(ws.Cells(headerRow + 1, 1), ws.Cells(lastRow, helperCol))
        .Header = xlNo
        .Apply
    End With

    ws.Range(ws.Cells(headerRow + 1, helperCol), ws.Cells(lastRow, helperCol)).ClearContents
End Sub