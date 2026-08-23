Welcome to the Dump wiki!

hey 
Private Sub Worksheet_Change(ByVal Target As Range)

    If Intersect(Target, Range("C2:C3")) Is Nothing Then Exit Sub

    On Error GoTo SafeExit
    Application.EnableEvents = False

    Dim wsDB As Worksheet
    Set wsDB = ThisWorkbook.Sheets("database")

    Dim dbRow As Long
    Dim oldDate As Variant, oldShift As Variant

    oldDate = Range("J1").Value
    oldShift = Range("J2").Value

    If Range("C4").Value <> "" And oldDate <> "" Then
        dbRow = wsDB.Cells(wsDB.Rows.Count, 1).End(xlUp).Row + 1
        wsDB.Cells(dbRow, 1).Value = oldDate
        wsDB.Cells(dbRow, 2).Value = oldShift
        wsDB.Cells(dbRow, 3).Value = Range("C4").Value
        wsDB.Cells(dbRow, 4).Value = Range("C5").Value
        wsDB.Cells(dbRow, 5).Value = Range("C6").Value
        wsDB.Cells(dbRow, 6).Value = Range("C7").Value
    End If

    Range("C4:C7").ClearContents

    Dim i As Long
    For i = 2 To wsDB.Cells(wsDB.Rows.Count, 1).End(xlUp).Row
        If Format(wsDB.Cells(i, 1).Value, "yyyy-mm-dd") = Format(Range("C2").Value, "yyyy-mm-dd") And _
           CStr(wsDB.Cells(i, 2).Value) = CStr(Range("C3").Value) Then
            Range("C4").Value = wsDB.Cells(i, 3).Value
            Range("C5").Value = wsDB.Cells(i, 4).Value
            Range("C6").Value = wsDB.Cells(i, 5).Value
            Range("C7").Value = wsDB.Cells(i, 6).Value
            Exit For
        End If
    Next i

    Range("J1").Value = Range("C2").Value
    Range("J2").Value = Range("C3").Value

SafeExit:
    Application.EnableEvents = True

End Sub

