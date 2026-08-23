Private Sub Worksheet_Change(ByVal Target As Range)

    If Intersect(Target, Range("B1:B2")) Is Nothing Then Exit Sub

    On Error GoTo SafeExit
    Application.EnableEvents = False

    Dim wsProd As Worksheet, wsDelay As Worksheet
    Set wsProd = ThisWorkbook.Sheets("DB_production")
    Set wsDelay = ThisWorkbook.Sheets("DB_Delay")

    Dim oldDate As Variant, oldShift As Variant
    oldDate = Range("J1").Value
    oldShift = Range("J2").Value

    Dim dbRow As Long, r As Long, i As Long
    Const FIRSTROW As Long = 5
    Const LASTROW As Long = 44

    If oldDate <> "" Then

        ' --- Delete existing DB_production row(s) for old date/shift ---
        For i = wsProd.Cells(wsProd.Rows.Count, 1).End(xlUp).Row To 3 Step -1
            If Format(wsProd.Cells(i, 1).Value, "yyyy-mm-dd") = Format(oldDate, "yyyy-mm-dd") And _
               CStr(wsProd.Cells(i, 2).Value) = CStr(oldShift) Then
                wsProd.Rows(i).Delete
            End If
        Next i

        ' --- Re-save production summary ONLY if it has real data ---
        If Application.WorksheetFunction.CountA(Range("W3:AN3")) > 0 Then
            dbRow = wsProd.Cells(wsProd.Rows.Count, 1).End(xlUp).Row + 1
            If dbRow < 3 Then dbRow = 3
            wsProd.Cells(dbRow, 1).Value = oldDate
            wsProd.Cells(dbRow, 2).Value = oldShift
            wsProd.Range(wsProd.Cells(dbRow, 3), wsProd.Cells(dbRow, 22)).Value = _
                Range("W3:AN3").Value
        End If

        ' --- Delete existing DB_Delay row(s) for old date/shift ---
        For i = wsDelay.Cells(wsDelay.Rows.Count, 1).End(xlUp).Row To 4 Step -1
            If Format(wsDelay.Cells(i, 1).Value, "yyyy-mm-dd") = Format(oldDate, "yyyy-mm-dd") And _
               CStr(wsDelay.Cells(i, 2).Value) = CStr(oldShift) Then
                wsDelay.Rows(i).Delete
            End If
        Next i

        ' --- Re-save every filled delay row ---
        For r = FIRSTROW To LASTROW
            If Cells(r, "Q").Value <> "" Then
                dbRow = wsDelay.Cells(wsDelay.Rows.Count, 1).End(xlUp).Row + 1
                If dbRow < 4 Then dbRow = 4
                wsDelay.Cells(dbRow, 1).Value = oldDate
                wsDelay.Cells(dbRow, 2).Value = oldShift
                wsDelay.Range(wsDelay.Cells(dbRow, 3), wsDelay.Cells(dbRow, 28)).Value = _
                    Range(Cells(r, "Q"), Cells(r, "AP")).Value
            End If
        Next r

    End If

    ' STEP B: Clear both blocks
    Range("W3:AN3").ClearContents
    Range("N" & FIRSTROW & ":AP" & LASTROW).ClearContents

    ' STEP C1: Reload production summary
    For i = 3 To wsProd.Cells(wsProd.Rows.Count, 1).End(xlUp).Row
        If Format(wsProd.Cells(i, 1).Value, "yyyy-mm-dd") = Format(Range("B1").Value, "yyyy-mm-dd") And _
           CStr(wsProd.Cells(i, 2).Value) = CStr(Range("B2").Value) Then
            Range("W3:AN3").Value = wsProd.Range(wsProd.Cells(i, 3), wsProd.Cells(i, 22)).Value
            Exit For
        End If
    Next i

    ' STEP C2: Reload delay rows
    Dim loadRow As Long
    loadRow = FIRSTROW
    For i = 4 To wsDelay.Cells(wsDelay.Rows.Count, 1).End(xlUp).Row
        If Format(wsDelay.Cells(i, 1).Value, "yyyy-mm-dd") = Format(Range("B1").Value, "yyyy-mm-dd") And _
           CStr(wsDelay.Cells(i, 2).Value) = CStr(Range("B2").Value) Then
            Cells(loadRow, "N").Value = loadRow - FIRSTROW + 1
            Range(Cells(loadRow, "Q"), Cells(loadRow, "AP")).Value = _
                wsDelay.Range(wsDelay.Cells(i, 3), wsDelay.Cells(i, 28)).Value
            loadRow = loadRow + 1
        End If
    Next i

    Range("J1").Value = Range("B1").Value
    Range("J2").Value = Range("B2").Value

SafeExit:
    Application.EnableEvents = True

End Sub