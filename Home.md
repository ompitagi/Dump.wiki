' --- Re-save production summary ONLY if it has real data ---
If Application.WorksheetFunction.CountA(Range("W3:AN3")) > 0 Then
    dbRow = wsProd.Cells(wsProd.Rows.Count, 1).End(xlUp).Row + 1
    If dbRow < 3 Then dbRow = 3
    wsProd.Cells(dbRow, 1).Value = oldDate
    wsProd.Cells(dbRow, 2).Value = oldShift
    wsProd.Range("C" & dbRow & ":T" & dbRow).Value = Range("W3:AN3").Value
    wsProd.Range("U" & dbRow).Value = Range("AP3").Value
    wsProd.Range("V" & dbRow).Value = Range("AO3").Value
ElseIf Application.WorksheetFunction.CountA(Range("I4:J6")) > 0 Then
    dbRow = wsProd.Cells(wsProd.Rows.Count, 1).End(xlUp).Row + 1
    If dbRow < 3 Then dbRow = 3
    wsProd.Cells(dbRow, 1).Value = oldDate
    wsProd.Cells(dbRow, 2).Value = oldShift
End If

If Application.WorksheetFunction.CountA(Range("W3:AN3")) > 0 Or _
   Application.WorksheetFunction.CountA(Range("I4:J6")) > 0 Then
    wsProd.Cells(dbRow, 25).Value = Range("I4").Value
    wsProd.Cells(dbRow, 26).Value = Range("J4").Value
    wsProd.Cells(dbRow, 27).Value = Range("I5").Value
    wsProd.Cells(dbRow, 28).Value = Range("J5").Value
    wsProd.Cells(dbRow, 29).Value = Range("I6").Value
    wsProd.Cells(dbRow, 30).Value = Range("J6").Value
    wsProd.Cells(dbRow, 31).Value = Range("E4").Value
    wsProd.Cells(dbRow, 32).Value = Range("E5").Value
    wsProd.Cells(dbRow, 33).Value = Range("E6").Value
End If