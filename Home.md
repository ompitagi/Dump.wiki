If Application.WorksheetFunction.CountA(Range("W3:AN3")) > 0 Then
        dbRow = wsProd.Cells(wsProd.Rows.Count, 1).End(xlUp).Row + 1
        If dbRow < 3 Then dbRow = 3
        wsProd.Cells(dbRow, 1).Value = oldDate
        wsProd.Cells(dbRow, 2).Value = oldShift
        wsProd.Range("C" & dbRow & ":T" & dbRow).Value = Range("W3:AN3").Value
        wsProd.Range("U" & dbRow).Value = Range("AP3").Value
        wsProd.Range("V" & dbRow).Value = Range("AO3").Value
    End If