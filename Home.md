wsProd.Cells(dbRow, 24).Value = Range("B8").Value  ' Schedule (col X = 24)

Range("B8").ClearContents

Range("B8").Value = wsProd.Cells(i, 24).Value