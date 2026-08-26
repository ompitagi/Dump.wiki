Private Sub Worksheet_Change(ByVal Target As Range)

If Intersect(Target, Range("B1:B2")) Is Nothing Then Exit Sub

On Error GoTo SafeExit
Application.EnableEvents = False

Dim wsProd As Worksheet, wsDelay As Worksheet
Set wsProd = ThisWorkbook.Sheets("DB_production")
Set wsDelay = ThisWorkbook.Sheets("DB_Delay")

Dim oldDate As Variant, oldShift As Variant
oldDate = Range("BA1").Value
oldShift = Range("BA2").Value

Dim dbRow As Long, r As Long, i As Long
Const FIRSTROW As Long = 5
Const lastRow As Long = 44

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
       wsProd.Range("C" & dbRow & ":T" & dbRow).Value = Range("W3:AN3").Value
       wsProd.Range("U" & dbRow).Value = Range("AP3").Value
       wsProd.Range("V" & dbRow).Value = Range("AO3").Value
       '---body_details---
       wsProd.Cells(dbRow, 25).Value = Range("I4").Value ' Innova_Start (col Y = 25)
wsProd.Cells(dbRow, 26).Value = Range("J4").Value ' Innova_End (col Z = 26)
wsProd.Cells(dbRow, 27).Value = Range("I5").Value ' Fortuner_Start (col AA = 27)
wsProd.Cells(dbRow, 28).Value = Range("J5").Value ' Fortuner_End (col AB = 28)
wsProd.Cells(dbRow, 29).Value = Range("I6").Value ' CMPV_Start (col AC = 29)
wsProd.Cells(dbRow, 30).Value = Range("J6").Value ' CMPV_End (col AD = 30)
wsProd.Cells(dbRow, 31).Value = Range("E4").Value ' MPV (col AE = 31)
wsProd.Cells(dbRow, 32).Value = Range("E5").Value ' SUV (col AF = 32)
wsProd.Cells(dbRow, 33).Value = Range("E6").Value ' CMPV (col AG = 33)
            
    End If

    ' --- Delete existing DB_Delay row(s) for old date/shift ---
    For i = wsDelay.Cells(wsDelay.Rows.Count, 1).End(xlUp).Row To 4 Step -1
        If Format(wsDelay.Cells(i, 1).Value, "yyyy-mm-dd") = Format(oldDate, "yyyy-mm-dd") And _
           CStr(wsDelay.Cells(i, 2).Value) = CStr(oldShift) Then
            wsDelay.Rows(i).Delete
        End If
        

    Next i

    ' --- Re-save every filled delay row ---
    For r = FIRSTROW To lastRow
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
Call SortDatabase(wsProd, 2, 1, 2, 22)
Call SortDatabase(wsDelay, 3, 1, 2, 28)

' STEP B: Clear both blocks
Range("W3:AN3").ClearContents
Range("N" & FIRSTROW & ":AN" & lastRow).ClearContents
Range("N" & FIRSTROW & ":AN" & lastRow).ClearContents

' STEP C1: Reload production summary
For i = 3 To wsProd.Cells(wsProd.Rows.Count, 1).End(xlUp).Row
    If Format(wsProd.Cells(i, 1).Value, "yyyy-mm-dd") = Format(Range("B1").Value, "yyyy-mm-dd") And _
       CStr(wsProd.Cells(i, 2).Value) = CStr(Range("B2").Value) Then
        Range("W3:AN3").Value = wsProd.Range(wsProd.Cells(i, 3), wsProd.Cells(i, 20)).Value
        'body summary
        Range("I4").Value = wsProd.Cells(i, 25).Value
Range("J4").Value = wsProd.Cells(i, 26).Value
Range("I5").Value = wsProd.Cells(i, 27).Value
Range("J5").Value = wsProd.Cells(i, 28).Value
Range("I6").Value = wsProd.Cells(i, 29).Value
Range("J6").Value = wsProd.Cells(i, 30).Value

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
        Range(Cells(loadRow, "Q"), Cells(loadRow, "AN")).Value = _
            wsDelay.Range(wsDelay.Cells(i, 3), wsDelay.Cells(i, 26)).Value
        loadRow = loadRow + 1
    End If
Next i

Range("BA1").Value = Range("B1").Value
Range("BA2").Value = Range("B2").Value
SafeExit:
Application.EnableEvents = True
End Sub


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

 
 
 

