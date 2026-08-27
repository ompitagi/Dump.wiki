Private Sub LoadSchedulePlan()
    Dim sched As String
    sched = Range("B8").Value

    Dim planCells As Variant
    planCells = Array("W3", "Y3", "AA3", "AC3", "AE3", "AG3", "AI3", "AK3", "AM3")

    Dim srcRange As Range
    Dim hrs As Integer

    Select Case sched
        Case "A"
            Set srcRange = Range("E25:K25"): hrs = 7
        Case "B"
            Set srcRange = Range("E26:L26"): hrs = 8
        Case "C"
            Set srcRange = Range("E27:I27"): hrs = 5
        Case Else
            Exit Sub
    End Select

    Dim i As Integer
    For i = 0 To 8
        If i < hrs Then
            Range(planCells(i)).Value = srcRange.Cells(1, i + 1).Value
        Else
            Range(planCells(i)).ClearContents
        End If
    Next i
End Sub