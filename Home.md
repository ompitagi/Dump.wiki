If Not Intersect(Target, Range("B8")) Is Nothing Then
    Application.EnableEvents = False
    Call LoadSchedulePlan
    Application.EnableEvents = True
    Exit Sub
End If