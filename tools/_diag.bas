Public Sub T()
    Dim o As Object, f As Integer, r As String
    Dim s As Shape, glass As Shape
    On Error GoTo eh
    Set o = CreateObject("LiquidGlassAddin.Connect")
    Dim tgt As Shape
    For Each s In ActiveWindow.View.Slide.Shapes
        If InStr(s.Name, "Rectangle") = 1 Then Set tgt = s
    Next s
    If tgt Is Nothing Then
        r = "NO_TARGET"
    Else
        tgt.Select
        r = "target=" & tgt.Name & vbCrLf
        o.OnApply Nothing
        r = r & o.Diag()
        For Each s In ActiveWindow.View.Slide.Shapes
            If s.Tags("LG_Kind") = "glass" Then Set glass = s
        Next s
        If glass Is Nothing Then
            r = r & vbCrLf & "NO_GLASS_TAG"
        Else
            glass.Select
            r = r & vbCrLf & "---- selected glass ----" & vbCrLf & o.Diag()
        End If
    End If
    f = FreeFile
    Open Environ("TEMP") & "\lg_diag.txt" For Output As #f
    Print #f, r
    Close #f
    Exit Sub
eh:
    f = FreeFile
    Open Environ("TEMP") & "\lg_diag.txt" For Output As #f
    Print #f, "ERR " & Err.Number & " " & Err.Description
    Close #f
End Sub
