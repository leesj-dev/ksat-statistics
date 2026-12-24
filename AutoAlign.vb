Option Explicit

' Draws every table on the Output sheet from the Input sheet.
' Calculation of mean / SD candidates is done by run.py; this module only rebuilds
' raw -> standard scores from the mean and SD in Input!C10:D26 and draws.
' The project code page is Mac Roman, so Korean text is never typed here: it is copied from cells.

Private Const CUT_COLOR As Long = 44        ' orange: grade cut
Private Const NO_SCORE As Long = 1          ' black: raw score that cannot occur, or nobody got it
Private Const BLANK_GRADE As Long = 38      ' pink: grade that nobody received

Private limits(1 To 8) As Double
Private pctDigits As Long

Private Sub Worksheet_Activate()
    Dim ok As Boolean
    On Error GoTo Finish
    With Application
        .ScreenUpdating = False
        .EnableEvents = False
        .DisplayAlerts = False
        .Calculation = xlCalculationManual
        .StatusBar = "Drawing..."
    End With
    DrawAll
    ok = True
Finish:
    Dim message As String
    If Not ok Then message = Err.Description
    With Application
        .Calculation = xlCalculationAutomatic
        .DisplayAlerts = True
        .EnableEvents = True
        .ScreenUpdating = True
        .StatusBar = False
    End With
    If Not ok Then MsgBox "AutoAlign: " & message, vbExclamation
End Sub

Private Sub DrawAll()
    Dim src As Worksheet, m As Long, n As Long, g As Long, k As Long
    Dim cuts(1 To 2, 1 To 9) As Variant

    Set src = Worksheets("Input")
    For g = 1 To 8
        limits(g) = src.Cells(28 + g, 1).Value
    Next g
    pctDigits = src.Range("B39").Value

    Me.UsedRange.Clear
    src.Range("A7:D26").Copy Destination:=Me.Range("A1")
    src.Range("F1:N109").Copy Destination:=Me.Range("F1")
    src.Range("O1:AC3").Copy Destination:=Me.Range("O1")
    Me.Range("C4:D20").Interior.ColorIndex = xlNone
    Me.Range("H:H,K:K").ColumnWidth = 6

    For k = 1 To 2
        DrawStandard src, k, cuts
    Next k
    For m = 1 To 3
        For n = 1 To 7
            If Not IsEmpty(src.Cells(55 * m - 54, 11 * n + 20).Value) Then DrawTamgu src, m, n
        Next n
    Next m
    DrawKorMath cuts
End Sub

' ---------------------------------------------------------------- helpers
Private Function HalfUp(ByVal x As Double, Optional ByVal digits As Long = 0) As Double
    ' VBA's Round is banker's rounding, which breaks scores ending in exactly .5
    HalfUp = Int(x * 10 ^ digits + 0.5 + 0.000000001) / 10 ^ digits
End Function

Private Function GradeOf(ByVal above As Double, ByVal total As Double) As Long
    Dim g As Long
    GradeOf = 1
    For g = 1 To 8
        If above >= limits(g) * total Then GradeOf = g + 1
    Next g
End Function

Private Function PctOf(ByVal above As Double, ByVal same As Double, ByVal total As Double) As Double
    PctOf = HalfUp(100 * (1 - (above + same / 2) / total), pctDigits)
End Function

Private Sub Frame(ByVal target As Range)
    With target
        .Borders.LineStyle = xlContinuous
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Font.Name = Worksheets("Input").Range("AE4").Font.Name
        .Font.Size = Worksheets("Input").Range("AE4").Font.Size
    End With
End Sub

' ---------------------------------------------------------------- Korean / Math distribution (k = 1, 2)
Private Sub DrawStandard(ByVal src As Worksheet, ByVal k As Long, ByRef cuts() As Variant)
    Dim t As Variant, c As Variant, out() As Variant
    Dim i As Long, rows As Long, left As Long, total As Double, above As Double, g As Long

    left = 8 * k + 7
    t = src.Range(src.Cells(4, left), src.Cells(150, left)).Value
    c = src.Range(src.Cells(4, left + 3), src.Cells(150, left + 3)).Value
    For i = 1 To 147
        If IsEmpty(t(i, 1)) Or IsEmpty(c(i, 1)) Then Exit For
        rows = i
        total = total + c(i, 1)
    Next i
    Me.Cells(1, left + 6).Value = total
    If total = 0 Then Exit Sub

    ReDim out(1 To rows, 1 To 7)
    For i = 1 To rows
        g = GradeOf(above, total)
        out(i, 1) = t(i, 1)
        out(i, 2) = g
        out(i, 3) = PctOf(above, c(i, 1), total)
        out(i, 4) = c(i, 1)
        out(i, 5) = c(i, 1) / total
        above = above + c(i, 1)
        out(i, 6) = above
        out(i, 7) = above / total
        cuts(k, g) = t(i, 1)
    Next i
    With Me.Range(Me.Cells(4, left), Me.Cells(3 + rows, left + 6))
        .Value = out
        .Columns(4).NumberFormat = "#,##0"
        .Columns(6).NumberFormat = "#,##0"
        .Columns(5).NumberFormat = "0.00%"
        .Columns(7).NumberFormat = "0.00%"
    End With
    Frame Me.Range(Me.Cells(4, left), Me.Cells(3 + rows, left + 6))
    For i = 1 To rows
        g = out(i, 2)
        If out(i, 1) = cuts(k, g) Then Me.Range(Me.Cells(3 + i, left), Me.Cells(3 + i, left + 6)).Interior.ColorIndex = CUT_COLOR
    Next i
    For g = 1 To 9
        PutCut Me.Cells(4 + g, 3 * k + 3), cuts(k, g), Empty
    Next g
End Sub

Private Sub PutCut(ByVal target As Range, ByVal cut As Variant, ByVal span As Variant)
    If IsEmpty(cut) Then
        target.Value = "-"
        target.Interior.ColorIndex = BLANK_GRADE
    Else
        target.Value = cut
    End If
    target.HorizontalAlignment = xlCenter
    If Not IsEmpty(span) Then
        ' ambiguous cut: possible values go into the spacer column on the right
        With target.Offset(0, 2)
            .NumberFormat = "@"
            .Value = CStr(span)
            .Font.Size = 8
            .Font.ColorIndex = 3
            .HorizontalAlignment = xlCenter
        End With
    End If
End Sub

' ---------------------------------------------------------------- one Tamgu subject
Private Sub DrawTamgu(ByVal src As Worksheet, ByVal m As Long, ByVal n As Long)
    Dim info As Worksheet, name As String, idx As Long, i As Long, j As Long, r As Long, g As Long, c As Long
    Dim top As Long, left As Long, mean As Double, sd As Double, total As Double, above As Double
    Dim tv As Variant, cv As Variant, body(1 To 51, 1 To 8) As Variant, score(0 To 50) As Long
    Dim used As Long, cut(1 To 9) As Variant, note As Variant, known As Boolean, box As Range, missing As String

    Set info = Worksheets("Intermediate")
    top = 55 * m - 51
    left = 9 * n + 22
    name = src.Cells(top - 3, 11 * n + 20).Value
    For i = 1 To 17
        If src.Cells(9 + i, 2).Value = name Then idx = i
    Next i

    ' header (subject, mean, SD, number of examinees) and column titles
    src.Cells(top - 3, 11 * n + 20).Copy Destination:=Me.Cells(top - 3, left)
    src.Range(src.Cells(top - 3, 11 * n + 24), src.Cells(top - 3, 11 * n + 29)).Copy Destination:=Me.Cells(top - 3, left + 2)
    src.Cells(top - 1, 11 * n + 20).Copy Destination:=Me.Cells(top - 1, left)
    src.Range(src.Cells(top - 1, 11 * n + 23), src.Cells(top - 1, 11 * n + 29)).Copy Destination:=Me.Cells(top - 1, left + 1)
    Me.Range(Me.Cells(top - 3, left), Me.Cells(top - 3, left + 1)).Merge

    tv = src.Range(src.Cells(top, 11 * n + 23), src.Cells(top + 48, 11 * n + 23)).Value
    cv = src.Range(src.Cells(top, 11 * n + 26), src.Cells(top + 48, 11 * n + 26)).Value
    For i = 1 To 49
        If IsEmpty(tv(i, 1)) Or IsEmpty(cv(i, 1)) Then Exit For
        used = i
        total = total + cv(i, 1)
    Next i
    Me.Cells(top - 3, left + 3).Value = Empty
    Me.Cells(top - 3, left + 5).Value = Empty
    Me.Cells(top - 3, left + 7).Value = total
    Frame Me.Range(Me.Cells(top - 3, left), Me.Cells(top - 3, left + 7))
    Frame Me.Range(Me.Cells(top - 1, left), Me.Cells(top - 1, left + 7))
    If idx = 0 Or used = 0 Then Exit Sub
    If Val(src.Cells(9 + idx, 4).Value) <= 0 Then Exit Sub
    mean = src.Cells(9 + idx, 3).Value
    sd = src.Cells(9 + idx, 4).Value
    Me.Cells(top - 3, left + 3).Value = mean
    Me.Cells(top - 3, left + 5).Value = sd
    Me.Cells(top - 3, left + 3).NumberFormat = "0.00##"
    Me.Cells(top - 3, left + 5).NumberFormat = "0.00##"
    Me.Cells(top - 3, left + 7).NumberFormat = "#,##0"

    For r = 0 To 50
        score(r) = HalfUp(10 * (r - mean) / sd + 50)
    Next r

    ' every observed standard score must come from some raw score
    For i = 1 To used
        g = 0
        For r = 0 To 50
            If r <> 1 And r <> 49 And score(r) = tv(i, 1) Then g = 1
        Next r
        If g = 0 Then missing = missing & " " & tv(i, 1)
    Next i

    ' body: rows run from raw score 50 down to 0
    j = 1
    For i = 1 To 51
        r = 51 - i
        body(i, 1) = r
        If r <> 1 And r <> 49 Then
            If r = 50 Then
                g = 1
            Else
                g = IIf(score(r) <> score(IIf(r = 48, 50, IIf(r = 0, 2, r + 1))), 1, 0)
            End If
            If g = 1 Then
                Do While j <= used
                    If tv(j, 1) <= score(r) Then Exit Do
                    j = j + 1
                Loop
                body(i, 2) = score(r)
                body(i, 3) = GradeOf(above, total)
                body(i, 5) = 0
                If j <= used Then
                    If tv(j, 1) = score(r) Then body(i, 5) = cv(j, 1)
                End If
                body(i, 4) = PctOf(above, body(i, 5), total)
                body(i, 6) = body(i, 5) / total
                above = above + body(i, 5)
                body(i, 7) = above
                body(i, 8) = above / total
            End If
        End If
    Next i
    With Me.Range(Me.Cells(top, left), Me.Cells(top + 50, left + 7))
        .Value = body
        .Columns(5).NumberFormat = "#,##0"
        .Columns(6).NumberFormat = "0.00%"
        .Columns(7).NumberFormat = "#,##0"
        .Columns(8).NumberFormat = "0.00%"
    End With
    Frame Me.Range(Me.Cells(top, left), Me.Cells(top + 50, left + 7))

    ' merge raw scores that share one standard score, find the cuts
    i = 1
    Do While i <= 51
        If IsEmpty(body(i, 2)) Then
            Me.Range(Me.Cells(top + i - 1, left + 1), Me.Cells(top + i - 1, left + 7)).Interior.ColorIndex = NO_SCORE
            j = i
        Else
            j = i
            Do While j < 51
                If Not IsEmpty(body(j + 1, 2)) Or body(j + 1, 1) = 49 Or body(j + 1, 1) = 1 Then Exit Do
                j = j + 1
            Loop
            If j > i Then
                For c = left + 1 To left + 7
                    Me.Range(Me.Cells(top + i - 1, c), Me.Cells(top + j - 1, c)).Merge
                Next c
            End If
            If body(i, 5) = 0 Then
                Me.Range(Me.Cells(top + i - 1, left + 1), Me.Cells(top + j - 1, left + 7)).Interior.ColorIndex = NO_SCORE
            Else
                cut(body(i, 3)) = body(j, 1)
            End If
        End If
        i = j + 1
    Loop
    For g = 1 To 9
        If Not IsEmpty(cut(g)) Then
            i = 51 - cut(g)
            Me.Cells(top + i - 1, left).Interior.ColorIndex = CUT_COLOR
            For c = left + 1 To left + 7
                Me.Cells(top + i - 1, c).MergeArea.Interior.ColorIndex = CUT_COLOR
            Next c
        End If
    Next g

    ' notes written by run.py are shown only while the mean and SD are still the ones it chose
    If info.Range("A1").Value = "KSAT_EST_V2" Then
        If Not IsEmpty(info.Cells(1 + idx, 2).Value) Then
            known = Abs(info.Cells(1 + idx, 2).Value - mean) < 0.0000001 And Abs(info.Cells(1 + idx, 3).Value - sd) < 0.0000001
        End If
    End If
    With Me.Cells(top - 2, left)
        If missing <> "" Then
            .Value = "MISMATCH:" & missing
            .Font.ColorIndex = 3
        ElseIf known Then
            .Value = info.Cells(1 + idx, 4).Value
        End If
        .Font.Size = 8
    End With
    If known Then
        For r = 0 To 50
            note = info.Cells(1 + idx, 13 + r).Value
            If Not IsEmpty(note) Then
                With Me.Cells(top + 50 - r, left + 8)
                    .Value = note
                    .Font.Size = 8
                    .Font.ColorIndex = 3
                End With
            End If
        Next r
    End If

    ' cut box on the left
    If n < 4 Then
        Set box = Me.Cells(12 * m + 17, 3 * n + 3)
    Else
        Set box = Me.Cells(12 * n + 17, 3 * m + 3)
    End If
    For g = 1 To 9
        note = Empty
        If known And g < 9 Then note = info.Cells(1 + idx, 4 + g).Value
        PutCut box.Offset(g - 1, 0), cut(g), note
    Next g
End Sub

' ---------------------------------------------------------------- Korean / Math raw-score cuts by elective score
Private Sub DrawKorMath(ByRef cuts() As Variant)
    Dim info As Worksheet, ws As Worksheet, title As String, row As Long, top As Long, col As Long
    Dim i As Long, k As Long, g As Long, x As Long, y As Long, xMax As Long, yMax As Long, t As Long, found As Variant

    Set info = Worksheets("Intermediate")
    If info.Range("A1").Value <> "KSAT_EST_V2" Then Exit Sub
    ' sheet name: guk-su deung-geup-keot
    title = ChrW(&HAD6D) & ChrW(&HC218) & " " & ChrW(&HB4F1) & ChrW(&HAE09) & ChrW(&HCEF7)
    For i = 1 To Worksheets.Count
        If Worksheets(i).Name = title Then Set ws = Worksheets(i)
    Next i
    If ws Is Nothing Then
        If IsEmpty(info.Range("A21").Value) Then Exit Sub
        Set ws = Worksheets.Add(After:=Worksheets(Worksheets.Count))
        ws.Name = title
        Me.Activate
    End If
    ws.Cells.Clear
    top = 1
    For row = 21 To 25
        If IsEmpty(info.Cells(row, 1).Value) Then Exit For
        xMax = info.Cells(row, 5).Value
        yMax = info.Cells(row, 6).Value
        k = IIf(xMax = 76, 1, 2)
        ws.Cells(top, 1).Value = info.Cells(row, 1).Value
        ws.Cells(top, 2).Value = Format(info.Cells(row, 2).Value, "0.0000") & " x + " & Format(info.Cells(row, 3).Value, "0.0000") & " y + " & Format(info.Cells(row, 4).Value, "0.000")
        ws.Cells(top, 14).Value = info.Cells(row, 7).Value
        ws.Cells(top + 1, 1).Value = Worksheets("Input").Range("G4").Value
        For g = 1 To 8
            ws.Cells(top + 1 + g, 1).Value = g
        Next g
        col = 1
        For y = yMax To 0 Step -1
            If y <> 1 And y <> yMax - 1 Then
                col = col + 1
                ws.Cells(top + 1, col).Value = y
                For g = 1 To 8
                    found = "-"
                    If Not IsEmpty(cuts(k, g)) Then
                        For x = xMax To 0 Step -1
                            If x <> 1 And x <> xMax - 1 Then
                                t = HalfUp(info.Cells(row, 2).Value * x + info.Cells(row, 3).Value * y + info.Cells(row, 4).Value)
                                If t < cuts(k, g) Then Exit For
                                If GradeByCut(t, k, g, cuts) Then found = x + y
                            End If
                        Next x
                    End If
                    ws.Cells(top + 1 + g, col).Value = found
                Next g
            End If
        Next y
        Frame ws.Range(ws.Cells(top + 1, 1), ws.Cells(top + 9, col))
        Worksheets("Input").Range("AE3").Copy
        ws.Range(ws.Cells(top + 1, 1), ws.Cells(top + 1, col)).PasteSpecial Paste:=xlPasteFormats
        Application.CutCopyMode = False
        ws.Range(ws.Cells(top + 1, 2), ws.Cells(top + 1, col)).ColumnWidth = 4.5
        top = top + 11
    Next row
End Sub

Private Function GradeByCut(ByVal t As Long, ByVal k As Long, ByVal g As Long, ByRef cuts() As Variant) As Boolean
    ' True when t is in grade g, i.e. not already in a better grade
    Dim i As Long
    GradeByCut = True
    For i = 1 To g - 1
        If Not IsEmpty(cuts(k, i)) Then
            If t >= cuts(k, i) Then GradeByCut = False
        End If
    Next i
End Function
