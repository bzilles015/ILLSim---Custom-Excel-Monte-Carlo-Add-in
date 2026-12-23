Attribute VB_Name = "modExplore"
Option Explicit

Private Const FMT As String = "#,##0.00####;[Red](#,##0.00####);0"
Private Const PCT As String = "0.0%"
Private history As Workbook

Private Function NewPage(ByVal title As String) As Worksheet
    Dim b As Workbook
    Set b = Application.Workbooks.Add(xlWBATWorksheet)
    Set NewPage = b.Worksheets(1)
    NewPage.Name = title
    ActiveWindow.DisplayGridlines = False
    NewPage.Tab.Color = RGB(16, 137, 130)
End Function

Private Sub Band(ByVal area As Range, ByVal caption As String, Optional ByVal large As Boolean = False)
    With area
        .Merge
        .NumberFormat = "@"
        .Cells(1, 1).Value2 = caption
        .Interior.Color = IIf(large, RGB(22, 46, 76), RGB(16, 112, 110))
        .Font.Color = vbWhite
        .Font.Bold = True
        .Font.Size = IIf(large, 16, 11)
        .RowHeight = IIf(large, 36, 24)
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With
End Sub

Private Sub Heading(ByVal area As Range, ByVal labels As Variant)
    With area
        .Value2 = labels
        .Font.Bold = True
        .Font.Color = RGB(22, 46, 76)
        .Interior.Color = RGB(220, 235, 243)
        .RowHeight = 24
        .VerticalAlignment = xlCenter
    End With
End Sub

Private Sub Note(ByVal area As Range, ByVal caption As String)
    With area
        .Merge
        .NumberFormat = "@"
        .Cells(1, 1).Value2 = caption
        .WrapText = True
        .RowHeight = 33
        .Font.Color = RGB(52, 74, 94)
        .VerticalAlignment = xlCenter
    End With
End Sub

Private Sub RequireOK(ByVal msg As String)
    If Len(msg) > 0 Then Err.Raise vbObjectError + 702, "ILLSim", msg
End Sub

Public Sub Explore_Demo()
    Dim s As Worksheet
    Set s = NewPage("Launch plan")
    s.Columns("A").ColumnWidth = 25
    s.Columns("B").ColumnWidth = 18
    s.Columns("C").ColumnWidth = 62
    Band s.Range("A1:C1"), "ILLSim    /    Will this launch break even?", True
    Note s.Range("A2:C2"), "1    Click Quick Run. The three uncertain inputs and two outputs below are already set up."
    Heading s.Range("A4:C4"), Array("Assumption", "Base case", "What changes in each trial")
    s.Range("A5:C5").Value2 = Array("Units sold", 1200, "PERT estimate from 600 to 1,800 units, most likely 1,200.")
    s.Range("A6:C6").Value2 = Array("Selling price", 80, "Uniform price between 72 and 88.")
    s.Range("A7:C7").Value2 = Array("Cost per unit", 46, "Triangular cost from 38 to 62, most likely 46.")
    s.Range("A8:C8").Value2 = Array("Fixed costs", 35000, "Try changing this to 40,000 for a second scenario.")
    Heading s.Range("A10:C10"), Array("Output", "Base case", "Question")
    s.Range("A11").Value2 = "Profit"
    s.Range("B11").Formula = "=B5*(B6-B7)-B8"
    s.Range("C11").Value2 = "What fraction of trials lose money?"
    s.Range("A12").Value2 = "Revenue"
    s.Range("B12").Formula = "=B5*B6"
    s.Range("C12").Value2 = "How often do sales exceed 100,000?"
    s.Range("B5:B12").NumberFormat = "#,##0.00;[Red](#,##0.00);0"
    s.Range("B5").NumberFormat = "#,##0"
    s.Range("B8").Interior.Color = RGB(255, 238, 183)
    s.Rows("5:8").RowHeight = 23
    s.Rows("11:12").RowHeight = 23
    Band s.Range("A14:C14"), "Explore the results"
    Note s.Range("A15:C15"), "2    On Summary, select Profit in row 5 and click Dashboard. Enter 0 in the gold cell to split trials around break-even."
    Note s.Range("A16:C16"), "3    Return to Summary and click Save Scenario. Keep the comparison workbook open, change fixed costs here and run again."
    Note s.Range("A17:C17"), "4    Save the second scenario to see the change from the first. Use a fixed seed in Settings to compare the same random draws."
    RequireOK Setup_AddInput(s.Range("B5"), "PERT", 600, 1200, 1800, "", "Units sold", , , True)
    RequireOK Setup_AddInput(s.Range("B6"), "Uniform", 72, 88, 0)
    RequireOK Setup_AddInput(s.Range("B7"), "Triangular", 38, 46, 62)
    RequireOK Setup_AddOutput(s.Range("B11"))
    RequireOK Setup_AddOutput(s.Range("B12"))
    s.Activate
    s.Range("B8").Select
End Sub

' Resolve the selected output using the report in front of the user, independent of the latest run.
Private Function SelectedOutput(ByRef s As Worksheet, ByRef raw As Worksheet, ByRef logSheet As Worksheet, ByRef ni As Long) As Long
    Dim prefix As String, r As Long, c As Long
    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Function
    Set s = ActiveSheet
    If s.Name = "ILLSim Summary" Then prefix = "ILLSim "
    If s.Name <> prefix & "Summary" Then Exit Function
    If s.Range("A1").Value2 <> "ILLSim - Simulation Summary" Then Exit Function
    r = ActiveCell.Row
    If r < 5 Then r = 5
    If r > 16384 Then Exit Function
    If Len(s.Cells(r, 2).Value2) = 0 Or Not IsNumeric(s.Cells(r, 3).Value2) Then Exit Function
    Set raw = s.Parent.Worksheets(prefix & "Raw Data")
    Set logSheet = s.Parent.Worksheets(prefix & "Run Log")
    c = 2
    Do While Left$(raw.Cells(1, c).Value2, 4) = "IN: "
        c = c + 1
    Loop
    ni = c - 2
    If c + r - 5 > raw.Columns.Count Then Exit Function
    If ni < 1 Or raw.Cells(1, c + r - 5).Value2 <> "OUT: " & s.Cells(r, 1).Value2 Then Exit Function
    If raw.Cells(raw.Rows.Count, 1).End(xlUp).Row - 1 <> s.Cells(r, 3).Value2 + s.Cells(r, 4).Value2 Then Exit Function
    SelectedOutput = r
End Function

Private Function NeedOutput(ByRef s As Worksheet, ByRef raw As Worksheet, ByRef lg As Worksheet, ByRef ni As Long) As Long
    NeedOutput = SelectedOutput(s, raw, lg, ni)
    If NeedOutput = 0 Then RequireOK "Open a complete ILLSim Summary and select a cell in the output row. For older truncated reports, run again."
End Function

Private Sub CopyNumbers(ByVal source As Range, ByVal dest As Range)
    Dim pos As Long, size As Long, stepN As Long
    stepN = 100000 \ source.Columns.Count
    For pos = 1 To source.Rows.Count Step stepN
        size = Application.Min(stepN, source.Rows.Count - pos + 1)
        dest.Cells(pos, 1).Resize(size, source.Columns.Count).Value2 = source.Cells(pos, 1).Resize(size, source.Columns.Count).Value2
    Next pos
End Sub

Public Sub Explore_Dashboard()
    Dim s As Worksheet, raw As Worksheet, lg As Worksheet, d As Worksheet, t As Worksheet
    Dim ni As Long, r As Long, n As Long, i As Long, j As Long, yr As String, xr As String, rowN As Long
    Dim below As String, above As String, target As Variant, z As Long, last As Long
    r = NeedOutput(s, raw, lg, ni)
    n = s.Cells(r, 3).Value2 + s.Cells(r, 4).Value2
    If s.Cells(r, 3).Value2 = 0 Then RequireOK "No valid trials for this output. Check the model formula and run again."
    Set d = NewPage("Decision")
    Set t = d.Parent.Worksheets.Add(After:=d)
    t.Name = "Trials"
    t.Range("A1").Value2 = "Outcome"
    t.Range("B1").Resize(1, ni).Value2 = raw.Range("B1").Resize(1, ni).Value2
    CopyNumbers raw.Cells(2, ni + r - 3).Resize(n, 1), t.Range("A2")
    CopyNumbers raw.Cells(2, 2).Resize(n, ni), t.Range("B2")
    t.Range("A1").Resize(1, ni + 1).EntireColumn.ColumnWidth = 20
    t.Range("A1").Resize(1, ni + 1).Font.Bold = True
    d.Activate
    d.Columns("A:F").ColumnWidth = 19
    d.Columns("A").ColumnWidth = 27
    d.Range("A1:F19").RowHeight = 21
    d.Range("A1:F19").VerticalAlignment = xlCenter
    Band d.Range("A1:F1"), "ILLSim    /    " & s.Cells(r, 1).Value2, True
    Note d.Range("A2:F2"), lg.Range("B5").Value2 & "   |   " & s.Cells(r, 2).Value2 & "   |   Seed " & lg.Range("B9").Value2 & "   |   " & Format$(n, "#,##0") & " trials   |   " & s.Cells(r, 4).Value2 & " excluded"
    yr = "Trials!$A$2:$A$" & (n + 1)
    below = "--ISNUMBER(" & yr & "),--(" & yr & "<=$A$5)"
    above = "--ISNUMBER(" & yr & "),--(" & yr & ">$A$5)"
    Heading d.Range("A4:F4"), Array("Edit target", "At or below", "Above", "Avg gap below*", "Avg excess*", "Below zero")
    target = s.Cells(r, 16).Value2
    If IsEmpty(target) Or Not IsNumeric(target) Then target = s.Cells(r, 11).Value2
    d.Range("A5").Value2 = CDbl(target)
    d.Range("A5").Interior.Color = RGB(255, 230, 151)
    d.Range("A5").Validation.Add xlValidateDecimal, xlValidAlertStop, xlBetween, "-1E+307", "1E+307"
    d.Range("B5").Formula = "=IF(ISNUMBER(A5),SUMPRODUCT(" & below & ")/COUNT(" & yr & "),"""")"
    d.Range("C5").Formula = "=IF(ISNUMBER(B5),1-B5,"""")"
    d.Range("D5").Formula = "=IF(AND(ISNUMBER(B5),B5>0),A5-SUMPRODUCT(" & below & "," & yr & ")/(B5*COUNT(" & yr & ")),"""")"
    d.Range("E5").Formula = "=IF(AND(ISNUMBER(C5),C5>0),SUMPRODUCT(" & above & "," & yr & ")/(C5*COUNT(" & yr & "))-A5,"""")"
    d.Range("F5").Formula = "=COUNTIF(" & yr & ",""<0"")/COUNT(" & yr & ")"
    d.Range("A5:F5").NumberFormat = FMT
    d.Range("B5:C5,F5").NumberFormat = PCT
    d.Range("A5:F5").Font.Bold = True
    Note d.Range("A6:F6"), "* Edit the gold cell. The starting target comes from Summary or defaults to the median. Gaps average only the indicated group, with ties in the lower group."
    Band d.Range("A8:F8"), "Outcome range    /    Tail averages include ties at each cutoff"
    Heading d.Range("A9:F9"), Array("Mean", "P5", "Median", "P95", "Avg at or < P5", "Avg at or > P95")
    For i = 0 To 3
        d.Cells(10, i + 1).Value2 = s.Cells(r, Array(5, 8, 11, 14)(i)).Value2
    Next i
    d.Range("E10").Formula = "=SUMPRODUCT(--ISNUMBER(" & yr & "),--(" & yr & "<=B10)," & yr & ")/SUMPRODUCT(--ISNUMBER(" & yr & "),--(" & yr & "<=B10))"
    d.Range("F10").Formula = "=SUMPRODUCT(--ISNUMBER(" & yr & "),--(" & yr & ">=D10)," & yr & ")/SUMPRODUCT(--ISNUMBER(" & yr & "),--(" & yr & ">=D10))"
    d.Range("A10:F10").NumberFormat = FMT
    Band d.Range("A12:F12"), "Which inputs differ across the two groups?"
    Note d.Range("A13:F13"), "Compare input averages for valid trials. Shift is the upper group minus the lower group, in input units and standard deviations. Association does not establish cause."
    Heading d.Range("A14:F14"), Array("Input", "All valid", "At or below", "Above", "Shift", "Shift in SD")
    For i = 1 To ni
        j = 14 + i
        xr = "Trials!" & t.Cells(2, i + 1).Resize(n, 1).Address
        d.Cells(j, 1).NumberFormat = "@"
        d.Cells(j, 1).Value2 = Mid$(t.Cells(1, i + 1).Value2, 5)
        d.Cells(j, 2).Formula = "=SUMPRODUCT(--ISNUMBER(" & yr & ")," & xr & ")/COUNT(" & yr & ")"
        d.Cells(j, 3).Formula = "=IF(AND(ISNUMBER(B5),B5>0),SUMPRODUCT(" & below & "," & xr & ")/(B5*COUNT(" & yr & ")),"""")"
        d.Cells(j, 4).Formula = "=IF(AND(ISNUMBER(C5),C5>0),SUMPRODUCT(" & above & "," & xr & ")/(C5*COUNT(" & yr & ")),"""")"
        d.Cells(j, 5).Formula = "=IF(COUNT(C" & j & ":D" & j & ")=2,D" & j & "-C" & j & ","""")"
        d.Cells(j, 6).Formula = "=IFERROR(E" & j & "/STDEV(" & xr & "),"""")"
    Next i
    d.Range("B15").Resize(ni, 5).NumberFormat = FMT
    d.Range("A15").Resize(ni, 1).WrapText = True
    d.Range("A15").Resize(ni, 1).EntireRow.AutoFit
    d.Range("F15").Resize(ni, 1).FormatConditions.AddDatabar
    rowN = 16 + ni
    Band d.Cells(rowN, 1).Resize(1, 6), "Stability check    /    Cumulative mean as trials accumulate"
    Heading d.Cells(rowN + 1, 1).Resize(1, 3), Array("Trials", "Valid", "Mean")
    z = Application.Min(10, n)
    For i = 1 To z
        last = CLng(n * CDbl(i) / z)
        yr = "Trials!A2:A" & (last + 1)
        d.Cells(rowN + 1 + i, 1).Value2 = last
        d.Cells(rowN + 1 + i, 2).Formula = "=COUNT(" & yr & ")"
        d.Cells(rowN + 1 + i, 3).Formula = "=IFERROR(AVERAGE(" & yr & "),"""")"
    Next i
    d.Cells(rowN + 2, 3).Resize(z, 1).NumberFormat = FMT
    Dim co As ChartObject, ln As Series
    With d.Cells(rowN + 1, 4).Resize(11, 3)
        Set co = d.ChartObjects.Add(.Left, .Top, .Width, .Height)
    End With
    With co.Chart
        .ChartType = xlLineMarkers
        Do While .SeriesCollection.Count > 0
            .SeriesCollection(1).Delete
        Loop
        Set ln = .SeriesCollection.NewSeries
        ln.XValues = d.Cells(rowN + 2, 1).Resize(z, 1)
        ln.Values = d.Cells(rowN + 2, 3).Resize(z, 1)
        ln.Format.Line.ForeColor.RGB = RGB(16, 112, 110)
        .HasLegend = False
    End With
    Note d.Cells(rowN + 12, 1).Resize(1, 6), "Large late movements suggest more trials may help. A flat mean does not guarantee stable tails. Standard deviations use all input draws."
    d.Calculate
    On Error Resume Next
    With d.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = IIf(ni <= 12, 1, False)
        .PrintArea = d.Range("A1:F" & (rowN + 12)).Address
    End With
    On Error GoTo 0
    d.Range("A5").Select
End Sub

' Keep one comparison book per session. Start a new baseline when the source changes.
Private Function OpenHistory() As Boolean
    Dim b As Workbook
    If history Is Nothing Then Exit Function
    For Each b In Application.Workbooks
        If b Is history Then OpenHistory = True: Exit Function
    Next b
End Function

Public Sub Explore_Save(Optional ByVal caption As String = "")
    Dim s As Worksheet, raw As Worksheet, lg As Worksheet, h As Worksheet, r As Long, ni As Long
    Dim src As String, j As Long, i As Long, fresh As Boolean
    r = NeedOutput(s, raw, lg, ni)
    If s.Cells(r, 3).Value2 = 0 Then RequireOK "This output has no valid trials."
    src = lg.Range("B5").Value2 & " / " & s.Cells(r, 2).Value2 & " / " & s.Cells(r, 1).Value2
    fresh = Not OpenHistory()
    If Not fresh Then
        Set h = history.Worksheets(1)
        fresh = (h.Name <> "Scenarios" Or h.Range("A2").Value2 <> src Or h.Range("A1").Value2 <> "ILLSim    /    Scenario comparison")
    End If
    If Not fresh Then fresh = (history.Worksheets.Count < 2)
    If Not fresh Then fresh = (history.Worksheets(2).Name <> "Forecast curves")
    If caption = "" Then
        caption = Trim$(InputBox("Name this snapshot of " & s.Cells(r, 1).Value2 & "." & vbCrLf & IIf(fresh, "This starts a new comparison workbook.", "This adds a row to " & historyName() & "."), "ILLSim", IIf(fresh, "Baseline", "Alternative")))
        If caption = "" Then Exit Sub
    End If
    If fresh Then
        Set h = NewPage("Scenarios")
        Set history = h.Parent
        Band h.Range("A1:J1"), "ILLSim    /    Scenario comparison", True
        Note h.Range("A2:J2"), src
        Note h.Range("A3:J3"), "Changes are relative to the first snapshot. Compare identical units and targets. Keep this workbook open and use Save Scenario on another Summary row for the same output."
        Heading h.Range("A5:N5"), Array("Scenario", "Mean", "Mean change", "P5", "Median", "P95", "Target", "At or below", "Above", "Valid trials", "Excluded", "Seed", "Run date", "Sampling")
        h.Columns("A").ColumnWidth = 26
        h.Columns("B:L").ColumnWidth = 16
        h.Columns("M").ColumnWidth = 24
        h.Columns("N").ColumnWidth = 54
        h.Range("B6").Select
        ActiveWindow.FreezePanes = True
    End If
    j = h.Cells(h.Rows.Count, 1).End(xlUp).Row + 1
    If Application.CountA(h.Cells(j, 1).Resize(1, 14)) > 0 Then RequireOK "The next comparison row is occupied. Move your notes before adding another scenario."
    s.Calculate
    h.Cells(j, 1).NumberFormat = "@"
    h.Cells(j, 1).Value2 = caption
    h.Cells(j, 2).Value2 = s.Cells(r, 5).Value2
    h.Cells(j, 3).Formula = "=B" & j & "-$B$6"
    For i = 0 To 2
        h.Cells(j, 4 + i).Value2 = s.Cells(r, Array(8, 11, 14)(i)).Value2
    Next i
    h.Cells(j, 7).Resize(1, 3).Value2 = s.Cells(r, 16).Resize(1, 3).Value2
    h.Cells(j, 10).Resize(1, 2).Value2 = s.Cells(r, 3).Resize(1, 2).Value2
    h.Cells(j, 12).Value2 = lg.Range("B9").Value2
    h.Cells(j, 13).Value2 = lg.Range("B3").Value2
    h.Cells(j, 14).Value2 = lg.Range("B10").Value2
    h.Cells(j, 2).Resize(1, 6).NumberFormat = FMT
    h.Cells(j, 8).Resize(1, 2).NumberFormat = PCT
    h.Cells(j, 13).NumberFormat = "yyyy-mm-dd hh:mm"
    h.Rows(j).RowHeight = 24
    If j Mod 2 = 0 Then h.Cells(j, 1).Resize(1, 14).Interior.Color = RGB(231, 245, 243)
    SaveCurve h, s, r, j
    h.Calculate
    history.Activate
    h.Activate
    h.Cells(j, 1).Select
End Sub

Private Function historyName() As String
    If OpenHistory() Then historyName = history.Name
End Function

' Profile the selected observations without changing them or assuming a particular distribution.
Public Sub Explore_Profile()
    Dim sel As Range, data As Variant, a() As Double, x As Variant, n As Long, i As Long, j As Long
    Dim mean As Double, m2 As Double, delta As Double, d As Worksheet, vals As Variant
    Dim freq As Object, spec As String, weight As String, f As Long
    If TypeName(Selection) <> "Range" Then RequireOK "Select a column of historical observations."
    Set sel = Selection
    If sel.Areas.Count <> 1 Or sel.Columns.Count <> 1 Then RequireOK "Select observations in one column."
    ' A click on the column letter selects every row, so keep only the rows the sheet uses.
    Set sel = Application.Intersect(sel, sel.Worksheet.UsedRange)
    If sel Is Nothing Then RequireOK "The selected column is empty."
    If sel.CountLarge < 2 Or sel.CountLarge > 1000000 Then RequireOK "Select 2 to 1,000,000 observations in one column."
    data = sel.Value2
    Set freq = CreateObject("Scripting.Dictionary")
    ReDim a(1 To UBound(data))
    For i = 1 To UBound(data)
        x = data(i, 1)
        If VarType(x) = vbDouble Then
            n = n + 1
            a(n) = x
            delta = x - mean
            mean = mean + delta / n
            m2 = m2 + delta * (x - mean)
            If freq.Count <= 30 Then freq(x) = CLng(freq(x)) + 1
        End If
    Next i
    If n < 2 Then RequireOK "Select at least two numeric observations. Headers, text, blanks and errors are ignored."
    QSort a, 1, n
    Set d = NewPage("Observations")
    d.Columns("A").ColumnWidth = 24
    d.Columns("B:C").ColumnWidth = 20
    d.Columns("D").ColumnWidth = 46
    Band d.Range("A1:D1"), "ILLSim    /    Historical observations", True
    Note d.Range("A2:D2"), sel.Address(External:=True) & "   |   " & n & " numbers   |   " & UBound(data) - n & " excluded"
    Heading d.Range("A4:D4"), Array("Statistic", "Value", "", "How to use it")
    vals = Array(mean, Sqr(m2 / (n - 1)), a(1), Pctl(a, n, 0.05), Pctl(a, n, 0.5), Pctl(a, n, 0.95), a(n))
    For i = 0 To 6
        d.Cells(5 + i, 1).Value2 = Array("Mean", "Sample SD", "Minimum", "P5", "Median", "P95", "Maximum")(i)
        d.Cells(5 + i, 2).Value2 = vals(i)
    Next i
    d.Range("B5:B11").NumberFormat = FMT
    Note d.Range("C5:D6"), "For roughly symmetric data, try Normal with the mean and sample SD. Check whether negative draws are realistic."
    Note d.Range("C7:D8"), "For strictly positive, right-skewed values, try Lognormal with the arithmetic mean and SD."
    Note d.Range("C9:D11"), "The middle 90% of observations is described by P5 to P95. Past extremes are not necessarily future limits."
    CompareFits d, a, n, mean, Sqr(m2 / (n - 1))
    If freq.Count = 1 Then
        Band d.Range("A13:D13"), "Constant series    /    Keep this assumption fixed unless new evidence suggests variation."
    ElseIf freq.Count <= 30 Then
        Band d.Range("A13:D13"), "Observed frequencies    /    Discrete input"
        Note d.Range("A14:D14"), "For repeatable categories, copy the text in A15 into Add Input > Discrete. Only observed values can be drawn."
        Heading d.Range("A17:C17"), Array("Value", "Count", "Share")
        j = 17
        i = 1
        Do While i <= n
            j = j + 1
            f = freq(a(i))
            d.Cells(j, 1).Value2 = a(i)
            d.Cells(j, 2).Value2 = f
            d.Cells(j, 3).Value2 = f / n
            d.Cells(j, 3).NumberFormat = PCT
            If spec <> "" Then spec = spec & ";"
            weight = Trim$(Str$(f / n))
            If Left$(weight, 1) = "." Then weight = "0" & weight
            spec = spec & Trim$(Str$(a(i))) & ":" & weight
            i = i + f
        Loop
        d.Range("A15:D15").Merge
        d.Range("A15").NumberFormat = "@"
        d.Range("A15").Value2 = spec
        d.Range("A15").Interior.Color = RGB(255, 238, 183)
        d.Range("A15").Select
    Else
        Band d.Range("A13:D13"), "Distribution check    /    Compare the observed shape with your model"
        Heading d.Range("A15:C15"), Array("Percentile", "Observation", "Relative position")
        For i = 0 To 10
            d.Cells(16 + i, 1).Value2 = i / 10
            d.Cells(16 + i, 2).Value2 = Pctl(a, n, i / 10)
            d.Cells(16 + i, 3).Value2 = (d.Cells(16 + i, 2).Value2 - a(1)) / (a(n) - a(1))
        Next i
        d.Range("A16:A26,C16:C26").NumberFormat = PCT
        d.Range("C16:C26").FormatConditions.AddDatabar
    End If
End Sub

' A portable probability calculator. Keep the raw helper column in its own sheet.
Public Sub Explore_Range()
    Dim s As Worksheet, raw As Worksheet, lg As Worksheet, d As Worksheet, t As Worksheet
    Dim ni As Long, r As Long, n As Long, yr As String, i As Long, co As ChartObject, ser As Series
    r = NeedOutput(s, raw, lg, ni)
    n = s.Cells(r, 3).Value2 + s.Cells(r, 4).Value2
    If s.Cells(r, 3).Value2 = 0 Then RequireOK "No valid trials. Check this output and rerun."
    Set d = NewPage("Range Explorer")
    Set t = d.Parent.Worksheets.Add(After:=d)
    t.Name = "Trials"
    t.Range("A1").Value2 = "Outcome"
    t.Columns("A").ColumnWidth = 23
    CopyNumbers raw.Cells(2, ni + r - 3).Resize(n, 1), t.Range("A2")
    yr = "Trials!$A$2:$A$" & (n + 1)
    d.Activate
    d.Columns("A:F").ColumnWidth = 19
    d.Range("A1:F23").RowHeight = 20
    Band d.Range("A1:F1"), "Range Explorer    /    " & s.Cells(r, 1).Value2, True
    Note d.Range("A2:F2"), lg.Range("B5").Value2 & "   |   " & s.Cells(r, 2).Value2 & "   |   " & Format$(s.Cells(r, 3).Value2, "#,##0") & " valid trials   |   " & s.Cells(r, 4).Value2 & " excluded"
    Band d.Range("A3:F3"), "What is the chance of landing between two values?"
    Heading d.Range("A4:F4"), Array("Lower limit", "Upper limit", "Below", "Inside", "Above", "Trials inside")
    d.Range("A5").Value2 = s.Cells(r, 9).Value2
    d.Range("B5").Value2 = s.Cells(r, 13).Value2
    d.Range("A5:B5").NumberFormat = "#,##0.00####"
    d.Range("C5").Formula = "=IF(AND(COUNT(A5:B5)=2,A5<=B5),SUMPRODUCT(--ISNUMBER(" & yr & "),--(" & yr & "<A5))/COUNT(" & yr & "),"""")"
    d.Range("E5").Formula = "=IF(ISNUMBER(C5),SUMPRODUCT(--ISNUMBER(" & yr & "),--(" & yr & ">B5))/COUNT(" & yr & "),"""")"
    d.Range("F5").Formula = "=IF(ISNUMBER(C5),ROUND((1-C5-E5)*COUNT(" & yr & "),0),"""")"
    d.Range("D5").Formula = "=IF(ISNUMBER(F5),F5/COUNT(" & yr & "),"""")"
    d.Range("C5:E5").NumberFormat = "0.0%"
    d.Range("F5").NumberFormat = "#,##0"
    Note d.Range("A6:F6"), ""
    d.Range("A6").NumberFormat = "General"
    d.Range("A6").Formula = "=IF(COUNT(A5:B5)<>2,""Enter both limits as numbers."",IF(A5>B5,""Lower limit must be less than or equal to upper limit."",""Edit the gold limits. Both endpoints count as inside. Initial limits are P10 and P90.""))"
    With d.Range("A7:F10")
        Set co = d.ChartObjects.Add(.Left, .Top, .Width, .Height)
    End With
    With co.Chart
        .ChartType = xlBarStacked
        Do While .SeriesCollection.Count > 0
            .SeriesCollection(1).Delete
        Loop
        For i = 0 To 2
            Set ser = .SeriesCollection.NewSeries
            ser.Name = d.Cells(4, i + 3).Value2
            ser.Values = d.Cells(5, i + 3)
            ser.Format.Fill.ForeColor.RGB = Array(RGB(110, 140, 180), RGB(16, 137, 130), RGB(234, 147, 64))(i)
        Next i
        .Axes(xlValue).MaximumScale = 1
        .Axes(xlValue).MinimumScale = 0
        .Axes(xlValue).HasMajorGridlines = False
        .Axes(xlValue).TickLabelPosition = xlNone
        .Axes(xlCategory).TickLabelPosition = xlNone
        .ChartGroups(1).GapWidth = 20
        .HasLegend = True
        .Legend.Position = xlLegendPositionBottom
    End With
    Band d.Range("A12:F12"), "Which values bound the middle share of outcomes?"
    Heading d.Range("A13:F13"), Array("Middle share", "Lower cutoff", "Upper cutoff", "Actual share", "Median", "Mean")
    d.Range("A14").Value2 = 0.8
    d.Range("A14").Validation.Add xlValidateDecimal, xlValidAlertStop, xlBetween, "0", "1"
    d.Range("B14").Formula = "=IF(AND(ISNUMBER(A14),A14>=0,A14<=1),PERCENTILE(" & yr & ",(1-A14)/2),"""")"
    d.Range("C14").Formula = "=IF(ISNUMBER(B14),PERCENTILE(" & yr & ",(1+A14)/2),"""")"
    d.Range("D14").Formula = "=IF(ISNUMBER(B14),SUMPRODUCT(--ISNUMBER(" & yr & "),--(" & yr & ">=B14),--(" & yr & "<=C14))/COUNT(" & yr & "),"""")"
    d.Range("E14").Formula = "=MEDIAN(" & yr & ")"
    d.Range("F14").Formula = "=AVERAGE(" & yr & ")"
    d.Range("B14:C14,E14:F14").NumberFormat = FMT
    d.Range("A14,D14").NumberFormat = "0.0%"
    Note d.Range("A15:F15"), "Enter a percentage such as 90%. Equal tails set the cutoffs. Ties and interpolation can change actual coverage. This calculation is independent of the limits above."
    Band d.Range("A17:F17"), "What value corresponds to a specific percentile?"
    Heading d.Range("A18:F18"), Array("Percentile", "Value", "At or below", "Above", "Minimum", "Maximum")
    d.Range("A19").Value2 = 0.95
    d.Range("A19").Validation.Add xlValidateDecimal, xlValidAlertStop, xlBetween, "0", "1"
    d.Range("B19").Formula = "=IF(AND(ISNUMBER(A19),A19>=0,A19<=1),PERCENTILE(" & yr & ",A19),"""")"
    d.Range("C19").Formula = "=IF(ISNUMBER(B19),SUMPRODUCT(--ISNUMBER(" & yr & "),--(" & yr & "<=B19))/COUNT(" & yr & "),"""")"
    d.Range("D19").Formula = "=IF(ISNUMBER(C19),1-C19,"""")"
    d.Range("E19").Formula = "=MIN(" & yr & ")"
    d.Range("F19").Formula = "=MAX(" & yr & ")"
    d.Range("A19,C19:D19").NumberFormat = "0.0%"
    d.Range("B19,E19:F19").NumberFormat = FMT
    Note d.Range("A20:F20"), "For a cost output, try 95% to find a budget covering roughly 95% of simulated costs. Enter 5% for a low revenue estimate."
    d.Range("A5:B5,A14,A19").Interior.Color = RGB(255, 230, 151)
    d.Range("A5:F5,A14:F14,A19:F19").Font.Bold = True
    d.Calculate
    d.Range("A5").Select
End Sub


' Quantile matching is a descriptive screen. Support and tail assumptions still need review.
Private Sub CompareFits(ByVal original As Worksheet, ByRef a() As Double, ByVal n As Long, ByVal mu As Double, ByVal sd As Double)
    Dim d As Worksheet, spec(1 To 8) As DistSpec, score(1 To 8) As Double, pred(1 To 8, 1 To 19) As Double
    Dim names As Variant, pars As Variant, args As Variant, count As Long, m As Long, i As Long, k As Long
    Dim j As Long, idx(1 To 8) As Long, swap As Long, errText As String, lo As Double, hi As Double
    Dim alpha As Double, beta As Double, shapeSum As Double, whole As Boolean, loss As Double
    Dim co As ChartObject, ser As Series, observed(1 To 19) As Double
    lo = a(1): hi = a(n)
    If n < 20 Or sd <= 0 Or lo = hi Then Exit Sub
    whole = lo >= 0
    If whole Then
        For i = 1 To n
            If a(i) <> Fix(a(i)) Then whole = False: Exit For
        Next i
    End If
    If lo > 0 And hi < 1 Then
        shapeSum = mu * (1 - mu) / (sd * sd) - 1
        alpha = mu * shapeSum: beta = (1 - mu) * shapeSum
    End If
    names = Array("Normal", "Uniform", "Lognormal", "Triangular", "PERT", "Beta", "Poisson", "Bernoulli")
    pars = Array(Array(mu, sd, 0), Array(lo, hi, 0), Array(mu, sd, 0), _
        Array(lo, 3 * mu - lo - hi, hi), Array(lo, (6 * mu - lo - hi) / 4, hi), _
        Array(alpha, beta, 0), Array(mu, 0, 0), Array(mu, 0, 0))
    For k = 1 To 19: observed(k) = Pctl(a, n, k / 20): Next k
    For i = 0 To UBound(names)
        If (i = 2 And lo <= 0) Or (i = 5 And shapeSum <= 0) Then GoTo NextFit
        If i >= 6 And Not whole Then GoTo NextFit
        If i = 7 And hi > 1 Then GoTo NextFit
        If whole And hi = 1 And i <> 7 Then GoTo NextFit
        args = pars(i)
        m = count + 1
        If Not Dist_Build(CStr(names(i)), CDbl(args(0)), CDbl(args(1)), CDbl(args(2)), "", spec(m), errText) Then GoTo NextFit
        loss = 0
        For k = 1 To 19
            pred(m, k) = Dist_Inv(spec(m), k / 20)
            loss = loss + Abs(pred(m, k) - observed(k))
        Next k
        score(m) = loss / 19
        count = m: idx(m) = m
        For j = m To 2 Step -1
            If score(idx(j - 1)) <= score(idx(j)) Then Exit For
            swap = idx(j): idx(j) = idx(j - 1): idx(j - 1) = swap
        Next j
NextFit:
    Next i
    If count = 0 Then Exit Sub
    Set d = original.Parent.Worksheets.Add(After:=original)
    d.Name = "Compare fits"
    ActiveWindow.DisplayGridlines = False
    d.Columns("A:G").ColumnWidth = 17
    d.Columns("A").ColumnWidth = 19
    Band d.Range("A1:G1"), "Closest percentile match    /    " & Dist_Name(spec(idx(1)).Kind), True
    Note d.Range("A2:G2"), "Ranked by mean absolute error across 19 observed percentiles, P5 to P95. Lower is closer in the original units. This is an in-sample comparison, not a goodness-of-fit test."
    Heading d.Range("A4:G4"), Array("Candidate", "Avg error", "P5 error", "P95 error", "Parameter 1", "Parameter 2", "Parameter 3")
    For i = 1 To count
        m = idx(i)
        d.Cells(4 + i, 1).Value2 = Dist_Name(spec(m).Kind)
        d.Cells(4 + i, 2).Value2 = score(m)
        d.Cells(4 + i, 3).Value2 = pred(m, 1) - observed(1)
        d.Cells(4 + i, 4).Value2 = pred(m, 19) - observed(19)
        d.Cells(4 + i, 5).Value2 = spec(m).P1
        If spec(m).Kind <> DK_POISSON And spec(m).Kind <> DK_BERNOULLI Then d.Cells(4 + i, 6).Value2 = spec(m).P2
        If spec(m).Kind = DK_PERT Or spec(m).Kind = DK_TRIANGULAR Then d.Cells(4 + i, 7).Value2 = spec(m).P3
    Next i
    d.Range("B5:G12").NumberFormat = "#,##0.0000##;[Red](#,##0.0000##);0"
    d.Range("A5:G5").Interior.Color = RGB(208, 243, 231)
    Note d.Range("A13:G13"), "Parameters follow Add Input order. Normal and Lognormal use mean and sample SD. Uniform uses observed extremes. Triangular and PERT estimate the mode from the mean and extremes."
    Note d.Range("A14:G14"), "Beta uses moments for values strictly between 0 and 1. Poisson uses the mean of whole counts. Check support, outliers and the possibility of unseen extremes before choosing."
    Heading d.Range("A16:D16"), Array("Percentile", "Observed", "Closest fit", "Fit - observed")
    For k = 1 To 19
        d.Cells(16 + k, 1).Value2 = k / 20
        d.Cells(16 + k, 2).Value2 = observed(k)
        d.Cells(16 + k, 3).Value2 = pred(idx(1), k)
        d.Cells(16 + k, 4).Value2 = pred(idx(1), k) - observed(k)
    Next k
    d.Range("A17:A35").NumberFormat = "0%"
    d.Range("B17:D35").NumberFormat = "#,##0.0000##"
    With d.Range("E16:G35")
        Set co = d.ChartObjects.Add(.Left, .Top, .Width, .Height)
    End With
    With co.Chart
        .ChartType = xlLine
        Do While .SeriesCollection.Count > 0: .SeriesCollection(1).Delete: Loop
        For i = 2 To 3
            Set ser = .SeriesCollection.NewSeries
            ser.Name = d.Cells(16, i).Value2
            ser.XValues = d.Range("A17:A35")
            ser.Values = d.Cells(17, i).Resize(19, 1)
            ser.Format.Line.ForeColor.RGB = IIf(i = 2, RGB(20, 65, 110), RGB(13, 154, 135))
            If i = 3 Then ser.Format.Line.DashStyle = msoLineDash
        Next i
        .HasLegend = True
        .Legend.Position = xlLegendPositionBottom
    End With
    original.Activate
    original.Hyperlinks.Add Anchor:=original.Range("A3"), Address:="", SubAddress:="'Compare fits'!A1", TextToDisplay:="Compare fits >"
    original.Range("B3").Value2 = "Closest match"
    original.Range("C3").Value2 = Dist_Name(spec(idx(1)).Kind)
End Sub

Private Sub SaveCurve(ByVal h As Worksheet, ByVal s As Worksheet, ByVal r As Long, ByVal j As Long)
    Dim d As Worksheet, co As ChartObject, ser As Series, i As Long, col As Long
    If j = 6 And h.Parent.Worksheets.Count = 1 Then
        Set d = h.Parent.Worksheets.Add(After:=h)
        d.Name = "Forecast curves"
        ActiveWindow.DisplayGridlines = False
        d.Columns("A:I").ColumnWidth = 18
        Band d.Range("A1:I1"), "Forecast curves    /    Compare low, central and high outcomes", True
        Note d.Range("A2:I2"), "Each curve shows the outcome at seven percentiles. Compare like units. The chart shows the first eight scenarios. Additional snapshots appear in the table to the right."
        d.Range("A4").Value2 = "Percentile"
        For i = 0 To 6
            d.Cells(5 + i, 1).Value2 = Array(0.05, 0.1, 0.25, 0.5, 0.75, 0.9, 0.95)(i)
        Next i
        d.Range("A5:A11").NumberFormat = "0%"
        With d.Range("A13:I31")
            Set co = d.ChartObjects.Add(.Left, .Top, .Width, .Height)
        End With
        co.Name = "ForecastComparison"
        co.Chart.ChartType = xlXYScatterLines
        Do While co.Chart.SeriesCollection.Count > 0: co.Chart.SeriesCollection(1).Delete: Loop
        h.Hyperlinks.Add Anchor:=h.Range("A4"), Address:="", SubAddress:="'Forecast curves'!A1", TextToDisplay:="Compare curves >"
    Else
        Set d = h.Parent.Worksheets("Forecast curves")
        Set co = d.ChartObjects("ForecastComparison")
    End If
    col = d.Cells(4, d.Columns.Count).End(xlToLeft).Column + 1
    If col > d.Columns.Count Then Exit Sub
    If Application.CountA(d.Cells(4, col).Resize(8, 1)) > 0 Then Exit Sub
    d.Cells(4, col).NumberFormat = "@"
    d.Cells(4, col).Value2 = h.Cells(j, 1).Value2
    d.Cells(4, col).WrapText = True
    d.Cells(4, col).ColumnWidth = 18
    d.Cells(4, col).Interior.Color = RGB(220, 235, 243)
    For i = 0 To 6
        d.Cells(5 + i, col).Value2 = s.Cells(r, 8 + i).Value2
    Next i
    d.Cells(5, col).Resize(7, 1).NumberFormat = "#,##0.00##"
    If col <= 9 Then
        Set ser = co.Chart.SeriesCollection.NewSeries
        ser.Name = "='Forecast curves'!" & d.Cells(4, col).Address
        ser.XValues = d.Range("A5:A11")
        ser.Values = d.Cells(5, col).Resize(7, 1)
        ser.MarkerStyle = xlMarkerStyleCircle
        ser.MarkerSize = 5
        co.Chart.HasLegend = True
        co.Chart.Legend.Position = xlLegendPositionBottom
        With co.Chart.Axes(xlCategory)
            .MinimumScale = 0
            .MaximumScale = 1
            .MajorUnit = 0.1
            .TickLabels.NumberFormat = "0%"
            .TickLabelPosition = xlLow
        End With
    End If
End Sub


