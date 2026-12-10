Attribute VB_Name = "FunnelReport"
Option Explicit

' ============================================================================
' Lead Funnel Report
' ----------------------------------------------------------------------------
' Reads a raw CRM lead export from the "Leads" sheet, checks data quality,
' and builds a one-click funnel report:
'   - KPIs (leads, clients won, lead-to-client conversion, response time)
'   - conversion and drop-off at every funnel stage
'   - conversion by lead source and by manager
'   - auto-generated key findings and a funnel chart
' Rows with broken data are not counted; they are listed on "Data Issues".
'
' Run: Alt+F8 -> BuildFunnelReport
' Author: Yana Kovalchuk
' ============================================================================

Private Const SHEET_LEADS As String = "Leads"
Private Const SHEET_SETTINGS As String = "Settings"
Private Const SHEET_REPORT As String = "Report"
Private Const SHEET_ISSUES As String = "Data Issues"

Private Const COL_ID As Long = 1
Private Const COL_DATE As Long = 2
Private Const COL_SOURCE As Long = 3
Private Const COL_MANAGER As Long = 4
Private Const COL_STAGE As Long = 5
Private Const COL_STATUS As Long = 6
Private Const COL_HOURS As Long = 7
Private Const NUM_COLS As Long = 7

Private Const STAGE_COUNT As Long = 5

Private Function StageNames() As Variant
    StageNames = Array("New", "Contacted", "Qualified", "Proposal", "Won")
End Function

' ============================================================================
' Main macro
' ============================================================================
Public Sub BuildFunnelReport()
    Dim wsLeads As Worksheet, wsReport As Worksheet, wsIssues As Worksheet
    Dim data As Variant, stages As Variant
    Dim lastRow As Long, nRows As Long, r As Long, i As Long, k As Long

    Dim reached(0 To STAGE_COUNT - 1) As Long
    Dim lostAt(0 To STAGE_COUNT - 1) As Long
    Dim totalLeads As Long, wonLeads As Long, openLeads As Long
    Dim excludedRows As Long, outOfPeriod As Long
    Dim hoursSum As Double, hoursCount As Long

    Dim srcNames() As String, srcLeads() As Long, srcWon() As Long, srcCount As Long
    Dim mgrNames() As String, mgrLeads() As Long, mgrWon() As Long
    Dim mgrHours() As Double, mgrHoursN() As Long, mgrCount As Long

    Dim startDate As Variant, endDate As Variant
    Dim leadId As String, sourceName As String, managerName As String
    Dim stageText As String, statusRaw As String, statusText As String
    Dim stageIdx As Long, problems As String
    Dim leadDate As Date, hasHours As Boolean, hoursNum As Double

    On Error GoTo Fail
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ' ---- read input -------------------------------------------------------
    Set wsLeads = ThisWorkbook.Worksheets(SHEET_LEADS)
    lastRow = LastDataRow(wsLeads)
    If lastRow < 2 Then
        MsgBox "The " & SHEET_LEADS & " sheet has no data.", vbExclamation
        GoTo CleanUp
    End If
    data = wsLeads.Range(wsLeads.Cells(2, 1), wsLeads.Cells(lastRow, NUM_COLS)).Value
    nRows = UBound(data, 1)
    stages = StageNames()
    ReadPeriod startDate, endDate

    ReDim srcNames(1 To nRows): ReDim srcLeads(1 To nRows): ReDim srcWon(1 To nRows)
    ReDim mgrNames(1 To nRows): ReDim mgrLeads(1 To nRows): ReDim mgrWon(1 To nRows)
    ReDim mgrHours(1 To nRows): ReDim mgrHoursN(1 To nRows)

    Set wsIssues = PrepareSheet(SHEET_ISSUES)
    wsIssues.Range("A1:C1").Value = Array("Sheet row", "Lead ID", "Problem")
    StyleHeader wsIssues.Range("A1:C1")

    ' ---- validate and aggregate --------------------------------------------
    For r = 1 To nRows
        If RowIsBlank(data, r) Then GoTo NextRow

        problems = ""
        leadId = SafeText(data(r, COL_ID))
        sourceName = SafeText(data(r, COL_SOURCE))
        managerName = SafeText(data(r, COL_MANAGER))
        stageText = SafeText(data(r, COL_STAGE))
        statusRaw = SafeText(data(r, COL_STATUS))
        statusText = LCase$(statusRaw)

        If leadId = "" Then AddProblem problems, "missing Lead ID"
        If Not TryGetDate(data(r, COL_DATE), leadDate) Then AddProblem problems, "missing or invalid date"
        If sourceName = "" Then AddProblem problems, "missing source"
        If managerName = "" Then AddProblem problems, "missing manager"

        stageIdx = StageIndex(stageText)
        If stageIdx < 0 Then AddProblem problems, "unknown stage """ & stageText & """"

        Select Case statusText
            Case "won"
                If stageIdx >= 0 And stageIdx <> STAGE_COUNT - 1 Then
                    AddProblem problems, "status is Won but stage is " & stageText
                End If
            Case "open", "lost"
                If stageIdx = STAGE_COUNT - 1 Then
                    AddProblem problems, "stage is Won but status is " & statusRaw
                End If
            Case Else
                AddProblem problems, "unknown status """ & statusRaw & """"
        End Select

        hasHours = False
        If SafeText(data(r, COL_HOURS)) <> "" Then
            If IsNumeric(data(r, COL_HOURS)) Then
                hoursNum = CDbl(data(r, COL_HOURS))
                If hoursNum >= 0 Then
                    hasHours = True
                Else
                    AddProblem problems, "negative hours to first contact"
                End If
            Else
                AddProblem problems, "hours to first contact is not a number"
            End If
        End If

        If problems <> "" Then
            excludedRows = excludedRows + 1
            wsIssues.Cells(excludedRows + 1, 1).Value = r + 1
            wsIssues.Cells(excludedRows + 1, 2).Value = leadId
            wsIssues.Cells(excludedRows + 1, 3).Value = problems
            GoTo NextRow
        End If

        ' period filter (optional, from Settings!B2:B3)
        If Not IsEmpty(startDate) Then
            If Int(leadDate) < startDate Then
                outOfPeriod = outOfPeriod + 1
                GoTo NextRow
            End If
        End If
        If Not IsEmpty(endDate) Then
            If Int(leadDate) > endDate Then
                outOfPeriod = outOfPeriod + 1
                GoTo NextRow
            End If
        End If

        totalLeads = totalLeads + 1
        For i = 0 To stageIdx
            reached(i) = reached(i) + 1
        Next i
        Select Case statusText
            Case "won": wonLeads = wonLeads + 1
            Case "lost": lostAt(stageIdx) = lostAt(stageIdx) + 1
            Case "open": openLeads = openLeads + 1
        End Select

        k = FindOrAdd(srcNames, srcCount, sourceName)
        srcLeads(k) = srcLeads(k) + 1
        If statusText = "won" Then srcWon(k) = srcWon(k) + 1

        k = FindOrAdd(mgrNames, mgrCount, managerName)
        mgrLeads(k) = mgrLeads(k) + 1
        If statusText = "won" Then mgrWon(k) = mgrWon(k) + 1
        If hasHours Then
            mgrHours(k) = mgrHours(k) + hoursNum
            mgrHoursN(k) = mgrHoursN(k) + 1
            hoursSum = hoursSum + hoursNum
            hoursCount = hoursCount + 1
        End If
NextRow:
    Next r

    If excludedRows = 0 Then wsIssues.Range("A2").Value = "No data issues found."
    wsIssues.Columns("A:C").AutoFit

    If totalLeads = 0 Then
        MsgBox "No valid leads in the selected period. Check the Settings dates " & _
               "and the Data Issues sheet.", vbExclamation
        GoTo CleanUp
    End If

    ' ---- write report ------------------------------------------------------
    Set wsReport = PrepareSheet(SHEET_REPORT)
    WriteReport wsReport, stages, reached, lostAt, totalLeads, wonLeads, openLeads, _
                excludedRows, outOfPeriod, hoursSum, hoursCount, startDate, endDate, _
                srcNames, srcLeads, srcWon, srcCount, _
                mgrNames, mgrLeads, mgrWon, mgrHours, mgrHoursN, mgrCount

    wsReport.Activate
    wsReport.Range("A1").Select

CleanUp:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    If totalLeads > 0 Then
        MsgBox "Report ready: " & totalLeads & " leads analysed, " & _
               excludedRows & " rows excluded (see " & SHEET_ISSUES & ").", vbInformation
    End If
    Exit Sub

Fail:
    MsgBox "Report failed: " & Err.Description, vbCritical
    totalLeads = 0
    Resume CleanUp
End Sub

' ============================================================================
' Report layout
' ============================================================================
Private Sub WriteReport(ByVal ws As Worksheet, ByVal stages As Variant, _
        ByRef reached() As Long, ByRef lostAt() As Long, _
        ByVal totalLeads As Long, ByVal wonLeads As Long, ByVal openLeads As Long, _
        ByVal excludedRows As Long, ByVal outOfPeriod As Long, _
        ByVal hoursSum As Double, ByVal hoursCount As Long, _
        ByVal startDate As Variant, ByVal endDate As Variant, _
        ByRef srcNames() As String, ByRef srcLeads() As Long, ByRef srcWon() As Long, ByVal srcCount As Long, _
        ByRef mgrNames() As String, ByRef mgrLeads() As Long, ByRef mgrWon() As Long, _
        ByRef mgrHours() As Double, ByRef mgrHoursN() As Long, ByVal mgrCount As Long)

    Dim i As Long, r As Long, k As Long, funnelTop As Long
    Dim dropIdx As Long, minStep As Double, stepRate As Double
    Dim order() As Long
    Dim bestSrc As Long, worstSrc As Long
    Dim fastMgr As Long, slowMgr As Long, avgH As Double
    Dim co As ChartObject

    ' ---- title -------------------------------------------------------------
    ws.Range("A1").Value = "Lead Funnel Report"
    ws.Range("A1").Font.Size = 16
    ws.Range("A1").Font.Bold = True
    ws.Range("A2").Value = "Period: " & PeriodText(startDate, endDate) & _
                           "   |   Generated: " & Format(Now, "yyyy-mm-dd hh:nn")
    ws.Range("A2").Font.Color = RGB(89, 89, 89)

    ' ---- KPIs --------------------------------------------------------------
    ws.Range("A4:E4").Value = Array("Leads in report", "Won (clients)", _
        "Lead-to-client conversion", "Avg hours to first contact", "Rows excluded")
    StyleHeader ws.Range("A4:E4")
    ws.Range("A5").Value = totalLeads
    ws.Range("B5").Value = wonLeads
    ws.Range("C5").Value = SafeDiv(wonLeads, totalLeads)
    ws.Range("C5").NumberFormat = "0.0%"
    If hoursCount > 0 Then
        ws.Range("D5").Value = hoursSum / hoursCount
        ws.Range("D5").NumberFormat = "0.0"
    Else
        ws.Range("D5").Value = "n/a"
    End If
    ws.Range("E5").Value = excludedRows
    With ws.Range("A5:E5")
        .Font.Size = 14
        .Font.Bold = True
        .HorizontalAlignment = xlLeft
    End With

    ' ---- funnel by stage -------------------------------------------------
    r = 8
    funnelTop = r
    ws.Cells(r - 1, 1).Value = "Funnel by stage"
    ws.Cells(r - 1, 1).Font.Bold = True
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 5)).Value = Array("Stage", "Leads reached", _
        "% of all leads", "Conversion from previous stage", "Lost at this stage")
    StyleHeader ws.Range(ws.Cells(r, 1), ws.Cells(r, 5))

    dropIdx = 1
    minStep = 2
    For i = 0 To STAGE_COUNT - 1
        ws.Cells(r + 1 + i, 1).Value = stages(i)
        ws.Cells(r + 1 + i, 2).Value = reached(i)
        ws.Cells(r + 1 + i, 3).Value = SafeDiv(reached(i), totalLeads)
        If i = 0 Then
            ws.Cells(r + 1 + i, 4).Value = "-"
        Else
            stepRate = SafeDiv(reached(i), reached(i - 1))
            ws.Cells(r + 1 + i, 4).Value = stepRate
            If stepRate < minStep Then
                minStep = stepRate
                dropIdx = i
            End If
        End If
        If i = STAGE_COUNT - 1 Then
            ws.Cells(r + 1 + i, 5).Value = "-"
        Else
            ws.Cells(r + 1 + i, 5).Value = lostAt(i)
        End If
    Next i
    ws.Range(ws.Cells(r + 1, 3), ws.Cells(r + STAGE_COUNT, 4)).NumberFormat = "0.0%"
    ws.Range(ws.Cells(r + 1, 2), ws.Cells(r + STAGE_COUNT, 5)).HorizontalAlignment = xlRight
    ' highlight the weakest step of the funnel
    ws.Range(ws.Cells(r + 1 + dropIdx, 1), ws.Cells(r + 1 + dropIdx, 5)).Interior.Color = RGB(252, 228, 214)
    AddBorders ws.Range(ws.Cells(r, 1), ws.Cells(r + STAGE_COUNT, 5))

    ' ---- by source -----------------------------------------------------------
    r = r + STAGE_COUNT + 3
    ws.Cells(r - 1, 1).Value = "Conversion by lead source"
    ws.Cells(r - 1, 1).Font.Bold = True
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 4)).Value = Array("Source", "Leads", "Won", "Conversion")
    StyleHeader ws.Range(ws.Cells(r, 1), ws.Cells(r, 4))
    SortByRateDesc order, srcCount, srcWon, srcLeads
    For i = 1 To srcCount
        k = order(i)
        ws.Cells(r + i, 1).Value = srcNames(k)
        ws.Cells(r + i, 2).Value = srcLeads(k)
        ws.Cells(r + i, 3).Value = srcWon(k)
        ws.Cells(r + i, 4).Value = SafeDiv(srcWon(k), srcLeads(k))
    Next i
    ws.Range(ws.Cells(r + 1, 4), ws.Cells(r + srcCount, 4)).NumberFormat = "0.0%"
    AddBorders ws.Range(ws.Cells(r, 1), ws.Cells(r + srcCount, 4))
    bestSrc = order(1)
    worstSrc = order(srcCount)

    ' ---- by manager ----------------------------------------------------------
    r = r + srcCount + 3
    ws.Cells(r - 1, 1).Value = "Performance by manager"
    ws.Cells(r - 1, 1).Font.Bold = True
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 5)).Value = Array("Manager", "Leads", "Won", _
        "Conversion", "Avg hours to first contact")
    StyleHeader ws.Range(ws.Cells(r, 1), ws.Cells(r, 5))
    SortByRateDesc order, mgrCount, mgrWon, mgrLeads
    fastMgr = 0
    slowMgr = 0
    For i = 1 To mgrCount
        k = order(i)
        ws.Cells(r + i, 1).Value = mgrNames(k)
        ws.Cells(r + i, 2).Value = mgrLeads(k)
        ws.Cells(r + i, 3).Value = mgrWon(k)
        ws.Cells(r + i, 4).Value = SafeDiv(mgrWon(k), mgrLeads(k))
        If mgrHoursN(k) > 0 Then
            avgH = mgrHours(k) / mgrHoursN(k)
            ws.Cells(r + i, 5).Value = avgH
            If fastMgr = 0 Then
                fastMgr = k
                slowMgr = k
            Else
                If avgH < mgrHours(fastMgr) / mgrHoursN(fastMgr) Then fastMgr = k
                If avgH > mgrHours(slowMgr) / mgrHoursN(slowMgr) Then slowMgr = k
            End If
        Else
            ws.Cells(r + i, 5).Value = "n/a"
        End If
    Next i
    ws.Range(ws.Cells(r + 1, 4), ws.Cells(r + mgrCount, 4)).NumberFormat = "0.0%"
    ws.Range(ws.Cells(r + 1, 5), ws.Cells(r + mgrCount, 5)).NumberFormat = "0.0"
    AddBorders ws.Range(ws.Cells(r, 1), ws.Cells(r + mgrCount, 5))

    ' ---- key findings --------------------------------------------------------
    r = r + mgrCount + 3
    ws.Cells(r - 1, 1).Value = "Key findings"
    ws.Cells(r - 1, 1).Font.Bold = True

    ws.Cells(r, 1).Value = "1. Biggest drop-off: " & stages(dropIdx - 1) & " -> " & stages(dropIdx) & _
        ". Only " & Format(minStep, "0.0%") & " of leads move on; " & lostAt(dropIdx - 1) & _
        " leads were lost at the " & stages(dropIdx - 1) & " stage."
    r = r + 1

    If srcCount > 1 Then
        ws.Cells(r, 1).Value = "2. Best source: " & srcNames(bestSrc) & " (" & _
            Format(SafeDiv(srcWon(bestSrc), srcLeads(bestSrc)), "0.0%") & " conversion). Weakest: " & _
            srcNames(worstSrc) & " (" & Format(SafeDiv(srcWon(worstSrc), srcLeads(worstSrc)), "0.0%") & ")."
        r = r + 1
    End If

    If fastMgr > 0 And fastMgr <> slowMgr Then
        ws.Cells(r, 1).Value = "3. Response time matters: " & mgrNames(fastMgr) & " replies in " & _
            Format(mgrHours(fastMgr) / mgrHoursN(fastMgr), "0.0") & " h on average and converts " & _
            Format(SafeDiv(mgrWon(fastMgr), mgrLeads(fastMgr)), "0.0%") & "; " & mgrNames(slowMgr) & _
            " replies in " & Format(mgrHours(slowMgr) / mgrHoursN(slowMgr), "0.0") & " h and converts " & _
            Format(SafeDiv(mgrWon(slowMgr), mgrLeads(slowMgr)), "0.0%") & "."
        r = r + 1
    End If

    ws.Cells(r, 1).Value = "4. Data quality: " & excludedRows & " rows excluded from the report " & _
        "(see the " & SHEET_ISSUES & " sheet). " & openLeads & " leads are still open."
    If outOfPeriod > 0 Then
        ws.Cells(r, 1).Value = ws.Cells(r, 1).Value & " " & outOfPeriod & " leads are outside the period."
    End If

    ' ---- formatting ----------------------------------------------------------
    ws.Columns("A").ColumnWidth = 22
    ws.Columns("B:E").ColumnWidth = 17
    ws.Rows(4).RowHeight = 30
    ws.Rows(funnelTop).RowHeight = 30

    ' ---- funnel chart --------------------------------------------------------
    On Error Resume Next
    Set co = ws.ChartObjects.Add(Left:=ws.Range("G4").Left, Top:=ws.Range("G4").Top, _
                                 Width:=420, Height:=260)
    With co.Chart
        .ChartType = xlBarClustered
        .SetSourceData Source:=ws.Range(ws.Cells(funnelTop, 1), ws.Cells(funnelTop + STAGE_COUNT, 2))
        .HasTitle = True
        .ChartTitle.Text = "Lead funnel"
        .HasLegend = False
        .Axes(xlCategory).ReversePlotOrder = True
        .SeriesCollection(1).HasDataLabels = True
        .SeriesCollection(1).Format.Fill.ForeColor.RGB = RGB(31, 78, 121)
        .ChartGroups(1).GapWidth = 60
    End With
    On Error GoTo 0
End Sub

' ============================================================================
' Helpers
' ============================================================================
Private Function PrepareSheet(ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet, co As ChartObject
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = sheetName
    Else
        For Each co In ws.ChartObjects
            co.Delete
        Next co
        ws.Cells.Clear
    End If
    Set PrepareSheet = ws
End Function

Private Sub ReadPeriod(ByRef startDate As Variant, ByRef endDate As Variant)
    Dim ws As Worksheet
    startDate = Empty
    endDate = Empty
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SHEET_SETTINGS)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    If VarType(ws.Range("B2").Value) = vbDate Then startDate = Int(CDate(ws.Range("B2").Value))
    If VarType(ws.Range("B3").Value) = vbDate Then endDate = Int(CDate(ws.Range("B3").Value))
End Sub

Private Function PeriodText(ByVal startDate As Variant, ByVal endDate As Variant) As String
    If IsEmpty(startDate) And IsEmpty(endDate) Then
        PeriodText = "all dates"
    ElseIf IsEmpty(startDate) Then
        PeriodText = "up to " & Format(endDate, "yyyy-mm-dd")
    ElseIf IsEmpty(endDate) Then
        PeriodText = "from " & Format(startDate, "yyyy-mm-dd")
    Else
        PeriodText = Format(startDate, "yyyy-mm-dd") & " to " & Format(endDate, "yyyy-mm-dd")
    End If
End Function

Private Function LastDataRow(ByVal ws As Worksheet) As Long
    Dim c As Long, r As Long, m As Long
    For c = 1 To NUM_COLS
        r = ws.Cells(ws.Rows.Count, c).End(xlUp).Row
        If r > m Then m = r
    Next c
    LastDataRow = m
End Function

Private Function RowIsBlank(ByRef data As Variant, ByVal r As Long) As Boolean
    Dim c As Long
    For c = 1 To NUM_COLS
        If SafeText(data(r, c)) <> "" Then Exit Function
    Next c
    RowIsBlank = True
End Function

Private Function SafeText(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    SafeText = Trim$(CStr(v))
End Function

Private Function TryGetDate(ByVal v As Variant, ByRef d As Date) As Boolean
    If IsError(v) Then Exit Function
    If VarType(v) = vbDate Then
        d = CDate(v)
        TryGetDate = True
    ElseIf VarType(v) = vbDouble Then
        ' a date pasted as a plain serial number (years 2000-2099)
        If v >= 36526 And v <= 73050 Then
            d = CDate(v)
            TryGetDate = True
        End If
    End If
End Function

Private Function StageIndex(ByVal stageText As String) As Long
    Dim stages As Variant, i As Long
    stages = StageNames()
    For i = 0 To UBound(stages)
        If StrComp(stages(i), stageText, vbTextCompare) = 0 Then
            StageIndex = i
            Exit Function
        End If
    Next i
    StageIndex = -1
End Function

Private Sub AddProblem(ByRef problems As String, ByVal text As String)
    If problems <> "" Then problems = problems & "; "
    problems = problems & text
End Sub

Private Function FindOrAdd(ByRef names() As String, ByRef n As Long, ByVal key As String) As Long
    Dim i As Long
    For i = 1 To n
        If StrComp(names(i), key, vbTextCompare) = 0 Then
            FindOrAdd = i
            Exit Function
        End If
    Next i
    n = n + 1
    names(n) = key
    FindOrAdd = n
End Function

Private Function SafeDiv(ByVal a As Double, ByVal b As Double) As Double
    If b = 0 Then
        SafeDiv = 0
    Else
        SafeDiv = a / b
    End If
End Function

' Insertion sort of item indexes by won/leads, highest first.
Private Sub SortByRateDesc(ByRef order() As Long, ByVal n As Long, _
                           ByRef won() As Long, ByRef leads() As Long)
    Dim i As Long, j As Long, tmp As Long
    ReDim order(1 To n)
    For i = 1 To n
        order(i) = i
    Next i
    For i = 2 To n
        tmp = order(i)
        j = i - 1
        Do While j >= 1
            If SafeDiv(won(order(j)), leads(order(j))) >= SafeDiv(won(tmp), leads(tmp)) Then Exit Do
            order(j + 1) = order(j)
            j = j - 1
        Loop
        order(j + 1) = tmp
    Next i
End Sub

Private Sub StyleHeader(ByVal rng As Range)
    With rng
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 121)
        .WrapText = True
        .VerticalAlignment = xlCenter
    End With
End Sub

Private Sub AddBorders(ByVal rng As Range)
    With rng.Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = RGB(191, 191, 191)
    End With
End Sub
