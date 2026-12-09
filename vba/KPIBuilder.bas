Attribute VB_Name = "KPIBuilder"
Option Explicit

' ============================================================================
' KPI_Builder - Offline Excel KPI Dashboard Automation Engine
' Works inside KPI_Builder.xlam (Add-in) and exported .xlsm workbooks.
' ============================================================================

Public Sub RunKPIBuilderRibbon(control As Object)
    BuildOrRefreshKPIDashboard True
End Sub

Public Sub RefreshKPIDashboard()
    BuildOrRefreshKPIDashboard False
End Sub

Public Sub BuildOrRefreshKPIDashboard(Optional ByVal PromptForHeadings As Boolean = True)
    Dim wb As Workbook
    Dim srcWs As Worksheet
    Dim dashWs As Worksheet
    Dim lastRow As Long, lastCol As Long
    Dim headerRow As Long
    Dim r As Long, c As Long
    Dim numCol As Long, catCol As Long, dateCol As Long
    Dim defaultTitle As String, defaultSubtitle As String
    Dim customTitle As String, customSubtitle As String
    Dim catDict As Object
    Dim catKey As String
    Dim catKeys As Variant
    Dim cleanCount As Long
    Dim colLetterNum As String, colLetterCat As String
    Dim chartObj As ChartObject
    Dim maxCats As Long

    On Error GoTo ErrHandler

    If ActiveWorkbook Is Nothing Then
        MsgBox "Please open a workbook with tabular data first.", vbExclamation, "KPI Studio"
        Exit Sub
    End If
    Set wb = ActiveWorkbook

    Set srcWs = FindSourceWorksheet(wb)
    If srcWs Is Nothing Then
        MsgBox "No data worksheet found to analyze.", vbExclamation, "KPI Studio"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    headerRow = DetectHeaderRow(srcWs)
    lastRow = srcWs.Cells(srcWs.Rows.Count, 1).End(xlUp).Row
    For c = 2 To 25
        Dim tmpLast As Long
        tmpLast = srcWs.Cells(srcWs.Rows.Count, c).End(xlUp).Row
        If tmpLast > lastRow Then lastRow = tmpLast
    Next c
    lastCol = srcWs.Cells(headerRow, srcWs.Columns.Count).End(xlToLeft).Column

    If lastRow <= headerRow Or lastCol < 1 Then
        GoTo CleanupNoData
    End If

    DetectColumns srcWs, headerRow, lastRow, lastCol, dateCol, catCol, numCol
    If numCol = 0 Then numCol = lastCol
    If catCol = 0 Then catCol = 1

    defaultTitle = DeriveDefaultTitle(wb)
    defaultSubtitle = "Auto-generated offline KPI summary from sheet '" & srcWs.Name & "'"

    If WorksheetExists(wb, "KPI_Dashboard") Then
        Set dashWs = wb.Worksheets("KPI_Dashboard")
        If Trim$(CStr(dashWs.Range("B2").Value)) <> "" Then defaultTitle = CStr(dashWs.Range("B2").Value)
        If Trim$(CStr(dashWs.Range("B3").Value)) <> "" Then defaultSubtitle = CStr(dashWs.Range("B3").Value)
    End If

    If PromptForHeadings Then
        Application.ScreenUpdating = True
        customTitle = InputBox("Enter your custom Dashboard Title:", "KPI Studio — Editable Heading", defaultTitle)
        If StrPtr(customTitle) = 0 Then GoTo CleanExit
        If Trim$(customTitle) = "" Then customTitle = defaultTitle

        customSubtitle = InputBox("Enter your custom Dashboard Subtitle:", "KPI Studio — Editable Subtitle", defaultSubtitle)
        If StrPtr(customSubtitle) = 0 Then customSubtitle = defaultSubtitle
        If Trim$(customSubtitle) = "" Then customSubtitle = defaultSubtitle
        Application.ScreenUpdating = False
    Else
        customTitle = defaultTitle
        customSubtitle = defaultSubtitle
    End If

    If WorksheetExists(wb, "KPI_Dashboard") Then
        Set dashWs = wb.Worksheets("KPI_Dashboard")
        dashWs.Cells.Clear
        Do While dashWs.ChartObjects.Count > 0
            dashWs.ChartObjects(1).Delete
        Loop
    Else
        Set dashWs = wb.Worksheets.Add(Before:=wb.Worksheets(1))
        dashWs.Name = "KPI_Dashboard"
    End If

    dashWs.Activate
    ActiveWindow.DisplayGridlines = False

    ' Banner Title & Subtitle
    With dashWs.Range("B2:H2")
        .Merge
        .Value = customTitle
        .Font.Name = "Calibri"
        .Font.Size = 20
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(15, 23, 42)
        .VerticalAlignment = xlCenter
        .RowHeight = 36
    End With

    With dashWs.Range("B3:H3")
        .Merge
        .Value = customSubtitle
        .Font.Name = "Calibri"
        .Font.Size = 11
        .Font.Color = RGB(203, 213, 225)
        .Interior.Color = RGB(30, 41, 59)
        .VerticalAlignment = xlCenter
        .RowHeight = 22
    End With

    colLetterNum = Split(srcWs.Cells(1, numCol).Address(True, False), "$")(0)
    colLetterCat = Split(srcWs.Cells(1, catCol).Address(True, False), "$")(0)

    Dim dataStart As Long
    dataStart = headerRow + 1
    Dim numRangeRef As String, catRangeRef As String
    numRangeRef = "'" & srcWs.Name & "'!" & colLetterNum & dataStart & ":" & colLetterNum & lastRow
    catRangeRef = "'" & srcWs.Name & "'!" & colLetterCat & dataStart & ":" & colLetterCat & lastRow

    ' 4 KPI Summary Cards
    CreateKPICard dashWs, "B5", "Total " & CStr(srcWs.Cells(headerRow, numCol).Value), "=SUM(" & numRangeRef & ")", "#,##0.00"
    CreateKPICard dashWs, "D5", "Average " & CStr(srcWs.Cells(headerRow, numCol).Value), "=AVERAGE(" & numRangeRef & ")", "#,##0.00"
    CreateKPICard dashWs, "F5", "Peak Value", "=MAX(" & numRangeRef & ")", "#,##0.00"
    CreateKPICard dashWs, "H5", "Cleaned Records", "=COUNTA(" & catRangeRef & ")", "#,##0"

    ' Unique category summary table using Scripting.Dictionary
    Set catDict = CreateObject("Scripting.Dictionary")
    cleanCount = 0
    For r = dataStart To lastRow
        catKey = Trim$(CStr(srcWs.Cells(r, catCol).Value))
        If catKey <> "" And LCase$(catKey) <> "total" And LCase$(catKey) <> "grand total" Then
            If Not catDict.Exists(catKey) Then catDict.Add catKey, 1
            cleanCount = cleanCount + 1
        End If
    Next r

    dashWs.Range("B9").Value = CStr(srcWs.Cells(headerRow, catCol).Value)
    dashWs.Range("C9").Value = "Total " & CStr(srcWs.Cells(headerRow, numCol).Value)
    dashWs.Range("D9").Value = "Record Count"
    dashWs.Range("E9").Value = "Share %"
    With dashWs.Range("B9:E9")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(37, 99, 235)
        .RowHeight = 22
    End With

    catKeys = catDict.Keys
    maxCats = UBound(catKeys)
    If maxCats > 14 Then maxCats = 14

    Dim outRow As Long
    For r = 0 To maxCats
        outRow = 10 + r
        dashWs.Cells(outRow, 2).Value = catKeys(r)
        dashWs.Cells(outRow, 3).Formula = "=SUMIFS(" & numRangeRef & "," & catRangeRef & ",B" & outRow & ")"
        dashWs.Cells(outRow, 3).NumberFormat = "#,##0.00"
        dashWs.Cells(outRow, 4).Formula = "=COUNTIFS(" & catRangeRef & ",B" & outRow & ")"
        dashWs.Cells(outRow, 4).NumberFormat = "#,##0"
        dashWs.Cells(outRow, 5).Formula = "=IFERROR(C" & outRow & "/$B$6,0)"
        dashWs.Cells(outRow, 5).NumberFormat = "0.0%"
        If r Mod 2 = 1 Then
            dashWs.Range("B" & outRow & ":E" & outRow).Interior.Color = RGB(241, 245, 249)
        End If
    Next r

    Dim tblLastRow As Long
    tblLastRow = 10 + maxCats

    ' Add native chart
    Set chartObj = dashWs.ChartObjects.Add(Left:=dashWs.Range("F9").Left, Top:=dashWs.Range("F9").Top, Width:=430, Height:=270)
    With chartObj.Chart
        .ChartType = xlColumnClustered
        .SetSourceData Source:=dashWs.Range("B9:C" & tblLastRow)
        .HasTitle = True
        .ChartTitle.Text = CStr(srcWs.Cells(headerRow, numCol).Value) & " by " & CStr(srcWs.Cells(headerRow, catCol).Value)
        .HasLegend = False
    End With

    dashWs.Columns("B:I").AutoFit
    dashWs.Columns("B:I").ColumnWidth = 20

    MsgBox "KPI Dashboard updated successfully (" & cleanCount & " rows analyzed).", vbInformation, "KPI Studio"

CleanExit:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub

CleanupNoData:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "No valid tabular rows found in '" & srcWs.Name & "'.", vbExclamation, "KPI Studio"
    Exit Sub

ErrHandler:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "KPI Builder Error (" & Err.Number & "): " & Err.Description, vbCritical, "KPI Studio"
End Sub

Private Sub CreateKPICard(ws As Worksheet, topLeft As String, labelText As String, formulaText As String, numFmt As String)
    Dim rngLabel As Range, rngVal As Range
    Set rngLabel = ws.Range(topLeft)
    Set rngVal = rngLabel.Offset(1, 0)

    rngLabel.Value = labelText
    rngLabel.Font.Size = 10
    rngLabel.Font.Bold = True
    rngLabel.Font.Color = RGB(100, 116, 139)
    rngLabel.Interior.Color = RGB(248, 250, 252)

    rngVal.Formula = formulaText
    rngVal.NumberFormat = numFmt
    rngVal.Font.Size = 16
    rngVal.Font.Bold = True
    rngVal.Font.Color = RGB(15, 23, 42)
    rngVal.Interior.Color = RGB(248, 250, 252)
    rngVal.RowHeight = 28

    ws.Range(rngLabel, rngVal).Borders.Color = RGB(203, 213, 225)
End Sub

Private Function WorksheetExists(wb As Workbook, nameText As String) As Boolean
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If StrComp(ws.Name, nameText, vbTextCompare) = 0 Then
            WorksheetExists = True
            Exit Function
        End If
    Next ws
    WorksheetExists = False
End Function

Private Function FindSourceWorksheet(wb As Workbook) As Worksheet
    Dim ws As Worksheet
    If WorksheetExists(wb, "Cleaned_Data") Then
        Set FindSourceWorksheet = wb.Worksheets("Cleaned_Data")
        Exit Function
    End If
    For Each ws In wb.Worksheets
        If StrComp(ws.Name, "KPI_Dashboard", vbTextCompare) <> 0 Then
            Set FindSourceWorksheet = ws
            Exit Function
        End If
    Next ws
    Set FindSourceWorksheet = Nothing
End Function

Private Function DetectHeaderRow(ws As Worksheet) As Long
    Dim r As Long, c As Long, nonEmpty As Long
    For r = 1 To 10
        nonEmpty = 0
        For c = 1 To 15
            If Trim$(CStr(ws.Cells(r, c).Value)) <> "" Then nonEmpty = nonEmpty + 1
        Next c
        If nonEmpty >= 2 Then
            DetectHeaderRow = r
            Exit Function
        End If
    Next r
    DetectHeaderRow = 1
End Function

Private Sub DetectColumns(ws As Worksheet, headerRow As Long, lastRow As Long, lastCol As Long, ByRef dateCol As Long, ByRef catCol As Long, ByRef numCol As Long)
    Dim c As Long, r As Long, sampleEnd As Long
    Dim numHits As Long, dateHits As Long, totalHits As Long
    Dim val As Variant

    dateCol = 0
    catCol = 0
    numCol = 0
    sampleEnd = lastRow
    If sampleEnd > headerRow + 30 Then sampleEnd = headerRow + 30

    For c = 1 To lastCol
        numHits = 0
        dateHits = 0
        totalHits = 0
        For r = headerRow + 1 To sampleEnd
            val = ws.Cells(r, c).Value
            If Not IsEmpty(val) And Trim$(CStr(val)) <> "" Then
                totalHits = totalHits + 1
                If IsDate(val) Then
                    dateHits = dateHits + 1
                ElseIf IsNumeric(val) Then
                    numHits = numHits + 1
                End If
            End If
        Next r

        If totalHits > 0 Then
            If dateCol = 0 And dateHits >= totalHits * 0.6 Then
                dateCol = c
            ElseIf numCol = 0 And numHits >= totalHits * 0.6 Then
                numCol = c
            ElseIf catCol = 0 Then
                catCol = c
            End If
        End If
    Next c
End Sub

Private Function DeriveDefaultTitle(wb As Workbook) As String
    Dim base As String
    Dim dotPos As Long
    base = wb.Name
    dotPos = InStrRev(base, ".")
    If dotPos > 1 Then base = Left$(base, dotPos - 1)
    base = Replace(base, "_", " ")
    base = Replace(base, "-", " ")
    DeriveDefaultTitle = Trim$(base) & " Performance Overview"
End Function
