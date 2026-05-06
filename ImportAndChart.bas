Attribute VB_Name = "ImportAndChart"
'
' ImportAndChart.bas
' ==================
' Imports tabular data from an external CSV file, restructures it into a
' formatted Excel Table (ListObject), and automatically generates a column
' chart on a dedicated chart sheet.
'
' Typical use case: a production controller receives a daily CSV extract of
' machine output data (items produced, downtime, scrap rate) and wants a
' clean dashboard built in one click without any manual copy-paste.
'
' ENTRY POINT: ImportDataAndBuildChart
'
' Author  : Michael Marouen
' Version : 1.3.0
'

Option Explicit

' ── CONFIGURATION ─────────────────────────────────────────────────────────────
' Adapt these constants to your environment. No other changes required.

Private Const CSV_FILE_PATH     As String = "C:\Data\daily_output.csv"
Private Const DATA_SHEET_NAME   As String = "Data"
Private Const CHART_SHEET_NAME  As String = "Dashboard"
Private Const TABLE_NAME        As String = "tblDailyOutput"
Private Const HEADER_COLOR      As Long = 1644912   ' Dark blue (#191970 Mirabaud-style)
Private Const CHART_TITLE       As String = "Daily Production Output — Current Month"

' ─────────────────────────────────────────────────────────────────────────────

' ── MAIN ENTRY POINT ──────────────────────────────────────────────────────────

Public Sub ImportDataAndBuildChart()
    '
    ' Orchestrates the full import → clean → chart pipeline.
    ' Wrapped in error handling so failures surface with a clear message.
    '

    On Error GoTo ErrorHandler

    Application.ScreenUpdating = False  ' Prevent flickering during sheet operations
    Application.Calculation = xlCalculationManual  ' Speed up large pastes

    Dim wsData  As Worksheet
    Dim wsChart As Worksheet

    ' Step 1 — prepare the target sheets
    Set wsData  = GetOrCreateSheet(DATA_SHEET_NAME)
    Set wsChart = GetOrCreateSheet(CHART_SHEET_NAME)

    ' Step 2 — clear previous data so we do not accumulate stale rows
    ClearSheetContents wsData

    ' Step 3 — read the CSV and paste into the data sheet
    Dim rowCount As Long
    rowCount = LoadCsvToSheet(CSV_FILE_PATH, wsData)
    If rowCount = 0 Then
        MsgBox "No data found in: " & CSV_FILE_PATH, vbExclamation, "Import aborted"
        GoTo Cleanup
    End If

    ' Step 4 — format the pasted range as a proper Excel Table
    FormatAsTable wsData, rowCount

    ' Step 5 — build or refresh the chart on the dashboard sheet
    BuildColumnChart wsData, wsChart, rowCount

    MsgBox rowCount - 1 & " rows imported and chart updated successfully.", _
           vbInformation, "Import complete"

Cleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Exit Sub

ErrorHandler:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "ImportAndChart"
End Sub

' ── SHEET HELPERS ─────────────────────────────────────────────────────────────

Private Function GetOrCreateSheet(sheetName As String) As Worksheet
    '
    ' Returns an existing sheet by name, or creates it if absent.
    ' This makes the macro safe to run on a fresh workbook.
    '
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(sheetName)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = sheetName
    End If

    Set GetOrCreateSheet = ws
End Function


Private Sub ClearSheetContents(ws As Worksheet)
    ' Removes all cells, formatting, and any embedded objects from the sheet.
    ws.Cells.Clear

    ' Also remove any existing ListObjects (Excel Tables) to avoid name conflicts
    Dim lo As ListObject
    For Each lo In ws.ListObjects
        lo.Delete
    Next lo
End Sub

' ── CSV IMPORT ────────────────────────────────────────────────────────────────

Private Function LoadCsvToSheet(filePath As String, ws As Worksheet) As Long
    '
    ' Opens the CSV using QueryTable (Excel's native CSV engine).
    ' QueryTable handles quoting, delimiter detection, and encoding correctly.
    ' Returns the number of rows written (including header), or 0 on failure.
    '

    If Dir(filePath) = "" Then
        MsgBox "CSV file not found:" & vbCrLf & filePath, vbCritical, "File missing"
        LoadCsvToSheet = 0
        Exit Function
    End If

    Dim qt As QueryTable
    ' Place the data starting at A1
    Set qt = ws.QueryTables.Add( _
        Connection:="TEXT;" & filePath, _
        Destination:=ws.Range("A1") _
    )

    With qt
        .TextFileParseType       = xlDelimited
        .TextFileCommaDelimiter  = True      ' CSV uses commas
        .TextFileConsecutiveDelimiter = False
        .TextFilePlatform        = 65001     ' UTF-8
        .PreserveFormatting      = False
        .RefreshOnFileOpen       = False
        .Refresh BackgroundQuery:=False      ' Wait for data before continuing
    End With

    ' Count populated rows (header + data)
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    ' Clean up the QueryTable object — we keep the pasted values, not the connection
    qt.Delete

    LoadCsvToSheet = lastRow
End Function

' ── TABLE FORMATTING ──────────────────────────────────────────────────────────

Private Sub FormatAsTable(ws As Worksheet, rowCount As Long)
    '
    ' Converts the pasted range into a named Excel Table with styled headers.
    ' A ListObject enables auto-filtering, structured references, and easier
    ' range addressing for the chart series below.
    '

    Dim lastCol  As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    Dim dataRange As Range
    Set dataRange = ws.Range(ws.Cells(1, 1), ws.Cells(rowCount, lastCol))

    ' Create the ListObject (Excel Table)
    Dim lo As ListObject
    Set lo = ws.ListObjects.Add( _
        SourceType:=xlSrcRange, _
        Source:=dataRange, _
        XlListObjectHasHeaders:=xlYes _
    )
    lo.Name = TABLE_NAME

    ' Apply a clean table style
    lo.TableStyle = "TableStyleMedium9"

    ' Custom header: dark background, white bold text
    With lo.HeaderRowRange
        .Interior.Color  = HEADER_COLOR
        .Font.Color      = RGB(255, 255, 255)
        .Font.Bold       = True
    End With

    ' Auto-fit columns for readability
    dataRange.EntireColumn.AutoFit
End Sub

' ── CHART BUILDER ─────────────────────────────────────────────────────────────

Private Sub BuildColumnChart(wsData As Worksheet, wsChart As Worksheet, rowCount As Long)
    '
    ' Creates (or replaces) a clustered column chart on the dashboard sheet.
    ' Assumes the CSV has at least:
    '   Column A: date or category label
    '   Column B: primary numeric series (e.g. "Units Produced")
    '   Column C: secondary numeric series (e.g. "Scrap Count")   [optional]
    '

    ' Remove any existing chart objects on the dashboard to avoid duplicates
    Dim co As ChartObject
    For Each co In wsChart.ChartObjects
        co.Delete
    Next co

    ' Define data ranges: labels in column A, values in columns B and C
    Dim rngLabels  As Range
    Dim rngSeries1 As Range
    Dim rngSeries2 As Range

    Set rngLabels  = wsData.Range("A2:A" & rowCount)   ' Category axis labels (skip header)
    Set rngSeries1 = wsData.Range("B2:B" & rowCount)   ' First series
    Set rngSeries2 = wsData.Range("C2:C" & rowCount)   ' Second series (if it exists)

    ' Place the chart on the dashboard, sized to fill most of the visible area
    Dim cht As ChartObject
    Set cht = wsChart.ChartObjects.Add(Left:=10, Top:=10, Width:=720, Height:=360)

    With cht.Chart
        .ChartType = xlColumnClustered

        ' Clear auto-detected series and add them manually for clean labelling
        .SeriesCollection.NewSeries
        With .SeriesCollection(1)
            .Name   = wsData.Cells(1, 2).Value   ' Header of column B
            .Values = rngSeries1
            .XValues = rngLabels
        End With

        ' Only add second series if column C has data
        If wsData.Cells(1, 3).Value <> "" Then
            .SeriesCollection.NewSeries
            With .SeriesCollection(2)
                .Name    = wsData.Cells(1, 3).Value   ' Header of column C
                .Values  = rngSeries2
                .XValues = rngLabels
            End With
        End If

        ' Chart title and axis labels
        .HasTitle = True
        .ChartTitle.Text = CHART_TITLE

        .Axes(xlCategory).HasTitle = True
        .Axes(xlCategory).AxisTitle.Text = wsData.Cells(1, 1).Value   ' Column A header

        .Axes(xlValue).HasTitle = True
        .Axes(xlValue).AxisTitle.Text = "Count"

        ' Clean up the legend position
        .Legend.Position = xlLegendPositionBottom

        ' Remove gridlines for a cleaner look
        .Axes(xlValue).MajorGridlines.Delete
    End With
End Sub
