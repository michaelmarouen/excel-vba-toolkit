Attribute VB_Name = "QuoteGenerator"
'
' QuoteGenerator.bas
' ==================
' Displays an interactive UserForm where an operator enters client and line-item
' details. On confirmation the module:
'   1. Writes a formatted quote to a dedicated worksheet
'   2. Calculates line totals, subtotal, VAT (Swiss 8.1 %), and grand total
'   3. Exports the quote sheet to a PDF named QUOTE_<Reference>_<Date>.pdf
'
' The form is intentionally simple — no database, no API calls — so it works
' in any Excel installation without add-ins.
'
' ENTRY POINT: ShowQuoteForm
'
' Author  : Michael Marouen
' Version : 2.0.1
'

Option Explicit

' ── CONFIGURATION ─────────────────────────────────────────────────────────────

Private Const QUOTE_SHEET_NAME  As String = "Quote"
Private Const PDF_OUTPUT_FOLDER As String = "C:\Documents\Quotes\"
Private Const COMPANY_NAME      As String = "Helvetica Engineering SA"
Private Const COMPANY_ADDRESS   As String = "Route de Frontenex 62, 1207 Genève"
Private Const COMPANY_PHONE     As String = "+41 22 700 00 00"
Private Const COMPANY_EMAIL     As String = "info@helvetica-eng.example.com"
Private Const VAT_RATE          As Double = 0.081   ' Swiss standard VAT rate (8.1%)
Private Const CURRENCY          As String = "CHF"

' Column indices on the Quote sheet for line items
Private Const COL_LINE_NUM      As Integer = 1   ' A
Private Const COL_DESCRIPTION   As Integer = 2   ' B
Private Const COL_UNIT          As Integer = 3   ' C
Private Const COL_QTY           As Integer = 4   ' D
Private Const COL_UNIT_PRICE    As Integer = 5   ' E
Private Const COL_TOTAL         As Integer = 6   ' F

' First row where line items start (rows above are the header block)
Private Const FIRST_LINE_ROW    As Integer = 14

' ── DATA STRUCTURE ────────────────────────────────────────────────────────────

' We use a Type to bundle all the quote data cleanly — avoids long parameter lists
Private Type QuoteData
    ClientName    As String
    ClientAddress As String
    ClientEmail   As String
    Reference     As String
    ValidityDays  As Integer
    Notes         As String
    Lines()       As QuoteLine
    LineCount     As Integer
End Type

Private Type QuoteLine
    Description As String
    Unit        As String
    Quantity    As Double
    UnitPrice   As Double
End Type

' ── ENTRY POINT ───────────────────────────────────────────────────────────────

Public Sub ShowQuoteForm()
    '
    ' Launches the quote input UserForm. The form calls back to BuildQuote
    ' once the user confirms. This sub is assigned to a ribbon button or
    ' a worksheet button for operator access.
    '

    ' The UserForm (frmQuote) is defined separately in the VBA project.
    ' This call loads and shows it modally — execution pauses here until
    ' the user closes the form.
    frmQuote.Show vbModal
End Sub

' ── CALLED BY THE FORM ────────────────────────────────────────────────────────

Public Sub BuildQuote(q As QuoteData)
    '
    ' Receives the completed QuoteData struct from the UserForm and
    ' produces the formatted worksheet and PDF.
    '

    On Error GoTo ErrorHandler

    Application.ScreenUpdating = False

    Dim ws As Worksheet
    Set ws = GetOrCreateQuoteSheet()

    ' Clear any previous quote content
    ws.Cells.Clear
    ws.Cells.UnMerge

    ' Build the quote in three sections
    WriteHeader    ws, q
    WriteLineItems ws, q
    WriteTotals    ws, q

    ' Final formatting passes
    ApplySheetStyle ws
    ws.Columns.AutoFit

    ' Export to PDF
    Dim pdfPath As String
    pdfPath = ExportToPdf(ws, q.Reference)

    Application.ScreenUpdating = True
    MsgBox "Quote " & q.Reference & " created." & vbCrLf & _
           "PDF saved to: " & pdfPath, vbInformation, "Quote generated"
    Exit Sub

ErrorHandler:
    Application.ScreenUpdating = True
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "QuoteGenerator"
End Sub

' ── HEADER SECTION ────────────────────────────────────────────────────────────

Private Sub WriteHeader(ws As Worksheet, q As QuoteData)
    '
    ' Writes the company letterhead, quote metadata, and client block
    ' into the top rows of the sheet.
    '

    With ws
        ' ─ Company block (rows 1–3)
        .Cells(1, 1).Value = COMPANY_NAME
        .Cells(2, 1).Value = COMPANY_ADDRESS
        .Cells(3, 1).Value = COMPANY_PHONE & "   " & COMPANY_EMAIL

        ' Style the company name as a title
        .Cells(1, 1).Font.Size  = 16
        .Cells(1, 1).Font.Bold  = True

        ' ─ Quote reference and date (rows 1–3, right side)
        .Cells(1, 5).Value = "QUOTE"
        .Cells(2, 5).Value = "Reference:"
        .Cells(2, 6).Value = q.Reference
        .Cells(3, 5).Value = "Date:"
        .Cells(3, 6).Value = Format(Now, "dd.mm.yyyy")

        ' ─ Validity line (row 4)
        .Cells(4, 5).Value = "Valid for:"
        .Cells(4, 6).Value = q.ValidityDays & " days"

        ' ─ Divider row (row 6)
        .Rows(6).Interior.Color = RGB(30, 50, 120)

        ' ─ Client block (rows 7–10)
        .Cells(7, 1).Value  = "Client:"
        .Cells(8, 1).Value  = q.ClientName
        .Cells(9, 1).Value  = q.ClientAddress
        .Cells(10, 1).Value = q.ClientEmail

        .Cells(7, 1).Font.Bold = True

        ' ─ Column headers for line items (row 12)
        .Cells(12, COL_LINE_NUM).Value  = "#"
        .Cells(12, COL_DESCRIPTION).Value = "Description"
        .Cells(12, COL_UNIT).Value      = "Unit"
        .Cells(12, COL_QTY).Value       = "Qty"
        .Cells(12, COL_UNIT_PRICE).Value = "Unit Price (" & CURRENCY & ")"
        .Cells(12, COL_TOTAL).Value     = "Total (" & CURRENCY & ")"

        ' Style the column header row
        With .Rows(12)
            .Font.Bold       = True
            .Font.Color      = RGB(255, 255, 255)
            .Interior.Color  = RGB(30, 50, 120)
        End With
    End With
End Sub

' ── LINE ITEMS ────────────────────────────────────────────────────────────────

Private Sub WriteLineItems(ws As Worksheet, q As QuoteData)
    '
    ' Writes each quote line starting at FIRST_LINE_ROW.
    ' Alternates row background colour for readability.
    '

    Dim i As Integer
    For i = 0 To q.LineCount - 1
        Dim r As Integer
        r = FIRST_LINE_ROW + i   ' Current worksheet row

        Dim ln As QuoteLine
        ln = q.Lines(i)

        With ws
            .Cells(r, COL_LINE_NUM).Value    = i + 1
            .Cells(r, COL_DESCRIPTION).Value = ln.Description
            .Cells(r, COL_UNIT).Value        = ln.Unit
            .Cells(r, COL_QTY).Value         = ln.Quantity
            .Cells(r, COL_UNIT_PRICE).Value  = ln.UnitPrice

            ' Formula: Qty × Unit price — stored as a value for PDF portability
            .Cells(r, COL_TOTAL).Value = ln.Quantity * ln.UnitPrice

            ' Alternate row shading (zebra stripe)
            If i Mod 2 = 0 Then
                .Rows(r).Interior.Color = RGB(235, 240, 255)
            End If
        End With
    Next i
End Sub

' ── TOTALS BLOCK ──────────────────────────────────────────────────────────────

Private Sub WriteTotals(ws As Worksheet, q As QuoteData)
    '
    ' Computes subtotal, VAT, and grand total and writes them below the lines.
    '

    Dim lastLineRow As Integer
    lastLineRow = FIRST_LINE_ROW + q.LineCount - 1

    ' Sum of all line totals
    Dim subtotal As Double
    Dim i As Integer
    For i = 0 To q.LineCount - 1
        subtotal = subtotal + q.Lines(i).Quantity * q.Lines(i).UnitPrice
    Next i

    Dim vatAmount  As Double
    Dim grandTotal As Double
    vatAmount  = subtotal * VAT_RATE
    grandTotal = subtotal + vatAmount

    Dim totRow As Integer
    totRow = lastLineRow + 2   ' Leave one blank row as visual separator

    With ws
        ' Subtotal row
        .Cells(totRow, COL_DESCRIPTION).Value = "Subtotal"
        .Cells(totRow, COL_TOTAL).Value       = subtotal
        .Cells(totRow, COL_TOTAL).NumberFormat = "#,##0.00"
        .Cells(totRow, COL_DESCRIPTION).Font.Bold = True

        ' VAT row
        .Cells(totRow + 1, COL_DESCRIPTION).Value = "VAT (" & Format(VAT_RATE * 100, "0.0") & "%)"
        .Cells(totRow + 1, COL_TOTAL).Value       = vatAmount
        .Cells(totRow + 1, COL_TOTAL).NumberFormat = "#,##0.00"

        ' Grand total row — larger font, coloured background
        With .Rows(totRow + 2)
            .Interior.Color = RGB(30, 50, 120)
            .Font.Color     = RGB(255, 255, 255)
            .Font.Bold      = True
            .Font.Size      = 12
        End With
        .Cells(totRow + 2, COL_DESCRIPTION).Value = "TOTAL " & CURRENCY
        .Cells(totRow + 2, COL_TOTAL).Value       = grandTotal
        .Cells(totRow + 2, COL_TOTAL).NumberFormat = "#,##0.00"

        ' Notes block (if provided)
        If q.Notes <> "" Then
            .Cells(totRow + 4, 1).Value = "Notes:"
            .Cells(totRow + 4, 1).Font.Bold = True
            .Cells(totRow + 5, 1).Value = q.Notes
        End If
    End With
End Sub

' ── SHEET STYLE ───────────────────────────────────────────────────────────────

Private Sub ApplySheetStyle(ws As Worksheet)
    ' Hide gridlines for a cleaner printed look
    ws.Parent.Windows(1).DisplayGridlines = False

    ' Number format for price columns
    ws.Columns(COL_UNIT_PRICE).NumberFormat = "#,##0.00"
    ws.Columns(COL_TOTAL).NumberFormat      = "#,##0.00"

    ' Set column widths for predictable PDF layout
    ws.Columns(COL_DESCRIPTION).ColumnWidth = 40
    ws.Columns(COL_QTY).ColumnWidth        = 8
    ws.Columns(COL_UNIT_PRICE).ColumnWidth  = 16
    ws.Columns(COL_TOTAL).ColumnWidth       = 16
End Sub

' ── PDF EXPORT ────────────────────────────────────────────────────────────────

Private Function ExportToPdf(ws As Worksheet, reference As String) As String
    '
    ' Exports the quote sheet to a PDF file.
    ' Returns the full path to the created PDF.
    '

    ' Ensure output folder exists
    If Dir(PDF_OUTPUT_FOLDER, vbDirectory) = "" Then
        MkDir PDF_OUTPUT_FOLDER
    End If

    ' Build filename: QUOTE_REF-2024-001_20241114.pdf
    Dim fileName As String
    fileName = "QUOTE_" & reference & "_" & Format(Now, "yyyymmdd") & ".pdf"

    Dim fullPath As String
    fullPath = PDF_OUTPUT_FOLDER & fileName

    ' ExportAsFixedFormat produces a print-quality PDF from the sheet's print area
    ws.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:=fullPath, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=False

    ExportToPdf = fullPath
End Function

' ── SHEET HELPER ──────────────────────────────────────────────────────────────

Private Function GetOrCreateQuoteSheet() As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(QUOTE_SHEET_NAME)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = QUOTE_SHEET_NAME
    End If

    Set GetOrCreateQuoteSheet = ws
End Function
