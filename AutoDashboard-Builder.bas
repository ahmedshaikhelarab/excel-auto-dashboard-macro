Attribute VB_Name = "AutoDashboard"
'==============================================================================
' AutoDashboard - one-click dashboard builder for Excel
'
' WHAT IT DOES
'   You paste a raw sales table on the sheet called "Data", press one button,
'   and this module cleans the table, builds the summary tables and draws the
'   charts on the sheet called "Dashboard".
'
' HOW TO INSTALL (once per workbook)
'   1. Save the workbook as .xlsm (File > Save As > Excel Macro-Enabled Workbook).
'   2. Press Alt+F11 to open the VBA editor.
'   3. File > Import File... and pick AutoDashboard-Builder.bas.
'   4. Back in Excel, press Alt+F8, choose BuildDashboard, and press Options...
'      to assign it to a button (or assign it to the shape you paste on Data).
'
' WHAT IT EXPECTS
'   One header row on "Data", then one row per sales line. It looks for these
'   header names (case-insensitive, spaces ignored):
'       Date, Branch, Product, Qty (or Quantity), Price (or Unit Price)
'       Category is optional.
'   If a header is not recognised, the column falls back to its position, in
'   the order above. Check the first run against your own totals.
'
' WHAT IT DOES NOT DO
'   It does not touch the Data sheet, and it does not delete anything outside
'   the sheets it owns ("Clean", "Summary", "Dashboard").
'==============================================================================
Option Explicit

Private Const SRC_SHEET   As String = "Data"
Private Const CLEAN_SHEET As String = "Clean"
Private Const SUM_SHEET   As String = "Summary"
Private Const DASH_SHEET  As String = "Dashboard"

'------------------------------------------------------------------ entry point
Public Sub BuildDashboard()
    Dim t0 As Double
    t0 = Timer
    On Error GoTo Failed

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    CleanData
    BuildSummary
    BuildCharts

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.StatusBar = False
    ThisWorkbook.Worksheets(DASH_SHEET).Activate

    MsgBox "Dashboard rebuilt from " & Format$(Sheets(CLEAN_SHEET).Cells(Sheets(CLEAN_SHEET).Rows.Count, 1).End(xlUp).Row - 1, "#,##0") & _
           " clean rows." & vbCrLf & "Took " & Format$(Timer - t0, "0.0") & " seconds.", _
           vbInformation, "AutoDashboard"
    Exit Sub

Failed:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.StatusBar = False
    MsgBox "The dashboard could not be built." & vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description & vbCrLf & vbCrLf & _
           "Most often this means the Data sheet has no header row the module " & _
           "recognises, or a date column holds text it cannot read.", _
           vbExclamation, "AutoDashboard"
End Sub

'------------------------------------------------------------------ 1. cleaning
' Reads the whole Data sheet into memory, keeps only real sales lines, and
' writes a typed table to Clean. Nothing on Data is changed.
Private Sub CleanData()
    Dim ws As Worksheet, out As Worksheet
    Set ws = EnsureSheet(SRC_SHEET)
    Set out = EnsureSheet(CLEAN_SHEET)

    Dim v As Variant
    v = ws.UsedRange.Value2
    If IsEmpty(v) Then Err.Raise vbObjectError + 1, , "The Data sheet is empty."

    Dim firstRow As Long, lastRow As Long, lastCol As Long
    firstRow = 1
    lastRow = UBound(v, 1)
    lastCol = UBound(v, 2)

    ' find the header row: the first row that carries a recognisable date header
    Dim hr As Long
    hr = 0
    Dim r As Long, c As Long
    For r = 1 To Application.Min(lastRow, 20)
        For c = 1 To lastCol
            If HeaderKey(CStr(SafeText(v(r, c)))) = "date" Then
                hr = r
                Exit For
            End If
        Next c
        If hr > 0 Then Exit For
    Next r
    If hr = 0 Then Err.Raise vbObjectError + 2, , "No header row with a Date column was found on the Data sheet."

    ' map columns by header name, fall back to position
    Dim cDate As Long, cBranch As Long, cProduct As Long, cQty As Long, cPrice As Long, cCat As Long
    cDate = ColIndex(v, hr, lastCol, "date")
    cBranch = ColIndex(v, hr, lastCol, "branch")
    cProduct = ColIndex(v, hr, lastCol, "product")
    cQty = ColIndex(v, hr, lastCol, "qty")
    If cQty = 0 Then cQty = ColIndex(v, hr, lastCol, "quantity")
    cPrice = ColIndex(v, hr, lastCol, "price")
    cCat = ColIndex(v, hr, lastCol, "category")

    If cDate = 0 Then cDate = 1
    If cBranch = 0 Then cBranch = 2
    If cProduct = 0 Then cProduct = 3
    If cQty = 0 Then cQty = 4
    If cPrice = 0 Then cPrice = 5

    ' write the clean table
    out.Cells.Clear
    out.Range("A1:F1").Value2 = Array("Date", "Branch", "Product", "Category", "Qty", "Sales")
    HeaderStyle out.Range("A1:F1")

    Dim buf() As Variant
    ReDim buf(1 To lastRow - hr, 1 To 6)
    Dim n As Long, skipped As Long
    Dim dt As Date, br As String, pr As String, ct As String
    Dim q As Double, p As Double
    Dim okDate As Boolean

    For r = hr + 1 To lastRow
        If IsHeaderRepeat(v, r, lastCol) Then
            skipped = skipped + 1
        Else
            okDate = ParseDate(v(r, cDate), dt)
            q = ParseNumber(v(r, cQty))
            p = ParseNumber(v(r, cPrice))
            br = CleanText(SafeText(v(r, cBranch)))
            pr = CleanText(SafeText(v(r, cProduct)))
            If cCat > 0 Then ct = CleanText(SafeText(v(r, cCat)))

            If okDate And Len(br) > 0 And Len(pr) > 0 And q <> 0 Then
                n = n + 1
                buf(n, 1) = dt
                buf(n, 2) = br
                buf(n, 3) = pr
                buf(n, 4) = ct
                buf(n, 5) = q
                buf(n, 6) = q * p
            Else
                skipped = skipped + 1
            End If
        End If
    Next r

    If n = 0 Then Err.Raise vbObjectError + 3, , "No usable sales rows were found after cleaning."

    out.Range("A2").Resize(n, 6).Value2 = buf
    out.Range("A2").Resize(n, 1).NumberFormat = "yyyy-mm-dd"
    out.Range("E2:F" & n + 1).NumberFormat = "#,##0.00"
    out.Range("A1:F" & n + 1).AutoFilter
    out.Columns("A:F").AutoFit
    out.Activate
    out.Range("A1").Select
    Application.StatusBar = "Cleaned: " & n & " rows kept, " & skipped & " skipped"
End Sub

'------------------------------------------------------------------ 2. summary
' Builds four small tables on Summary: KPIs, by month, by branch, by product.
Private Sub BuildSummary()
    Dim ws As Worksheet
    Set ws = EnsureSheet(SUM_SHEET)
    ws.Cells.Clear

    Dim data As Variant
    data = ThisWorkbook.Worksheets(CLEAN_SHEET).Range("A2").Resize( _
           ThisWorkbook.Worksheets(CLEAN_SHEET).Cells(Rows.Count, 1).End(xlUp).Row - 1, 6).Value2

    Dim mon As Object, br As Object, pr As Object
    Set mon = CreateObject("Scripting.Dictionary")
    Set br = CreateObject("Scripting.Dictionary")
    Set pr = CreateObject("Scripting.Dictionary")

    Dim i As Long
    Dim total As Double, lines As Long, qty As Double
    Dim k As String

    For i = 1 To UBound(data, 1)
        k = Format$(data(i, 1), "yyyy-mm")
        mon(k) = Num(mon(k)) + Num(data(i, 6))
        k = CStr(data(i, 2))
        br(k) = Num(br(k)) + Num(data(i, 6))
        k = CStr(data(i, 3))
        pr(k) = Num(pr(k)) + Num(data(i, 6))
        total = total + Num(data(i, 6))
        qty = qty + Num(data(i, 5))
        lines = lines + 1
    Next i

    Dim row As Long
    row = 1

    ' --- KPI block
    ws.Cells(row, 1).Value2 = "KPI"
    ws.Cells(row, 2).Value2 = "Value"
    HeaderStyle ws.Range(ws.Cells(row, 1), ws.Cells(row, 2))
    row = row + 1
    WriteKpi ws, row, "Sales", total, "#,##0"
    WriteKpi ws, row, "Units", qty, "#,##0"
    WriteKpi ws, row, "Sales lines", lines, "#,##0"
    If lines > 0 Then WriteKpi ws, row, "Average line value", total / lines, "#,##0.00"

    ' --- by month
    row = row + 2
    Dim mStart As Long
    mStart = row
    ws.Cells(row, 1).Value2 = "Month"
    ws.Cells(row, 2).Value2 = "Sales"
    HeaderStyle ws.Range(ws.Cells(row, 1), ws.Cells(row, 2))
    row = row + 1
    Dim keys As Variant, j As Long
    keys = SortedKeys(mon)
    For j = LBound(keys) To UBound(keys)
        ws.Cells(row, 1).Value2 = keys(j)
        ws.Cells(row, 2).Value2 = mon(keys(j))
        row = row + 1
    Next j
    ws.Range(ws.Cells(mStart + 1, 2), ws.Cells(row - 1, 2)).NumberFormat = "#,##0"

    ' --- by branch (fixed alphabetical order, strongest first column of numbers)
    row = row + 2
    Dim bStart As Long
    bStart = row
    ws.Cells(row, 1).Value2 = "Branch"
    ws.Cells(row, 2).Value2 = "Sales"
    ws.Cells(row, 3).Value2 = "Share of sales"
    HeaderStyle ws.Range(ws.Cells(row, 1), ws.Cells(row, 3))
    row = row + 1
    keys = SortedKeys(br)
    For j = LBound(keys) To UBound(keys)
        ws.Cells(row, 1).Value2 = keys(j)
        ws.Cells(row, 2).Value2 = br(keys(j))
        ws.Cells(row, 3).Value2 = br(keys(j)) / total
        row = row + 1
    Next j
    ws.Range(ws.Cells(bStart + 1, 2), ws.Cells(row - 1, 2)).NumberFormat = "#,##0"
    ws.Range(ws.Cells(bStart + 1, 3), ws.Cells(row - 1, 3)).NumberFormat = "0.0%"

    ' --- by product (top 10 by sales)
    row = row + 2
    Dim pStart As Long
    pStart = row
    ws.Cells(row, 1).Value2 = "Product"
    ws.Cells(row, 2).Value2 = "Sales"
    HeaderStyle ws.Range(ws.Cells(row, 1), ws.Cells(row, 2))
    row = row + 1
    keys = TopKeys(pr, 10)
    For j = LBound(keys) To UBound(keys)
        ws.Cells(row, 1).Value2 = keys(j)
        ws.Cells(row, 2).Value2 = pr(keys(j))
        row = row + 1
    Next j
    ws.Range(ws.Cells(pStart + 1, 2), ws.Cells(row - 1, 2)).NumberFormat = "#,##0"

    ws.Columns("A:C").AutoFit
    ws.Columns("A").ColumnWidth = 26
End Sub

'------------------------------------------------------------------ 3. charts
' Draws the monthly trend and the branch and product charts on Dashboard.
Private Sub BuildCharts()
    Dim dash As Worksheet, sum As Worksheet
    Set dash = EnsureSheet(DASH_SHEET)
    Set sum = ThisWorkbook.Worksheets(SUM_SHEET)

    Dim shp As Shape
    For Each shp In dash.Shapes
        If shp.Type = msoChart Then shp.Delete
    Next shp

    If dash.Cells(1, 1).Value2 = "" Then
        dash.Cells(1, 1).Value2 = "AutoDashboard"
        dash.Cells(1, 1).Font.Size = 18
        dash.Cells(1, 1).Font.Bold = True
    End If

    ' locate the three tables on Summary by their header text
    Dim mRow As Long, bRow As Long, pRow As Long, r As Long
    For r = 1 To sum.Cells(Rows.Count, 1).End(xlUp).Row
        Select Case LCase$(CStr(sum.Cells(r, 1).Value2))
            Case "month": mRow = r
            Case "branch": bRow = r
            Case "product": pRow = r
        End Select
    Next r

    Dim lastM As Long, lastB As Long, lastP As Long
    lastM = sum.Cells(mRow, 1).End(xlDown).Row
    lastB = sum.Cells(bRow, 1).End(xlDown).Row
    lastP = sum.Cells(pRow, 1).End(xlDown).Row

    Dim ch As ChartObject

    ' monthly trend
    Set ch = dash.ChartObjects.Add(Left:=dash.Range("B3").Left, Top:=dash.Range("B3").Top, Width:=430, Height:=220)
    With ch.Chart
        .ChartType = xlColumnClustered
        .SetSourceData Source:=sum.Range(sum.Cells(mRow, 1), sum.Cells(lastM, 2))
        .HasTitle = True
        .ChartTitle.Text = "Sales by month"
        .HasLegend = False
        .Axes(xlValue).TickLabels.NumberFormat = "#,##0"
    End With

    ' branch chart
    Set ch = dash.ChartObjects.Add(Left:=dash.Range("H3").Left, Top:=dash.Range("H3").Top, Width:=430, Height:=220)
    With ch.Chart
        .ChartType = xlBarClustered
        .SetSourceData Source:=sum.Range(sum.Cells(bRow, 1), sum.Cells(lastB, 2))
        .HasTitle = True
        .ChartTitle.Text = "Sales by branch"
        .HasLegend = False
        .Axes(xlCategory).ReverseOrder = True
        .Axes(xlValue).TickLabels.NumberFormat = "#,##0"
    End With

    ' product chart
    Set ch = dash.ChartObjects.Add(Left:=dash.Range("B17").Left, Top:=dash.Range("B17").Top, Width:=430, Height:=220)
    With ch.Chart
        .ChartType = xlBarClustered
        .SetSourceData Source:=sum.Range(sum.Cells(pRow, 1), sum.Cells(lastP, 2))
        .HasTitle = True
        .ChartTitle.Text = "Top 10 products by sales"
        .HasLegend = False
        .Axes(xlCategory).ReverseOrder = True
        .Axes(xlValue).TickLabels.NumberFormat = "#,##0"
    End With
End Sub

'------------------------------------------------------------------ helpers
Private Function EnsureSheet(ByVal nm As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nm)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add
        ws.Name = nm
    End If
    Set EnsureSheet = ws
End Function

' Header names arrive with capitals, spaces and punctuation; reduce them to a key.
Private Function HeaderKey(ByVal s As String) As String
    s = LCase$(Trim$(s))
    s = Replace(s, " ", "")
    s = Replace(s, "_", "")
    s = Replace(s, ".", "")
    Select Case s
        Case "date", "day", "transactiondate", "salesdate": HeaderKey = "date"
        Case "branch", "store", "shop", "outlet": HeaderKey = "branch"
        Case "product", "item", "description", "itemname": HeaderKey = "product"
        Case "qty", "quantity", "units", "unitssold": HeaderKey = "qty"
        Case "price", "unitprice", "sellingprice": HeaderKey = "price"
        Case "category", "department", "dept", "group": HeaderKey = "category"
        Case Else: HeaderKey = s
    End Select
End Function

' Column number whose header maps to the key, or 0 when the sheet has none.
Private Function ColIndex(ByVal v As Variant, ByVal headerRow As Long, ByVal lastCol As Long, ByVal key As String) As Long
    Dim c As Long
    For c = 1 To lastCol
        If HeaderKey(CStr(SafeText(v(headerRow, c)))) = key Then
            ColIndex = c
            Exit Function
        End If
    Next c
    ColIndex = 0
End Function

' True when the row repeats the header (branch exports do this every few thousand rows).
Private Function IsHeaderRepeat(ByVal v As Variant, ByVal r As Long, ByVal lastCol As Long) As Boolean
    Dim c As Long, hits As Long
    For c = 1 To lastCol
        Select Case HeaderKey(CStr(SafeText(v(r, c))))
            Case "date", "branch", "product", "qty", "price", "category": hits = hits + 1
        End Select
    Next c
    IsHeaderRepeat = (hits >= 3)
End Function

' Dates arrive as real dates, as text in several formats, or as Excel serials.
Private Function ParseDate(ByVal x As Variant, ByRef out As Date) As Boolean
    On Error Resume Next
    ParseDate = False
    If IsDate(x) Then
        out = CDate(x)
        ParseDate = True
        Exit Function
    End If
    Dim s As String
    s = Trim$(CStr(SafeText(x)))
    If Len(s) = 0 Then Exit Function
    ' 05/03/2026 and 2026-03-05 and 5.3.2026
    Dim parts() As String, sep As String, i As Long
    For i = 1 To 3
        Select Case i
            Case 1: sep = "/"
            Case 2: sep = "-"
            Case 3: sep = "."
        End Select
        parts = Split(s, sep)
        If UBound(parts) = 2 Then
            If Len(parts(0)) = 4 Then
                out = DateSerial(CLng(parts(0)), CLng(parts(1)), CLng(parts(2)))
            Else
                out = DateSerial(CLng(parts(2)), CLng(parts(1)), CLng(parts(0)))
            End If
            If Year(out) >= 1990 And Year(out) <= 2100 Then
                ParseDate = True
                Exit Function
            End If
        End If
    Next i
    ' Excel serial number stored as text
    If IsNumeric(s) Then
        If CDbl(s) > 20000 And CDbl(s) < 80000 Then
            out = DateSerial(1899, 12, 30) + CDbl(s)
            ParseDate = True
        End If
    End If
    Err.Clear
End Function

' Numbers arrive with spaces, thousands separators or a currency suffix.
Private Function ParseNumber(ByVal x As Variant) As Double
    Dim s As String
    If IsNumeric(x) Then
        ParseNumber = CDbl(x)
        Exit Function
    End If
    s = Trim$(CStr(SafeText(x)))
    s = Replace(s, ",", "")
    s = Replace(s, " ", "")
    s = Replace(s, "EGP", "")
    s = Replace(s, "£", "")
    On Error Resume Next
    ParseNumber = CDbl(s)
    On Error GoTo 0
End Function

Private Function CleanText(ByVal s As String) As String
    s = Trim$(s)
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    CleanText = s
End Function

Private Function SafeText(ByVal x As Variant) As String
    If IsError(x) Then
        SafeText = ""
    ElseIf IsNull(x) Then
        SafeText = ""
    ElseIf IsEmpty(x) Then
        SafeText = ""
    Else
        SafeText = CStr(x)
    End If
End Function

Private Function Num(ByVal x As Variant) As Double
    If IsEmpty(x) Then Num = 0 Else Num = CDbl(x)
End Function

Private Sub HeaderStyle(ByVal rng As Range)
    With rng
        .Font.Bold = True
        .Interior.Color = RGB(20, 52, 43)
        .Font.Color = RGB(255, 255, 255)
    End With
End Sub

Private Sub WriteKpi(ByVal ws As Worksheet, ByRef row As Long, ByVal label As String, ByVal value As Double, ByVal fmt As String)
    ws.Cells(row, 1).Value2 = label
    ws.Cells(row, 2).Value2 = value
    ws.Cells(row, 2).NumberFormat = fmt
    row = row + 1
End Sub

' Dictionary keys sorted as text, so months read in calendar order.
Private Function SortedKeys(ByVal d As Object) As Variant
    Dim a() As String, i As Long, j As Long, tmp As String
    ReDim a(0 To d.Count - 1)
    For i = 0 To d.Count - 1
        a(i) = d.Keys()(i)
    Next i
    For i = LBound(a) To UBound(a) - 1
        For j = i + 1 To UBound(a)
            If a(j) < a(i) Then
                tmp = a(i): a(i) = a(j): a(j) = tmp
            End If
        Next j
    Next i
    SortedKeys = a
End Function

' The n keys with the largest values, largest first.
Private Function TopKeys(ByVal d As Object, ByVal n As Long) As Variant
    Dim a() As String, v() As Double, i As Long, j As Long, tS As String, tD As Double
    Dim cnt As Long
    cnt = d.Count
    If cnt = 0 Then
        TopKeys = Array()
        Exit Function
    End If
    ReDim a(0 To cnt - 1)
    ReDim v(0 To cnt - 1)
    For i = 0 To cnt - 1
        a(i) = d.Keys()(i)
        v(i) = CDbl(d(a(i)))
    Next i
    For i = LBound(a) To UBound(a) - 1
        For j = i + 1 To UBound(a)
            If v(j) > v(i) Then
                tS = a(i): a(i) = a(j): a(j) = tS
                tD = v(i): v(i) = v(j): v(j) = tD
            End If
        Next j
    Next i
    If cnt > n Then
        ReDim Preserve a(0 To n - 1)
    End If
    TopKeys = a
End Function
