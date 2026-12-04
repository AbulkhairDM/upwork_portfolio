Attribute VB_Name = "ReportBuilder"
Option Explicit
' ---------------------------------------------------------------------------
' One-click report builder (DEMO on simulated process data).
' Expects a sheet "Data" with columns: Timestamp | Tag | Value | Unit | Quality
' Creates: "Summary" sheet (per-tag min/max/mean/count) and one sheet per tag
' with a trend chart. Bad-quality and blank values are skipped.
' ---------------------------------------------------------------------------

Public Sub BuildReport()
    Dim wsData As Worksheet
    On Error Resume Next
    Set wsData = ThisWorkbook.Worksheets("Data")
    On Error GoTo 0
    If wsData Is Nothing Then
        MsgBox "Sheet 'Data' not found. Run ImportCsv first.", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Dim t As Double: t = Timer

    DeleteReportSheets

    Dim lastRow As Long
    lastRow = wsData.Cells(wsData.Rows.Count, 1).End(xlUp).Row
    Dim arr As Variant
    arr = wsData.Range("A2:E" & lastRow).Value

    ' Collect row indexes per tag
    Dim tags As Object: Set tags = CreateObject("Scripting.Dictionary")
    Dim i As Long
    For i = 1 To UBound(arr, 1)
        If LCase$(CStr(arr(i, 5))) = "good" And IsNumeric(arr(i, 3)) And Not IsEmpty(arr(i, 3)) Then
            If Not tags.Exists(CStr(arr(i, 2))) Then tags.Add CStr(arr(i, 2)), New Collection
            tags(CStr(arr(i, 2))).Add i
        End If
    Next i

    Dim wsSum As Worksheet
    Set wsSum = ThisWorkbook.Worksheets.Add(After:=wsData)
    wsSum.Name = "Summary"
    wsSum.Range("A1:F1").Value = Array("Tag", "Unit", "Min", "Max", "Mean", "Count")

    Dim k As Variant, r As Long: r = 2
    For Each k In tags.Keys
        WriteTagSheet CStr(k), tags(k), arr, wsSum, r
        r = r + 1
    Next k

    With wsSum.Range("A1:F1")
        .Font.Bold = True
        .Interior.Color = RGB(31, 78, 121)
        .Font.Color = vbWhite
    End With
    wsSum.Range("C2:E" & r - 1).NumberFormat = "0.00"
    wsSum.Columns("A:F").AutoFit
    wsSum.Activate

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "Report built for " & tags.Count & " tags in " & Format(Timer - t, "0.0") & " s.", vbInformation
End Sub

Private Sub WriteTagSheet(tagName As String, rows As Collection, arr As Variant, wsSum As Worksheet, sumRow As Long)
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = Left$(Replace(tagName, ".", "_"), 31)
    ws.Range("A1:B1").Value = Array("Timestamp", "Value")

    Dim out() As Variant
    ReDim out(1 To rows.Count, 1 To 2)
    Dim j As Long
    For j = 1 To rows.Count
        out(j, 1) = arr(rows(j), 1)
        out(j, 2) = arr(rows(j), 3)
    Next j
    ws.Range("A2").Resize(rows.Count, 2).Value = out
    ws.Columns("A").NumberFormat = "yyyy-mm-dd hh:mm"
    ws.Columns("A:B").AutoFit
    ws.Range("A1:B1").Font.Bold = True

    Dim n As Long: n = rows.Count + 1
    Dim rng As String: rng = "B2:B" & n
    wsSum.Cells(sumRow, 1).Value = tagName
    wsSum.Cells(sumRow, 2).Value = arr(rows(1), 4)
    wsSum.Cells(sumRow, 3).Value = Application.WorksheetFunction.Min(ws.Range(rng))
    wsSum.Cells(sumRow, 4).Value = Application.WorksheetFunction.Max(ws.Range(rng))
    wsSum.Cells(sumRow, 5).Value = Application.WorksheetFunction.Average(ws.Range(rng))
    wsSum.Cells(sumRow, 6).Value = rows.Count

    Dim co As ChartObject
    Set co = ws.ChartObjects.Add(Left:=ws.Range("D2").Left, Top:=ws.Range("D2").Top, Width:=520, Height:=280)
    With co.Chart
        .ChartType = xlLine
        .SetSourceData ws.Range("A1:B" & n)
        .HasTitle = True
        .ChartTitle.Text = tagName
        .HasLegend = False
    End With
End Sub

Private Sub DeleteReportSheets()
    Dim ws As Worksheet
    Application.DisplayAlerts = False
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> "Data" Then
            If ws.Name = "Summary" Or ws.Name Like "*_*" Then ws.Delete
        End If
    Next ws
    Application.DisplayAlerts = True
End Sub

' Optional helper: pick a CSV and load it into the "Data" sheet.
Public Sub ImportCsv()
    Dim f As Variant
    f = Application.GetOpenFilename("CSV files (*.csv), *.csv")
    If VarType(f) = vbBoolean Then Exit Sub

    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Data")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
        ws.Name = "Data"
    Else
        ws.Cells.Clear
    End If

    With ws.QueryTables.Add(Connection:="TEXT;" & f, Destination:=ws.Range("A1"))
        .TextFileParseType = xlDelimited
        .TextFileCommaDelimiter = True
        .TextFileColumnDataTypes = Array(xlGeneralFormat, xlTextFormat, xlGeneralFormat, xlTextFormat, xlTextFormat)
        .Refresh BackgroundQuery:=False
        .Delete
    End With
    ws.Columns("A:E").AutoFit
End Sub
