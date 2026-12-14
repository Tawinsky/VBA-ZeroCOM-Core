Attribute VB_Name = "Bench_02_GridVsMemoryETL"
Option Explicit

''' =====================================================================
''' Bench_02_GridVsMemoryETL
''' Compares classic Excel cell-by-cell iteration (Range.Cells + Range.Find)
''' against 2D Variant() RAM arrays backed by Scripting.Dictionary and
''' dictHandler.TryGet across a 100,000-row Orders x Catalog enrichment.
'''
''' Note on Source Encoding:
'''   100% 7-bit ASCII source so VBE imports cleanly on any Windows ANSI
'''   codepage without UTF-8 mojibake.
'''
''' Required Core Import:
'''   - src/dictHandler.cls (v1.1.0+)
'''
''' Entry Point (Alt+F8):
'''   - Run_Bench02_GridVsMemoryETL
''' =====================================================================

Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpPerformanceCount As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long

Private Const REPORT_SHEET_NAME As String = "Bench_02_GridVsRAM"
Private Const CATALOG_SIZE As Long = 2000
Private Const FULL_ORDER_ROWS As Long = 100000
Private Const LEGACY_SAMPLE_ROWS As Long = 2500
Private Const PRNG_SEED As Long = 90210

Public Sub Run_Bench02_GridVsMemoryETL()
Dim prevScreen As Boolean
Dim prevCalc As XlCalculation
Dim prevAlerts As Boolean
Dim prevStatus As Variant
Dim errNum As Long
Dim errDesc As String

prevScreen = Application.ScreenUpdating
prevCalc = Application.Calculation
prevAlerts = Application.DisplayAlerts
prevStatus = Application.StatusBar

On Error GoTo EH

Dim hostWb As Workbook
Set hostWb = ResolveHostWorkbook()

Application.ScreenUpdating = False
Application.Calculation = xlCalculationManual
Application.DisplayAlerts = False

Dim ws As Worksheet
Set ws = PrepareReportSheet(hostWb, REPORT_SHEET_NAME)

Dim qpcFreq As Currency
QueryPerformanceFrequency qpcFreq

' 1. Synthesize deterministic Catalog (2,000 SKUs) and Orders (100,000 rows)
Application.StatusBar = "[Bench 02] Synthesizing 2,000-SKU catalog & 100,000 order lines..."
Dim arrCatalog() As Variant
Dim arrOrders() As Variant
BuildSyntheticDatasets arrCatalog, arrOrders

Dim msGridSample As Double
Dim msGridProjected As Double
Dim chkGridSample As Double

Dim msRamCom As Double
Dim chkRamComFull As Double
Dim chkRamComSample As Double
Dim comStatus As String

Dim msRamZeroCom As Double
Dim chkRamZeroFull As Double
Dim chkRamZeroSample As Double

' -----------------------------------------------------------------
' METHOD A: Legacy Cell-by-Cell Grid Loop (Capped at 2,500 rows)
' Uses temporary staging columns on ws, then wipes clean.
' -----------------------------------------------------------------
Application.StatusBar = "[Bench 02] Running Legacy Range.Cells + .Find sample (" & LEGACY_SAMPLE_ROWS & " rows)..."
ws.Range("A1").Resize(CATALOG_SIZE, 3).Value2 = arrCatalog

Dim sampleOrders() As Variant
Dim R As Long
Dim c As Long
ReDim sampleOrders(1 To LEGACY_SAMPLE_ROWS, 1 To 3)
For R = 1 To LEGACY_SAMPLE_ROWS
    For c = 1 To 3
        sampleOrders(R, c) = arrOrders(R, c)
    Next c
Next R
ws.Range("F1").Resize(LEGACY_SAMPLE_ROWS, 3).Value2 = sampleOrders
Erase sampleOrders

Dim t0 As Currency
Dim t1 As Currency
Dim catLookupCol As Range
Dim hitCell As Range
Dim sku As String
Dim unitPrice As Double
Dim qty As Double
Dim lineTotal As Double

Set catLookupCol = ws.Range(ws.Cells(1, 1), ws.Cells(CATALOG_SIZE, 1))
chkGridSample = 0#

QueryPerformanceCounter t0
For R = 1 To LEGACY_SAMPLE_ROWS
    sku = CStr(ws.Cells(R, 7).Value2)
    qty = CDbl(ws.Cells(R, 8).Value2)
    Set hitCell = catLookupCol.Find(What:=sku, LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=True)
    If Not hitCell Is Nothing Then
        unitPrice = CDbl(ws.Cells(hitCell.Row, 3).Value2)
        lineTotal = qty * unitPrice
        ws.Cells(R, 9).Value2 = lineTotal
        chkGridSample = chkGridSample + lineTotal
    Else
        ws.Cells(R, 9).Value2 = 0#
    End If
Next R
QueryPerformanceCounter t1

msGridSample = ElapsedMs(t0, t1, qpcFreq)
msGridProjected = msGridSample * (CDbl(FULL_ORDER_ROWS) / CDbl(LEGACY_SAMPLE_ROWS))
ws.Cells.Clear

' -----------------------------------------------------------------
' METHOD B: 2D Variant() in RAM + Scripting.Dictionary (100,000 rows)
' -----------------------------------------------------------------
Application.StatusBar = "[Bench 02] Running 2D RAM Array + Scripting.Dictionary (100,000 rows)..."
RunRamScriptingJoin arrCatalog, arrOrders, qpcFreq, msRamCom, chkRamComSample, chkRamComFull, comStatus

' -----------------------------------------------------------------
' METHOD C: 2D Variant() in RAM + dictHandler.TryGet (100,000 rows)
' -----------------------------------------------------------------
Application.StatusBar = "[Bench 02] Running 2D RAM Array + dictHandler.TryGet (100,000 rows)..."
RunRamZeroComJoin arrCatalog, arrOrders, qpcFreq, msRamZeroCom, chkRamZeroSample, chkRamZeroFull

' -----------------------------------------------------------------
' RENDER REPORT ON DEDICATED WORKSHEET
' -----------------------------------------------------------------
RenderBench02Report ws, msGridSample, msGridProjected, chkGridSample, _
                    msRamCom, chkRamComSample, chkRamComFull, comStatus, _
                    msRamZeroCom, chkRamZeroSample, chkRamZeroFull

ws.Activate
ws.Range("A1").Select


Cleanup:
On Error GoTo 0
Erase arrCatalog
Erase arrOrders
If VarType(prevStatus) = vbBoolean Then
Application.StatusBar = False
Else
Application.StatusBar = prevStatus
End If
Application.DisplayAlerts = prevAlerts
Application.Calculation = prevCalc
Application.ScreenUpdating = prevScreen
If errNum <> 0 Then
Err.Raise errNum, "Bench_02_GridVsMemoryETL.Run_Bench02_GridVsMemoryETL", errDesc
End If
Exit Sub

EH:
errNum = Err.Number
errDesc = Err.Description
Resume Cleanup
End Sub

Private Sub BuildSyntheticDatasets(ByRef outCatalog() As Variant, ByRef outOrders() As Variant)
ReDim outCatalog(1 To CATALOG_SIZE, 1 To 3)
ReDim outOrders(1 To FULL_ORDER_ROWS, 1 To 3)

Dim state As Long
Dim i As Long
Dim catIdx As Long
state = PRNG_SEED

For i = 1 To CATALOG_SIZE
    state = NextLcg(state)
    outCatalog(i, 1) = "CAT-" & Right$("00000" & CStr(i), 5)
    outCatalog(i, 2) = "Industrial Component #" & CStr(i)
    outCatalog(i, 3) = Round(5# + ((state Mod 9500&) / 100#), 2)
Next i

For i = 1 To FULL_ORDER_ROWS
    state = NextLcg(state)
    outOrders(i, 1) = "ORD-" & CStr(1000000 + i)
    ' 90% valid catalog hits, 10% unmatched SKUs
    If (state Mod 10&) = 0& Then
        outOrders(i, 2) = "CAT-99999"
    Else
        catIdx = (state Mod CATALOG_SIZE) + 1&
        outOrders(i, 2) = outCatalog(catIdx, 1)
    End If
    outOrders(i, 3) = CDbl((state Mod 12&) + 1&)
Next i


End Sub

Private Sub RunRamScriptingJoin( _
ByRef arrCatalog() As Variant, _
ByRef arrOrders() As Variant, _
ByVal qpcFreq As Currency, _
ByRef outMs As Double, _
ByRef outSampleChk As Double, _
ByRef outFullChk As Double, _
ByRef outStatus As String)

Dim sd As Object
On Error Resume Next
Set sd = CreateObject("Scripting.Dictionary")
If Err.Number <> 0 Or sd Is Nothing Then
    outStatus = "COM_BLOCKED (Err " & Err.Number & ")"
    Err.Clear
    On Error GoTo 0
    Exit Sub
End If
On Error GoTo 0
sd.CompareMode = 0

Dim t0 As Currency
Dim t1 As Currency
Dim R As Long
Dim sku As String
Dim price As Double
Dim lineTotal As Double
Dim outMatrix() As Double

QueryPerformanceCounter t0
ReDim outMatrix(1 To FULL_ORDER_ROWS, 1 To 1)

For R = 1 To CATALOG_SIZE
    sd.Item(CStr(arrCatalog(R, 1))) = CDbl(arrCatalog(R, 3))
Next R

outSampleChk = 0#
outFullChk = 0#

For R = 1 To FULL_ORDER_ROWS
    sku = CStr(arrOrders(R, 2))
    If sd.Exists(sku) Then
        price = CDbl(sd.Item(sku))
        lineTotal = CDbl(arrOrders(R, 3)) * price
        outMatrix(R, 1) = lineTotal
        outFullChk = outFullChk + lineTotal
        If R <= LEGACY_SAMPLE_ROWS Then outSampleChk = outSampleChk + lineTotal
    End If
Next R
Set sd = Nothing
QueryPerformanceCounter t1

outMs = ElapsedMs(t0, t1, qpcFreq)
outStatus = "OK (100,000 rows processed in RAM)"
Erase outMatrix


End Sub

Private Sub RunRamZeroComJoin( _
ByRef arrCatalog() As Variant, _
ByRef arrOrders() As Variant, _
ByVal qpcFreq As Currency, _
ByRef outMs As Double, _
ByRef outSampleChk As Double, _
ByRef outFullChk As Double)

Dim t0 As Currency
Dim t1 As Currency
Dim dh As dictHandler
Dim R As Long
Dim vPrice As Variant
Dim lineTotal As Double
Dim outMatrix() As Double

QueryPerformanceCounter t0
Set dh = New dictHandler
ReDim outMatrix(1 To FULL_ORDER_ROWS, 1 To 1)

For R = 1 To CATALOG_SIZE
    dh.SetValue CStr(arrCatalog(R, 1)), CDbl(arrCatalog(R, 3))
Next R

outSampleChk = 0#
outFullChk = 0#

For R = 1 To FULL_ORDER_ROWS
    If dh.TryGet(CStr(arrOrders(R, 2)), vPrice) Then
        lineTotal = CDbl(arrOrders(R, 3)) * CDbl(vPrice)
        outMatrix(R, 1) = lineTotal
        outFullChk = outFullChk + lineTotal
        If R <= LEGACY_SAMPLE_ROWS Then outSampleChk = outSampleChk + lineTotal
    End If
Next R
Set dh = Nothing
QueryPerformanceCounter t1

outMs = ElapsedMs(t0, t1, qpcFreq)
Erase outMatrix


End Sub

Private Sub RenderBench02Report( _
ByVal ws As Worksheet, _
ByVal msGridSample As Double, _
ByVal msGridProj As Double, _
ByVal chkGridSample As Double, _
ByVal msRamCom As Double, _
ByVal chkComSample As Double, _
ByVal chkComFull As Double, _
ByVal comStatus As String, _
ByVal msRamZero As Double, _
ByVal chkZeroSample As Double, _
ByVal chkZeroFull As Double)

Dim outArr(1 To 10, 1 To 7) As Variant
Dim c As Long

outArr(1, 1) = "VBA-ZeroCOM-Core - Benchmark 02: Grid Cell-Loop vs. In-Memory RAM ETL"
outArr(2, 1) = "Workload:"
outArr(2, 2) = Format$(FULL_ORDER_ROWS, "#,##0") & " Order lines joined against " & _
               Format$(CATALOG_SIZE, "#,##0") & " Master SKUs | " & GetRuntimeDescriptor()

outArr(4, 1) = "Architecture / Pattern"
outArr(4, 2) = "Rows Executed"
outArr(4, 3) = "Measured Time (ms)"
outArr(4, 4) = "100k Equivalent (ms)"
outArr(4, 5) = "Throughput (rows/sec)"
outArr(4, 6) = "Speedup vs Worksheet Grid"
outArr(4, 7) = "Checksum Parity"

' Row 5: Legacy Grid
outArr(5, 1) = "A. Legacy Range.Cells + Range.Find (Worksheet COM)"
outArr(5, 2) = LEGACY_SAMPLE_ROWS
outArr(5, 3) = Round(msGridSample, 2)
outArr(5, 4) = Round(msGridProj, 2)
outArr(5, 5) = IIf(msGridSample > 0#, Round((CDbl(LEGACY_SAMPLE_ROWS) / msGridSample) * 1000#, 0), 0)
outArr(5, 6) = "1.0x (Baseline)"
outArr(5, 7) = "Sample=" & Format$(chkGridSample, "#,##0.00")

' Row 6: RAM + Scripting.Dictionary
outArr(6, 1) = "B. 2D Variant() RAM + Scripting.Dictionary (C++ COM)"
outArr(6, 2) = IIf(msRamCom > 0#, FULL_ORDER_ROWS, 0)
outArr(6, 3) = IIf(msRamCom > 0#, Round(msRamCom, 2), comStatus)
outArr(6, 4) = IIf(msRamCom > 0#, Round(msRamCom, 2), "N/A")
outArr(6, 5) = IIf(msRamCom > 0#, Round((CDbl(FULL_ORDER_ROWS) / msRamCom) * 1000#, 0), "N/A")
outArr(6, 6) = IIf(msRamCom > 0#, Format$(msGridProj / msRamCom, "#,##0.0") & "x faster", "N/A")
If msRamCom > 0# Then
    outArr(6, 7) = IIf(Abs(chkComSample - chkGridSample) < 0.01, "PASS (Full=" & Format$(chkComFull, "#,##0.00") & ")", "MISMATCH")
Else
    outArr(6, 7) = comStatus
End If

' Row 7: RAM + dictHandler.TryGet
outArr(7, 1) = "C. 2D Variant() RAM + dictHandler.TryGet (Zero-COM)"
outArr(7, 2) = FULL_ORDER_ROWS
outArr(7, 3) = Round(msRamZero, 2)
outArr(7, 4) = Round(msRamZero, 2)
outArr(7, 5) = IIf(msRamZero > 0#, Round((CDbl(FULL_ORDER_ROWS) / msRamZero) * 1000#, 0), 0)
outArr(7, 6) = IIf(msRamZero > 0#, Format$(msGridProj / msRamZero, "#,##0.0") & "x faster", "N/A")
If Abs(chkZeroSample - chkGridSample) < 0.01 And (msRamCom = 0# Or Abs(chkZeroFull - chkComFull) < 0.01) Then
    outArr(7, 7) = "PASS (Full=" & Format$(chkZeroFull, "#,##0.00") & ")"
Else
    outArr(7, 7) = "MISMATCH"
End If

outArr(9, 1) = "Architectural Takeaway:"
outArr(10, 1) = "Eliminating per-cell COM marshalling (Range.Cells + Range.Find) with 2D RAM arrays + single-lookup dictHandler.TryGet " & _
                "cuts 100,000-row joins from " & Format$(msGridProj / 1000#, "0.0") & " sec (projected) down to " & _
                Format$(msRamZero, "0.0") & " ms with zero external COM dependencies."

ws.Range("A1").Resize(10, 7).Value2 = outArr

ws.Cells.Font.Name = "Segoe UI"
ws.Cells.Font.Size = 10
ws.Range("A1").Font.Size = 14
ws.Range("A1").Font.Bold = True
ws.Range("A2").Font.Bold = True
ws.Range("A9").Font.Bold = True
FormatHeaderRow ws.Range("A4:G4")
ws.Range("A7:G7").Font.Bold = True
ws.Range("A7:G7").Interior.Color = RGB(230, 244, 234)

ws.Range("B5:B7").NumberFormat = "#,##0"
ws.Range("C5:D7").NumberFormat = "#,##0.00"
ws.Range("E5:E7").NumberFormat = "#,##0"

' AutoFit strictly on tabular range A4:G7 so title/takeaway rows do not stretch Column A
ws.Range("A4:G7").Columns.AutoFit
For c = 1 To 7
    ws.Columns(c).ColumnWidth = ws.Columns(c).ColumnWidth + 3
Next c

With ws.Range("A10:G10")
    .Merge
    .WrapText = True
    .VerticalAlignment = xlTop
    .Interior.Color = RGB(248, 249, 250)
End With
ws.Rows(10).RowHeight = 32


End Sub

' =====================================================================
' STANDALONE HARNESS HELPERS
' =====================================================================

Private Function NextLcg(ByVal state As Long) As Long
Const A As Long = 16807
Const M As Long = 2147483647
Const Q As Long = 127773
Const R As Long = 2836
Dim hi As Long
Dim lo As Long
Dim test As Long

hi = state \ Q
lo = state Mod Q
test = A * lo - R * hi
If test > 0 Then
    NextLcg = test
Else
    NextLcg = test + M
End If


End Function

Private Function ElapsedMs(ByVal cStart As Currency, ByVal cEnd As Currency, ByVal cFreq As Currency) As Double
If cFreq > 0@ Then
ElapsedMs = ((cEnd - cStart) / cFreq) * 1000#
End If
End Function

Private Function ResolveHostWorkbook() As Workbook
If Application.Workbooks.Count = 0 Then
Set ResolveHostWorkbook = Application.Workbooks.Add(xlWBATWorksheet)
ElseIf ActiveWorkbook Is Nothing Then
Set ResolveHostWorkbook = Application.Workbooks.Add(xlWBATWorksheet)
ElseIf ActiveWorkbook.IsAddin Then
Set ResolveHostWorkbook = Application.Workbooks.Add(xlWBATWorksheet)
Else
Set ResolveHostWorkbook = ActiveWorkbook
End If
End Function

Private Function PrepareReportSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
Dim ws As Worksheet
On Error Resume Next
Set ws = wb.Worksheets(sheetName)
On Error GoTo 0

If ws Is Nothing Then
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = sheetName
Else
    ws.Cells.Clear
End If
Set PrepareReportSheet = ws


End Function

Private Sub FormatHeaderRow(ByVal targetRange As Range)
With targetRange
.Font.Bold = True
.Font.Color = RGB(255, 255, 255)
.Interior.Color = RGB(31, 78, 120)
End With
End Sub

Private Function GetRuntimeDescriptor() As String
#If Win64 Then
GetRuntimeDescriptor = "Excel " & Application.Version & " (64-bit VBA7)"
#Else
GetRuntimeDescriptor = "Excel " & Application.Version & " (32-bit VBA7)"
#End If
End Function

