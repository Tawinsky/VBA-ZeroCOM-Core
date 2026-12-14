Attribute VB_Name = "Bench_01_HashEngine"
Option Explicit

''' =====================================================================
''' Bench_01_HashEngine
''' Reproducible microsecond benchmark comparing:
'''   1. dictHandler v1.1.1 (Zero-COM deterministic hash map)
'''   2. Scripting.Dictionary (Late-bound scrrun.dll COM baseline)
'''   3. VBA.Collection (Native VBE7 red-black tree baseline)
'''
''' Note on Source Encoding:
'''   100% 7-bit ASCII source so VBE imports cleanly on any Windows ANSI
'''   codepage without UTF-8 mojibake. Runtime symbols (such as micro 'u')
'''   are generated via ChrW$().
'''
''' Required Core Import:
'''   - src/dictHandler.cls (v1.1.1)
'''
''' Entry Point (Alt+F8):
'''   - Run_Bench01_HashEngine
''' =====================================================================

Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpPerformanceCount As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long

Private Const REPORT_SHEET_NAME As String = "Bench_01_HashEngine"
Private Const ITEM_COUNT As Long = 50000
Private Const CHURN_RATIO As Double = 0.4
Private Const PRNG_SEED As Long = 133742

Public Sub Run_Bench01_HashEngine()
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

Dim qpcFreq As Currency
QueryPerformanceFrequency qpcFreq

' 1. Pre-generate deterministic keys and lookup probes outside timed regions
Application.StatusBar = "[Bench 01] Pre-generating " & Format$(ITEM_COUNT, "#,##0") & " deterministic keys..."
Dim keysInsert() As String
Dim keysProbe() As String
Dim valsInit() As Long
Dim valsUpsert() As Long
Dim churnCount As Long

churnCount = CLng(CDbl(ITEM_COUNT) * CHURN_RATIO)
BuildDeterministicWorkload keysInsert, keysProbe, valsInit, valsUpsert

' Timings matrix: (1..5 phases, 1..3 engines)
' Phases: 1=Insert, 2=Mixed Lookup (50% hit/50% miss), 3=Upsert, 4=Churn (Remove+ReAdd), 5=Teardown
Dim ms(1 To 5, 1 To 3) As Double
Dim checksums(1 To 3) As Double
Dim statusNotes(1 To 3) As String

' 2. Benchmark Engine 1: dictHandler (Zero-COM)
Application.StatusBar = "[Bench 01] Profiling dictHandler (Zero-COM)..."
BenchDictHandler keysInsert, keysProbe, valsInit, valsUpsert, churnCount, qpcFreq, ms, checksums(1), statusNotes(1)

' 3. Benchmark Engine 2: Scripting.Dictionary (Late-Bound COM)
Application.StatusBar = "[Bench 01] Profiling Scripting.Dictionary (scrrun.dll)..."
BenchScriptingDict keysInsert, keysProbe, valsInit, valsUpsert, churnCount, qpcFreq, ms, checksums(2), statusNotes(2)

' 4. Benchmark Engine 3: VBA.Collection (Native VBE7)
Application.StatusBar = "[Bench 01] Profiling VBA.Collection (VBE7)..."
BenchVbaCollection keysInsert, keysProbe, valsInit, valsUpsert, churnCount, qpcFreq, ms, checksums(3), statusNotes(3)

' 5. Render dedicated worksheet report
Application.StatusBar = "[Bench 01] Rendering report worksheet..."
Dim ws As Worksheet
Set ws = PrepareReportSheet(hostWb, REPORT_SHEET_NAME)
RenderBench01Report ws, ms, checksums, statusNotes, churnCount

ws.Activate
ws.Range("A1").Select


Cleanup:
On Error GoTo 0
Erase keysInsert
Erase keysProbe
Erase valsInit
Erase valsUpsert
If VarType(prevStatus) = vbBoolean Then
Application.StatusBar = False
Else
Application.StatusBar = prevStatus
End If
Application.DisplayAlerts = prevAlerts
Application.Calculation = prevCalc
Application.ScreenUpdating = prevScreen
If errNum <> 0 Then
Err.Raise errNum, "Bench_01_HashEngine.Run_Bench01_HashEngine", errDesc
End If
Exit Sub

EH:
errNum = Err.Number
errDesc = Err.Description
Resume Cleanup
End Sub

' =====================================================================
' WORKLOAD GENERATOR (PARK-MILLER LCG - BIT-IDENTICAL ON x86 & x64)
' =====================================================================

Private Sub BuildDeterministicWorkload( _
ByRef keysInsert() As String, _
ByRef keysProbe() As String, _
ByRef valsInit() As Long, _
ByRef valsUpsert() As Long)

ReDim keysInsert(1 To ITEM_COUNT)
ReDim keysProbe(1 To ITEM_COUNT)
ReDim valsInit(1 To ITEM_COUNT)
ReDim valsUpsert(1 To ITEM_COUNT)

Dim state As Long
Dim i As Long
state = PRNG_SEED

For i = 1 To ITEM_COUNT
    state = NextLcg(state)
    keysInsert(i) = "SKU-" & Right$("000000" & Hex$(state), 6) & "-" & CStr(i)
    valsInit(i) = (state And &H7FFF&) + 1&
    valsUpsert(i) = valsInit(i) + 100&

    ' Even indices probe existing keys (hit); odd indices probe non-existent keys (miss)
    If (i And 1&) = 0& Then
        keysProbe(i) = keysInsert(i)
    Else
        keysProbe(i) = "MISS-" & Right$("000000" & Hex$(state), 6) & "-" & CStr(i)
    End If
Next i


End Sub

' =====================================================================
' ENGINE 1: dictHandler (Zero-COM)
' =====================================================================

Private Sub BenchDictHandler( _
ByRef keysInsert() As String, _
ByRef keysProbe() As String, _
ByRef valsInit() As Long, _
ByRef valsUpsert() As Long, _
ByVal churnCount As Long, _
ByVal qpcFreq As Currency, _
ByRef ms() As Double, _
ByRef outChecksum As Double, _
ByRef outNote As String)

Dim dh As dictHandler
Dim t0 As Currency
Dim t1 As Currency
Dim i As Long
Dim vOut As Variant
Dim acc As Double

Set dh = New dictHandler

' Phase 1: Sequential Add
QueryPerformanceCounter t0
For i = 1 To ITEM_COUNT
    dh.Add keysInsert(i), valsInit(i)
Next i
QueryPerformanceCounter t1
ms(1, 1) = ElapsedMs(t0, t1, qpcFreq)

' Phase 2: Mixed Lookup (TryGet: single hash probe, zero exception overhead)
acc = 0#
QueryPerformanceCounter t0
For i = 1 To ITEM_COUNT
    If dh.TryGet(keysProbe(i), vOut) Then
        acc = acc + CDbl(vOut)
    End If
Next i
QueryPerformanceCounter t1
ms(2, 1) = ElapsedMs(t0, t1, qpcFreq)

' Phase 3: In-place Upsert (SetValue)
QueryPerformanceCounter t0
For i = 1 To ITEM_COUNT
    dh.SetValue keysInsert(i), valsUpsert(i)
Next i
QueryPerformanceCounter t1
ms(3, 1) = ElapsedMs(t0, t1, qpcFreq)

' Phase 4: Tombstone Churn (Remove 40% + Re-Add 40%, triggering automatic RehashClean)
QueryPerformanceCounter t0
For i = 1 To churnCount
    dh.Remove keysInsert(i)
Next i
For i = 1 To churnCount
    dh.Add keysInsert(i), valsUpsert(i)
Next i
QueryPerformanceCounter t1
ms(4, 1) = ElapsedMs(t0, t1, qpcFreq)

' Final verification checksum across all live keys
For i = 1 To ITEM_COUNT
    acc = acc + CDbl(dh.Item(keysInsert(i)))
Next i
outChecksum = acc
outNote = "OK | Count=" & Format$(dh.Count, "#,##0") & " \vert{} Capacity=" & Format$(dh.Capacity, "#,##0")

' Phase 5: Memory Teardown
QueryPerformanceCounter t0
Set dh = Nothing
QueryPerformanceCounter t1
ms(5, 1) = ElapsedMs(t0, t1, qpcFreq)


End Sub

' =====================================================================
' ENGINE 2: Scripting.Dictionary (Late-Bound COM Baseline)
' =====================================================================

Private Sub BenchScriptingDict( _
ByRef keysInsert() As String, _
ByRef keysProbe() As String, _
ByRef valsInit() As Long, _
ByRef valsUpsert() As Long, _
ByVal churnCount As Long, _
ByVal qpcFreq As Currency, _
ByRef ms() As Double, _
ByRef outChecksum As Double, _
ByRef outNote As String)

Dim sd As Object
On Error Resume Next
Set sd = CreateObject("Scripting.Dictionary")
If Err.Number <> 0 Or sd Is Nothing Then
    outNote = "COM_BLOCKED (Err " & Err.Number & ": scrrun.dll restricted)"
    Err.Clear
    On Error GoTo 0
    Exit Sub
End If
On Error GoTo 0

sd.CompareMode = 0 ' vbBinaryCompare

Dim t0 As Currency
Dim t1 As Currency
Dim i As Long
Dim acc As Double

' Phase 1: Sequential Add
QueryPerformanceCounter t0
For i = 1 To ITEM_COUNT
    sd.Add keysInsert(i), valsInit(i)
Next i
QueryPerformanceCounter t1
ms(1, 2) = ElapsedMs(t0, t1, qpcFreq)

' Phase 2: Mixed Lookup (Requires Exists() before Item() to prevent silent key auto-creation)
acc = 0#
QueryPerformanceCounter t0
For i = 1 To ITEM_COUNT
    If sd.Exists(keysProbe(i)) Then
        acc = acc + CDbl(sd.Item(keysProbe(i)))
    End If
Next i
QueryPerformanceCounter t1
ms(2, 2) = ElapsedMs(t0, t1, qpcFreq)

' Phase 3: Upsert via Item() Let
QueryPerformanceCounter t0
For i = 1 To ITEM_COUNT
    sd.Item(keysInsert(i)) = valsUpsert(i)
Next i
QueryPerformanceCounter t1
ms(3, 2) = ElapsedMs(t0, t1, qpcFreq)

' Phase 4: Churn (Remove 40% + Re-Add 40%)
QueryPerformanceCounter t0
For i = 1 To churnCount
    sd.Remove keysInsert(i)
Next i
For i = 1 To churnCount
    sd.Add keysInsert(i), valsUpsert(i)
Next i
QueryPerformanceCounter t1
ms(4, 2) = ElapsedMs(t0, t1, qpcFreq)

For i = 1 To ITEM_COUNT
    acc = acc + CDbl(sd.Item(keysInsert(i)))
Next i
outChecksum = acc
outNote = "OK | Late-Bound IDispatch | Count=" & Format$(sd.Count, "#,##0")

' Phase 5: COM Node Teardown
QueryPerformanceCounter t0
Set sd = Nothing
QueryPerformanceCounter t1
ms(5, 2) = ElapsedMs(t0, t1, qpcFreq)


End Sub

' =====================================================================
' ENGINE 3: VBA.Collection (Native VBE7 Baseline)
' =====================================================================

Private Sub BenchVbaCollection( _
ByRef keysInsert() As String, _
ByRef keysProbe() As String, _
ByRef valsInit() As Long, _
ByRef valsUpsert() As Long, _
ByVal churnCount As Long, _
ByVal qpcFreq As Currency, _
ByRef ms() As Double, _
ByRef outChecksum As Double, _
ByRef outNote As String)

Dim col As Collection
Dim t0 As Currency
Dim t1 As Currency
Dim i As Long
Dim vTmp As Variant
Dim acc As Double

Set col = New Collection

' Phase 1: Sequential Add
QueryPerformanceCounter t0
For i = 1 To ITEM_COUNT
    col.Add valsInit(i), keysInsert(i)
Next i
QueryPerformanceCounter t1
ms(1, 3) = ElapsedMs(t0, t1, qpcFreq)

' Phase 2: Mixed Lookup (Collection lacks Exists/TryGet; misses force Err 5 exception handling)
acc = 0#
On Error Resume Next
QueryPerformanceCounter t0
For i = 1 To ITEM_COUNT
    vTmp = col.Item(keysProbe(i))
    If Err.Number = 0 Then
        acc = acc + CDbl(vTmp)
    Else
        Err.Clear
    End If
Next i
QueryPerformanceCounter t1
On Error GoTo 0
ms(2, 3) = ElapsedMs(t0, t1, qpcFreq)

' Phase 3: Upsert (Collection items are immutable; overwrite requires Remove + Add)
QueryPerformanceCounter t0
For i = 1 To ITEM_COUNT
    col.Remove keysInsert(i)
    col.Add valsUpsert(i), keysInsert(i)
Next i
QueryPerformanceCounter t1
ms(3, 3) = ElapsedMs(t0, t1, qpcFreq)

' Phase 4: Churn
QueryPerformanceCounter t0
For i = 1 To churnCount
    col.Remove keysInsert(i)
Next i
For i = 1 To churnCount
    col.Add valsUpsert(i), keysInsert(i)
Next i
QueryPerformanceCounter t1
ms(4, 3) = ElapsedMs(t0, t1, qpcFreq)

For i = 1 To ITEM_COUNT
    acc = acc + CDbl(col.Item(keysInsert(i)))
Next i
outChecksum = acc
outNote = "OK | Case-Insensitive Only | Count=" & Format$(col.Count, "#,##0")

' Phase 5: Teardown
QueryPerformanceCounter t0
Set col = Nothing
QueryPerformanceCounter t1
ms(5, 3) = ElapsedMs(t0, t1, qpcFreq)


End Sub

' =====================================================================
' WORKSHEET REPORT RENDERER (100% 7-BIT ASCII SOURCE)
' =====================================================================

Private Sub RenderBench01Report( _
ByVal ws As Worksheet, _
ByRef ms() As Double, _
ByRef chk() As Double, _
ByRef engineNote() As String, _
ByVal churnCount As Long)

Dim outArr(1 To 18, 1 To 7) As Variant
Dim phaseNames(1 To 5) As String
Dim phaseOps(1 To 5) As Long
Dim microSym As String
Dim p As Long
Dim c As Long
Dim totalDh As Double
Dim totalSd As Double
Dim totalCol As Double

microSym = ChrW$(&HB5) ' Micro sign (u) generated safely at runtime

phaseNames(1) = "1. Sequential Insert (Add 50k unique keys)"
phaseNames(2) = "2. Mixed Lookup (50% Hit / 50% Miss)"
phaseNames(3) = "3. In-Place Upsert / Overwrite (50k keys)"
phaseNames(4) = "4. Tombstone Churn (20k Remove + 20k Add)"
phaseNames(5) = "5. Memory Teardown (Set obj = Nothing)"

phaseOps(1) = ITEM_COUNT
phaseOps(2) = ITEM_COUNT
phaseOps(3) = ITEM_COUNT
phaseOps(4) = churnCount * 2&
phaseOps(5) = 0&

outArr(1, 1) = "VBA-ZeroCOM-Core - Benchmark 01: Hash Engine Comparison"
outArr(2, 1) = "Environment:"
outArr(2, 2) = GetRuntimeDescriptor() & " | Dataset N = " & Format$(ITEM_COUNT, "#,##0") & " keys | Timer: Win32 QPC"

outArr(4, 1) = "Benchmark Phase"
outArr(4, 2) = "dictHandler (ms)"
outArr(4, 3) = "Scripting.Dict (ms)"
outArr(4, 4) = "VBA.Collection (ms)"
outArr(4, 5) = "dictHandler (" & microSym & "s/op)"
outArr(4, 6) = "dictHandler (ops/sec)"
outArr(4, 7) = "Relative vs Scripting.Dict"

For p = 1 To 5
    outArr(4 + p, 1) = phaseNames(p)
    outArr(4 + p, 2) = Round(ms(p, 1), 2)
    outArr(4 + p, 3) = IIf(ms(p, 2) > 0#, Round(ms(p, 2), 2), "BLOCKED")
    outArr(4 + p, 4) = Round(ms(p, 3), 2)

    If ms(p, 1) > 0# And phaseOps(p) > 0& Then
        outArr(4 + p, 5) = Round((ms(p, 1) * 1000#) / CDbl(phaseOps(p)), 2)
        outArr(4 + p, 6) = Round((CDbl(phaseOps(p)) / ms(p, 1)) * 1000#, 0)
    Else
        outArr(4 + p, 5) = "-"
        outArr(4 + p, 6) = "-"
    End If

    outArr(4 + p, 7) = DescribeRelativeSpeed(ms(p, 1), ms(p, 2))

    totalDh = totalDh + ms(p, 1)
    totalSd = totalSd + ms(p, 2)
    totalCol = totalCol + ms(p, 3)
Next p

outArr(10, 1) = "TOTAL END-TO-END (190,000 ops + teardown)"
outArr(10, 2) = Round(totalDh, 2)
outArr(10, 3) = IIf(totalSd > 0#, Round(totalSd, 2), "BLOCKED")
outArr(10, 4) = Round(totalCol, 2)
outArr(10, 5) = Round((totalDh * 1000#) / CDbl(ITEM_COUNT * 3& + churnCount * 2&), 2)
outArr(10, 6) = Round((CDbl(ITEM_COUNT * 3& + churnCount * 2&) / totalDh) * 1000#, 0)
outArr(10, 7) = DescribeRelativeSpeed(totalDh, totalSd)

' Second Table: Functional & Architectural Matrix (aligned across columns A:G)
outArr(12, 1) = "Engine & Runtime Model"
outArr(12, 2) = "Zero-COM (GPO Safe)"
outArr(12, 3) = "Case-Sensitive Keys"
outArr(12, 4) = "Safe Lookup & Upsert"
outArr(12, 5) = "Checksum"
outArr(12, 6) = "Math Parity"
outArr(12, 7) = "State Diagnostics"

outArr(13, 1) = "dictHandler v1.1.1 (Zero-COM VBA)"
outArr(13, 2) = "YES (No external COM DLLs)"
outArr(13, 3) = "YES (vbBinaryCompare)"
outArr(13, 4) = "YES (TryGet + SetValue)"
outArr(13, 5) = chk(1)
outArr(13, 6) = "BASELINE"
outArr(13, 7) = engineNote(1)

outArr(14, 1) = "Scripting.Dictionary (Compiled C++ DLL)"
outArr(14, 2) = "NO (Blocked if scrrun.dll restricted)"
outArr(14, 3) = "YES (CompareMode=0)"
outArr(14, 4) = "RISK (Item() auto-creates missing keys)"
outArr(14, 5) = IIf(totalSd > 0#, chk(2), "N/A")
outArr(14, 6) = IIf(totalSd > 0#, IIf(chk(2) = chk(1), "EXACT MATCH", "MISMATCH"), "COM_BLOCKED")
outArr(14, 7) = engineNote(2)

outArr(15, 1) = "VBA.Collection (Compiled C++ VBE7)"
outArr(15, 2) = "YES (Native VBE7)"
outArr(15, 3) = "NO (Case-insensitive only)"
outArr(15, 4) = "NO (Misses raise Err 5; no overwrite)"
outArr(15, 5) = chk(3)
outArr(15, 6) = IIf(chk(3) = chk(1), "EXACT MATCH", "MISMATCH")
outArr(15, 7) = engineNote(3)

Dim lookupUs As String
lookupUs = IIf(ms(2, 1) > 0#, Format$((ms(2, 1) * 1000#) / CDbl(ITEM_COUNT), "0.00"), "0.00")

outArr(17, 1) = "How to Interpret These Numbers:"
outArr(18, 1) = "Scripting.Dictionary (scrrun.dll) and VBA.Collection (VBE7.dll) execute compiled C++ machine code, whereas " & _
                "dictHandler v1.1.1 runs 100% inside interpreted VBA p-code using a zero-copy SafeArray1D BSTR word span (" & _
                lookupUs & " " & microSym & "s/lookup; " & Format$(ITEM_COUNT, "#,##0") & " lookups in " & Format$(ms(2, 1), "0.0") & " ms). " & _
                "dictHandler delivers full Zero-COM portability under strict corporate GPO/EDR, binary case-sensitivity, " & _
                "non-allocating TryGet safety, in-place SetValue upserts, and bit-exact 32/64-bit hash parity."

ws.Range("A1").Resize(18, 7).Value2 = outArr

' Clean tabular styling & explicit column padding (prevents truncated bold headers)
ws.Cells.Font.Name = "Segoe UI"
ws.Cells.Font.Size = 10
ws.Range("A1").Font.Size = 14
ws.Range("A1").Font.Bold = True
ws.Range("A2").Font.Bold = True
ws.Range("A17").Font.Bold = True

FormatHeaderRow ws.Range("A4:G4")
ws.Range("A10:G10").Font.Bold = True
ws.Range("A10:G10").Interior.Color = RGB(235, 241, 248)
FormatHeaderRow ws.Range("A12:G12")
ws.Range("A13:G13").Interior.Color = RGB(230, 244, 234)

ws.Range("B5:E10").NumberFormat = "#,##0.00"
ws.Range("F5:F10").NumberFormat = "#,##0"
ws.Range("E13:E15").NumberFormat = "#,##0"

' AutoFit strictly on the two tables (rows 4..15) so title/notes never distort column widths
ws.Range("A4:G15").Columns.AutoFit
For c = 1 To 7
    ws.Columns(c).ColumnWidth = ws.Columns(c).ColumnWidth + 3
Next c

With ws.Range("A18:G18")
    .Merge
    .WrapText = True
    .VerticalAlignment = xlTop
    .Interior.Color = RGB(248, 249, 250)
End With
ws.Rows(18).RowHeight = 42


End Sub

Private Function DescribeRelativeSpeed(ByVal dhMs As Double, ByVal sdMs As Double) As String
If sdMs <= 0# Then
DescribeRelativeSpeed = "COM_BLOCKED"
ElseIf dhMs <= 0# Then
DescribeRelativeSpeed = "N/A"
ElseIf dhMs <= sdMs Then
DescribeRelativeSpeed = Format$(sdMs / dhMs, "0.00") & "x faster"
Else
DescribeRelativeSpeed = Format$(dhMs / sdMs, "0.0") & "x slower (VBA vs C++)"
End If
End Function

' =====================================================================
' STANDALONE HARNESS HELPERS (ZERO EXTERNAL MODULE DEPENDENCIES)
' =====================================================================

Private Function NextLcg(ByVal state As Long) As Long
' Schrage's overflow-safe Park-Miller LCG: X_{n+1} = (16807 * X_n) mod 2147483647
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

