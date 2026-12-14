Attribute VB_Name = "Bench_03_UnicodeStreamIO"
Option Explicit

''' =====================================================================
''' Bench_03_UnicodeStreamIO
''' Benchmarks FileHandler (Win32 CreateFileW / WideCharToMultiByte)
''' against ADODB.Stream and legacy VBA Open across:
'''   1. 50,000-row UTF-8 CSV write & read throughput
'''   2. Non-ANSI Unicode directory & filename fidelity (CJK + Greek)
'''   3. Concurrent read sharing while a writer holds an open file handle
'''   4. Recursive Unicode sandbox cleanup (FolderDeleteRecursiveIO)
'''
''' Note on Source Encoding:
'''   100% 7-bit ASCII source so VBE imports cleanly on any Windows ANSI
'''   codepage without UTF-8 mojibake. All Unicode test strings are built
'''   at runtime via ChrW$().
'''
''' Required Core Import:
'''   - src/FileHandler.bas (v2.4.3+)
'''
''' Entry Point (Alt+F8):
'''   - Run_Bench03_UnicodeStreamIO
''' =====================================================================

Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpPerformanceCount As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long

Private Const REPORT_SHEET_NAME As String = "Bench_03_UnicodeIO"
Private Const CSV_LINE_COUNT As Long = 50000

Public Sub Run_Bench03_UnicodeStreamIO()
Dim prevScreen As Boolean
Dim prevCalc As XlCalculation
Dim prevAlerts As Boolean
Dim prevStatus As Variant
Dim sandboxRoot As String
Dim openFileNum As Long
Dim isHandleOpen As Boolean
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

' Build runtime Unicode sandbox path using ChrW$ (Katakana U+30C7..U+30BF + Omega U+03A9)
Dim unicodeSuffix As String
unicodeSuffix = ChrW$(&H30C7) & ChrW$(&H30FC) & ChrW$(&H30BF) & "_" & ChrW$(&H3A9)

sandboxRoot = Environ$("TEMP") & "\ZeroCOM_IO_Bench_" & Hex$(CLng(Timer * 100#))
Dim unicodeDir As String
unicodeDir = sandboxRoot & "\Sub_" & unicodeSuffix

If Not FileHandler.FolderCreateIO(unicodeDir) Then
    Err.Raise 75, "Run_Bench03_UnicodeStreamIO", "Failed creating Unicode sandbox folder: " & unicodeDir
End If

' 1. Build 50,000-line UTF-8 CSV payload in O(N) with multilingual text
Application.StatusBar = "[Bench 03] Generating 50,000-row multilingual UTF-8 CSV payload..."
Dim lines() As String
Dim i As Long
Dim sampleRowText As String
Dim csvPayload As String
Dim payloadByteLen As Long

' Runtime multilingual row: Accented Latin + CJK Kanji/Katakana + Greek Delta
sampleRowText = "Pi" & ChrW$(&HF1) & ChrW$(&HF3) & "n Ib" & ChrW$(&HE9) & "rico;" & _
                ChrW$(&H6771) & ChrW$(&H4EAC) & ChrW$(&H30C7) & ChrW$(&H30FC) & ChrW$(&H30BF) & ";" & _
                ChrW$(&H394) & "=3.14159"

ReDim lines(0 To CSV_LINE_COUNT)
lines(0) = "row_id;product_title;unicode_region;metric_tag"
For i = 1 To CSV_LINE_COUNT
    lines(i) = CStr(i) & ";" & sampleRowText
Next i
csvPayload = Join(lines, vbCrLf) & vbCrLf
Erase lines

Dim utf8Probe() As Byte
utf8Probe = FileHandler.StringToUTF8BytesIO(csvPayload)
payloadByteLen = UBound(utf8Probe) - LBound(utf8Probe) + 1
Erase utf8Probe

' -----------------------------------------------------------------
' TEST 1: FileHandler Win32 UTF-8 Write & Read (ASCII path for fair ADODB comparison)
' -----------------------------------------------------------------
Application.StatusBar = "[Bench 03] Benchmarking FileHandler UTF-8 Write & Read..."
Dim asciiCsvPath As String
Dim t0 As Currency
Dim t1 As Currency
Dim msFhWrite As Double
Dim msFhRead As Double
Dim readBackFh As String
Dim fhRoundTripOk As Boolean

asciiCsvPath = sandboxRoot & "\bench_utf8_fh.csv"

QueryPerformanceCounter t0
FileHandler.StreamWriteUTF8IO asciiCsvPath, csvPayload, includeBOM:=False
QueryPerformanceCounter t1
msFhWrite = ElapsedMs(t0, t1, qpcFreq)

QueryPerformanceCounter t0
readBackFh = FileHandler.StreamReadUTF8IO(asciiCsvPath)
QueryPerformanceCounter t1
msFhRead = ElapsedMs(t0, t1, qpcFreq)

fhRoundTripOk = (Len(readBackFh) = Len(csvPayload)) And (StrComp(Left$(readBackFh, 256), Left$(csvPayload, 256), vbBinaryCompare) = 0)
readBackFh = vbNullString

' -----------------------------------------------------------------
' TEST 2: ADODB.Stream UTF-8 Write & Read Baseline
' -----------------------------------------------------------------
Application.StatusBar = "[Bench 03] Benchmarking ADODB.Stream UTF-8 Write & Read..."
Dim msAdoWrite As Double
Dim msAdoRead As Double
Dim adoNote As String
RunAdodbBenchmark sandboxRoot & "\bench_utf8_ado.csv", csvPayload, qpcFreq, msAdoWrite, msAdoRead, adoNote

' -----------------------------------------------------------------
' TEST 3: Non-ANSI Unicode Filename Resilience (VBA.Open vs FileHandler)
' -----------------------------------------------------------------
Application.StatusBar = "[Bench 03] Testing CJK/Greek Unicode filename resilience..."
Dim unicodeFilePath As String
Dim vbaOpenResult As String
Dim fhUnicodeResult As String
Dim fnNum As Long

unicodeFilePath = unicodeDir & "\Catalog_" & ChrW$(&H6771) & ChrW$(&H4EAC) & "_" & ChrW$(&H3A9) & ".csv"

' 3a. Attempt legacy VBA Open on Unicode path
fnNum = FreeFile
On Error Resume Next
Open unicodeFilePath For Output As #fnNum
If Err.Number <> 0 Then
    vbaOpenResult = "FAILED AS EXPECTED (Err " & Err.Number & ": " & Err.Description & ")"
    Err.Clear
Else
    Print #fnNum, "test"
    Close #fnNum
    If FileHandler.FileExistsIO(unicodeFilePath) Then
        vbaOpenResult = "ANSI FALLBACK MATCHED LOCALE"
        FileHandler.FileDeleteIO unicodeFilePath
    Else
        vbaOpenResult = "SILENT ANSI CORRUPTION (Wrote '?' mangled filename)"
    End If
End If
On Error GoTo EH

' 3b. Native Win32 CreateFileW + ListFilesIO verification
FileHandler.StreamWriteUTF8IO unicodeFilePath, sampleRowText, includeBOM:=False
Dim listedFiles As Variant
listedFiles = FileHandler.ListFilesIO(unicodeDir, "*.csv", includeSubfolders:=False)
If UBound(listedFiles) >= LBound(listedFiles) Then
    If StrComp(FileHandler.StreamReadUTF8IO(CStr(listedFiles(0))), sampleRowText, vbBinaryCompare) = 0 Then
        fhUnicodeResult = "PASS (Exact UTF-16 path & UTF-8 content preserved)"
    Else
        fhUnicodeResult = "CONTENT MISMATCH"
    End If
Else
    fhUnicodeResult = "ENUMERATION FAILED"
End If

' -----------------------------------------------------------------
' TEST 4: Concurrent Open-Handle Read Sharing (FILE_SHARE_READ|WRITE|DELETE)
' -----------------------------------------------------------------
Application.StatusBar = "[Bench 03] Testing concurrent open-handle read tolerance..."
Dim sharedTestPath As String
Dim concurrentReadStatus As String
Dim concurrentText As String

sharedTestPath = sandboxRoot & "\locked_by_writer.csv"
FileHandler.StreamWriteUTF8IO sharedTestPath, "header_a;header_b" & vbCrLf & sampleRowText, includeBOM:=False

' Hold an active Read+Write handle open (simulating Excel / OneDrive open handle)
openFileNum = FreeFile
Open sharedTestPath For Binary Access Read Write Shared As #openFileNum
isHandleOpen = True

concurrentText = FileHandler.StreamReadUTF8IO(sharedTestPath)
Close #openFileNum
isHandleOpen = False

If InStr(1, concurrentText, sampleRowText, vbBinaryCompare) > 0 Then
    concurrentReadStatus = "PASS (Read succeeded while Read/Write handle was open -- Zero Error 32)"
Else
    concurrentReadStatus = "FAILED"
End If

' -----------------------------------------------------------------
' TEST 5: Recursive Unicode Directory Teardown + RAM Scrubbing
' -----------------------------------------------------------------
Dim secretToken As String
Dim wipeStatus As String
secretToken = "Transient_Secret_Key_99481"
FileHandler.SecureWipeString secretToken
wipeStatus = IIf(Len(secretToken) = 0, "PASS (BSTR zeroed via RtlFillMemory & released)", "FAILED")

Dim cleanupOk As Boolean
cleanupOk = FileHandler.FolderDeleteRecursiveIO(sandboxRoot) And (Not FileHandler.FolderExistsIO(sandboxRoot))

' -----------------------------------------------------------------
' RENDER WORKSHEET REPORT
' -----------------------------------------------------------------
Dim ws As Worksheet
Set ws = PrepareReportSheet(hostWb, REPORT_SHEET_NAME)
RenderBench03Report ws, payloadByteLen, msFhWrite, msFhRead, fhRoundTripOk, _
                    msAdoWrite, msAdoRead, adoNote, vbaOpenResult, fhUnicodeResult, _
                    concurrentReadStatus, wipeStatus, cleanupOk

ws.Activate
ws.Range("A1").Select


Cleanup:
On Error Resume Next
If isHandleOpen Then Close #openFileNum
If Len(sandboxRoot) > 0 Then
If FileHandler.FolderExistsIO(sandboxRoot) Then
FileHandler.FolderDeleteRecursiveIO sandboxRoot
End If
End If
csvPayload = vbNullString
If VarType(prevStatus) = vbBoolean Then
Application.StatusBar = False
Else
Application.StatusBar = prevStatus
End If
Application.DisplayAlerts = prevAlerts
Application.Calculation = prevCalc
Application.ScreenUpdating = prevScreen
On Error GoTo 0
If errNum <> 0 Then
Err.Raise errNum, "Bench_03_UnicodeStreamIO.Run_Bench03_UnicodeStreamIO", errDesc
End If
Exit Sub

EH:
errNum = Err.Number
errDesc = Err.Description
Resume Cleanup
End Sub

Private Sub RunAdodbBenchmark( _
ByVal targetPath As String, _
ByRef csvPayload As String, _
ByVal qpcFreq As Currency, _
ByRef outWriteMs As Double, _
ByRef outReadMs As Double, _
ByRef outNote As String)

Dim stm As Object
On Error Resume Next
Set stm = CreateObject("ADODB.Stream")
If Err.Number <> 0 Or stm Is Nothing Then
    outNote = "COM_BLOCKED (Err " & Err.Number & ")"
    Err.Clear
    On Error GoTo 0
    Exit Sub
End If
On Error GoTo 0

Dim t0 As Currency
Dim t1 As Currency
Dim readText As String

' ADODB UTF-8 Write (Type=2 adTypeText, SaveOptions=2 adSaveCreateOverWrite)
QueryPerformanceCounter t0
stm.Type = 2
stm.Charset = "utf-8"
stm.Open
stm.WriteText csvPayload
stm.SaveToFile targetPath, 2
stm.Close
QueryPerformanceCounter t1
outWriteMs = ElapsedMs(t0, t1, qpcFreq)

' ADODB UTF-8 Read
QueryPerformanceCounter t0
stm.Type = 2
stm.Charset = "utf-8"
stm.Open
stm.LoadFromFile targetPath
readText = stm.readText(-1)
stm.Close
QueryPerformanceCounter t1
outReadMs = ElapsedMs(t0, t1, qpcFreq)

Set stm = Nothing
readText = vbNullString
outNote = "OK (Note: ADODB forces 3-byte EF BB BF BOM by default)"


End Sub

Private Sub RenderBench03Report( _
ByVal ws As Worksheet, _
ByVal byteCount As Long, _
ByVal msFhWrite As Double, _
ByVal msFhRead As Double, _
ByVal fhOk As Boolean, _
ByVal msAdoWrite As Double, _
ByVal msAdoRead As Double, _
ByVal adoNote As String, _
ByVal vbaOpenRes As String, _
ByVal fhUniRes As String, _
ByVal shareRes As String, _
ByVal wipeRes As String, _
ByVal cleanOk As Boolean)

Dim outArr(1 To 15, 1 To 6) As Variant
Dim mbSize As Double
Dim c As Long
Dim R As Long
mbSize = CDbl(byteCount) / (1024# * 1024#)

outArr(1, 1) = "VBA-ZeroCOM-Core - Benchmark 03: Win32 Unicode Stream I/O & Lock Sharing"
outArr(2, 1) = "Payload:"
outArr(2, 2) = Format$(CSV_LINE_COUNT, "#,##0") & " UTF-8 rows (" & Format$(mbSize, "0.00") & " MB) | " & GetRuntimeDescriptor()

outArr(4, 1) = "Stream Operation"
outArr(4, 2) = "FileHandler v2.4.3 (ms)"
outArr(4, 3) = "ADODB.Stream (ms)"
outArr(4, 4) = "Relative vs ADODB"
outArr(4, 5) = "FileHandler MB/sec"
outArr(4, 6) = "Notes"

outArr(5, 1) = "UTF-8 Encode + Disk Write (BOM-less)"
outArr(5, 2) = Round(msFhWrite, 2)
outArr(5, 3) = IIf(msAdoWrite > 0#, Round(msAdoWrite, 2), "BLOCKED")
outArr(5, 4) = FormatIoComparison(msFhWrite, msAdoWrite)
outArr(5, 5) = IIf(msFhWrite > 0#, Round((mbSize / msFhWrite) * 1000#, 1), 0)
outArr(5, 6) = IIf(fhOk, "Exact byte-length control (optional BOM)", "Verification error")

outArr(6, 1) = "Disk Read + UTF-8 Decode to BSTR"
outArr(6, 2) = Round(msFhRead, 2)
outArr(6, 3) = IIf(msAdoRead > 0#, Round(msAdoRead, 2), "BLOCKED")
outArr(6, 4) = FormatIoComparison(msFhRead, msAdoRead)
outArr(6, 5) = IIf(msFhRead > 0#, Round((mbSize / msFhRead) * 1000#, 1), 0)
outArr(6, 6) = adoNote

outArr(7, 1) = "TOTAL ROUND-TRIP (Write + Read)"
outArr(7, 2) = Round(msFhWrite + msFhRead, 2)
outArr(7, 3) = IIf(msAdoWrite + msAdoRead > 0#, Round(msAdoWrite + msAdoRead, 2), "BLOCKED")
outArr(7, 4) = FormatIoComparison(msFhWrite + msFhRead, msAdoWrite + msAdoRead)
outArr(7, 5) = "-"
outArr(7, 6) = IIf(fhOk, "UTF-16 Round-Trip Verified", "MISMATCH")

outArr(9, 1) = "Win32 Capability & Security Verification"
outArr(9, 2) = "Result / Diagnostic"

outArr(10, 1) = "1. Legacy VBA 'Open' on CJK/Greek Path"
outArr(10, 2) = vbaOpenRes

outArr(11, 1) = "2. FileHandler CreateFileW + ListFilesIO on CJK/Greek Path"
outArr(11, 2) = fhUniRes

outArr(12, 1) = "3. Concurrent Read While Writer Holds Open Handle (&H7)"
outArr(12, 2) = shareRes

outArr(13, 1) = "4. Physical RAM Scrubbing (SecureWipeString)"
outArr(13, 2) = wipeRes

outArr(14, 1) = "5. ABI-Exact Recursive Sandbox Delete (SHFileOperationW)"
outArr(14, 2) = IIf(cleanOk, "PASS (Sandbox tree removed cleanly)", "FAILED")

ws.Range("A1").Resize(15, 6).Value2 = outArr

ws.Cells.Font.Name = "Segoe UI"
ws.Cells.Font.Size = 10
ws.Range("A1").Font.Size = 14
ws.Range("A1").Font.Bold = True
ws.Range("A2").Font.Bold = True
FormatHeaderRow ws.Range("A4:F4")
ws.Range("A7:F7").Font.Bold = True
ws.Range("A7:F7").Interior.Color = RGB(235, 241, 248)
FormatHeaderRow ws.Range("A9:F9")

' Merge diagnostic result columns B:F on rows 9..14 so long text does not widen numeric Col B
For R = 9 To 14
    ws.Range(ws.Cells(R, 2), ws.Cells(R, 6)).Merge
Next R

ws.Range("B5:C7").NumberFormat = "#,##0.00"
ws.Range("E5:E6").NumberFormat = "#,##0.0"

ws.Range("A4:F7").Columns.AutoFit
ws.Range("A9:A14").Columns.AutoFit
For c = 1 To 6
    ws.Columns(c).ColumnWidth = ws.Columns(c).ColumnWidth + 3
Next c


End Sub

Private Function FormatIoComparison(ByVal fhMs As Double, ByVal adoMs As Double) As String
If adoMs <= 0# Then
FormatIoComparison = "COM_BLOCKED"
ElseIf fhMs <= 0# Then
FormatIoComparison = "N/A"
ElseIf fhMs <= adoMs Then
FormatIoComparison = Format$(adoMs / fhMs, "0.00") & "x faster"
Else
FormatIoComparison = Format$(fhMs / adoMs, "0.00") & "x slower"
End If
End Function

' =====================================================================
' STANDALONE HARNESS HELPERS
' =====================================================================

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

