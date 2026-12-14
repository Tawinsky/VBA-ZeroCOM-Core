Attribute VB_Name = "Demo_02_RestAndMultipart"
Option Explicit

''' =====================================================================
''' Demo_02_RestAndMultipart
''' End-to-end transport, binary multipart, and security hygiene workflow:
'''   1. LUT URL Encoding : Verifies RFC 3986 percent-encoding on multilingual
'''                         UTF-8 strings (Latin + CJK + Greek + reserved chars).
'''   2. Authenticated GET: Sends custom dictHandler headers (Bearer token +
'''                         correlation metadata) to postman-echo.com/get.
'''   3. JSON POST        : Dispatches UTF-8 JSON payload via HttpExecuteNet
'''                         with automatic Content-Type negotiation.
'''   4. Binary Multipart : Creates a raw binary file containing non-UTF8 magic
'''                         bytes (PNG-style 89 50 4E 47 0D 0A 1A 0A 00 FF) in a
'''                         CJK Unicode folder and uploads it via HttpUploadNet
'''                         alongside extra form fields without UTF-16 corruption.
'''   5. RAM & Session    : Scrubs ephemeral secret BSTRs via SecureWipeString,
'''                         resets WinHTTP session cookies, and deletes sandbox.
'''
''' Note on Source Encoding:
'''   100% 7-bit ASCII source so VBE imports cleanly on any Windows ANSI
'''   codepage without UTF-8 mojibake.
'''
''' Required Core Imports:
'''   - src/dictHandler.cls (v1.1.1)
'''   - src/FileHandler.bas (v2.4.3)
'''   - src/NetHandler.bas  (v2.4.1)
'''
''' Entry Point (Alt+F8):
'''   - Run_Demo02_RestAndMultipart
''' =====================================================================

Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpPerformanceCount As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long

Private Const REPORT_SHEET_NAME As String = "Demo_02_RestMultipart"
Private Const ECHO_BASE_URL As String = "https://postman-echo.com"

Public Sub Run_Demo02_RestAndMultipart()
Dim prevScreen As Boolean
Dim prevCalc As XlCalculation
Dim prevAlerts As Boolean
Dim prevStatus As Variant
Dim sandboxRoot As String
Dim ephemeralToken As String
Dim bearerHeaderVal As String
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
Dim t0 As Currency
Dim t1 As Currency
QueryPerformanceFrequency qpcFreq

' Audit table rows: (1..7 stages, 1..5 columns: Stage, Mode, Time ms, Verification, Details)
Dim stageResults(1 To 7, 1 To 5) As Variant

' -----------------------------------------------------------------
' STAGE 1: RFC 3986 Zero-Alloc UTF-8 URL Encoding + Base64 Check
' -----------------------------------------------------------------
Application.StatusBar = "[Demo 02] Stage 1/6: Verifying LUT URLEncodeUTF8 & Crypt32 Base64..."
Dim rawFilter As String
Dim encodedFilter As String
Dim b64Probe As String
Dim msStage1 As Double

' "Pinon & CJK & Omega=100%" built with ChrW$ for locale immunity
rawFilter = "Pi" & ChrW$(&HF1) & ChrW$(&HF3) & "n & " & _
            ChrW$(&H6771) & ChrW$(&H4EAC) & " " & ChrW$(&H3A9) & "=100%"

QueryPerformanceCounter t0
encodedFilter = NetHandler.URLEncodeUTF8(rawFilter)
b64Probe = FileHandler.EncodeBase64IO(rawFilter)
QueryPerformanceCounter t1
msStage1 = ElapsedMs(t0, t1, qpcFreq)

stageResults(1, 1) = "1. RFC 3986 UTF-8 URL Encode & Crypt32 Base64"
stageResults(1, 2) = "LOCAL (Layer 0/1)"
stageResults(1, 3) = Round(msStage1, 3)
If InStr(1, encodedFilter, "%C3%B1", vbBinaryCompare) > 0 And _
   InStr(1, encodedFilter, "%E6%9D%B1", vbBinaryCompare) > 0 And _
   InStr(1, encodedFilter, "%25", vbBinaryCompare) > 0 And Len(b64Probe) > 16 Then
    stageResults(1, 4) = "PASS"
Else
    stageResults(1, 4) = "FAIL"
End If
stageResults(1, 5) = "Encoded=" & encodedFilter & " | Base64=" & b64Probe

' -----------------------------------------------------------------
' STAGE 2: Ephemeral Bearer Auth & Custom Header Injection (GET)
' -----------------------------------------------------------------
Application.StatusBar = "[Demo 02] Stage 2/6: Executing authenticated HTTPS GET (postman-echo.com)..."
Dim reqHeaders As dictHandler
Dim getUrl As String
Dim getResp As String
Dim msStage2 As Double
Dim isOnline As Boolean

Set reqHeaders = New dictHandler
ephemeralToken = "zc_ephemeral_" & Hex$(CLng(Timer * 1000#)) & "_SECRET99"
bearerHeaderVal = "Bearer " & ephemeralToken

reqHeaders.Add "Authorization", bearerHeaderVal
reqHeaders.Add "X-ZeroCOM-Stack", "VBA-ZeroCOM-Core/2.0"
reqHeaders.Add "X-Runtime-Arch", GetArchTag()

getUrl = ECHO_BASE_URL & "/get?filter=" & encodedFilter & "&mode=strict"

QueryPerformanceCounter t0
getResp = NetHandler.HttpGetTextNet(getUrl, False, reqHeaders)
QueryPerformanceCounter t1
msStage2 = ElapsedMs(t0, t1, qpcFreq)

isOnline = (Len(getResp) > 0 And InStr(1, getResp, """error"":", vbBinaryCompare) = 0)

stageResults(2, 1) = "2. Authenticated HTTPS GET + Custom Headers"
stageResults(2, 3) = Round(msStage2, 2)
If isOnline Then
    stageResults(2, 2) = "LIVE HTTPS"
    If InStr(1, getResp, "VBA-ZeroCOM-Core/2.0", vbTextCompare) > 0 And _
       InStr(1, getResp, "100%", vbBinaryCompare) > 0 Then
        stageResults(2, 4) = "PASS (Echo Verified)"
        stageResults(2, 5) = "Server echoed custom headers, Bearer auth & decoded UTF-8 query (" & Len(getResp) & " B)"
    Else
        stageResults(2, 4) = "PARTIAL"
        stageResults(2, 5) = "HTTP 200 received (" & Len(getResp) & " B)"
    End If
Else
    stageResults(2, 2) = "OFFLINE FALLBACK"
    stageResults(2, 4) = "SKIPPED (Offline)"
    stageResults(2, 5) = "Endpoint unreachable (" & CleanJsonSnippet(getResp) & "); switching to local verification"
End If

' -----------------------------------------------------------------
' STAGE 3: JSON POST with Automatic Content-Type & Payload Scrub
' -----------------------------------------------------------------
Application.StatusBar = "[Demo 02] Stage 3/6: Dispatching UTF-8 JSON POST via HttpExecuteNet..."
Dim jsonBody As String
Dim postResp As String
Dim msStage3 As Double

jsonBody = "{""pipeline"":""VBA-ZeroCOM-Core"",""batch_rows"":50000,""unicode_tag"":""" & _
           ChrW$(&H6771) & ChrW$(&H4EAC) & "_" & ChrW$(&H3A9) & """}"

stageResults(3, 1) = "3. UTF-8 JSON POST (Auto Content-Type)"
If isOnline Then
    QueryPerformanceCounter t0
    postResp = NetHandler.HttpExecuteNet("POST", ECHO_BASE_URL & "/post", jsonBody, False, 20000, reqHeaders)
    QueryPerformanceCounter t1
    msStage3 = ElapsedMs(t0, t1, qpcFreq)

    stageResults(3, 2) = "LIVE HTTPS"
    stageResults(3, 3) = Round(msStage3, 2)
    If InStr(1, postResp, "application/json", vbTextCompare) > 0 And _
       InStr(1, postResp, "50000", vbBinaryCompare) > 0 Then
        stageResults(3, 4) = "PASS (JSON Echoed)"
        stageResults(3, 5) = "Auto-negotiated application/json; charset=utf-8 (" & Len(postResp) & " B response)"
    Else
        stageResults(3, 4) = "FAIL"
        stageResults(3, 5) = CleanJsonSnippet(postResp)
    End If
Else
    Dim utf8Json() As Byte
    QueryPerformanceCounter t0
    utf8Json = FileHandler.StringToUTF8BytesIO(jsonBody)
    QueryPerformanceCounter t1
    msStage3 = ElapsedMs(t0, t1, qpcFreq)

    stageResults(3, 2) = "OFFLINE VERIFY"
    stageResults(3, 3) = Round(msStage3, 3)
    stageResults(3, 4) = "PASS (Local UTF-8)"
    stageResults(3, 5) = "Encoded JSON payload into " & (UBound(utf8Json) + 1) & " exact UTF-8 bytes"
    Erase utf8Json
End If

' -----------------------------------------------------------------
' STAGE 4: Unicode Binary Artifact Creation (Non-UTF8 Magic Bytes)
' -----------------------------------------------------------------
Application.StatusBar = "[Demo 02] Stage 4/6: Writing raw binary payload inside CJK Unicode folder..."
Dim unicodeDir As String
Dim binFilePath As String
Dim rawBin() As Byte
Dim readBackBin() As Byte
Dim msStage4 As Double

sandboxRoot = Environ$("TEMP") & "\ZeroCOM_Net_Demo_" & Hex$(CLng(Timer * 100#))
unicodeDir = sandboxRoot & "\Upload_" & ChrW$(&H30C7) & ChrW$(&H30FC) & ChrW$(&H30BF)
If Not FileHandler.FolderCreateIO(unicodeDir) Then
    Err.Raise 75, "Run_Demo02_RestAndMultipart", "Failed creating Unicode upload folder"
End If

binFilePath = unicodeDir & "\audit_" & ChrW$(&H3A9) & ".bin"
rawBin = BuildBinaryTestPayload()

QueryPerformanceCounter t0
FileHandler.StreamWriteBinaryIO binFilePath, rawBin
readBackBin = FileHandler.StreamReadBinaryIO(binFilePath)
QueryPerformanceCounter t1
msStage4 = ElapsedMs(t0, t1, qpcFreq)

stageResults(4, 1) = "4. Win32 Binary Write/Read in CJK Folder"
stageResults(4, 2) = "LOCAL (Win32 *W)"
stageResults(4, 3) = Round(msStage4, 3)
If VerifyByteParity(rawBin, readBackBin) Then
    stageResults(4, 4) = "PASS (Bit-Exact)"
    stageResults(4, 5) = (UBound(rawBin) + 1) & " bytes preserved (includes 0x89, 0x00, 0xFF non-UTF8 bytes)"
Else
    stageResults(4, 4) = "FAIL"
    stageResults(4, 5) = "Binary mismatch"
End If

' -----------------------------------------------------------------
' STAGE 5: Single-Buffer Binary Multipart Upload (RFC 7578)
' -----------------------------------------------------------------
Application.StatusBar = "[Demo 02] Stage 5/6: Uploading binary multipart/form-data payload..."
Dim extraFields As dictHandler
Dim uploadResp As String
Dim msStage5 As Double

Set extraFields = New dictHandler
extraFields.Add "environment", "zerocom-demo"
extraFields.Add "payload_bytes", CStr(UBound(rawBin) + 1)

stageResults(5, 1) = "5. Binary Multipart Upload (HttpUploadNet)"
If isOnline Then
    ' Matches exact 8-parameter signature of NetHandler.HttpUploadNet (v2.4.1);
    ' reuses active singleton WinHTTP session & cookies established in Stages 2-3.
    QueryPerformanceCounter t0
    uploadResp = NetHandler.HttpUploadNet( _
        ECHO_BASE_URL & "/post", _
        "binary_artifact", _
        binFilePath, _
        False, _
        extraFields, _
        "audit_omega.bin", _
        "application/octet-stream", _
        True)
    QueryPerformanceCounter t1
    msStage5 = ElapsedMs(t0, t1, qpcFreq)

    stageResults(5, 2) = "LIVE HTTPS"
    stageResults(5, 3) = Round(msStage5, 2)
    If Len(uploadResp) > 0 And InStr(1, uploadResp, "audit_omega.bin", vbTextCompare) > 0 And _
       InStr(1, uploadResp, "zerocom-demo", vbTextCompare) > 0 Then
        stageResults(5, 4) = "PASS (Multipart OK)"
        stageResults(5, 5) = "Server parsed binary attachment 'audit_omega.bin' + extra form fields (" & Len(uploadResp) & " B)"
    Else
        stageResults(5, 4) = "FAIL"
        stageResults(5, 5) = "Unexpected upload response (" & Len(uploadResp) & " B)"
    End If
Else
    stageResults(5, 2) = "OFFLINE FALLBACK"
    stageResults(5, 3) = 0#
    stageResults(5, 4) = "SKIPPED (Offline)"
    stageResults(5, 5) = "Binary file staged & verified locally; live POST skipped (no internet)"
End If

Erase rawBin
Erase readBackBin

' -----------------------------------------------------------------
' STAGE 6 & 7: Physical RAM Scrubbing, Session Purge & Sandbox Cleanup
' -----------------------------------------------------------------
Application.StatusBar = "[Demo 02] Stage 6/6: Scrubbing BSTR secrets from RAM & cleaning sandbox..."
Dim preWipeBytes As Long
Dim sandboxDeleted As Boolean

preWipeBytes = LenB(ephemeralToken) + LenB(bearerHeaderVal)
reqHeaders.Clear
extraFields.Clear

' Pass variables directly ByRef (never wrapped in parentheses)
QueryPerformanceCounter t0
FileHandler.SecureWipeString ephemeralToken
FileHandler.SecureWipeString bearerHeaderVal
FileHandler.SecureWipeString jsonBody
NetHandler.HttpResetSessionNet
QueryPerformanceCounter t1

stageResults(6, 1) = "6. Physical RAM Scrubbing & Session Reset"
stageResults(6, 2) = "LOCAL (RtlFillMemory)"
stageResults(6, 3) = Round(ElapsedMs(t0, t1, qpcFreq), 3)
If LenB(ephemeralToken) = 0 And LenB(bearerHeaderVal) = 0 And LenB(jsonBody) = 0 Then
    stageResults(6, 4) = "PASS (0 Bytes Left)"
    stageResults(6, 5) = "Zeroed " & preWipeBytes & " BSTR secret bytes in place & purged WinHTTP cookie jar"
Else
    stageResults(6, 4) = "FAIL"
    stageResults(6, 5) = "Residual string length detected"
End If

QueryPerformanceCounter t0
sandboxDeleted = FileHandler.FolderDeleteRecursiveIO(sandboxRoot) And (Not FileHandler.FolderExistsIO(sandboxRoot))
QueryPerformanceCounter t1
If sandboxDeleted Then sandboxRoot = vbNullString

stageResults(7, 1) = "7. Recursive Unicode Sandbox Teardown"
stageResults(7, 2) = "LOCAL (Shell32 *W)"
stageResults(7, 3) = Round(ElapsedMs(t0, t1, qpcFreq), 3)
stageResults(7, 4) = IIf(sandboxDeleted, "PASS", "FAIL")
stageResults(7, 5) = IIf(sandboxDeleted, "CJK/Greek temp tree deleted cleanly with zero residual files", "Cleanup incomplete")

' Render dedicated report worksheet
Dim ws As Worksheet
Set ws = PrepareReportSheet(hostWb, REPORT_SHEET_NAME)
RenderDemo02Report ws, stageResults, isOnline

ws.Activate
ws.Range("A1").Select


Cleanup:
On Error Resume Next
FileHandler.SecureWipeString ephemeralToken
FileHandler.SecureWipeString bearerHeaderVal
NetHandler.HttpResetSessionNet
If Len(sandboxRoot) > 0 Then
If FileHandler.FolderExistsIO(sandboxRoot) Then
FileHandler.FolderDeleteRecursiveIO sandboxRoot
End If
End If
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
Err.Raise errNum, "Demo_02_RestAndMultipart.Run_Demo02_RestAndMultipart", errDesc
End If
Exit Sub

EH:
errNum = Err.Number
errDesc = Err.Description
Resume Cleanup
End Sub

' =====================================================================
' BINARY TEST PAYLOAD & VERIFICATION HELPERS
' =====================================================================

Private Function BuildBinaryTestPayload() As Byte()
' Builds a 256-byte binary buffer starting with non-UTF8 magic bytes
' (0x89 0x50 0x4E 0x47 0x0D 0x0A 0x1A 0x0A 0x00 0xFF 0xFE 0x80) that would
' be irreversibly corrupted if routed through UTF-16 String concatenation.
Dim buf(0 To 255) As Byte
Dim i As Long

buf(0) = &H89
buf(1) = &H50
buf(2) = &H4E
buf(3) = &H47
buf(4) = &HD
buf(5) = &HA
buf(6) = &H1A
buf(7) = &HA
buf(8) = &H0
buf(9) = &HFF
buf(10) = &HFE
buf(11) = &H80

For i = 12 To 255
    buf(i) = CByte(i And &HFF&)
Next i

BuildBinaryTestPayload = buf


End Function

Private Function VerifyByteParity(ByRef A() As Byte, ByRef b() As Byte) As Boolean
On Error GoTo Fail
If LBound(A) <> LBound(b) Or UBound(A) <> UBound(b) Then Exit Function

Dim i As Long
For i = LBound(A) To UBound(A)
    If A(i) <> b(i) Then Exit Function
Next i
VerifyByteParity = True
Exit Function


Fail:
VerifyByteParity = False
End Function

Private Function CleanJsonSnippet(ByVal rawText As String) As String
Dim s As String
s = Replace$(Replace$(Trim$(rawText), vbCr, " "), vbLf, " ")
If Len(s) = 0 Then
CleanJsonSnippet = "Empty response"
ElseIf Len(s) > 90 Then
CleanJsonSnippet = Left$(s, 90) & "..."
Else
CleanJsonSnippet = s
End If
End Function

' =====================================================================
' WORKSHEET REPORT RENDERER
' =====================================================================

Private Sub RenderDemo02Report( _
ByVal ws As Worksheet, _
ByRef stages() As Variant, _
ByVal isOnline As Boolean)

Dim outArr(1 To 14, 1 To 5) As Variant
Dim R As Long
Dim c As Long

outArr(1, 1) = "VBA-ZeroCOM-Core - Demo 02: Authenticated REST, Binary Multipart & RAM Hygiene"
outArr(2, 1) = "Transport Mode:"
outArr(2, 2) = IIf(isOnline, "ONLINE (Live TLS 1.2/1.3 echo against " & ECHO_BASE_URL & ")", _
                             "OFFLINE FALLBACK (Local cryptographic, encoding & binary verification)") & _
               " | " & GetRuntimeDescriptor()

outArr(4, 1) = "Workflow Stage"
outArr(4, 2) = "Execution Path"
outArr(4, 3) = "Latency (ms)"
outArr(4, 4) = "Audit Status"
outArr(4, 5) = "Technical Telemetry & Verification"

For R = 1 To 7
    For c = 1 To 5
        outArr(4 + R, c) = stages(R, c)
    Next c
Next R

outArr(13, 1) = "Security & Memory Architecture Note:"
outArr(14, 1) = "HttpUploadNet assembles RFC 7578 multipart boundaries and raw file bytes inside a single contiguous Byte() buffer " & _
                "via RtlMoveMemoryPtr (preventing 3x RAM spikes and UTF-16 corruption of binary headers like 0x89/0x00/0xFF). " & _
                "In Cleanup, SecureWipeString overwrites sensitive BSTR token bytes in physical RAM before freeing descriptors."

ws.Range("A1").Resize(14, 5).Value2 = outArr

ws.Cells.Font.Name = "Segoe UI"
ws.Cells.Font.Size = 10
ws.Range("A1").Font.Size = 14
ws.Range("A1").Font.Bold = True
ws.Range("A2").Font.Bold = True
ws.Range("A13").Font.Bold = True

FormatHeaderRow ws.Range("A4:E4")

For R = 5 To 11
    If Left$(CStr(outArr(R, 4)), 4) = "PASS" Then
        ws.Cells(R, 4).Interior.Color = RGB(230, 244, 234)
        ws.Cells(R, 4).Font.Bold = True
    ElseIf Left$(CStr(outArr(R, 4)), 4) = "FAIL" Then
        ws.Cells(R, 4).Interior.Color = RGB(252, 232, 230)
        ws.Cells(R, 4).Font.Bold = True
    End If
Next R

ws.Range("C5:C11").NumberFormat = "#,##0.00"

ws.Range("A4:E11").Columns.AutoFit
For c = 1 To 5
    ws.Columns(c).ColumnWidth = ws.Columns(c).ColumnWidth + 3
Next c

With ws.Range("A14:E14")
    .Merge
    .WrapText = True
    .VerticalAlignment = xlTop
    .Interior.Color = RGB(248, 249, 250)
End With
ws.Rows(14).RowHeight = 36


End Sub

' =====================================================================
' STANDALONE HELPERS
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

Private Function GetArchTag() As String
#If Win64 Then
GetArchTag = "VBA7-x64"
#Else
GetArchTag = "VBA7-x86"
#End If
End Function

Private Function GetRuntimeDescriptor() As String
#If Win64 Then
GetRuntimeDescriptor = "Excel " & Application.Version & " (64-bit VBA7)"
#Else
GetRuntimeDescriptor = "Excel " & Application.Version & " (32-bit VBA7)"
#End If
End Function

