Attribute VB_Name = "Demo_01_PublicMacroETL"
Option Explicit

''' =====================================================================
''' Demo_01_PublicMacroETL
''' End-to-end Zero-COM financial ETL pipeline combining all 3 core modules:
'''   1. NetHandler  : Downloads the official European Central Bank (ECB)
'''                    90-day EuroFX XML feed (eurofxref-hist-90d.xml) over
'''                    HTTPS (TLS 1.2/1.3), with automatic offline fallback.
'''   2. FileHandler : Caches and reads back the UTF-8 stream in %TEMP% using
'''                    Win32 CreateFileW handles, then cleans up sandbox.
'''   3. dictHandler : Parses ECB  XML nodes in O(N) pure VBA (zero
'''                    MSXML2.DOMDocument COM dependency), indexes ~2,000
'''                    [Date|Currency] FX pairs, normalizes 50,000
'''                    multi-currency orders to EUR in-place in RAM, and
'''                    dumps all 50,000 rows (350,000 cells) via single-block
'''                    Value2 writeback.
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
'''   - Run_Demo01_PublicMacroETL
''' =====================================================================

Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpPerformanceCount As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long

Private Const REPORT_SHEET_NAME As String = "Demo_01_ECB_EuroFX"
Private Const ECB_XML_URL As String = "https://www.ecb.europa.eu/stats/eurofxref/eurofxref-hist-90d.xml"
Private Const ORDER_COUNT As Long = 50000
Private Const PRNG_SEED As Long = 202612

Public Sub Run_Demo01_PublicMacroETL()
Dim prevScreen As Boolean
Dim prevCalc As XlCalculation
Dim prevAlerts As Boolean
Dim prevStatus As Variant
Dim sandboxDir As String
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

Dim msFetch As Double
Dim msCacheIo As Double
Dim msParseIndex As Double
Dim msTransform As Double
Dim feedSourceMode As String

' -----------------------------------------------------------------
' STEP 1: Fetch Official Live ECB 90-Day EuroFX XML Feed
' -----------------------------------------------------------------
Application.StatusBar = "[Demo 01] Fetching official ECB 90-day EuroFX XML feed via NetHandler..."
Dim rawXml As String

QueryPerformanceCounter t0
rawXml = NetHandler.HttpGetTextNet(ECB_XML_URL, False)
QueryPerformanceCounter t1
msFetch = ElapsedMs(t0, t1, qpcFreq)

If Len(rawXml) > 512 And InStr(1, rawXml, "<Cube", vbBinaryCompare) > 0 And _
   InStr(1, rawXml, "currency=", vbBinaryCompare) > 0 Then
    feedSourceMode = "LIVE HTTPS (ecb.europa.eu/stats/eurofxref-hist-90d.xml | TLS 1.2/1.3)"
Else
    rawXml = BuildOfflineFallbackFxXml()
    feedSourceMode = "OFFLINE FALLBACK (Synthetic 60-day ECB XML matrix)"
End If

' -----------------------------------------------------------------
' STEP 2: Persist & Read Back UTF-8 Cache via Win32 FileHandler
' -----------------------------------------------------------------
Application.StatusBar = "[Demo 01] Caching UTF-8 XML in %TEMP% via FileHandler..."
Dim xmlCachePath As String
Dim cachedXml As String
Dim cacheBytes As Long

sandboxDir = Environ$("TEMP") & "\ZeroCOM_ECB_Demo_" & Hex$(CLng(Timer * 100#))
If Not FileHandler.FolderCreateIO(sandboxDir) Then
    Err.Raise 75, "Run_Demo01_PublicMacroETL", "Unable to create temp cache folder: " & sandboxDir
End If
xmlCachePath = sandboxDir & "\ecb_eurofxref_90d.xml"

QueryPerformanceCounter t0
FileHandler.StreamWriteUTF8IO xmlCachePath, rawXml, False
cachedXml = FileHandler.StreamReadUTF8IO(xmlCachePath)
QueryPerformanceCounter t1
msCacheIo = ElapsedMs(t0, t1, qpcFreq)

cacheBytes = Len(cachedXml)
rawXml = vbNullString

' -----------------------------------------------------------------
' STEP 3: Zero-COM <Cube> XML Stream Parser -> dictHandler (No MSXML2)
' -----------------------------------------------------------------
Application.StatusBar = "[Demo 01] Parsing ECB XML & indexing [Date|Currency] pairs in dictHandler..."
Dim fxMap As dictHandler
Dim fxLatest As dictHandler
Dim activeDates() As String
Dim dateCount As Long

Set fxMap = New dictHandler
Set fxLatest = New dictHandler

QueryPerformanceCounter t0
ParseEcbXmlIntoMaps cachedXml, fxMap, fxLatest, activeDates, dateCount
QueryPerformanceCounter t1
msParseIndex = ElapsedMs(t0, t1, qpcFreq)
cachedXml = vbNullString

If dateCount = 0 Then
    Err.Raise 5, "Run_Demo01_PublicMacroETL", "No valid FX dates parsed from ECB XML stream."
End If

' -----------------------------------------------------------------
' STEP 4: Synthesize 50,000 International Orders & Normalize In-Place
' -----------------------------------------------------------------
Application.StatusBar = "[Demo 01] Normalizing 50,000 multi-currency orders to EUR in RAM..."
Dim basketCcys(1 To 9) As String
basketCcys(1) = "EUR"
basketCcys(2) = "USD"
basketCcys(3) = "GBP"
basketCcys(4) = "JPY"
basketCcys(5) = "CHF"
basketCcys(6) = "PLN"
basketCcys(7) = "SEK"
basketCcys(8) = "CAD"
basketCcys(9) = "AUD"

' Pre-allocate full 7-column matrix once (1..50000, 1..7) outside timed ETL
' so cols 6 (ECB FX Rate) and 7 (Normalized EUR) are populated in-place
' without duplicating ~11 MB in a second output array.
Dim ordersMatrix() As Variant
BuildSyntheticOrders ordersMatrix, activeDates, dateCount, basketCcys

Dim ccySlotMap As dictHandler
Dim aggCounts(1 To 9) As Long
Dim aggLocalSum(1 To 9) As Double
Dim aggEurSum(1 To 9) As Double
Dim aggRateSample(1 To 9) As Double
Dim grandTotalEur As Double
Dim exactDateHits As Long
Dim fallbackHits As Long

Set ccySlotMap = New dictHandler
Dim cIdx As Long
For cIdx = 1 To 9
    ccySlotMap.Add basketCcys(cIdx), cIdx
Next cIdx

QueryPerformanceCounter t0
NormalizeAndAggregateOrders ordersMatrix, fxMap, fxLatest, ccySlotMap, _
                            aggCounts, aggLocalSum, aggEurSum, aggRateSample, _
                            grandTotalEur, exactDateHits, fallbackHits
QueryPerformanceCounter t1
msTransform = ElapsedMs(t0, t1, qpcFreq)

' -----------------------------------------------------------------
' STEP 5: Clean Up Sandbox & Bulk-Dump All 50,000 Rows + Summary
' -----------------------------------------------------------------
FileHandler.FolderDeleteRecursiveIO sandboxDir
sandboxDir = vbNullString
NetHandler.HttpResetSessionNet

Application.StatusBar = "[Demo 01] Writing 50,000 normalized rows (350,000 cells) in a single block..."
Dim ws As Worksheet
Set ws = PrepareReportSheet(hostWb, REPORT_SHEET_NAME)
RenderDemo01Report ws, feedSourceMode, cacheBytes, dateCount, fxMap.Count, _
                   qpcFreq, msFetch, msCacheIo, msParseIndex, msTransform, _
                   basketCcys, aggCounts, aggLocalSum, aggEurSum, aggRateSample, _
                   grandTotalEur, exactDateHits, fallbackHits, ordersMatrix, _
                   activeDates(1), activeDates(dateCount)

ws.Activate
ws.Range("A1").Select


Cleanup:
On Error Resume Next
Erase ordersMatrix
Erase activeDates
If Len(sandboxDir) > 0 Then
If FileHandler.FolderExistsIO(sandboxDir) Then
FileHandler.FolderDeleteRecursiveIO sandboxDir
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
Err.Raise errNum, "Demo_01_PublicMacroETL.Run_Demo01_PublicMacroETL", errDesc
End If
Exit Sub

EH:
errNum = Err.Number
errDesc = Err.Description
Resume Cleanup
End Sub

' =====================================================================
' STEP 3 HELPER: ZERO-COM ECB  XML STREAM PARSER (NO MSXML2)
' =====================================================================

Private Sub ParseEcbXmlIntoMaps( _
ByRef xmlText As String, _
ByVal fxMap As dictHandler, _
ByVal fxLatest As dictHandler, _
ByRef outDates() As String, _
ByRef outDateCount As Long)

' Parses official ECB gesmes:Envelope XML nodes in a single O(N) linear scan:
'   <Cube time='2026-12-11'>
'       <Cube currency='USD' rate='1.0820'/>
' Supports both single-quoted (') and double-quoted (") XML attributes.

Dim pos As Long
Dim tagEnd As Long
Dim currentDate As String
Dim attrTime As String
Dim attrCcy As String
Dim attrRate As String
Dim rateVal As Double
Dim dateCap As Long

dateCap = 128
ReDim outDates(1 To dateCap)
outDateCount = 0
fxLatest.SetValue "EUR", 1#

pos = InStr(1, xmlText, "<Cube", vbBinaryCompare)
Do While pos > 0
    tagEnd = InStr(pos + 5, xmlText, ">", vbBinaryCompare)
    If tagEnd = 0 Then Exit Do

    If tagEnd > pos + 6 Then
        attrTime = ExtractXmlAttr(xmlText, pos + 5, tagEnd, "time=")
        If Len(attrTime) = 10 Then
            currentDate = attrTime
            outDateCount = outDateCount + 1
            If outDateCount > dateCap Then
                dateCap = dateCap * 2
                ReDim Preserve outDates(1 To dateCap)
            End If
            outDates(outDateCount) = currentDate
            fxMap.SetValue currentDate & "|EUR", 1#
        ElseIf Len(currentDate) = 10 Then
            attrCcy = UCase$(ExtractXmlAttr(xmlText, pos + 5, tagEnd, "currency="))
            If Len(attrCcy) = 3 Then
                attrRate = ExtractXmlAttr(xmlText, pos + 5, tagEnd, "rate=")
                ' Val() always parses '.' as decimal point regardless of OS locale
                rateVal = Val(attrRate)
                If rateVal > 0# Then
                    fxMap.SetValue currentDate & "|" & attrCcy, rateVal
                    If Not fxLatest.Exists(attrCcy) Then
                        fxLatest.Add attrCcy, rateVal
                    End If
                End If
            End If
        End If
    End If

    pos = InStr(tagEnd + 1, xmlText, "<Cube", vbBinaryCompare)
Loop

If outDateCount > 0 Then
    ReDim Preserve outDates(1 To outDateCount)
End If


End Sub

Private Function ExtractXmlAttr( _
ByRef xmlText As String, _
ByVal spanStart As Long, _
ByVal spanEnd As Long, _
ByVal attrToken As String) As String

Dim pAttr As Long
Dim quoteCh As String
Dim valStart As Long
Dim valEnd As Long

pAttr = InStr(spanStart, xmlText, attrToken, vbBinaryCompare)
If pAttr = 0 Or pAttr >= spanEnd Then Exit Function

valStart = pAttr + Len(attrToken)
If valStart >= spanEnd Then Exit Function

quoteCh = Mid$(xmlText, valStart, 1)
If quoteCh <> "'" And quoteCh <> """" Then Exit Function

valStart = valStart + 1
valEnd = InStr(valStart, xmlText, quoteCh, vbBinaryCompare)
If valEnd > valStart And valEnd <= spanEnd Then
    ExtractXmlAttr = Mid$(xmlText, valStart, valEnd - valStart)
End If


End Function

' =====================================================================
' STEP 4 HELPERS: IN-PLACE 7-COLUMN MATRIX & O(N) EUR NORMALIZATION
' =====================================================================

Private Sub BuildSyntheticOrders( _
ByRef outOrders() As Variant, _
ByRef activeDates() As String, _
ByVal dateCount As Long, _
ByRef basketCcys() As String)

' Columns: 1=InvoiceID, 2=FixingDate, 3=SalesChannel, 4=OrigCCY,
'          5=LocalAmount, 6=ECB_FX_Rate (in-place), 7=NormalizedEUR (in-place)
ReDim outOrders(1 To ORDER_COUNT, 1 To 7)

Dim channels(1 To 4) As String
channels(1) = "B2B-Direct"
channels(2) = "Enterprise-EDI"
channels(3) = "Marketplace-API"
channels(4) = "Retail-POS"

Dim state As Long
Dim i As Long
Dim ccyIdx As Long
Dim dateIdx As Long
Dim baseAmt As Double

state = PRNG_SEED
For i = 1 To ORDER_COUNT
    state = NextLcg(state)
    dateIdx = (state Mod dateCount) + 1&
    ccyIdx = ((state \ 7&) Mod 9&) + 1&

    baseAmt = 25# + CDbl(state Mod 45000) / 100#
    If basketCcys(ccyIdx) = "JPY" Then
        baseAmt = Round(baseAmt * 150#, 0)
    End If

    outOrders(i, 1) = "INV-" & CStr(200000 + i)
    outOrders(i, 2) = activeDates(dateIdx)
    outOrders(i, 3) = channels((state Mod 4&) + 1&)
    outOrders(i, 4) = basketCcys(ccyIdx)
    outOrders(i, 5) = baseAmt
Next i


End Sub

Private Sub NormalizeAndAggregateOrders( _
ByRef ordersMatrix() As Variant, _
ByVal fxMap As dictHandler, _
ByVal fxLatest As dictHandler, _
ByVal ccySlotMap As dictHandler, _
ByRef aggCounts() As Long, _
ByRef aggLocalSum() As Double, _
ByRef aggEurSum() As Double, _
ByRef aggRateSample() As Double, _
ByRef outGrandEur As Double, _
ByRef outExactHits As Long, _
ByRef outFallbackHits As Long)

Dim i As Long
Dim ordDate As String
Dim ccy As String
Dim localAmt As Double
Dim fxRate As Double
Dim eurAmt As Double
Dim vRate As Variant
Dim vSlot As Variant
Dim slot As Long

outGrandEur = 0#
outExactHits = 0&
outFallbackHits = 0&

For i = 1 To ORDER_COUNT
    ordDate = CStr(ordersMatrix(i, 2))
    ccy = CStr(ordersMatrix(i, 4))
    localAmt = CDbl(ordersMatrix(i, 5))

    If fxMap.TryGet(ordDate & "|" & ccy, vRate) Then
        fxRate = CDbl(vRate)
        outExactHits = outExactHits + 1&
    ElseIf fxLatest.TryGet(ccy, vRate) Then
        fxRate = CDbl(vRate)
        outFallbackHits = outFallbackHits + 1&
    Else
        fxRate = 1#
    End If

    ' ECB quotes units of foreign currency per 1 EUR -> EUR = Local / Rate.
    ' Storing full IEEE-754 Double precision in cols 6 & 7 ensures Excel's
    ' status-bar SUM(G19:G50018) matches PORTFOLIO TOTAL (E15) to the cent.
    eurAmt = localAmt / fxRate
    ordersMatrix(i, 6) = fxRate
    ordersMatrix(i, 7) = eurAmt
    outGrandEur = outGrandEur + eurAmt

    If ccySlotMap.TryGet(ccy, vSlot) Then
        slot = CLng(vSlot)
        aggCounts(slot) = aggCounts(slot) + 1&
        aggLocalSum(slot) = aggLocalSum(slot) + localAmt
        aggEurSum(slot) = aggEurSum(slot) + eurAmt
        If aggRateSample(slot) = 0# Then aggRateSample(slot) = fxRate
    End If
Next i


End Sub

' =====================================================================
' OFFLINE FALLBACK GENERATOR (USED ONLY WHEN NO INTERNET ACCESS)
' =====================================================================

Private Function BuildOfflineFallbackFxXml() As String
Dim chunks(0 To 61) As String
Dim d As Long
Dim dt As Date
Dim drift As Double

chunks(0) = "<?xml version='1.0' encoding='UTF-8'?><gesmes:Envelope><Cube>"
dt = DateSerial(2026, 12, 11)

For d = 1 To 60
    drift = Sin(CDbl(d) * 0.15) * 0.012
    chunks(d) = "<Cube time='" & Format$(dt - (d - 1), "yyyy-mm-dd") & "'>" & _
                "<Cube currency='USD' rate='" & ToDotDec(1.054 + drift, 4) & "'/>" & _
                "<Cube currency='JPY' rate='" & ToDotDec(160.25 + (drift * 120#), 2) & "'/>" & _
                "<Cube currency='GBP' rate='" & ToDotDec(0.831 + (drift * 0.4), 4) & "'/>" & _
                "<Cube currency='CHF' rate='" & ToDotDec(0.932 + (drift * 0.3), 4) & "'/>" & _
                "<Cube currency='PLN' rate='" & ToDotDec(4.271 + (drift * 1.5), 4) & "'/>" & _
                "<Cube currency='SEK' rate='" & ToDotDec(11.52 + (drift * 2.1), 4) & "'/>" & _
                "<Cube currency='CAD' rate='" & ToDotDec(1.482 + (drift * 0.8), 4) & "'/>" & _
                "<Cube currency='AUD' rate='" & ToDotDec(1.645 + (drift * 0.9), 4) & "'/>" & _
                "</Cube>"
Next d
chunks(61) = "</Cube></gesmes:Envelope>"

BuildOfflineFallbackFxXml = Join(chunks, vbLf)


End Function

Private Function ToDotDec(ByVal num As Double, ByVal decimals As Long) As String
ToDotDec = Replace$(Format$(Round(num, decimals), "0." & String$(decimals, "0")), ",", ".")
End Function

' =====================================================================
' WORKSHEET DASHBOARD & 50,000-ROW BULK LEDGER RENDERER
' =====================================================================

Private Sub RenderDemo01Report( _
ByVal ws As Worksheet, _
ByVal feedMode As String, _
ByVal xmlChars As Long, _
ByVal dateCount As Long, _
ByVal fxPairCount As Long, _
ByVal qpcFreq As Currency, _
ByVal msFetch As Double, _
ByVal msIo As Double, _
ByVal msIndex As Double, _
ByVal msEtl As Double, _
ByRef ccys() As String, _
ByRef counts() As Long, _
ByRef localSums() As Double, _
ByRef eurSums() As Double, _
ByRef sampleRates() As Double, _
ByVal grandEur As Double, _
ByVal exactHits As Long, _
ByVal fallbackHits As Long, _
ByRef ordersMatrix() As Variant, _
ByVal newestDate As String, _
ByVal oldestDate As String)

Dim t0 As Currency
Dim t1 As Currency
Dim msWriteback As Double
Dim lastLedgerRow As Long

lastLedgerRow = 18& + ORDER_COUNT

' 1. Single-block 350,000-cell writeback (A19:G50018) timed independently
QueryPerformanceCounter t0
ws.Range("A19").Resize(ORDER_COUNT, 7).Value2 = ordersMatrix
QueryPerformanceCounter t1
msWriteback = ElapsedMs(t0, t1, qpcFreq)

' Release ~11 MB RAM array immediately after bulk grid transfer
Erase ordersMatrix

' 2. Build Top Executive Dashboard & Ledger Header (Rows 1..18)
Dim topArr(1 To 18, 1 To 7) As Variant

topArr(1, 1) = "VBA-ZeroCOM-Core - Demo 01: Live ECB EuroFX Multi-Currency ETL"
topArr(2, 1) = "Data Source:"
topArr(2, 2) = feedMode & " | Window: " & oldestDate & " to " & newestDate & " (" & dateCount & " fixing days)"
topArr(3, 1) = "Pipeline Telemetry:"
topArr(3, 2) = "HTTP Fetch: " & Format$(msFetch, "0.0") & " ms | Win32 UTF-8 Cache (" & _
               Format$(xmlChars, "#,##0") & " chars): " & Format$(msIo, "0.0") & " ms | Zero-COM XML Parse+Index (" & _
               Format$(fxPairCount, "#,##0") & " FX pairs): " & Format$(msIndex, "0.0") & " ms | 50k EUR Join+Group: " & _
               Format$(msEtl, "0.0") & " ms | 50k Grid Writeback (350k cells): " & Format$(msWriteback, "0.0") & " ms"

' Table 1: Aggregated Currency Exposure (Rows 5..15)
topArr(5, 1) = "Currency"
topArr(5, 2) = "Orders"
topArr(5, 3) = "Gross Local Amount"
topArr(5, 4) = "Sample ECB Fixing"
topArr(5, 5) = "Normalized EUR Total"
topArr(5, 6) = "Portfolio Share"
topArr(5, 7) = "Avg Order (EUR)"

Dim i As Long
Dim R As Long
Dim totalOrders As Long
For i = 1 To 9
    R = 5 + i
    topArr(R, 1) = ccys(i)
    topArr(R, 2) = counts(i)
    topArr(R, 3) = localSums(i)
    topArr(R, 4) = sampleRates(i)
    topArr(R, 5) = eurSums(i)
    topArr(R, 6) = IIf(grandEur > 0#, eurSums(i) / grandEur, 0#)
    topArr(R, 7) = IIf(counts(i) > 0&, eurSums(i) / CDbl(counts(i)), 0#)
    totalOrders = totalOrders + counts(i)
Next i

topArr(15, 1) = "PORTFOLIO TOTAL (EUR)"
topArr(15, 2) = totalOrders
topArr(15, 3) = "-"
topArr(15, 4) = "Exact=" & Format$(exactHits, "#,##0") & " / Fallback=" & fallbackHits
topArr(15, 5) = grandEur
topArr(15, 6) = 1#
topArr(15, 7) = IIf(totalOrders > 0&, grandEur / CDbl(totalOrders), 0#)

' Table 2 Header: Full 50,000-Record Normalized Ledger (Rows 17..50018)
topArr(17, 1) = "Full Normalized Transaction Ledger (" & Format$(ORDER_COUNT, "#,##0") & " records dumped via single-block Value2)"
topArr(18, 1) = "Invoice ID"
topArr(18, 2) = "Fixing Date"
topArr(18, 3) = "Sales Channel"
topArr(18, 4) = "Orig CCY"
topArr(18, 5) = "Local Amount"
topArr(18, 6) = "ECB FX Rate"
topArr(18, 7) = "Normalized (EUR)"

ws.Range("A1").Resize(18, 7).Value2 = topArr

' 3. Range-Scoped Styling (avoids formatting all 17 billion worksheet cells)
With ws.Range("A1:G" & CStr(lastLedgerRow)).Font
    .Name = "Segoe UI"
    .Size = 10
End With
ws.Range("A1").Font.Size = 14
ws.Range("A1").Font.Bold = True
ws.Range("A2:A3").Font.Bold = True
ws.Range("A17").Font.Bold = True

FormatHeaderRow ws.Range("A5:G5")
ws.Range("A15:G15").Font.Bold = True
ws.Range("A15:G15").Interior.Color = RGB(230, 244, 234)
FormatHeaderRow ws.Range("A18:G18")

ws.Range("B6:B15").NumberFormat = "#,##0"
ws.Range("C6:C14").NumberFormat = "#,##0.00"
ws.Range("D6:D14").NumberFormat = "0.0000"
ws.Range("E6:E15").NumberFormat = "#,##0.00"
ws.Range("F6:F15").NumberFormat = "0.0%"
ws.Range("G6:G15").NumberFormat = "#,##0.00"

ws.Range("B19:B" & CStr(lastLedgerRow)).NumberFormat = "@"
ws.Range("E19:E" & CStr(lastLedgerRow)).NumberFormat = "#,##0.00"
ws.Range("F19:F" & CStr(lastLedgerRow)).NumberFormat = "0.0000"
ws.Range("G19:G" & CStr(lastLedgerRow)).NumberFormat = "#,##0.00"

ws.Range("A18:G" & CStr(lastLedgerRow)).AutoFilter

' Cap AutoFit strictly to A5:G50 to avoid 50,000-row GDI font scan penalty
Dim c As Long
ws.Range("A5:G50").Columns.AutoFit
For c = 1 To 7
    ws.Columns(c).ColumnWidth = ws.Columns(c).ColumnWidth + 3
Next c


End Sub

' =====================================================================
' STANDALONE HELPERS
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
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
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

