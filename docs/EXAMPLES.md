# End-to-End Production Examples (`VBA-ZeroCOM-Core`)

This guide provides complete, compilable production patterns demonstrating how [`dictHandler.cls`](API_DictHandler.md), [`FileHandler.bas`](API_FileHandler.md), and [`NetHandler.bas`](API_NetHandler.md) operate together in high-volume, Zero-COM VBA pipelines.

All worksheet examples enforce:

* **100% In-Memory Array Processing:** Zero cell-by-cell (`Range.Cells` / `Offset`) iteration; ranges are captured once via `.Value2` into 2D `Variant` arrays and written back in a single block operation.
* **Explicit Workbook Context:** Procedures accept an explicit `targetWb As Workbook` parameter (defaulting safely to `ActiveWorkbook`) so they execute identically inside standalone `.xlsm` workbooks or compiled `.xlam` add-ins without `ThisWorkbook` sheet-lookup failures.
* **Deterministic Environment & Non-Reentrant Cleanup:** Excel calculation/screen states and sensitive `BSTR` buffers are always restored or scrubbed inside `Cleanup:` blocks that explicitly execute `On Error GoTo 0` before propagating exceptions.

---

## Index

1. [**In-Memory Hash Join (`Orders` x `Products`)**](#example-1-in-memory-hash-join) — `dictHandler` ($O(n + m)$ lookup enrichment)
2. [**Order-Preserving Deduplication**](#example-2-order-preserving-2d-dataset-deduplication) — `dictHandler` (single-pass duplicate filtering)
3. [**Single-Pass Multi-Metric Aggregation (`GROUP BY`)**](#example-3-single-pass-multi-metric-aggregation) — `dictHandler` (index-mapped accumulators without array re-boxing)
4. [**Unicode Batch CSV Consolidation on Synced OneDrive Paths**](#example-4-unicode-batch-csv-consolidation-on-onedrive-paths) — `FileHandler` (`ResolveLocalPathIO` + `ListFilesIO` + `StreamReadUTF8IO` + `StreamWriteUTF8IO`)
5. [**Authenticated REST Pipeline & Binary Multipart Upload**](#example-5-authenticated-rest-pipeline-and-binary-multipart-upload) — `NetHandler` + `dictHandler` + `FileHandler` (Bearer auth, LUT URL encoding, multipart upload, and `SecureWipeString`)

---

## Example 1: In-Memory Hash Join

### Scenario

Enrich an `Orders` worksheet (`OrderID | SKU | Qty`) with `ProductName` and `UnitPrice` from a `Products` master table (`SKU | ProductName | UnitPrice`) and compute `LineTotal`, avoiding slow `VLOOKUP`/`XLOOKUP` recalculation chains across $>100\text{k}$ rows.

### Implementation

```vb
Option Explicit

Public Sub JoinOrdersToProducts_BySku(Optional ByVal targetWb As Workbook = Nothing)
    Dim prevScreen As Boolean
    Dim prevCalc As XlCalculation
    Dim prevAlerts As Boolean
    Dim errNum As Long
    Dim errDesc As String

    prevScreen = Application.ScreenUpdating
    prevCalc = Application.Calculation
    prevAlerts = Application.DisplayAlerts

    On Error GoTo EH

    If targetWb Is Nothing Then Set targetWb = ActiveWorkbook
    If targetWb Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.DisplayAlerts = False

    Dim wsProducts As Worksheet
    Dim wsOrders As Worksheet
    Set wsProducts = targetWb.Worksheets("Products")
    Set wsOrders = targetWb.Worksheets("Orders")

    Dim lastProdRow As Long
    Dim lastOrderRow As Long
    lastProdRow = wsProducts.Cells(wsProducts.Rows.Count, 1).End(xlUp).Row
    lastOrderRow = wsOrders.Cells(wsOrders.Rows.Count, 1).End(xlUp).Row
    If lastProdRow < 2 Or lastOrderRow < 2 Then GoTo Cleanup

    ' 1. Capture both tables into 2D RAM arrays (1-based)
    Dim arrProd As Variant
    Dim arrOrders As Variant
    arrProd = wsProducts.Range(wsProducts.Cells(1, 1), wsProducts.Cells(lastProdRow, 3)).Value2
    arrOrders = wsOrders.Range(wsOrders.Cells(1, 1), wsOrders.Cells(lastOrderRow, 3)).Value2

    ' 2. Build SKU -> Product row index hash map in O(n)
    Dim skuIndex As New dictHandler
    Dim r As Long
    Dim skuKey As String

    For r = 2 To UBound(arrProd, 1)
        skuKey = UCase$(Trim$(CStr(arrProd(r, 1))))
        If Len(skuKey) > 0 Then
            skuIndex.SetValue skuKey, r
        End If
    Next r

    ' 3. Probe hash map in O(m) using non-throwing TryGet
    Dim arrOut() As Variant
    Dim prodRowVar As Variant
    Dim prodRow As Long
    Dim unitPrice As Double
    Dim qty As Double

    ReDim arrOut(1 To UBound(arrOrders, 1), 1 To 3)
    arrOut(1, 1) = "ProductName"
    arrOut(1, 2) = "UnitPrice"
    arrOut(1, 3) = "LineTotal"

    For r = 2 To UBound(arrOrders, 1)
        skuKey = UCase$(Trim$(CStr(arrOrders(r, 2))))
        If Len(skuKey) > 0 And skuIndex.TryGet(skuKey, prodRowVar) Then
            prodRow = CLng(prodRowVar)
            unitPrice = Val(arrProd(prodRow, 3))
            qty = Val(arrOrders(r, 3))

            arrOut(r, 1) = arrProd(prodRow, 2)
            arrOut(r, 2) = unitPrice
            arrOut(r, 3) = qty * unitPrice
        Else
            arrOut(r, 1) = "UNMATCHED_SKU"
            arrOut(r, 2) = Empty
            arrOut(r, 3) = Empty
        End If
    Next r

    ' 4. Single-block writeback to columns D:F
    wsOrders.Cells(1, 4).Resize(UBound(arrOut, 1), 3).Value2 = arrOut

Cleanup:
    On Error GoTo 0
    Application.DisplayAlerts = prevAlerts
    Application.Calculation = prevCalc
    Application.ScreenUpdating = prevScreen
    If errNum <> 0 Then
        Err.Raise errNum, "JoinOrdersToProducts_BySku", errDesc
    End If
    Exit Sub

EH:
    errNum = Err.Number
    errDesc = Err.Description
    Resume Cleanup
End Sub
```

### Engineering Notes

* **Complexity:** $O(n + m)$ average time, where $n$ is `Products` row count and $m$ is `Orders` row count, versus $O(n \times m)$ for unsorted linear scans.
* **Memory:** Storing the integer row index `r` inside `skuIndex` instead of duplicating row sub-arrays keeps dictionary payload overhead minimal (`16` bytes per `Variant` slot).
* **When to Avoid:** If `Products` has duplicate SKUs requiring one-to-many cartesian expansion, store a collection of row indices or pre-aggregate `Products` first.

---

## Example 2: Order-Preserving 2D Dataset Deduplication

### Scenario

Filter a raw staging sheet (`RawImport`) down to unique records based on a composite key (`Brand | Reference`), preserving the exact first-seen row order and writing the compacted dataset to `CleanImport`.

### Implementation

```vb
Option Explicit

Public Sub DeduplicateCompositeKey( _
    ByVal wsSource As Worksheet, _
    ByVal wsDest As Worksheet, _
    ByVal colKeyA As Long, _
    ByVal colKeyB As Long)

    Dim prevScreen As Boolean
    Dim prevCalc As XlCalculation
    Dim errNum As Long
    Dim errDesc As String

    prevScreen = Application.ScreenUpdating
    prevCalc = Application.Calculation

    On Error GoTo EH

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Dim lastRow As Long
    Dim lastCol As Long
    lastRow = wsSource.Cells(wsSource.Rows.Count, colKeyA).End(xlUp).Row
    lastCol = wsSource.Cells(1, wsSource.Columns.Count).End(xlToLeft).Column
    If lastRow < 2 Or lastCol < 1 Then GoTo Cleanup

    Dim srcData As Variant
    srcData = wsSource.Range(wsSource.Cells(1, 1), wsSource.Cells(lastRow, lastCol)).Value2

    Dim seenKeys As New dictHandler
    Dim keepRows() As Long
    Dim keepCount As Long
    Dim r As Long
    Dim c As Long
    Dim compositeKey As String

    ReDim keepRows(1 To lastRow)
    keepCount = 1
    keepRows(1) = 1 ' Always retain header row

    For r = 2 To lastRow
        compositeKey = UCase$(Trim$(CStr(srcData(r, colKeyA)))) & "|" & _
                       UCase$(Trim$(CStr(srcData(r, colKeyB))))

        If compositeKey <> "|" Then
            If Not seenKeys.Exists(compositeKey) Then
                seenKeys.Add compositeKey, True
                keepCount = keepCount + 1
                keepRows(keepCount) = r
            End If
        End If
    Next r

    ' Materialize compacted 2D output matrix sized strictly to unique rows
    Dim outData() As Variant
    Dim srcRow As Long
    ReDim outData(1 To keepCount, 1 To lastCol)

    For r = 1 To keepCount
        srcRow = keepRows(r)
        For c = 1 To lastCol
            outData(r, c) = srcData(srcRow, c)
        Next c
    Next r

    wsDest.Cells.ClearContents
    wsDest.Cells(1, 1).Resize(keepCount, lastCol).Value2 = outData

Cleanup:
    On Error GoTo 0
    Application.Calculation = prevCalc
    Application.ScreenUpdating = prevScreen
    If errNum <> 0 Then
        Err.Raise errNum, "DeduplicateCompositeKey", errDesc
    End If
    Exit Sub

EH:
    errNum = Err.Number
    errDesc = Err.Description
    Resume Cleanup
End Sub
```

### Engineering Notes

* **Complexity:** $O(n \times c)$ time where $n$ is input rows and $c$ is column count; $O(u)$ hash map entries where $u \le n$ is unique key count.
* **Delimiter Safety:** Always join multi-column keys with an unambiguous separator (`"|"` or `vbNullChar`) so `("AB", "C")` never collides with `("A", "BC")`.

---

## Example 3: Single-Pass Multi-Metric Aggregation

### Scenario

Aggregate transaction rows (`Category | Units | NetAmount`) to compute `OrderCount`, `TotalUnits`, and `TotalRevenue` per category in a single pass.

### Architectural Optimization

Storing a small `Variant()` array inside a dictionary for every group forces VBA to copy the array out and back on every update. Instead, map each `Category` key to its **row slot index** inside a preallocated 2D output buffer (`workspace`) and mutate accumulators directly in place.

### Implementation

```vb
Option Explicit

Public Function AggregateByCategoryInMemory(ByRef txData As Variant) As Variant
    ' Expects 1-based 2D array txData(1 To N, 1 To 3):
    '   Col 1: Category | Col 2: Units | Col 3: NetAmount
    ' Returns 1-based 2D summary array with headers in row 1.

    Dim rowIndexMap As New dictHandler
    Dim maxGroups As Long
    Dim r As Long
    Dim groupCount As Long
    Dim slotVar As Variant
    Dim slotIdx As Long
    Dim catKey As String

    maxGroups = UBound(txData, 1)
    Dim workspace() As Variant
    ReDim workspace(1 To maxGroups, 1 To 4)

    workspace(1, 1) = "Category"
    workspace(1, 2) = "TxCount"
    workspace(1, 3) = "TotalUnits"
    workspace(1, 4) = "TotalRevenue"
    groupCount = 1

    For r = 2 To UBound(txData, 1)
        catKey = Trim$(CStr(txData(r, 1)))
        If Len(catKey) > 0 Then
            If rowIndexMap.TryGet(catKey, slotVar) Then
                slotIdx = CLng(slotVar)
            Else
                groupCount = groupCount + 1
                slotIdx = groupCount
                rowIndexMap.Add catKey, slotIdx
                workspace(slotIdx, 1) = catKey
                workspace(slotIdx, 2) = 0&
                workspace(slotIdx, 3) = 0#
                workspace(slotIdx, 4) = 0#
            End If

            workspace(slotIdx, 2) = CLng(workspace(slotIdx, 2)) + 1&
            workspace(slotIdx, 3) = CDbl(workspace(slotIdx, 3)) + Val(txData(r, 2))
            workspace(slotIdx, 4) = CDbl(workspace(slotIdx, 4)) + Val(txData(r, 3))
        End If
    Next r

    ' Trim unused tail rows into final compact result
    Dim finalResult() As Variant
    Dim c As Long
    ReDim finalResult(1 To groupCount, 1 To 4)

    For r = 1 To groupCount
        For c = 1 To 4
            finalResult(r, c) = workspace(r, c)
        Next c
    Next r

    AggregateByCategoryInMemory = finalResult
End Function
```

### Engineering Notes

* **Complexity:** $O(n)$ single pass with **zero intermediate array copies** during accumulation.
* **Determinism:** Output groups appear in exact first-seen order across both 32-bit and 64-bit Excel.

---

## Example 4: Unicode Batch CSV Consolidation on OneDrive Paths

### Scenario

A workbook stored in a synced OneDrive folder needs to scan an `incoming` subfolder (containing filenames with non-ASCII Unicode characters such as `catálogo_otoño.csv` or `データ_01.csv`), merge all UTF-8 CSV payloads (even if one of the CSVs is currently open in Excel), write a clean UTF-8 BOM-less master file to `processed\consolidated_utf8.csv`, and strip any Windows *Mark of the Web* stream.

### Implementation

```vb
Option Explicit

Public Function ConsolidateUtf8CsvBatch(ByVal hostWb As Workbook) As Long
    ' Returns the number of UTF-8 CSV files consolidated.
    Dim baseDir As String
    Dim incomingDir As String
    Dim outputDir As String
    Dim outputFile As String
    Dim fileList As Variant
    Dim i As Long
    Dim rawCsv As String
    Dim bodySlice As String
    Dim firstLineEnd As Long
    Dim mergedChunks() As String
    Dim chunkCount As Long
    Dim finalPayload As String
    Dim errNum As Long
    Dim errSrc As String
    Dim errDesc As String

    On Error GoTo EH

    If hostWb Is Nothing Then Exit Function

    ' 1. Resolve OneDrive https:// URL to local disk path
    baseDir = FileHandler.ResolveLocalPathIO(hostWb.Path)
    If Len(baseDir) = 0 Or Left$(LCase$(baseDir), 4) = "http" Then
        Err.Raise 75, "ConsolidateUtf8CsvBatch", "Unable to resolve local disk path for workbook."
    End If

    incomingDir = baseDir & "\incoming"
    outputDir = baseDir & "\processed"
    outputFile = outputDir & "\consolidated_utf8.csv"

    If Not FileHandler.FolderExistsIO(incomingDir) Then Exit Function
    If Not FileHandler.FolderCreateIO(outputDir) Then
        Err.Raise 75, "ConsolidateUtf8CsvBatch", "Unable to create output directory: " & outputDir
    End If

    ' 2. Enumerate *.csv files with full UTF-16 filename fidelity
    fileList = FileHandler.ListFilesIO(incomingDir, "*.csv", includeSubfolders:=True)
    If UBound(fileList) < LBound(fileList) Then Exit Function

    ReDim mergedChunks(0 To UBound(fileList))
    chunkCount = 0

    For i = LBound(fileList) To UBound(fileList)
        FileHandler.UnblockLocalFile CStr(fileList(i))
        rawCsv = FileHandler.StreamReadUTF8IO(CStr(fileList(i)))

        ' Strip UTF-8 BOM character (&HFEFF) if present in source file
        If Len(rawCsv) > 0 Then
            If AscW(Left$(rawCsv, 1)) = &HFEFF Then
                rawCsv = Mid$(rawCsv, 2)
            End If
        End If

        If Len(rawCsv) > 0 Then
            If chunkCount = 0 Then
                ' Keep header from the first non-empty file
                mergedChunks(chunkCount) = TrimTrailingCrLf(rawCsv)
                chunkCount = chunkCount + 1
            Else
                ' Skip header line on subsequent files
                firstLineEnd = InStr(1, rawCsv, vbLf, vbBinaryCompare)
                If firstLineEnd > 0 And firstLineEnd < Len(rawCsv) Then
                    bodySlice = TrimTrailingCrLf(Mid$(rawCsv, firstLineEnd + 1))
                    If Len(bodySlice) > 0 Then
                        mergedChunks(chunkCount) = bodySlice
                        chunkCount = chunkCount + 1
                    End If
                End If
            End If
        End If
    Next i

    If chunkCount > 0 Then
        ReDim Preserve mergedChunks(0 To chunkCount - 1)
        finalPayload = Join(mergedChunks, vbCrLf) & vbCrLf
        FileHandler.StreamWriteUTF8IO outputFile, finalPayload, includeBOM:=False
        ConsolidateUtf8CsvBatch = chunkCount
    End If

Cleanup:
    On Error GoTo 0
    Erase mergedChunks
    finalPayload = vbNullString
    If errNum <> 0 Then
        Err.Raise errNum, errSrc, errDesc
    End If
    Exit Function

EH:
    errNum = Err.Number
    errSrc = IIf(Len(Err.Source) > 0, Err.Source, "ConsolidateUtf8CsvBatch")
    errDesc = Err.Description
    Resume Cleanup
End Function

Private Function TrimTrailingCrLf(ByVal textIn As String) As String
    Dim n As Long
    n = Len(textIn)
    Do While n > 0
        Select Case Mid$(textIn, n, 1)
            Case vbCr, vbLf
                n = n - 1
            Case Else
                Exit Do
        End Select
    Loop
    If n > 0 Then TrimTrailingCrLf = Left$(textIn, n)
End Function
```

### Engineering Notes

* **Zero ANSI Path Corruption & Concurrent Read Sharing:** Because `ListFilesIO` (`FindFirstFileW`) and `StreamReadUTF8IO` (`CreateFileW` with `FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE`) operate on native UTF-16 pointers, files named in Japanese, Cyrillic, Greek, or accented Latin scripts open cleanly even while open in Excel.
* **Memory Ceiling:** `Join(mergedChunks, vbCrLf)` allocates a single contiguous string in $O(N)$ total bytes rather than quadratic `finalPayload = finalPayload & ...` concatenation. Keep total batch size below ~250 MB on 32-bit Office.

---

## Example 5: Authenticated REST Pipeline and Binary Multipart Upload

### Scenario

Authenticate against an HTTPS REST service using a Bearer token stored transiently in RAM, query active batch metadata using RFC 3986 UTF-8 percent-encoding, upload a local binary `.xlsx` or `.csv` report via `multipart/form-data` alongside metadata fields, download a PDF audit receipt, and physically wipe the API token from process memory upon completion or failure.

### Implementation

```vb
Option Explicit

Public Function SyncBatchReportToApi( _
    ByVal apiBaseUrl As String, _
    ByRef bearerToken As String, _
    ByVal localReportPath As String, _
    ByVal receiptPdfPath As String) As Boolean

    Dim authHeaders As New dictHandler
    Dim formFields As New dictHandler
    Dim authHeaderValue As String
    Dim queryUrl As String
    Dim statusJson As String
    Dim uploadResp As String

    On Error GoTo Cleanup

    If Len(bearerToken) = 0 Then Exit Function
    If Not FileHandler.FileExistsIO(FileHandler.ResolveLocalPathIO(localReportPath)) Then Exit Function

    ' 1. Build Authorization header without persisting secrets to disk
    authHeaderValue = "Bearer " & bearerToken
    authHeaders.Add "Authorization", authHeaderValue
    authHeaders.Add "X-Client-Version", "VBA-ZeroCOM-Core/2.4"

    ' 2. Pre-flight status check with zero-allocation UTF-8 URL encoding
    queryUrl = apiBaseUrl & "/v1/batches/status?scope=" & _
               NetHandler.URLEncodeUTF8("inventory:eu-west/2026")

    statusJson = NetHandler.HttpGetTextNet(queryUrl, useAnsi:=False, customHeaders:=authHeaders)
    If InStr(1, statusJson, """error"":", vbBinaryCompare) > 0 Then
        GoTo Cleanup
    End If

    ' 3. Binary-safe multipart/form-data upload (single Byte() buffer, zero UTF-16 corruption)
    formFields.Add "environment", "production"
    formFields.Add "checksum_mode", "sha256"

    uploadResp = NetHandler.HttpUploadNet( _
        urlPath:=apiBaseUrl & "/v1/batches/upload", _
        fieldName:="batch_file", _
        fileData:=localReportPath, _
        isRawContent:=False, _
        extraParams:=formFields, _
        fileMimeType:="application/octet-stream", _
        includeAjaxHeader:=False)

    If Len(uploadResp) = 0 Then GoTo Cleanup

    ' 4. Download binary PDF receipt reusing persistent TLS session & auth headers
    If Not NetHandler.HttpDownloadFileNet( _
        urlPath:=apiBaseUrl & "/v1/batches/latest-receipt.pdf", _
        localPath:=receiptPdfPath, _
        customHeaders:=authHeaders) Then
        GoTo Cleanup
    End If

    SyncBatchReportToApi = True

Cleanup:
    On Error GoTo 0
    ' 5. Mandatory RAM & session hygiene (executes on both success and error paths)
    authHeaders.Clear
    formFields.Clear

    ' Pass variables directly ByRef (NEVER wrap in parentheses)
    FileHandler.SecureWipeString authHeaderValue
    FileHandler.SecureWipeString bearerToken

    NetHandler.HttpResetSessionNet
End Function
```

### Engineering Notes

* **Physical Memory Hygiene:** `SecureWipeString` zeroes the UTF-16 `BSTR` buffers of both `authHeaderValue` and caller-supplied `bearerToken` via `RtlFillMemory` before releasing them, and `HttpResetSessionNet` purges session cookies and sockets.
* **Binary Integrity:** Passing `fileMimeType:="application/octet-stream"` (or `"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"`) in `HttpUploadNet` streams raw bytes from `FileHandler.StreamReadBinaryIO` directly into the multipart `Byte()` payload without corrupting compressed `.xlsx` / `.zip` headers.