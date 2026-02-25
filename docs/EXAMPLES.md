# Practical integration examples

## Example 1 — In-memory indexing for large worksheet joins

When two worksheets need to be joined by a key (for example, `SKU`, `CustomerID`, or `OrderID`), a nested-loop approach becomes expensive at large row counts. If each row in sheet B scans all rows in sheet A, the amount of work grows quadratically.

A more scalable pattern is to read both sheets into `Variant` arrays, build an in-memory index from the first dataset using `dictHandler`, and then probe that index for each row in the second dataset using `TryGet`. This avoids repeated worksheet access during the join and keeps lookup logic explicit.

This pattern is appropriate here because `dictHandler` provides String-key lookups and supports a `TryGet` flow that avoids raising an error when a key is missing.

### Complete VBA example

```vb
Option Explicit

' Example scenario:
' - Sheet "Products" contains a master list by SKU
' - Sheet "Orders" contains transaction rows that need product attributes
'
' Products layout (starting row 2):
'   A = SKU
'   B = ProductName
'   C = UnitPrice
'
' Orders layout (starting row 2):
'   A = OrderID
'   B = SKU
'   C = Qty
'
' Output written to Orders columns D:F:
'   D = ProductName (matched)
'   E = UnitPrice (matched)
'   F = JoinStatus ("MATCH" / "NOT_FOUND" / "BLANK_SKU" / "ERROR_SKU")

Public Sub JoinOrdersToProducts_BySku()
    Dim wsProducts As Worksheet
    Dim wsOrders As Worksheet

    Dim prevScreenUpdating As Boolean
    Dim prevCalculation As XlCalculation

    Dim errNumber As Long
    Dim errSource As String
    Dim errDescription As String

    Dim lastRowProducts As Long
    Dim lastRowOrders As Long

    Dim arrProducts As Variant
    Dim arrOrders As Variant
    Dim arrOutput As Variant

    Dim productIndex As dictHandler

    Dim r As Long
    Dim productSku As String
    Dim lookupSku As String

    Dim productRowIndex As Long
    Dim matchedProductRow As Long

    Dim hitValue As Variant
    Dim rawSku As Variant

    prevScreenUpdating = Application.ScreenUpdating
    prevCalculation = Application.Calculation

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    On Error GoTo CleanExit

    Set wsProducts = ThisWorkbook.Worksheets("Products")
    Set wsOrders = ThisWorkbook.Worksheets("Orders")

    lastRowProducts = wsProducts.Cells(wsProducts.Rows.Count, "A").End(xlUp).Row
    lastRowOrders = wsOrders.Cells(wsOrders.Rows.Count, "B").End(xlUp).Row

    ' Nothing to do if either dataset has no data rows.
    If lastRowProducts < 2 Or lastRowOrders < 2 Then GoTo CleanExit

    ' Read worksheet ranges into memory (single read per dataset).
    arrProducts = wsProducts.Range("A2:C" & lastRowProducts).Value2
    arrOrders = wsOrders.Range("A2:C" & lastRowOrders).Value2

    Set productIndex = New dictHandler

    ' Build index from Products:
    ' Key   = SKU (String)
    ' Value = row index in arrProducts (Long stored as Variant)
    '
    ' SetValue is used so duplicate SKUs are handled deterministically
    ' (later row overwrites earlier row).
    For r = 1 To UBound(arrProducts, 1)
        rawSku = arrProducts(r, 1)

        If IsError(rawSku) Then
            productSku = vbNullString
        Else
            productSku = CStr(rawSku)
        End If

        If Len(productSku) > 0 Then
            productRowIndex = r
            productIndex.SetValue productSku, productRowIndex
        End If
    Next r

    ' Prepare output array for Orders rows, columns D:F (3 columns).
    ReDim arrOutput(1 To UBound(arrOrders, 1), 1 To 3)

    For r = 1 To UBound(arrOrders, 1)
        rawSku = arrOrders(r, 2)  ' Orders column B = SKU

        If IsError(rawSku) Then
            arrOutput(r, 1) = vbNullString
            arrOutput(r, 2) = Empty
            arrOutput(r, 3) = "ERROR_SKU"
        Else
            lookupSku = CStr(rawSku)

            If Len(lookupSku) = 0 Then
                arrOutput(r, 1) = vbNullString
                arrOutput(r, 2) = Empty
                arrOutput(r, 3) = "BLANK_SKU"
            ElseIf productIndex.TryGet(lookupSku, hitValue) Then
                ' hitValue contains the row index stored in productIndex.
                matchedProductRow = CLng(hitValue)

                arrOutput(r, 1) = arrProducts(matchedProductRow, 2) ' ProductName
                arrOutput(r, 2) = arrProducts(matchedProductRow, 3) ' UnitPrice
                arrOutput(r, 3) = "MATCH"
            Else
                arrOutput(r, 1) = vbNullString
                arrOutput(r, 2) = Empty
                arrOutput(r, 3) = "NOT_FOUND"
            End If
        End If
    Next r

    ' Write results back in one batch to Orders!D2:F...
    wsOrders.Range("D2").Resize(UBound(arrOutput, 1), UBound(arrOutput, 2)).Value2 = arrOutput

CleanExit:
    If Err.Number <> 0 Then
        errNumber = Err.Number
        errSource = Err.Source
        errDescription = Err.Description
    End If

    Application.ScreenUpdating = prevScreenUpdating
    Application.Calculation = prevCalculation

    If errNumber <> 0 Then
        Err.Raise errNumber, errSource, errDescription
    End If
End Sub
```

### Complexity discussion

A naive nested-loop join compares every order row against every product row, which is approximately `O(n * m)`. If both worksheets are large (for example, 200k+ rows each), that cost grows quickly.

The indexed approach separates the work into two main passes:

1. Build index from dataset A: `O(n)`
2. Probe index for dataset B: `O(m)`

The expected join behavior is therefore `O(n) + O(m)`, plus hashing work for each insert/lookup. Because the keys are Strings, hashing is `O(k)`, where `k` is key length. Very long keys can increase total cost even when row counts stay the same.

The trade-off is memory usage: both datasets and the index coexist in memory during processing. This is usually acceptable when avoiding quadratic scans is more important than minimizing memory consumption.

### When to avoid this pattern

Use a simpler approach when the indexing overhead is not justified:

1. Small datasets, where straightforward code is easier to read and maintain.
2. Non-String join keys if they are not normalized or encoded to String first.
3. Extremely long keys, where hashing cost and key storage size become a significant part of runtime.

## Example 2 — High-volume grouping and aggregation

For large transaction datasets, repeated rescans (for example, counting and summing per customer by searching the full dataset for each `CustomerID`) become expensive quickly. A more efficient approach is to process the rows once and maintain an in-memory aggregation table keyed by customer identifier.

In this pattern, `dictHandler` is used as the aggregation structure. Each key is a `CustomerID` (`String`), and each value is a small accumulator stored as a 2-element `Variant` array:

- element `0` = transaction count (`Long`)
- element `1` = total amount (`Double`)

`SetValue` provides the upsert behavior for both new and existing customers, and `TryGet` allows safe reads when a customer has not been seen yet.

### Complete VBA example

```vb
Option Explicit

' Simulated input schema (2D Variant array):
'   Column 1 = CustomerID (String)
'   Column 2 = Amount (Double)
'
' This example avoids worksheet objects and uses in-memory arrays only.
' It is suitable for large datasets (e.g., 300k+ rows) where a single-pass
' aggregation is preferable to repeated scans.

Public Sub AggregateTransactionsByCustomer()
    Const ROW_COUNT As Long = 300000
    Const CUSTOMER_POOL As Long = 50000

    Dim arrTransactions() As Variant
    Dim customerAgg As dictHandler
    Dim keys As Variant
    Dim arrSummary() As Variant

    Dim r As Long
    Dim summaryRow As Long

    Dim customerId As String
    Dim rawCustomerId As Variant
    Dim rawAmount As Variant
    Dim amountValue As Double

    Dim hitValue As Variant
    Dim acc As Variant

    ' Build a simulated dataset in memory.
    ' In production code, this array could come from a file parser,
    ' API response normalization, or an Excel range read.
    BuildSimulatedTransactions arrTransactions, ROW_COUNT, CUSTOMER_POOL

    Set customerAgg = New dictHandler

    ' Single-pass aggregation:
    ' - TryGet current accumulator for customer
    ' - Update count and sum if present
    ' - Otherwise initialize accumulator
    For r = 1 To UBound(arrTransactions, 1)
        rawCustomerId = arrTransactions(r, 1)
        rawAmount = arrTransactions(r, 2)

        ' Defensive validation for Variant inputs.
        If IsError(rawCustomerId) Then GoTo NextRow
        If IsError(rawAmount) Then GoTo NextRow
        If IsNull(rawCustomerId) Then GoTo NextRow
        If IsNull(rawAmount) Then GoTo NextRow

        customerId = CStr(rawCustomerId)
        If Len(customerId) = 0 Then GoTo NextRow

        amountValue = CDbl(rawAmount)

        If customerAgg.TryGet(customerId, hitValue) Then
            ' hitValue contains a 2-element Variant array:
            '   (0) Count As Long
            '   (1) Sum As Double
            acc = hitValue
            acc(0) = CLng(acc(0)) + 1
            acc(1) = CDbl(acc(1)) + amountValue
            customerAgg.SetValue customerId, acc
        Else
            acc = Array(1&, amountValue)
            customerAgg.SetValue customerId, acc
        End If

NextRow:
    Next r

    ' Materialize results into a dense 2D array for downstream use.
    ' Columns:
    '   1 = CustomerID
    '   2 = TransactionCount
    '   3 = TotalAmount
    keys = customerAgg.Keys

    If customerAgg.Count = 0 Then
        Debug.Print "No valid transactions to aggregate."
        Exit Sub
    End If

    ReDim arrSummary(1 To customerAgg.Count, 1 To 3)

    For r = LBound(keys) To UBound(keys)
        summaryRow = summaryRow + 1

        customerId = CStr(keys(r))
        If customerAgg.TryGet(customerId, hitValue) Then
            acc = hitValue

            arrSummary(summaryRow, 1) = customerId
            arrSummary(summaryRow, 2) = CLng(acc(0))
            arrSummary(summaryRow, 3) = CDbl(acc(1))
        End If
    Next r

    ' Example output: print a few rows to the Immediate Window.
    Debug.Print "Unique customers:"; customerAgg.Count
    PrintSummaryPreview arrSummary, 10
End Sub

Private Sub BuildSimulatedTransactions(ByRef arrTransactions() As Variant, _
                                       ByVal rowCount As Long, _
                                       ByVal customerPool As Long)
    Dim r As Long
    Dim customerNumber As Long
    Dim amountValue As Double

    ReDim arrTransactions(1 To rowCount, 1 To 2)

    For r = 1 To rowCount
        ' Reuse customer IDs so grouping produces repeated keys.
        customerNumber = ((r - 1) Mod customerPool) + 1

        ' CustomerID (String)
        arrTransactions(r, 1) = "CUST-" & Format$(customerNumber, "000000")

        ' Amount (Double), deterministic sample values.
        amountValue = CDbl((r Mod 97) + 1) * 1.25
        arrTransactions(r, 2) = amountValue
    Next r
End Sub

Private Sub PrintSummaryPreview(ByRef arrSummary() As Variant, ByVal maxRows As Long)
    Dim r As Long
    Dim lastRow As Long

    lastRow = UBound(arrSummary, 1)
    If maxRows < lastRow Then lastRow = maxRows

    Debug.Print "CustomerID", "TxnCount", "TotalAmount"

    For r = 1 To lastRow
        Debug.Print _
            CStr(arrSummary(r, 1)), _
            CLng(arrSummary(r, 2)), _
            CDbl(arrSummary(r, 3))
    Next r
End Sub
```

### Complexity discussion

A repeated-scan approach often looks like: for each customer, scan all rows to count and sum matching records. If there are many distinct customers, total work can approach `O(n * u)`, where `n` is row count and `u` is the number of unique customers.

The in-memory aggregation pattern processes each row once, so the main pass is expected `O(n)`, with hashing work on each insert/lookup. Because keys are Strings, hashing cost is `O(k)` per operation, where `k` is the `CustomerID` length.

Producing the final summary array adds another pass over the unique keys, `O(u)`. The overall pattern is therefore expected `O(n) + O(u)`, rather than repeated rescans of the original dataset.

### Memory considerations

This pattern trades memory for reduced CPU work. The transaction array remains in memory while the aggregation dictionary grows with one entry per unique customer. Each entry stores the key and a small accumulator value (count and sum).

For very large inputs, memory use is driven by:

1. Total number of rows in the source array.
2. Number of unique customers.
3. Average key length (`CustomerID` size).

If memory pressure is a concern, a common adjustment is to process the source in chunks and merge partial aggregates into the same `dictHandler` instance.

### When to avoid this pattern

Use a simpler approach when this structure is not a good fit:

1. Small datasets, where a straightforward loop with minimal abstraction is easier to maintain.
2. Non-String grouping keys that are not normalized to String before insertion.
3. Extremely long keys, where hashing and key storage overhead become significant.
4. Cases requiring guaranteed or sorted grouping output during accumulation, because `Keys()`/`Items()` may reflect insertion order in current behavior but that order is not contractual.

## Example 3 — Rule-based classification using reference lookup

A common data-preparation task is to normalize free-form or source-specific categories using a maintained reference table. At large row counts, repeatedly scanning the reference dataset for each input row is inefficient. A better approach is to build a lookup index once and then classify the main dataset in a single pass.

In this example, the reference dataset maps `RawCategory` to a normalized category and a risk flag. `dictHandler` is used as the in-memory lookup table:

- key = `RawCategory` (`String`)
- value = 2-element `Variant` array:
  - element `0` = `NormalizedCategory` (`String`)
  - element `1` = `RiskFlag` (`Boolean`)

The main dataset is then processed row by row. If a lookup exists, the normalized values are applied. If not, the row is marked as `UNCLASSIFIED`.

### Complete VBA example

```vb
Option Explicit

' Main dataset schema (2D Variant array):
'   Col 1 = ProductCode (String)
'   Col 2 = RawCategory (String)
'   Col 3 = Price (Double)
'
' Reference dataset schema (2D Variant array):
'   Col 1 = RawCategory (String)
'   Col 2 = NormalizedCategory (String)
'   Col 3 = RiskFlag (Boolean)
'
' Enriched output schema (2D Variant array):
'   Col 1 = ProductCode
'   Col 2 = RawCategory
'   Col 3 = Price
'   Col 4 = NormalizedCategory
'   Col 5 = RiskFlag
'   Col 6 = ClassificationStatus

Public Sub ClassifyProductsByReferenceLookup()
    Const MAIN_ROW_COUNT As Long = 200000
    Const REF_ROW_COUNT As Long = 120

    Dim arrMain() As Variant
    Dim arrReference() As Variant
    Dim arrOutput() As Variant

    Dim categoryIndex As dictHandler

    Dim r As Long
    Dim refValue As Variant
    Dim refPayload As Variant

    Dim rawProductCode As Variant
    Dim rawCategory As Variant
    Dim rawPrice As Variant

    Dim productCode As String
    Dim categoryKey As String
    Dim normalizedCategory As String
    Dim riskFlag As Boolean
    Dim priceValue As Double

    BuildReferenceDataset arrReference, REF_ROW_COUNT
    BuildMainDataset arrMain, MAIN_ROW_COUNT, arrReference

    Set categoryIndex = New dictHandler

    ' Build reference lookup index using SetValue (upsert behavior).
    ' If a RawCategory appears more than once, the later row overwrites the prior mapping.
    For r = 1 To UBound(arrReference, 1)
        rawCategory = arrReference(r, 1)

        If IsError(rawCategory) Then GoTo NextRefRow
        If IsNull(rawCategory) Then GoTo NextRefRow

        categoryKey = CStr(rawCategory)
        If Len(categoryKey) = 0 Then GoTo NextRefRow

        refPayload = Array(CStr(arrReference(r, 2)), CBool(arrReference(r, 3)))
        categoryIndex.SetValue categoryKey, refPayload

NextRefRow:
    Next r

    ' Prepare enriched output array.
    ReDim arrOutput(1 To UBound(arrMain, 1), 1 To 6)

    ' Process main dataset in one pass.
    For r = 1 To UBound(arrMain, 1)
        rawProductCode = arrMain(r, 1)
        rawCategory = arrMain(r, 2)
        rawPrice = arrMain(r, 3)

        ' Default output values for this row.
        productCode = vbNullString
        categoryKey = vbNullString
        normalizedCategory = "UNCLASSIFIED"
        riskFlag = False
        priceValue = 0#

        ' Defensive checks before conversions.
        If Not IsError(rawProductCode) Then
            If Not IsNull(rawProductCode) Then
                productCode = CStr(rawProductCode)
            End If
        End If

        If Not IsError(rawCategory) Then
            If Not IsNull(rawCategory) Then
                categoryKey = CStr(rawCategory)
            End If
        End If

        If Not IsError(rawPrice) Then
            If Not IsNull(rawPrice) Then
                priceValue = CDbl(rawPrice)
            End If
        End If

        If Len(categoryKey) > 0 Then
            If categoryIndex.TryGet(categoryKey, refValue) Then
                refPayload = refValue
                normalizedCategory = CStr(refPayload(0))
                riskFlag = CBool(refPayload(1))

                arrOutput(r, 1) = productCode
                arrOutput(r, 2) = categoryKey
                arrOutput(r, 3) = priceValue
                arrOutput(r, 4) = normalizedCategory
                arrOutput(r, 5) = riskFlag
                arrOutput(r, 6) = "CLASSIFIED"
            Else
                arrOutput(r, 1) = productCode
                arrOutput(r, 2) = categoryKey
                arrOutput(r, 3) = priceValue
                arrOutput(r, 4) = "UNCLASSIFIED"
                arrOutput(r, 5) = False
                arrOutput(r, 6) = "MISSING_REFERENCE"
            End If
        Else
            arrOutput(r, 1) = productCode
            arrOutput(r, 2) = vbNullString
            arrOutput(r, 3) = priceValue
            arrOutput(r, 4) = "UNCLASSIFIED"
            arrOutput(r, 5) = False
            arrOutput(r, 6) = "INVALID_CATEGORY"
        End If
    Next r

    ' Example preview of enriched output.
    Debug.Print "Rows processed:"; UBound(arrOutput, 1)
    PrintClassificationPreview arrOutput, 10
End Sub

Private Sub BuildReferenceDataset(ByRef arrReference() As Variant, ByVal rowCount As Long)
    Dim r As Long
    Dim rawCategory As String
    Dim normalizedCategory As String
    Dim riskFlag As Boolean

    ReDim arrReference(1 To rowCount, 1 To 3)

    For r = 1 To rowCount
        rawCategory = "CAT-" & Format$(((r - 1) Mod 40) + 1, "000")

        Select Case ((r - 1) Mod 5)
            Case 0
                normalizedCategory = "CHEMICALS"
                riskFlag = True
            Case 1
                normalizedCategory = "ELECTRONICS"
                riskFlag = False
            Case 2
                normalizedCategory = "MECHANICAL"
                riskFlag = False
            Case 3
                normalizedCategory = "FOOD"
                riskFlag = True
            Case Else
                normalizedCategory = "GENERAL"
                riskFlag = False
        End Select

        arrReference(r, 1) = rawCategory
        arrReference(r, 2) = normalizedCategory
        arrReference(r, 3) = riskFlag
    Next r
End Sub

Private Sub BuildMainDataset(ByRef arrMain() As Variant, _
                             ByVal rowCount As Long, _
                             ByRef arrReference() As Variant)
    Dim r As Long
    Dim categoryPool As Long
    Dim categoryNumber As Long

    ReDim arrMain(1 To rowCount, 1 To 3)

    categoryPool = 60 ' Larger than reference domain to create missing mappings.

    For r = 1 To rowCount
        arrMain(r, 1) = "PRD-" & Format$(r, "000000")

        categoryNumber = ((r - 1) Mod categoryPool) + 1
        arrMain(r, 2) = "CAT-" & Format$(categoryNumber, "000")

        arrMain(r, 3) = CDbl((r Mod 250) + 1) * 0.95
    Next r

    ' Inject a few invalid values to demonstrate defensive handling.
    If rowCount >= 3 Then arrMain(3, 2) = Null
    If rowCount >= 7 Then arrMain(7, 2) = CVErr(2042) ' #N/A
End Sub

Private Sub PrintClassificationPreview(ByRef arrOutput() As Variant, ByVal maxRows As Long)
    Dim r As Long
    Dim lastRow As Long

    lastRow = UBound(arrOutput, 1)
    If maxRows < lastRow Then lastRow = maxRows

    Debug.Print "ProductCode", "RawCategory", "Price", "NormalizedCategory", "RiskFlag", "Status"

    For r = 1 To lastRow
        Debug.Print _
            CStr(arrOutput(r, 1)), _
            CStr(arrOutput(r, 2)), _
            CDbl(arrOutput(r, 3)), _
            CStr(arrOutput(r, 4)), _
            CBool(arrOutput(r, 5)), _
            CStr(arrOutput(r, 6))
    Next r
End Sub
```

### Complexity discussion

A naive implementation would scan the reference dataset for every row in the main dataset, which is approximately `O(n * m)` where `n` is the main row count and `m` is the reference row count.

With an in-memory reference index, the work is split into:

1. Build the reference lookup: `O(m)`
2. Classify the main dataset in one pass: `O(n)`

The expected behavior is therefore `O(m) + O(n)`, plus hashing work per insert/lookup. Because the lookup key is a String (`RawCategory`), hashing cost is `O(k)` where `k` is key length.

### Memory considerations

This pattern keeps the reference dataset, main dataset, lookup index, and enriched output array in memory at the same time. That is often acceptable when predictable one-pass processing is more important than minimizing memory usage.

Memory usage is influenced by:

1. Number of rows in the main dataset.
2. Number of rows in the reference dataset.
3. Number of unique category keys.
4. Average length of `ProductCode` and `RawCategory` strings.
5. Size of the enriched output array.

If memory becomes a constraint, the main dataset can be processed in chunks while reusing the same reference index.

### When to avoid this pattern

Use a simpler or different approach when this pattern is not a good fit:

1. Small datasets, where a direct scan may be simpler to maintain.
2. Non-String category keys that are not normalized to String before lookup.
3. Extremely long category keys, where hashing and storage overhead become significant.
4. Cases where classification rules depend on multi-row context rather than a single-row lookup.
