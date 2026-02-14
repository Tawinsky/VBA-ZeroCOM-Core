VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "dictHandler"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

''' =====================================================================
''' dictHandler vNext Hardened
''' Zero-COM deterministic hash map for VBA 64-bit
'''
''' Author: Tawinsky
''' License: MIT
''' Version: 1.0.0
''' Date: 2026-02-14
'''
''' Description:
'''   Deterministic hash map implementation using separate chaining,
'''   power-of-two buckets and tombstone-based removal.
'''
''' Design Goals:
'''   - Zero-COM
'''   - Deterministic behavior
'''   - High performance for >500k entries
'''   - Explicit error semantics
'''
''' Internal Architecture:
'''   - Buckets: Long() sized to power-of-two; empty sentinel = -1
'''   - Entries: Array of Entry UDT, append-only for used slots
'''   - Removal: Node is unlinked from chain, slot remains tombstone
'''              with Key/Value cleared; used-space accounting persists
'''              until RehashClean compaction
'''   - Growth: RehashGrow doubles bucket count and rebuilds chains
'''   - Cleanup: RehashClean compacts live entries and resets tombstones
'''
''' Error Convention:
'''   - Err 5   : Invalid key (non-string), missing key on Item/Remove
'''   - Err 457 : Duplicate key on Add
'''
''' Complexity:
'''   Add/SetValue/Exists/Item/Remove: Average O(1), worst O(n)
'''   RehashGrow: O(n)
'''   RehashClean: O(n)
'''   Hashing: O(k) where k = key length
'''   Very long keys may dominate runtime; for typical business/JSON
'''   keys this cost is usually negligible
'''
''' Memory Notes:
'''   - O(capacity + used entries)
'''   - Variant payload dominates memory footprint for large datasets
'''   - Tombstones increase used density until cleanup is triggered
'''
''' Limitations:
'''   - Keys strictly String (vbBinaryCompare semantics)
'''   - Hash cost linear in key length
'''   - Not thread-safe (VBA single-thread context)
'''
''' Change Log:
'''   - 1.0.0: Hardened core with deterministic hashing, tombstones,
'''            load-factor maintenance, and Friend debug instrumentation.
''' =====================================================================

Private Const DEFAULT_CAPACITY As Long = 16
Private Const SENTINEL_NONE As Long = -1

Private Const STATE_UNUSED As Byte = 0
Private Const STATE_LIVE As Byte = 1
Private Const STATE_TOMBSTONE As Byte = 2

Private Type Entry
    Key As String
    Value As Variant
    Hash As Long
    NextIndex As Long
    State As Byte
End Type

Private mBuckets() As Long
Private mEntries() As Entry

Private mBucketCount As Long
Private mLiveCount As Long
Private mUsedCount As Long
Private mTombstones As Long
Private mDebugRehashCount As Long

Private Sub Class_Initialize()
    InitializeStorage DEFAULT_CAPACITY
End Sub

''' ---------------------------------------------------------------------
''' Add
''' ---------------------------------------------------------------------
''' <summary>
''' Inserts a new key/value pair.
''' </summary>
''' <param name="key">
'''   Must be String (vbBinaryCompare). Null or non-string raises Err 5.
''' </param>
''' <param name="value">
'''   Stored as Variant without coercion.
''' </param>
''' <raises>
'''   Err 5   - Invalid key
'''   Err 457 - Duplicate key
''' </raises>
''' <complexity>
'''   Average O(1)
''' </complexity>
''' ---------------------------------------------------------------------
Public Sub Add(ByVal key As Variant, ByVal value As Variant)
    Dim keyText As String
    keyText = RequireStringKey(key)

    Dim hashCode As Long
    hashCode = HashDjb2Xor33(keyText)

    If FindLiveEntryIndex(keyText, hashCode) <> SENTINEL_NONE Then
        Err.Raise 457, "dictHandler.Add", "Key already exists"
    End If

    EnsureMaintenanceForInsert
    InsertNewLiveEntry keyText, value, hashCode
End Sub

''' ---------------------------------------------------------------------
''' SetValue
''' ---------------------------------------------------------------------
''' <summary>
''' Upserts a key/value pair (insert if missing, overwrite if present).
''' </summary>
''' <param name="key">
'''   Must be String (vbBinaryCompare). Null or non-string raises Err 5.
''' </param>
''' <param name="value">
'''   Stored as Variant without coercion.
''' </param>
''' <raises>
'''   Err 5 - Invalid key
''' </raises>
''' <complexity>
'''   Average O(1)
''' </complexity>
''' ---------------------------------------------------------------------
Public Sub SetValue(ByVal key As Variant, ByVal value As Variant)
    Dim keyText As String
    keyText = RequireStringKey(key)

    Dim hashCode As Long
    hashCode = HashDjb2Xor33(keyText)

    Dim idx As Long
    idx = FindLiveEntryIndex(keyText, hashCode)
    If idx = SENTINEL_NONE Then
        EnsureMaintenanceForInsert
        InsertNewLiveEntry keyText, value, hashCode
    Else
        AssignVariant mEntries(idx).Value, value
    End If
End Sub

''' ---------------------------------------------------------------------
''' Exists
''' ---------------------------------------------------------------------
''' <summary>
''' Returns True if key exists in live entries.
''' </summary>
''' <param name="key">
'''   Must be String. Null or non-string raises Err 5.
''' </param>
''' <raises>
'''   Err 5 - Invalid key
''' </raises>
''' <complexity>
'''   Average O(1)
''' </complexity>
''' ---------------------------------------------------------------------
Public Function Exists(ByVal key As Variant) As Boolean
    Dim keyText As String
    keyText = RequireStringKey(key)

    Exists = (FindLiveEntryIndex(keyText, HashDjb2Xor33(keyText)) <> SENTINEL_NONE)
End Function

''' ---------------------------------------------------------------------
''' Item
''' ---------------------------------------------------------------------
''' <summary>
''' Returns the value associated with key.
''' </summary>
''' <param name="key">
'''   Must be String. Null or non-string raises Err 5.
''' </param>
''' <returns>
'''   Stored Variant value.
''' </returns>
''' <raises>
'''   Err 5 - Invalid key or missing key
''' </raises>
''' <complexity>
'''   Average O(1)
''' </complexity>
''' ---------------------------------------------------------------------
Public Function Item(ByVal key As Variant) As Variant
    Dim keyText As String
    keyText = RequireStringKey(key)

    Dim idx As Long
    idx = FindLiveEntryIndex(keyText, HashDjb2Xor33(keyText))
    If idx = SENTINEL_NONE Then
        Err.Raise 5, "dictHandler.Item", "Missing key"
    End If

    ReadVariant Item, mEntries(idx).Value
End Function

''' ---------------------------------------------------------------------
''' Remove
''' ---------------------------------------------------------------------
''' <summary>
''' Removes a key by unlinking it from chain and marking tombstone.
''' </summary>
''' <param name="key">
'''   Must be String. Null or non-string raises Err 5.
''' </param>
''' <raises>
'''   Err 5 - Invalid key or missing key
''' </raises>
''' <complexity>
'''   Average O(1)
''' </complexity>
''' ---------------------------------------------------------------------
Public Sub Remove(ByVal key As Variant)
    Dim keyText As String
    keyText = RequireStringKey(key)

    Dim hashCode As Long
    hashCode = HashDjb2Xor33(keyText)

    Dim bucket As Long
    bucket = BucketIndex(hashCode)

    Dim idx As Long
    Dim prev As Long
    idx = mBuckets(bucket)
    prev = SENTINEL_NONE

    Do While idx <> SENTINEL_NONE
        If mEntries(idx).State = STATE_LIVE Then
            If mEntries(idx).Hash = hashCode Then
                If StrComp(mEntries(idx).Key, keyText, vbBinaryCompare) = 0 Then
                    Exit Do
                End If
            End If
        End If
        prev = idx
        idx = mEntries(idx).NextIndex
    Loop

    If idx = SENTINEL_NONE Then
        Err.Raise 5, "dictHandler.Remove", "Missing key"
    End If

    If prev = SENTINEL_NONE Then
        mBuckets(bucket) = mEntries(idx).NextIndex
    Else
        mEntries(prev).NextIndex = mEntries(idx).NextIndex
    End If

    ' Tombstone strategy: preserve slot history in used-space accounting while
    ' immediately unlinking from active chains and releasing payload reference.
    mEntries(idx).State = STATE_TOMBSTONE
    mEntries(idx).Key = vbNullString
    ClearVariant mEntries(idx).Value
    mEntries(idx).Hash = 0
    mEntries(idx).NextIndex = SENTINEL_NONE

    mLiveCount = mLiveCount - 1
    mTombstones = mTombstones + 1

    If (mUsedCount > 0) Then
        If (TombstoneRatio > 0.3#) Or (UsedLoadFactor > 0.9#) Then
            RehashClean
        End If
    End If
End Sub

''' ---------------------------------------------------------------------
''' Keys
''' ---------------------------------------------------------------------
''' <summary>
''' Returns snapshot array (0-based) of live keys.
''' </summary>
''' <returns>
'''   Variant containing String() or Array() when empty.
'''   Snapshot array is 0-based.
'''   Order reflects insertion order but is NOT contractual.
''' </returns>
''' <complexity>
'''   O(n)
''' </complexity>
''' ---------------------------------------------------------------------
Public Function Keys() As Variant
    If mLiveCount = 0 Then
        Keys = Array()
        Exit Function
    End If

    Dim snapshot() As String
    ReDim snapshot(0 To mLiveCount - 1)

    Dim i As Long
    Dim w As Long
    For i = 0 To mUsedCount - 1
        If mEntries(i).State = STATE_LIVE Then
            snapshot(w) = mEntries(i).Key
            w = w + 1
        End If
    Next i

    Keys = snapshot
End Function

''' ---------------------------------------------------------------------
''' Items
''' ---------------------------------------------------------------------
''' <summary>
''' Returns snapshot array (0-based) of live values.
''' </summary>
''' <returns>
'''   Variant containing Variant() or Array() when empty.
'''   Snapshot array is 0-based.
'''   Order reflects insertion order but is NOT contractual.
''' </returns>
''' <complexity>
'''   O(n)
''' </complexity>
''' ---------------------------------------------------------------------
Public Function Items() As Variant
    If mLiveCount = 0 Then
        Items = Array()
        Exit Function
    End If

    Dim snapshot() As Variant
    ReDim snapshot(0 To mLiveCount - 1)

    Dim i As Long
    Dim w As Long
    For i = 0 To mUsedCount - 1
        If mEntries(i).State = STATE_LIVE Then
            ReadVariant snapshot(w), mEntries(i).Value
            w = w + 1
        End If
    Next i

    Items = snapshot
End Function

''' ---------------------------------------------------------------------
''' Count
''' ---------------------------------------------------------------------
''' <summary>
''' Returns number of live entries.
''' </summary>
''' ---------------------------------------------------------------------
Public Property Get Count() As Long
    Count = mLiveCount
End Property

''' ---------------------------------------------------------------------
''' Clear
''' ---------------------------------------------------------------------
''' <summary>
''' Resets the map to default empty state.
''' </summary>
''' <complexity>
'''   O(capacity)
''' </complexity>
''' ---------------------------------------------------------------------
Public Sub Clear()
    InitializeStorage DEFAULT_CAPACITY
End Sub

''' ---------------------------------------------------------------------
''' TryGet
''' ---------------------------------------------------------------------
''' <summary>
''' Attempts to read value by key without raising on missing key.
''' </summary>
''' <param name="key">
'''   Must be String. Null or non-string raises Err 5.
''' </param>
''' <param name="outValue">
'''   Output Variant. Cleared to Empty when key is missing.
''' </param>
''' <returns>
'''   True if found; otherwise False.
''' </returns>
''' <raises>
'''   Err 5 - Invalid key
''' </raises>
''' ---------------------------------------------------------------------
Public Function TryGet(ByVal key As Variant, ByRef outValue As Variant) As Boolean
    Dim keyText As String
    keyText = RequireStringKey(key)

    Dim idx As Long
    idx = FindLiveEntryIndex(keyText, HashDjb2Xor33(keyText))
    If idx = SENTINEL_NONE Then
        ClearVariant outValue
        TryGet = False
        Exit Function
    End If

    ReadVariant outValue, mEntries(idx).Value
    TryGet = True
End Function

''' ---------------------------------------------------------------------
''' Capacity
''' ---------------------------------------------------------------------
''' <summary>
''' Returns current bucket capacity (power-of-two).
''' </summary>
''' ---------------------------------------------------------------------
Public Property Get Capacity() As Long
    Capacity = mBucketCount
End Property

''' ---------------------------------------------------------------------
''' LiveLoadFactor
''' ---------------------------------------------------------------------
''' <summary>
''' Returns live density: live entries / bucket count.
''' </summary>
''' ---------------------------------------------------------------------
Public Property Get LiveLoadFactor() As Double
    If mBucketCount = 0 Then
        LiveLoadFactor = 0#
    Else
        LiveLoadFactor = CDbl(mLiveCount) / CDbl(mBucketCount)
    End If
End Property

''' ---------------------------------------------------------------------
''' UsedLoadFactor
''' ---------------------------------------------------------------------
''' <summary>
''' Returns used density: (live + tombstone historical slots) / buckets.
''' </summary>
''' ---------------------------------------------------------------------
Public Property Get UsedLoadFactor() As Double
    If mBucketCount = 0 Then
        UsedLoadFactor = 0#
    Else
        UsedLoadFactor = CDbl(mUsedCount) / CDbl(mBucketCount)
    End If
End Property

''' ---------------------------------------------------------------------
''' TombstoneRatio
''' ---------------------------------------------------------------------
''' <summary>
''' Returns tombstone ratio within used entry region.
''' </summary>
''' ---------------------------------------------------------------------
Public Property Get TombstoneRatio() As Double
    If mUsedCount = 0 Then
        TombstoneRatio = 0#
    Else
        TombstoneRatio = CDbl(mTombstones) / CDbl(mUsedCount)
    End If
End Property

''' ---------------------------------------------------------------------
''' RehashClean
''' ---------------------------------------------------------------------
''' <summary>
''' Compacts live entries, removes tombstones, rebuilds bucket chains.
''' </summary>
''' <complexity>
'''   O(n)
''' </complexity>
''' ---------------------------------------------------------------------
Public Sub RehashClean()
    mDebugRehashCount = mDebugRehashCount + 1

    Dim newEntries() As Entry
    Dim targetSize As Long
    Dim i As Long
    Dim w As Long

    targetSize = mBucketCount
    If targetSize < DEFAULT_CAPACITY Then
        targetSize = DEFAULT_CAPACITY
    End If

    ReDim newEntries(0 To targetSize - 1)

    ' Compact only live entries to restore contiguous used region and reset
    ' tombstone pressure before chain rebuild.
    w = 0
    For i = 0 To mUsedCount - 1
        If mEntries(i).State = STATE_LIVE Then
            newEntries(w).Key = mEntries(i).Key
            AssignVariant newEntries(w).Value, mEntries(i).Value
            newEntries(w).Hash = mEntries(i).Hash
            newEntries(w).NextIndex = SENTINEL_NONE
            newEntries(w).State = STATE_LIVE
            w = w + 1
        End If
    Next i

    mEntries = newEntries
    mUsedCount = w
    mLiveCount = w
    mTombstones = 0

    RebuildBuckets targetSize
End Sub

''' ---------------------------------------------------------------------
''' Debug_MaxChainLength (Friend)
''' ---------------------------------------------------------------------
''' <summary>
''' Returns maximum active chain length among all buckets.
''' Intended for stress diagnostics, not production API use.
''' </summary>
''' ---------------------------------------------------------------------
Friend Function Debug_MaxChainLength() As Long
    Dim b As Long
    Dim idx As Long
    Dim chainLen As Long
    Dim maxLen As Long

    For b = 0 To mBucketCount - 1
        chainLen = 0
        idx = mBuckets(b)
        Do While idx <> SENTINEL_NONE
            chainLen = chainLen + 1
            idx = mEntries(idx).NextIndex
        Loop

        If chainLen > maxLen Then
            maxLen = chainLen
        End If
    Next b

    Debug_MaxChainLength = maxLen
End Function

''' ---------------------------------------------------------------------
''' Debug_BucketHistogram (Friend)
''' ---------------------------------------------------------------------
''' <summary>
''' Returns per-bucket chain length histogram as Long().
''' Intended for distribution diagnostics in test modules.
''' </summary>
''' ---------------------------------------------------------------------
Friend Function Debug_BucketHistogram() As Variant
    Dim histogram() As Long
    Dim b As Long
    Dim idx As Long
    Dim chainLen As Long

    If mBucketCount <= 0 Then
        Debug_BucketHistogram = Array()
        Exit Function
    End If

    ReDim histogram(0 To mBucketCount - 1)

    For b = 0 To mBucketCount - 1
        chainLen = 0
        idx = mBuckets(b)
        Do While idx <> SENTINEL_NONE
            chainLen = chainLen + 1
            idx = mEntries(idx).NextIndex
        Loop
        histogram(b) = chainLen
    Next b

    Debug_BucketHistogram = histogram
End Function

''' ---------------------------------------------------------------------
''' Debug_RehashCount (Friend)
''' ---------------------------------------------------------------------
''' <summary>
''' Returns cumulative count of grow/clean rehash operations since init.
''' </summary>
''' ---------------------------------------------------------------------
Friend Property Get Debug_RehashCount() As Long
    Debug_RehashCount = mDebugRehashCount
End Property

Private Sub InitializeStorage(ByVal capacity As Long)
    mBucketCount = NormalizeCapacity(capacity)

    ReDim mBuckets(0 To mBucketCount - 1)
    FillLongArray mBuckets, SENTINEL_NONE

    ReDim mEntries(0 To mBucketCount - 1)

    mLiveCount = 0
    mUsedCount = 0
    mTombstones = 0
    mDebugRehashCount = 0
End Sub

Private Function NormalizeCapacity(ByVal capacity As Long) As Long
    Dim n As Long
    n = 1

    If capacity < DEFAULT_CAPACITY Then
        capacity = DEFAULT_CAPACITY
    End If

    Do While n < capacity
        n = n * 2
    Loop

    NormalizeCapacity = n
End Function

Private Sub EnsureMaintenanceForInsert()
    If mBucketCount = 0 Then
        InitializeStorage DEFAULT_CAPACITY
    End If

    ' Load-factor gates: clean first when tombstones/used density are too high,
    ' then grow when next insert would exceed target used density.
    If mUsedCount > 0 Then
        If (TombstoneRatio > 0.3#) Or (UsedLoadFactor > 0.9#) Then
            RehashClean
        End If
    End If

    If CDbl(mUsedCount + 1) / CDbl(mBucketCount) > 0.75# Then
        RehashGrow
    End If
End Sub

Private Sub RehashGrow()
    mDebugRehashCount = mDebugRehashCount + 1

    Dim newBucketCount As Long
    Dim nextCapacity As LongLong

    nextCapacity = mBucketCount
    nextCapacity = nextCapacity * 2

    If nextCapacity > 2147483647# Then
        Err.Raise 6, "dictHandler.RehashGrow", "Capacity overflow in RehashGrow"
    End If

    newBucketCount = CLng(nextCapacity)

    If UBound(mEntries) + 1 < newBucketCount Then
        ReDim Preserve mEntries(0 To newBucketCount - 1)
    End If

    ' Grow strategy keeps entry indices stable and only rebuilds bucket heads
    ' and NextIndex pointers, avoiding payload moves.
    RebuildBuckets newBucketCount
End Sub

Private Sub RebuildBuckets(ByVal newBucketCount As Long)
    Dim i As Long
    Dim bucket As Long

    mBucketCount = NormalizeCapacity(newBucketCount)

    ReDim mBuckets(0 To mBucketCount - 1)
    FillLongArray mBuckets, SENTINEL_NONE

    For i = 0 To mUsedCount - 1
        If mEntries(i).State = STATE_LIVE Then
            bucket = BucketIndex(mEntries(i).Hash)
            mEntries(i).NextIndex = mBuckets(bucket)
            mBuckets(bucket) = i
        Else
            mEntries(i).NextIndex = SENTINEL_NONE
        End If
    Next i
End Sub

Private Sub InsertNewLiveEntry(ByVal keyText As String, ByVal value As Variant, ByVal hashCode As Long)
    Dim idx As Long
    Dim bucket As Long

    idx = mUsedCount
    mUsedCount = mUsedCount + 1
    mLiveCount = mLiveCount + 1

    mEntries(idx).Key = keyText
    AssignVariant mEntries(idx).Value, value
    mEntries(idx).Hash = hashCode
    mEntries(idx).State = STATE_LIVE

    bucket = BucketIndex(hashCode)
    mEntries(idx).NextIndex = mBuckets(bucket)
    mBuckets(bucket) = idx
End Sub

Private Function FindLiveEntryIndex(ByVal keyText As String, ByVal hashCode As Long) As Long
    Dim idx As Long
    idx = mBuckets(BucketIndex(hashCode))

    Do While idx <> SENTINEL_NONE
        If mEntries(idx).State = STATE_LIVE Then
            If mEntries(idx).Hash = hashCode Then
                If StrComp(mEntries(idx).Key, keyText, vbBinaryCompare) = 0 Then
                    FindLiveEntryIndex = idx
                    Exit Function
                End If
            End If
        End If
        idx = mEntries(idx).NextIndex
    Loop

    FindLiveEntryIndex = SENTINEL_NONE
End Function

Private Function BucketIndex(ByVal hashCode As Long) As Long
    ' Bit-mask indexing requires power-of-two bucket count and is faster than Mod.
    BucketIndex = hashCode And (mBucketCount - 1)
End Function

Private Function HashDjb2Xor33(ByVal keyText As String) As Long
    Dim h As LongLong
    Dim i As Long
    Dim ch As Long

    ' Deterministic DJB2 XOR-33 on UTF-16 code units. Masking keeps hash
    ' non-negative and stable within 31-bit signed Long range.
    h = 5381
    For i = 1 To Len(keyText)
        ch = AscW(Mid$(keyText, i, 1)) And &HFFFF&
        h = ((h * 33) Xor ch) And &H7FFFFFFF
    Next i

    HashDjb2Xor33 = CLng(h And &H7FFFFFFF)
End Function

Private Function RequireStringKey(ByVal key As Variant) As String
    If VarType(key) <> vbString Then
        Err.Raise 5, "dictHandler", "Invalid key: expected String"
    End If

    RequireStringKey = key
End Function

Private Sub FillLongArray(ByRef values() As Long, ByVal fillValue As Long)
    Dim i As Long
    For i = LBound(values) To UBound(values)
        values(i) = fillValue
    Next i
End Sub

Private Sub AssignVariant(ByRef target As Variant, ByRef source As Variant)
    If IsObject(source) Then
        Set target = source
    Else
        target = source
    End If
End Sub

Private Sub ReadVariant(ByRef target As Variant, ByRef source As Variant)
    If IsObject(source) Then
        Set target = source
    Else
        target = source
    End If
End Sub

Private Sub ClearVariant(ByRef target As Variant)
    If IsObject(target) Then
        Set target = Nothing
    End If
    target = Empty
End Sub

''' ========================= GOVERNANCE =========================
''' This module is designed for:
'''   - VBA 64-bit only
'''   - Zero-COM environments
'''
''' Not supported:
'''   - 32-bit VBA
'''   - Object keys
'''   - Implicit type coercion
'''
''' Thread safety: Not thread-safe (VBA single-thread context)
''' =============================================================


