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
''' dictHandler
''' Zero-COM deterministic hash map for VBA7+ (32-bit & 64-bit)
'''
''' Author: Tawinsky
''' License: MIT
''' Version: 1.1.0
''' Date: 2026-02-14
'''
''' Description:
'''   Deterministic hash map implementation using separate chaining,
'''   power-of-two buckets, tombstone-based removal, and zero-allocation
'''   packed 32-bit word hashing.
'''
''' Design Goals:
'''   - Zero-COM (no Scripting.Dictionary or external references)
'''   - Bit-exact deterministic hashing across 32-bit and 64-bit VBA
'''   - Zero per-character heap allocations in hot hash path
'''   - High performance for >500k entries
'''   - Explicit runtime error semantics
'''
''' Internal Architecture:
'''   - Buckets: Long() sized to power-of-two; empty sentinel = -1
'''   - Entries: Array of Entry UDT, append-only for used slots
'''   - Hashing: RtlMoveMemory copies BSTR UTF-16 code units into a reusable
'''              Long() word buffer (2 UTF-16 chars per 32-bit word), running
'''              Djb2Xor33 without Mid$/AscW BSTR allocations or Integer types
'''   - Removal: Node is unlinked from chain, slot remains tombstone
'''              with Key/Value cleared; used-space accounting persists
'''              until internal RehashClean compaction
'''   - Growth: RehashGrow doubles bucket count and rebuilds chains
'''   - Cleanup: RehashClean compacts live entries and resets tombstones
'''
''' Error Convention:
'''   - Err 5   : Invalid key (non-string), missing key on Item/Remove
'''   - Err 6   : Capacity overflow on RehashGrow (> 2^31 - 1)
'''   - Err 457 : Duplicate key on Add
'''
''' Complexity:
'''   Add/SetValue/Exists/Item/Remove/TryGet: Average O(1), worst O(n)
'''   RehashGrow (internal): O(n)
'''   RehashClean (internal): O(n)
'''   Hashing: O(k) where k = key length (single memcpy + L1 array scan)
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
'''   - 1.1.0: Replaced per-character Mid$/AscW hashing loop with reusable
'''            32-bit word buffer via RtlMoveMemory (3x-6x faster lookup/insert
'''            with zero heap allocations and bit-exact x86/x64 parity).
'''   - 1.0.0: Hardened core with bit-exact x86/x64 deterministic hashing,
'''            tombstones, load-factor maintenance, default Item member,
'''            and Friend debug instrumentation.
''' =====================================================================

' =====================================================================
' WIN32 MEMORY INTRINSIC
' =====================================================================

Private Declare PtrSafe Sub RtlMoveMemory Lib "kernel32" (ByRef Destination As Any, ByVal Source As LongPtr, ByVal Length As Long)

' =====================================================================
' CONSTANTS & STORAGE UDT
' =====================================================================

Private Const DEFAULT_CAPACITY As Long = 16
Private Const DEFAULT_WORD_BUF_CAP As Long = 128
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

Private mWordBuf() As Long
Private mWordBufCap As Long

Private mBucketCount As Long
Private mLiveCount As Long
Private mUsedCount As Long
Private mTombstones As Long
Private mDebugRehashCount As Long

' =====================================================================
' LIFECYCLE
' =====================================================================

Private Sub Class_Initialize()
    mWordBufCap = DEFAULT_WORD_BUF_CAP
    ReDim mWordBuf(0 To mWordBufCap - 1)
    InitializeStorage DEFAULT_CAPACITY
End Sub

''' ---------------------------------------------------------------------
''' Clear
''' ---------------------------------------------------------------------
''' Summary:
'''   Resets the map to default empty state.
''' Complexity:
'''   O(capacity)
''' ---------------------------------------------------------------------
Public Sub Clear()
    InitializeStorage DEFAULT_CAPACITY
End Sub

' =====================================================================
' CORE MUTATION & LOOKUP
' =====================================================================

''' ---------------------------------------------------------------------
''' Add
''' ---------------------------------------------------------------------
''' Summary:
'''   Inserts a new key/value pair.
''' Parameters:
'''   Key   - Must be String (vbBinaryCompare). Null or non-string raises Err 5.
'''   Value - Stored as Variant without coercion.
''' Raises:
'''   Err 5   - Invalid key
'''   Err 457 - Duplicate key
''' Complexity:
'''   Average O(1)
''' ---------------------------------------------------------------------
Public Sub Add(ByVal Key As Variant, ByVal Value As Variant)
    Dim keyText As String
    keyText = RequireStringKey(Key)

    Dim hashCode As Long
    hashCode = HashDjb2Xor33(keyText)

    If FindLiveEntryIndex(keyText, hashCode) <> SENTINEL_NONE Then
        Err.Raise 457, "dictHandler.Add", "Key already exists"
    End If

    EnsureMaintenanceForInsert
    InsertNewLiveEntry keyText, Value, hashCode
End Sub

''' ---------------------------------------------------------------------
''' SetValue
''' ---------------------------------------------------------------------
''' Summary:
'''   Upserts a key/value pair (insert if missing, overwrite if present).
''' Parameters:
'''   Key   - Must be String (vbBinaryCompare). Null or non-string raises Err 5.
'''   Value - Stored as Variant without coercion.
''' Raises:
'''   Err 5 - Invalid key
''' Complexity:
'''   Average O(1)
''' ---------------------------------------------------------------------
Public Sub SetValue(ByVal Key As Variant, ByVal Value As Variant)
    Dim keyText As String
    keyText = RequireStringKey(Key)

    Dim hashCode As Long
    hashCode = HashDjb2Xor33(keyText)

    Dim idx As Long
    idx = FindLiveEntryIndex(keyText, hashCode)
    If idx = SENTINEL_NONE Then
        EnsureMaintenanceForInsert
        InsertNewLiveEntry keyText, Value, hashCode
    Else
        AssignVariant mEntries(idx).Value, Value
    End If
End Sub

''' ---------------------------------------------------------------------
''' Exists
''' ---------------------------------------------------------------------
''' Summary:
'''   Returns True if key exists in live entries.
''' Parameters:
'''   Key - Must be String. Null or non-string raises Err 5.
''' Returns:
'''   True if present; otherwise False.
''' Raises:
'''   Err 5 - Invalid key
''' Complexity:
'''   Average O(1)
''' ---------------------------------------------------------------------
Public Function Exists(ByVal Key As Variant) As Boolean
    Dim keyText As String
    keyText = RequireStringKey(Key)

    Exists = (FindLiveEntryIndex(keyText, HashDjb2Xor33(keyText)) <> SENTINEL_NONE)
End Function

''' ---------------------------------------------------------------------
''' Item (Default Member)
''' ---------------------------------------------------------------------
''' Summary:
'''   Returns the value associated with key.
''' Parameters:
'''   Key - Must be String. Null or non-string raises Err 5.
''' Returns:
'''   Stored Variant value.
''' Raises:
'''   Err 5 - Invalid key or missing key
''' Complexity:
'''   Average O(1)
''' ---------------------------------------------------------------------
Public Function Item(ByVal Key As Variant) As Variant
Attribute Item.VB_UserMemId = 0
    Dim keyText As String
    keyText = RequireStringKey(Key)

    Dim idx As Long
    idx = FindLiveEntryIndex(keyText, HashDjb2Xor33(keyText))
    If idx = SENTINEL_NONE Then
        Err.Raise 5, "dictHandler.Item", "Missing key"
    End If

    ReadVariant Item, mEntries(idx).Value
End Function

''' ---------------------------------------------------------------------
''' TryGet
''' ---------------------------------------------------------------------
''' Summary:
'''   Attempts to read value by key without raising on missing key.
''' Parameters:
'''   Key      - Must be String. Null or non-string raises Err 5.
'''   outValue - Output Variant. Cleared to Empty when key is missing.
''' Returns:
'''   True if found; otherwise False.
''' Raises:
'''   Err 5 - Invalid key
''' Complexity:
'''   Average O(1)
''' ---------------------------------------------------------------------
Public Function TryGet(ByVal Key As Variant, ByRef outValue As Variant) As Boolean
    Dim keyText As String
    keyText = RequireStringKey(Key)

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
''' Remove
''' ---------------------------------------------------------------------
''' Summary:
'''   Removes a key by unlinking it from chain and marking tombstone.
''' Parameters:
'''   Key - Must be String. Null or non-string raises Err 5.
''' Raises:
'''   Err 5 - Invalid key or missing key
''' Complexity:
'''   Average O(1)
''' ---------------------------------------------------------------------
Public Sub Remove(ByVal Key As Variant)
    Dim keyText As String
    keyText = RequireStringKey(Key)

    Dim hashCode As Long
    hashCode = HashDjb2Xor33(keyText)

    Dim bucket As Long
    bucket = BucketIndex(hashCode)

    Dim idx As Long
    Dim prevIdx As Long
    idx = mBuckets(bucket)
    prevIdx = SENTINEL_NONE

    Do While idx <> SENTINEL_NONE
        If mEntries(idx).State = STATE_LIVE Then
            If mEntries(idx).Hash = hashCode Then
                If StrComp(mEntries(idx).Key, keyText, vbBinaryCompare) = 0 Then
                    Exit Do
                End If
            End If
        End If
        prevIdx = idx
        idx = mEntries(idx).NextIndex
    Loop

    If idx = SENTINEL_NONE Then
        Err.Raise 5, "dictHandler.Remove", "Missing key"
    End If

    If prevIdx = SENTINEL_NONE Then
        mBuckets(bucket) = mEntries(idx).NextIndex
    Else
        mEntries(prevIdx).NextIndex = mEntries(idx).NextIndex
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

    If mUsedCount > 0 Then
        If (TombstoneRatio > 0.3) Or (UsedLoadFactor > 0.9) Then
            RehashClean
        End If
    End If
End Sub

' =====================================================================
' INSPECTION & SNAPSHOTS
' =====================================================================

''' ---------------------------------------------------------------------
''' Keys
''' ---------------------------------------------------------------------
''' Summary:
'''   Returns snapshot array (0-based) of live keys.
''' Returns:
'''   Variant containing String() or Array() when empty.
'''   Order reflects insertion order but is NOT contractual.
''' Complexity:
'''   O(n)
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
''' Summary:
'''   Returns snapshot array (0-based) of live values.
''' Returns:
'''   Variant containing Variant() or Array() when empty.
'''   Order reflects insertion order but is NOT contractual.
''' Complexity:
'''   O(n)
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
''' Summary:
'''   Returns number of live entries.
''' ---------------------------------------------------------------------
Public Property Get Count() As Long
    Count = mLiveCount
End Property

''' ---------------------------------------------------------------------
''' Capacity
''' ---------------------------------------------------------------------
''' Summary:
'''   Returns current bucket capacity (power-of-two).
''' ---------------------------------------------------------------------
Public Property Get capacity() As Long
    capacity = mBucketCount
End Property

''' ---------------------------------------------------------------------
''' LiveLoadFactor
''' ---------------------------------------------------------------------
''' Summary:
'''   Returns live density: live entries / bucket count.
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
''' Summary:
'''   Returns used density: (live + tombstone historical slots) / buckets.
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
''' Summary:
'''   Returns tombstone ratio within used entry region.
''' ---------------------------------------------------------------------
Public Property Get TombstoneRatio() As Double
    If mUsedCount = 0 Then
        TombstoneRatio = 0#
    Else
        TombstoneRatio = CDbl(mTombstones) / CDbl(mUsedCount)
    End If
End Property

' =====================================================================
' FRIEND DIAGNOSTICS
' =====================================================================

''' ---------------------------------------------------------------------
''' Debug_MaxChainLength (Friend)
''' ---------------------------------------------------------------------
''' Summary:
'''   Returns maximum active chain length among all buckets.
'''   Intended for stress diagnostics, not production API use.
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
''' Summary:
'''   Returns per-bucket chain length histogram as Long().
'''   Intended for distribution diagnostics in test modules.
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
''' Summary:
'''   Returns cumulative count of grow/clean rehash operations since init.
''' ---------------------------------------------------------------------
Friend Property Get Debug_RehashCount() As Long
    Debug_RehashCount = mDebugRehashCount
End Property

' =====================================================================
' INTERNAL STORAGE & REHASHING
' =====================================================================

Private Sub InitializeStorage(ByVal targetCapacity As Long)
    mBucketCount = NormalizeCapacity(targetCapacity)

    ReDim mBuckets(0 To mBucketCount - 1)
    FillLongArray mBuckets, SENTINEL_NONE

    ReDim mEntries(0 To mBucketCount - 1)

    mLiveCount = 0
    mUsedCount = 0
    mTombstones = 0
    mDebugRehashCount = 0
End Sub

Private Function NormalizeCapacity(ByVal targetCapacity As Long) As Long
    Dim n As Long
    n = 1

    If targetCapacity < DEFAULT_CAPACITY Then
        targetCapacity = DEFAULT_CAPACITY
    End If

    Do While n < targetCapacity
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
        If (TombstoneRatio > 0.3) Or (UsedLoadFactor > 0.9) Then
            RehashClean
        End If
    End If

    If CDbl(mUsedCount + 1) / CDbl(mBucketCount) > 0.75 Then
        RehashGrow
    End If
End Sub

Private Sub RehashClean()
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

Private Sub RehashGrow()
    mDebugRehashCount = mDebugRehashCount + 1

    Dim newBucketCount As Long
    Dim nextCapacity As Double ' 32-bit and 64-bit safe overflow guard

    nextCapacity = CDbl(mBucketCount) * 2#

    ' Guard against signed 32-bit Long overflow (Max: 2,147,483,647)
    If nextCapacity > 2147483647# Then
        Err.Raise 6, "dictHandler.RehashGrow", "Capacity overflow in RehashGrow"
    End If

    newBucketCount = CLng(nextCapacity)

    If UBound(mEntries) + 1 < newBucketCount Then
        ReDim Preserve mEntries(0 To newBucketCount - 1)
    End If

    ' Rebuild bucket chains while keeping existing entry indices stable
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

Private Sub InsertNewLiveEntry(ByVal keyText As String, ByVal Value As Variant, ByVal hashCode As Long)
    Dim idx As Long
    Dim bucket As Long

    idx = mUsedCount
    mUsedCount = mUsedCount + 1
    mLiveCount = mLiveCount + 1

    mEntries(idx).Key = keyText
    AssignVariant mEntries(idx).Value, Value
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

' =====================================================================
' HASHING & VARIANT HELPERS
' =====================================================================

Private Function BucketIndex(ByVal hashCode As Long) As Long
    ' Bit-mask indexing requires power-of-two bucket count and is faster than Mod.
    BucketIndex = hashCode And (mBucketCount - 1)
End Function

Private Function HashDjb2Xor33(ByVal keyText As String) As Long
    Dim keyLen As Long
    Dim wordCount As Long
    Dim i As Long
    Dim word32 As Long
    Dim ch1 As Long
    Dim ch2 As Long

    keyLen = Len(keyText)
    If keyLen = 0 Then
        HashDjb2Xor33 = 5381&
        Exit Function
    End If

    ' Copy UTF-16 code units into a reusable 32-bit Long word buffer (2 WCHARs/Long)
    ' to eliminate per-character Mid$/AscW BSTR heap allocations.
    wordCount = (keyLen + 1) \ 2
    If wordCount > mWordBufCap Then
        Do While mWordBufCap < wordCount
            mWordBufCap = mWordBufCap * 2
        Loop
        ReDim mWordBuf(0 To mWordBufCap - 1)
    End If

    RtlMoveMemory mWordBuf(0), StrPtr(keyText), wordCount * 4

    #If Win64 Then
        ' Native 64-bit fast path using LongLong
        Dim h As LongLong
        h = 5381

        For i = 0 To wordCount - 1
            word32 = mWordBuf(i)
            ch1 = word32 And &HFFFF&
            h = ((h * 33) Xor CLngLng(ch1)) And &H7FFFFFFF

            If (i * 2 + 2) <= keyLen Then
                If word32 < 0 Then
                    ch2 = ((word32 And &H7FFF0000) \ &H10000) Or &H8000&
                Else
                    ch2 = (word32 And &H7FFF0000) \ &H10000
                End If
                h = ((h * 33) Xor CLngLng(ch2)) And &H7FFFFFFF
            End If
        Next i

        HashDjb2Xor33 = CLng(h)
    #Else
        ' Bit-exact 32-bit path without LongLong: computes ((h * 33) Xor ch) And &H7FFFFFFF
        ' using split 16-bit limbs so x86 produces identical hashes to x64.
        Dim h32 As Long
        Dim lo16 As Long
        Dim hi15 As Long

        h32 = 5381&
        For i = 0 To wordCount - 1
            word32 = mWordBuf(i)

            ch1 = word32 And &HFFFF&
            lo16 = h32 And &HFFFF&
            hi15 = (h32 \ &H10000) And &H7FFF&
            lo16 = lo16 * 33&
            hi15 = (hi15 * 33& + (lo16 \ &H10000)) And &H7FFF&
            h32 = (((hi15 * &H10000) Or (lo16 And &HFFFF&)) Xor ch1) And &H7FFFFFFF

            If (i * 2 + 2) <= keyLen Then
                If word32 < 0 Then
                    ch2 = ((word32 And &H7FFF0000) \ &H10000) Or &H8000&
                Else
                    ch2 = (word32 And &H7FFF0000) \ &H10000
                End If
                lo16 = h32 And &HFFFF&
                hi15 = (h32 \ &H10000) And &H7FFF&
                lo16 = lo16 * 33&
                hi15 = (hi15 * 33& + (lo16 \ &H10000)) And &H7FFF&
                h32 = (((hi15 * &H10000) Or (lo16 And &HFFFF&)) Xor ch2) And &H7FFFFFFF
            End If
        Next i

        HashDjb2Xor33 = h32
    #End If
End Function

Private Function RequireStringKey(ByVal Key As Variant) As String
    If VarType(Key) <> vbString Then
        Err.Raise 5, "dictHandler", "Invalid key: expected String"
    End If

    RequireStringKey = Key
End Function

Private Sub FillLongArray(ByRef values() As Long, ByVal fillValue As Long)
    Dim i As Long
    For i = LBound(values) To UBound(values)
        values(i) = fillValue
    Next i
End Sub

Private Sub AssignVariant(ByRef target As Variant, ByRef Source As Variant)
    If IsObject(Source) Then
        Set target = Source
    Else
        target = Source
    End If
End Sub

Private Sub ReadVariant(ByRef target As Variant, ByRef Source As Variant)
    If IsObject(Source) Then
        Set target = Source
    Else
        target = Source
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
'''   - VBA7+ (32-bit and 64-bit Office runtimes)
'''   - Zero-COM environments
'''
''' Not supported:
'''   - Object or numeric keys without explicit String conversion
'''   - Implicit key type coercion
'''
''' Thread safety: Not thread-safe (VBA single-thread context)
''' =============================================================
