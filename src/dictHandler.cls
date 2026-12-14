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
Option Compare Binary

''' =====================================================================
''' dictHandler
''' Zero-COM deterministic hash map for VBA7+ (32-bit & 64-bit)
'''
''' Author: Tawinsky
''' License: MIT
''' Version: 1.1.1
''' Date: 2026-12-14
'''
''' Description:
'''   Deterministic hash map implementation using separate chaining,
'''   power-of-two buckets, tombstone-based removal, and zero-copy
'''   SAFEARRAY1D packed 32-bit word hashing.
'''
''' Design Goals:
'''   - Zero-COM (no Scripting.Dictionary or external references)
'''   - Bit-exact deterministic hashing across 32-bit and 64-bit VBA
'''   - Zero P/Invoke calls and zero heap allocations in hot lookup/insert path
'''   - High performance for >500k entries
'''   - Explicit runtime error semantics
'''
''' Internal Architecture:
'''   - Buckets: Long() sized to power-of-two; empty sentinel = -1,
'''              initialized via native RtlFillMemory (&HFF)
'''   - Entries: Array of Entry UDT, append-only for used slots
'''   - Hashing: Zero-copy SafeArray1D span (mSpanWords) maps directly onto
'''              StrPtr(keyText) in native VBA (zero RtlMoveMemory P/Invoke
'''              per key), unpacking 2 UTF-16 WCHARs per 32-bit Long word
'''              with 4-char loop unrolling on x64 and split-limb parity on x86
'''   - Lookup:  Inlined hot path using Option Compare Binary EqStr (=)
'''              and precomputed integer mGrowThreshold
'''   - Removal: Node is unlinked from chain, slot remains tombstone
'''              with Key/Value cleared; used-space accounting persists
'''              until internal RehashClean compaction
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
'''   Hashing: O(k) where k = key length (zero-copy L1 word scan)
'''
''' Change Log:
'''   - 1.1.1: Eliminated per-key RtlMoveMemory P/Invoke overhead via
'''            zero-copy SafeArray1D BSTR word span; unrolled 64-bit
'''            HashDjb2Xor33 to 4 chars/iter; inlined lookup/mutation hot
'''            paths with Option Compare Binary EqStr, integer growth
'''            thresholding, and RtlFillMemory bucket initialization.
'''   - 1.1.0: Replaced per-character Mid$/AscW hashing loop with 32-bit
'''            word hashing and split-limb x86/x64 hash parity.
'''   - 1.0.0: Hardened core with deterministic hashing, tombstones,
'''            load-factor maintenance, default Item member, and Friend
'''            debug instrumentation.
''' =====================================================================

' =====================================================================
' LOW-LEVEL RUNTIME & WIN32 MEMORY INTRINSICS (INIT / REHASH / TEARDOWN ONLY)
' =====================================================================

Private Declare PtrSafe Function VarPtrArray Lib "VBE7.dll" Alias "VarPtr" (ByRef Ptr() As Any) As LongPtr
Private Declare PtrSafe Sub RtlMoveMemoryPtr Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As LongPtr, ByRef Source As Any, ByVal Length As Long)
Private Declare PtrSafe Sub RtlFillMemory Lib "kernel32" (ByVal Destination As LongPtr, ByVal Length As Long, ByVal Fill As Byte)

' =====================================================================
' CONSTANTS, SAFEARRAY SPAN & STORAGE UDT
' =====================================================================

Private Const DEFAULT_CAPACITY As Long = 16
Private Const SENTINEL_NONE As Long = -1
Private Const MAX_FAST_FILL_BUCKETS As Long = &H1FFFFFFF

' cDims = 1 (low WORD) | FADF_AUTO (&H1) | FADF_FIXEDSIZE (&H10) (high WORD)
Private Const SA_FEATURES_FIXED_AUTO_1D As Long = &H110001

Private Const STATE_UNUSED As Byte = 0
Private Const STATE_LIVE As Byte = 1
Private Const STATE_TOMBSTONE As Byte = 2

Private Type SafeArrayBound
cElements As Long
lLbound As Long
End Type

' ABI-exact Win32 SAFEARRAY descriptor on both 32-bit (24B) and 64-bit (32B)
Private Type SafeArray1D
cDimsAndFeatures As Long
cbElements As Long
cLocks As Long
pvData As LongPtr
rgsabound0 As SafeArrayBound
End Type

Private Type Entry
Key As String
Value As Variant
Hash As Long
NextIndex As Long
state As Byte
End Type

Private mBuckets() As Long
Private mEntries() As Entry

Private mSaDesc As SafeArray1D
Private mSpanWords() As Long
Private mSpanBound As Boolean

Private mBucketCount As Long
Private mGrowThreshold As Long
Private mLiveCount As Long
Private mUsedCount As Long
Private mTombstones As Long
Private mDebugRehashCount As Long

' =====================================================================
' LIFECYCLE
' =====================================================================

Private Sub Class_Initialize()
Dim pSlot As LongPtr
Dim pDesc As LongPtr

With mSaDesc
        .cDimsAndFeatures = SA_FEATURES_FIXED_AUTO_1D
        .cbElements = 4&
        .cLocks = 1&
        .pvData = 0
        .rgsabound0.cElements = 0&
        .rgsabound0.lLbound = 0&
End With

pSlot = VarPtrArray(mSpanWords)
pDesc = VarPtr(mSaDesc)
RtlMoveMemoryPtr pSlot, pDesc, LenB(pDesc)
mSpanBound = True

InitializeStorage DEFAULT_CAPACITY


End Sub

Private Sub Class_Terminate()
If mSpanBound Then
Dim pSlot As LongPtr
Dim nullPtr As LongPtr

        mSaDesc.pvData = 0
        mSaDesc.rgsabound0.cElements = 0&
        pSlot = VarPtrArray(mSpanWords)
        If pSlot <> 0 Then
                RtlMoveMemoryPtr pSlot, nullPtr, LenB(nullPtr)
        End If
        mSpanBound = False
End If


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
' CORE MUTATION & LOOKUP (INLINED HOT PATHS)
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
If VarType(Key) <> vbString Then
Err.Raise 5, "dictHandler", "Invalid key: expected String"
End If

Dim keyText As String
Dim hashCode As Long
Dim idx As Long
Dim bucket As Long

keyText = Key
hashCode = HashDjb2Xor33(keyText)
idx = mBuckets(hashCode And (mBucketCount - 1&))

Do While idx <> SENTINEL_NONE
        If mEntries(idx).Hash = hashCode Then
                If mEntries(idx).Key = keyText Then
                        Err.Raise 457, "dictHandler.Add", "Key already exists"
                End If
        End If
        idx = mEntries(idx).NextIndex
Loop

If mTombstones > 0& Then
        If mUsedCount > 0& Then
                If (CDbl(mTombstones) > CDbl(mUsedCount) * 0.3) Or (CDbl(mUsedCount) > CDbl(mBucketCount) * 0.9) Then
                        RehashClean
                End If
        End If
End If
If mUsedCount >= mGrowThreshold Then
        RehashGrow
End If

idx = mUsedCount
mUsedCount = idx + 1&
mLiveCount = mLiveCount + 1&

mEntries(idx).Key = keyText
If IsObject(Value) Then
        Set mEntries(idx).Value = Value
Else
        mEntries(idx).Value = Value
End If
mEntries(idx).Hash = hashCode
mEntries(idx).state = STATE_LIVE

bucket = hashCode And (mBucketCount - 1&)
mEntries(idx).NextIndex = mBuckets(bucket)
mBuckets(bucket) = idx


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
If VarType(Key) <> vbString Then
Err.Raise 5, "dictHandler", "Invalid key: expected String"
End If

Dim keyText As String
Dim hashCode As Long
Dim idx As Long
Dim bucket As Long

keyText = Key
hashCode = HashDjb2Xor33(keyText)
idx = mBuckets(hashCode And (mBucketCount - 1&))

Do While idx <> SENTINEL_NONE
        If mEntries(idx).Hash = hashCode Then
                If mEntries(idx).Key = keyText Then
                        If IsObject(Value) Then
                                Set mEntries(idx).Value = Value
                        Else
                                mEntries(idx).Value = Value
                        End If
                        Exit Sub
                End If
        End If
        idx = mEntries(idx).NextIndex
Loop

If mTombstones > 0& Then
        If mUsedCount > 0& Then
                If (CDbl(mTombstones) > CDbl(mUsedCount) * 0.3) Or (CDbl(mUsedCount) > CDbl(mBucketCount) * 0.9) Then
                        RehashClean
                End If
        End If
End If
If mUsedCount >= mGrowThreshold Then
        RehashGrow
End If

idx = mUsedCount
mUsedCount = idx + 1&
mLiveCount = mLiveCount + 1&

mEntries(idx).Key = keyText
If IsObject(Value) Then
        Set mEntries(idx).Value = Value
Else
        mEntries(idx).Value = Value
End If
mEntries(idx).Hash = hashCode
mEntries(idx).state = STATE_LIVE

bucket = hashCode And (mBucketCount - 1&)
mEntries(idx).NextIndex = mBuckets(bucket)
mBuckets(bucket) = idx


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
If VarType(Key) <> vbString Then
Err.Raise 5, "dictHandler", "Invalid key: expected String"
End If

Dim keyText As String
Dim hashCode As Long
Dim idx As Long

keyText = Key
hashCode = HashDjb2Xor33(keyText)
idx = mBuckets(hashCode And (mBucketCount - 1&))

Do While idx <> SENTINEL_NONE
        If mEntries(idx).Hash = hashCode Then
                If mEntries(idx).Key = keyText Then
                        Exists = True
                        Exit Function
                End If
        End If
        idx = mEntries(idx).NextIndex
Loop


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
If VarType(Key) <> vbString Then
Err.Raise 5, "dictHandler", "Invalid key: expected String"
End If

Dim keyText As String
Dim hashCode As Long
Dim idx As Long

keyText = Key
hashCode = HashDjb2Xor33(keyText)
idx = mBuckets(hashCode And (mBucketCount - 1&))

Do While idx <> SENTINEL_NONE
        If mEntries(idx).Hash = hashCode Then
                If mEntries(idx).Key = keyText Then
                        If IsObject(mEntries(idx).Value) Then
                                Set Item = mEntries(idx).Value
                        Else
                                Item = mEntries(idx).Value
                        End If
                        Exit Function
                End If
        End If
        idx = mEntries(idx).NextIndex
Loop

Err.Raise 5, "dictHandler.Item", "Missing key"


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
If VarType(Key) <> vbString Then
Err.Raise 5, "dictHandler", "Invalid key: expected String"
End If

Dim keyText As String
Dim hashCode As Long
Dim idx As Long

keyText = Key
hashCode = HashDjb2Xor33(keyText)
idx = mBuckets(hashCode And (mBucketCount - 1&))

Do While idx <> SENTINEL_NONE
        If mEntries(idx).Hash = hashCode Then
                If mEntries(idx).Key = keyText Then
                        If IsObject(mEntries(idx).Value) Then
                                Set outValue = mEntries(idx).Value
                        Else
                                outValue = mEntries(idx).Value
                        End If
                        TryGet = True
                        Exit Function
                End If
        End If
        idx = mEntries(idx).NextIndex
Loop

If IsObject(outValue) Then
        Set outValue = Nothing
End If
outValue = Empty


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
If VarType(Key) <> vbString Then
Err.Raise 5, "dictHandler", "Invalid key: expected String"
End If

Dim keyText As String
Dim hashCode As Long
Dim bucket As Long
Dim idx As Long
Dim prevIdx As Long

keyText = Key
hashCode = HashDjb2Xor33(keyText)
bucket = hashCode And (mBucketCount - 1&)

idx = mBuckets(bucket)
prevIdx = SENTINEL_NONE

Do While idx <> SENTINEL_NONE
        If mEntries(idx).Hash = hashCode Then
                If mEntries(idx).Key = keyText Then
                        Exit Do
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

mEntries(idx).state = STATE_TOMBSTONE
mEntries(idx).Key = vbNullString
If IsObject(mEntries(idx).Value) Then
        Set mEntries(idx).Value = Nothing
End If
mEntries(idx).Value = Empty
mEntries(idx).Hash = 0&
mEntries(idx).NextIndex = SENTINEL_NONE

mLiveCount = mLiveCount - 1&
mTombstones = mTombstones + 1&

If mUsedCount > 0& Then
        If (CDbl(mTombstones) > CDbl(mUsedCount) * 0.3) Or (CDbl(mUsedCount) > CDbl(mBucketCount) * 0.9) Then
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
If mLiveCount = 0& Then
Keys = Array()
Exit Function
End If

Dim snapshot() As String
ReDim snapshot(0 To mLiveCount - 1&)

Dim i As Long
Dim w As Long
For i = 0& To mUsedCount - 1&
        If mEntries(i).state = STATE_LIVE Then
                snapshot(w) = mEntries(i).Key
                w = w + 1&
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
If mLiveCount = 0& Then
Items = Array()
Exit Function
End If

Dim snapshot() As Variant
ReDim snapshot(0 To mLiveCount - 1&)

Dim i As Long
Dim w As Long
For i = 0& To mUsedCount - 1&
        If mEntries(i).state = STATE_LIVE Then
                If IsObject(mEntries(i).Value) Then
                        Set snapshot(w) = mEntries(i).Value
                Else
                        snapshot(w) = mEntries(i).Value
                End If
                w = w + 1&
        End If
Next i

Items = snapshot


End Function

''' ---------------------------------------------------------------------
''' Count
''' ---------------------------------------------------------------------
Public Property Get Count() As Long
Count = mLiveCount
End Property

''' ---------------------------------------------------------------------
''' Capacity
''' ---------------------------------------------------------------------
Public Property Get Capacity() As Long
Capacity = mBucketCount
End Property

''' ---------------------------------------------------------------------
''' LiveLoadFactor
''' ---------------------------------------------------------------------
Public Property Get LiveLoadFactor() As Double
If mBucketCount = 0& Then
LiveLoadFactor = 0#
Else
LiveLoadFactor = CDbl(mLiveCount) / CDbl(mBucketCount)
End If
End Property

''' ---------------------------------------------------------------------
''' UsedLoadFactor
''' ---------------------------------------------------------------------
Public Property Get UsedLoadFactor() As Double
If mBucketCount = 0& Then
UsedLoadFactor = 0#
Else
UsedLoadFactor = CDbl(mUsedCount) / CDbl(mBucketCount)
End If
End Property

''' ---------------------------------------------------------------------
''' TombstoneRatio
''' ---------------------------------------------------------------------
Public Property Get TombstoneRatio() As Double
If mUsedCount = 0& Then
TombstoneRatio = 0#
Else
TombstoneRatio = CDbl(mTombstones) / CDbl(mUsedCount)
End If
End Property

' =====================================================================
' FRIEND DIAGNOSTICS
' =====================================================================

Friend Function Debug_MaxChainLength() As Long
Dim b As Long
Dim idx As Long
Dim chainLen As Long
Dim maxLen As Long

For b = 0& To mBucketCount - 1&
        chainLen = 0&
        idx = mBuckets(b)
        Do While idx <> SENTINEL_NONE
                chainLen = chainLen + 1&
                idx = mEntries(idx).NextIndex
        Loop

        If chainLen > maxLen Then
                maxLen = chainLen
        End If
Next b

Debug_MaxChainLength = maxLen


End Function

Friend Function Debug_BucketHistogram() As Variant
Dim histogram() As Long
Dim b As Long
Dim idx As Long
Dim chainLen As Long

If mBucketCount <= 0& Then
        Debug_BucketHistogram = Array()
        Exit Function
End If

ReDim histogram(0 To mBucketCount - 1&)

For b = 0& To mBucketCount - 1&
        chainLen = 0&
        idx = mBuckets(b)
        Do While idx <> SENTINEL_NONE
                chainLen = chainLen + 1&
                idx = mEntries(idx).NextIndex
        Loop
        histogram(b) = chainLen
Next b

Debug_BucketHistogram = histogram


End Function

Friend Property Get Debug_RehashCount() As Long
Debug_RehashCount = mDebugRehashCount
End Property

' =====================================================================
' INTERNAL STORAGE & REHASHING
' =====================================================================

Private Sub InitializeStorage(ByVal targetCapacity As Long)
mBucketCount = NormalizeCapacity(targetCapacity)
mGrowThreshold = (mBucketCount \ 4&) * 3&

ReDim mBuckets(0 To mBucketCount - 1&)
ResetBucketArray mBuckets, mBucketCount

ReDim mEntries(0 To mBucketCount - 1&)

mLiveCount = 0&
mUsedCount = 0&
mTombstones = 0&
mDebugRehashCount = 0&


End Sub

Private Function NormalizeCapacity(ByVal targetCapacity As Long) As Long
Dim n As Long
n = 1&

If targetCapacity < DEFAULT_CAPACITY Then
        targetCapacity = DEFAULT_CAPACITY
End If

Do While n < targetCapacity
        n = n * 2&
Loop

NormalizeCapacity = n


End Function

Private Sub RehashClean()
mDebugRehashCount = mDebugRehashCount + 1&

Dim newEntries() As Entry
Dim targetSize As Long
Dim i As Long
Dim w As Long

targetSize = mBucketCount
If targetSize < DEFAULT_CAPACITY Then
        targetSize = DEFAULT_CAPACITY
End If

ReDim newEntries(0 To targetSize - 1&)

w = 0&
For i = 0& To mUsedCount - 1&
        If mEntries(i).state = STATE_LIVE Then
                newEntries(w).Key = mEntries(i).Key
                If IsObject(mEntries(i).Value) Then
                        Set newEntries(w).Value = mEntries(i).Value
                Else
                        newEntries(w).Value = mEntries(i).Value
                End If
                newEntries(w).Hash = mEntries(i).Hash
                newEntries(w).NextIndex = SENTINEL_NONE
                newEntries(w).state = STATE_LIVE
                w = w + 1&
        End If
Next i

mEntries = newEntries
mUsedCount = w
mLiveCount = w
mTombstones = 0&

RebuildBuckets targetSize


End Sub

Private Sub RehashGrow()
mDebugRehashCount = mDebugRehashCount + 1&

Dim newBucketCount As Long
Dim nextCapacity As Double

nextCapacity = CDbl(mBucketCount) * 2#

If nextCapacity > 2147483647# Then
        Err.Raise 6, "dictHandler.RehashGrow", "Capacity overflow in RehashGrow"
End If

newBucketCount = CLng(nextCapacity)

If UBound(mEntries) + 1& < newBucketCount Then
        ReDim Preserve mEntries(0 To newBucketCount - 1&)
End If

RebuildBuckets newBucketCount


End Sub

Private Sub RebuildBuckets(ByVal newBucketCount As Long)
Dim i As Long
Dim bucket As Long
Dim mask As Long

mBucketCount = NormalizeCapacity(newBucketCount)
mGrowThreshold = (mBucketCount \ 4&) * 3&
mask = mBucketCount - 1&

ReDim mBuckets(0 To mask)
ResetBucketArray mBuckets, mBucketCount

For i = 0& To mUsedCount - 1&
        If mEntries(i).state = STATE_LIVE Then
                bucket = mEntries(i).Hash And mask
                mEntries(i).NextIndex = mBuckets(bucket)
                mBuckets(bucket) = i
        Else
                mEntries(i).NextIndex = SENTINEL_NONE
        End If
Next i


End Sub

Private Sub ResetBucketArray(ByRef buckets() As Long, ByVal bucketCount As Long)
' In two's complement, filling 4-byte Long slots with byte &HFF sets every element to -1 (SENTINEL_NONE)
If bucketCount <= MAX_FAST_FILL_BUCKETS Then
RtlFillMemory VarPtr(buckets(0)), bucketCount * 4&, &HFF
Else
Dim i As Long
For i = 0& To bucketCount - 1&
buckets(i) = SENTINEL_NONE
Next i
End If
End Sub

' =====================================================================
' ZERO-COPY SAFEARRAY1D HASHING (BIT-EXACT x86 / x64 PARITY)
' =====================================================================

Private Function HashDjb2Xor33(ByRef keyText As String) As Long
Dim keyLen As Long
Dim pairCount As Long
Dim i As Long
Dim word32 As Long
Dim ch1 As Long
Dim ch2 As Long

keyLen = Len(keyText)
If keyLen = 0& Then
        HashDjb2Xor33 = 5381&
        Exit Function
End If

pairCount = keyLen \ 2&

' Point locked SafeArray1D span directly at BSTR UTF-16 payload (zero memcpy, zero P/Invoke).
' Note: For odd keyLen, reading (pairCount + 1) * 4 bytes safely includes the mandatory 2-byte
' BSTR UTF-16 null terminator allocated by oleaut32, which is masked out via And &HFFFF&.
mSaDesc.pvData = StrPtr(keyText)
mSaDesc.rgsabound0.cElements = (keyLen + 1&) \ 2&

#If Win64 Then
        Dim h As LongLong
        Dim mask31 As LongLong
        Dim quadLimit As Long

        h = 5381
        mask31 = &H7FFFFFFF
        quadLimit = (pairCount \ 2&) * 2&
        i = 0&

        ' Unrolled 2-word (4-character) fast loop: applies bit-31 mask once every 4 chars
        ' (max intermediate value < 2.55e15 << 9.22e18 LongLong ceiling; bit-exact mod 2^31)
        Do While i < quadLimit
                word32 = mSpanWords(i)
                ch1 = word32 And &HFFFF&
                If word32 < 0& Then
                        ch2 = ((word32 And &H7FFFFFFF) \ &H10000) Or &H8000&
                Else
                        ch2 = word32 \ &H10000
                End If
                h = (h * 33) Xor ch1
                h = (h * 33) Xor ch2

                word32 = mSpanWords(i + 1&)
                ch1 = word32 And &HFFFF&
                If word32 < 0& Then
                        ch2 = ((word32 And &H7FFFFFFF) \ &H10000) Or &H8000&
                Else
                        ch2 = word32 \ &H10000
                End If
                h = (h * 33) Xor ch1
                h = ((h * 33) Xor ch2) And mask31

                i = i + 2&
        Loop

        If i < pairCount Then
                word32 = mSpanWords(i)
                ch1 = word32 And &HFFFF&
                If word32 < 0& Then
                        ch2 = ((word32 And &H7FFFFFFF) \ &H10000) Or &H8000&
                Else
                        ch2 = word32 \ &H10000
                End If
                h = (h * 33) Xor ch1
                h = ((h * 33) Xor ch2) And mask31
        End If

        If (keyLen And 1&) <> 0& Then
                ch1 = mSpanWords(pairCount) And &HFFFF&
                h = ((h * 33) Xor ch1) And mask31
        End If

        mSaDesc.pvData = 0
        mSaDesc.rgsabound0.cElements = 0&
        HashDjb2Xor33 = CLng(h)
#Else
        ' Bit-exact 32-bit path without LongLong using split 16-bit limbs
        Dim h32 As Long
        Dim lo16 As Long
        Dim hi15 As Long

        h32 = 5381&
        For i = 0& To pairCount - 1&
                word32 = mSpanWords(i)

                ch1 = word32 And &HFFFF&
                lo16 = (h32 And &HFFFF&) * 33&
                hi15 = (((h32 \ &H10000) And &H7FFF&) * 33& + (lo16 \ &H10000)) And &H7FFF&
                h32 = (((hi15 * &H10000) Or (lo16 And &HFFFF&)) Xor ch1) And &H7FFFFFFF

                If word32 < 0& Then
                        ch2 = ((word32 And &H7FFFFFFF) \ &H10000) Or &H8000&
                Else
                        ch2 = word32 \ &H10000
                End If
                lo16 = (h32 And &HFFFF&) * 33&
                hi15 = (((h32 \ &H10000) And &H7FFF&) * 33& + (lo16 \ &H10000)) And &H7FFF&
                h32 = (((hi15 * &H10000) Or (lo16 And &HFFFF&)) Xor ch2) And &H7FFFFFFF
        Next i

        If (keyLen And 1&) <> 0& Then
                ch1 = mSpanWords(pairCount) And &HFFFF&
                lo16 = (h32 And &HFFFF&) * 33&
                hi15 = (((h32 \ &H10000) And &H7FFF&) * 33& + (lo16 \ &H10000)) And &H7FFF&
                h32 = (((hi15 * &H10000) Or (lo16 And &HFFFF&)) Xor ch1) And &H7FFFFFFF
        End If

        mSaDesc.pvData = 0
        mSaDesc.rgsabound0.cElements = 0&
        HashDjb2Xor33 = h32
#End If


End Function

''' ========================= GOVERNANCE =========================
''' This module is designed for:
'''   - VBA7+ (32-bit and 64-bit Office runtimes on Windows)
'''   - Zero-COM environments
'''
''' Not supported:
'''   - Object or numeric keys without explicit String conversion
'''   - Implicit key type coercion
'''
''' Thread safety: Not thread-safe (VBA single-thread context)
''' =============================================================
