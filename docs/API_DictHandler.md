# `dictHandler` API Reference (`v1.1.1`)

* **Source File:** [`src/dictHandler.cls`](../src/dictHandler.cls)
* **Module Type:** Class Module (`Attribute VB_PredeclaredId = False`, `Option Compare Binary`)
* **Architectural Tier:** Layer 0 — Strict Zero-COM
* **System Dependencies:** `VBE7.dll` (`VarPtr` array descriptor bind on init/terminate) & `kernel32.dll` (`RtlMoveMemory` / `RtlFillMemory` during init/rehash only; **zero P/Invoke calls in lookup/insert hot paths**)
* **Supported Runtimes:** Windows VBA7+ (32-bit and 64-bit)

---

## 1. Overview & Behavioral Contracts

`dictHandler` is a deterministic, case-sensitive (`Option Compare Binary`) hash map engineered as a Zero-COM replacement for `Scripting.Dictionary`.

### Core Guarantees
* **Zero-Copy `SafeArray1D` Hot Path:** Maps a locked 32-bit `Long()` word span directly onto `StrPtr(keyText)` in native VBA memory—eliminating both per-character `BSTR` allocations and per-key `DllFunctionCall` P/Invoke marshalling overhead (`~3x–5x` faster than buffer-copy hashing).
* **Strict Key Typing:** Keys must be `String` (`VarType(Key) = vbString`). Passing numbers, `Null`, `Empty`, `Nothing`, or objects as keys raises `Err 5` immediately—no silent type coercion is performed.
* **Binary Key Comparison:** `"SKU-01"` and `"sku-01"` evaluate to distinct hashes and distinct entries using VBE's native binary `EqStr` (`=`) opcode. Normalize keys upstream (`UCase$` / `LCase$`) when case-insensitive semantics are required.
* **Unrestricted `Variant` Values:** Values can store scalars, arrays, `Empty`, `Null`, or COM/VBA object references (`IsObject` handled automatically via `Set`).
* **Bit-Exact x86 / x64 Parity:** `HashDjb2Xor33` produces identical 31-bit positive hash codes and bucket placements on both 32-bit and 64-bit Office.
* **Default Member Support:** `Item` declares `Attribute Item.VB_UserMemId = 0`, enabling `val = map("key")` shorthand when imported via `File -> Import File...`. Calling `map("key") = x` on the left-hand side of an assignment is intentionally disallowed; mutations must explicitly choose `.Add` (strict) or `.SetValue` (upsert).

---

## 2. Error Model

| Error Code | VBA Constant | Raised By | Trigger Condition |
| :--- | :--- | :--- | :--- |
| **`5`** | *Invalid procedure call or argument* | `Add`, `SetValue`, `Exists`, `Item`, `TryGet`, `Remove` | `VarType(Key) <> vbString` (e.g., `Null`, `Empty`, numeric, or object key). |
| **`5`** | *Invalid procedure call or argument* | `Item`, `Remove` | Target `Key` does not exist in live entries. |
| **`6`** | *Overflow* | `Add`, `SetValue` *(via `RehashGrow`)* | Next power-of-two bucket expansion exceeds signed 32-bit `Long` ceiling ($2^{31} - 1$). |
| **`457`** | *This key is already associated with an element* | `Add` | Target `Key` already exists in live entries. |

---

## 3. Lifecycle Methods

### `Class_Initialize` / `Class_Terminate` *(Internal)*
Automatically invoked on `New dictHandler` and teardown (`Set map = Nothing`). `Class_Initialize` binds the locked zero-copy `SafeArray1D` word span (`mSpanWords`) and initializes storage to `16` buckets (`mGrowThreshold = 12`). `Class_Terminate` zeroes `pvData` and detaches the custom `SafeArray1D` pointer cleanly before VBE reclaims the class instance.

### `Clear`
```vb
Public Sub Clear()
```
Resets the dictionary to its initial empty state (`Capacity = 16`, `Count = 0`), releasing all stored keys, scalar values, and object references.
* **Complexity:** $O(\text{DEFAULT\_CAPACITY})$

---

## 4. Core Mutation & Lookup Methods

### `Add`
```vb
Public Sub Add(ByVal Key As Variant, ByVal Value As Variant)
```
Inserts a new key/value pair into the map. Fails if the key already exists.
* **Parameters:**
  * `Key`: Non-null `String` identifier.
  * `Value`: Any scalar, array, or object `Variant`.
* **Raises:** `Err 5` (non-string key), `Err 457` (duplicate key), `Err 6` (capacity overflow).
* **Complexity:** Average $O(1)$ + $O(k)$ key hash; amortized $O(n)$ when load-factor maintenance triggers a rehash.

---

### `SetValue`
```vb
Public Sub SetValue(ByVal Key As Variant, ByVal Value As Variant)
```
Upserts a key/value pair: inserts a new entry when `Key` is absent, or overwrites the existing entry in place without modifying bucket chains when `Key` is already live.
* **Parameters:**
  * `Key`: Non-null `String` identifier.
  * `Value`: Any scalar, array, or object `Variant`.
* **Raises:** `Err 5` (non-string key), `Err 6` (capacity overflow on insert).
* **Complexity:** Average $O(1)$ + $O(k)$ key hash.

---

### `Exists`
```vb
Public Function Exists(ByVal Key As Variant) As Boolean
```
Tests whether `Key` is currently present among live entries.
* **Returns:** `True` if present; `False` otherwise.
* **Raises:** `Err 5` (non-string key).
* **Complexity:** Average $O(1)$ + $O(k)$ key hash.

---

### `Item` *(Default Member)*
```vb
Public Function Item(ByVal Key As Variant) As Variant
```
Retrieves the value associated with `Key`. Can be invoked explicitly (`map.Item("k")`) or implicitly (`map("k")`). Use `Set obj = map("k")` when the stored value is an object reference.
* **Returns:** Stored `Variant` payload.
* **Raises:** `Err 5` if `Key` is non-string or missing.
* **Complexity:** Average $O(1)$ + $O(k)$ key hash.

---

### `TryGet`
```vb
Public Function TryGet(ByVal Key As Variant, ByRef outValue As Variant) As Boolean
```
Single-lookup non-throwing read operation designed for hot ETL loops. Avoids double-hashing (`If map.Exists(k) Then v = map.Item(k)`).
* **Parameters:**
  * `Key`: Non-null `String` identifier.
  * `outValue`: Populated with the stored value (or object reference) when found; deterministically cleared to `Empty` (and `Nothing` if holding an object) when missing.
* **Returns:** `True` when found; `False` when missing.
* **Raises:** `Err 5` (non-string key only; never raises on missing key).
* **Complexity:** Average $O(1)$ + $O(k)$ key hash.

---

### `Remove`
```vb
Public Sub Remove(ByVal Key As Variant)
```
Unlinks `Key` from its bucket chain, immediately clears the slot's `Key` string and `Value` payload (releasing object references), and marks the slot as `STATE_TOMBSTONE`. Automatically triggers `RehashClean` if `TombstoneRatio > 0.3` or `UsedLoadFactor > 0.9`.
* **Raises:** `Err 5` if `Key` is non-string or missing.
* **Complexity:** Average $O(1)$ + $O(k)$ key hash; amortized $O(n)$ when compaction triggers.

---

## 5. Inspection & Snapshot Properties

### `Keys`
```vb
Public Function Keys() As Variant
```
Returns a 0-based `String()` snapshot of all live keys (`0 To Count - 1`), or an empty `Variant` array (`Array()`, where `UBound < LBound`) when `Count = 0`.
* **Ordering Note:** Reflects historical slot order across compactions; ordering is **not** a contractual FIFO queue.
* **Complexity:** $O(n)$

---

### `Items`
```vb
Public Function Items() As Variant
```
Returns a 0-based `Variant()` snapshot of all live values (`0 To Count - 1`) aligned index-for-index with `Keys()`, or `Array()` when `Count = 0`. Preserves object references.
* **Complexity:** $O(n)$

---

### `Count`
```vb
Public Property Get Count() As Long
```
Returns the exact number of active (`STATE_LIVE`) entries. Complexity: $O(1)$.

---

### `Capacity`
```vb
Public Property Get Capacity() As Long
```
Returns the current power-of-two bucket array length ($\ge 16$). Complexity: $O(1)$.

---

### `LiveLoadFactor` / `UsedLoadFactor` / `TombstoneRatio`
```vb
Public Property Get LiveLoadFactor() As Double
Public Property Get UsedLoadFactor() As Double
Public Property Get TombstoneRatio() As Double
```
Telemetry ratios for memory and density profiling:
* `LiveLoadFactor`: $\text{LiveCount} / \text{BucketCount}$
* `UsedLoadFactor`: $(\text{LiveCount} + \text{Tombstones}) / \text{BucketCount}$ (growth threshold: $\ge 0.75$; cleanup threshold: $> 0.90$)
* `TombstoneRatio`: $\text{Tombstones} / \text{UsedCount}$ (cleanup threshold: $> 0.30$)

---

## 6. Friend Diagnostics *(Internal / Test Scope)*

Callable only from modules inside the same VBA project (invisible across compiled add-in boundaries):

| Member | Signature | Purpose |
| :--- | :--- | :--- |
| `Debug_MaxChainLength` | `Friend Function Debug_MaxChainLength() As Long` | Scans all buckets in $O(\text{Capacity} + n)$ and returns the longest collision chain. |
| `Debug_BucketHistogram` | `Friend Function Debug_BucketHistogram() As Variant` | Returns a 0-based `Long()` array containing the active chain length of every bucket. |
| `Debug_RehashCount` | `Friend Property Get Debug_RehashCount() As Long` | Cumulative count of `RehashGrow` + `RehashClean` executions since initialization or `Clear`. |