<<<<<<< HEAD
## What it is

`DictHandler_ZC` is a VBA 64-bit, Zero-COM hash map implementation centered on `src/dictHandler.cls`, designed for deterministic key/value storage with explicit runtime error semantics.

It provides a native associative container for environments where `Scripting.Dictionary`, `Collection`, or other COM-dependent containers are not acceptable due to deployment constraints, policy restrictions, or strict reproducibility requirements.

The module addresses a common gap in large Excel/VBA data pipelines: predictable dictionary-like behavior at high entry counts, while keeping control over hashing, chaining, load factors, and cleanup behavior.

Core implementation uses power-of-two bucket arrays, separate chaining, and tombstone-based lifecycle accounting, with maintenance paths (`RehashGrow`, `RehashClean`) that keep average lookup/update costs close to O(1) under sustained insert/remove workloads.

Keys are strictly `String` under binary comparison semantics, and values are stored as `Variant` without implicit coercion. This design preserves caller intent and avoids silent type conversion side effects.

Error behavior is explicit by contract: invalid or missing key operations raise `Err 5`, and duplicate inserts raise `Err 457`. This makes failure modes deterministic and testable in automation-heavy VBA projects.

Typical usage scenarios include high-volume ETL macros, JSON/object assembly layers, intermediate indexing for worksheet joins, and deterministic in-memory caches in 64-bit Office runtimes.

Keywords: VBA 64-bit, Zero-COM, deterministic hash map, separate chaining, tombstones, explicit errors, load-factor maintenance, large-scale key/value indexing.

Typical limits to keep in mind: only `String` keys are supported, hashing cost scales with key length (O(k)), and extremely long keys can dominate runtime even when table operations are otherwise efficient.

### Summary
A deterministic, Zero-COM, 64-bit VBA hash map for high-volume `String -> Variant` workloads with explicit error contracts and controlled rehash/tombstone behavior.

It is not intended as a drop-in replacement for every Scripting.Dictionary usage, but as a controlled infrastructure component for scenarios where strict key typing, deterministic behavior, and large in-memory datasets are required.

## Design goals

- **Zero-COM core**: implement dictionary behavior without `Scripting.Dictionary`, `Collection`, or external COM dependencies, so deployment is stable in restricted VBA environments.
- **Determinism**: ensure repeatable behavior for key validation, hashing, lookup/update semantics, and error paths under identical inputs.
- **Scalability**: support large in-memory datasets (100k-500k+ entries) with average O(1) map operations and bounded maintenance strategies.
- **Controlled load factors**: use explicit thresholds for grow/clean paths to limit chain growth, control tombstone pressure, and keep lookup latency stable.
- **Explicit error contract**: enforce predictable runtime errors (`Err 5`, `Err 457`, overflow guard) instead of silent fallbacks.
- **No implicit coercion**: accept only `String` keys and keep `Variant` payloads as provided, avoiding hidden type conversions.
- **Operational robustness under churn**: remain stable under mixed insert/remove patterns via tombstone accounting plus periodic compaction (`RehashClean`).
- **64-bit focus**: optimize for modern Office/VBA 64-bit runtimes, including numeric safety in capacity growth paths and large-array operation patterns.

## When to use it / When NOT to use it

### When to use it

- Large ETL or transformation workflows in Excel/VBA where in-memory key lookup is a core operation.
- Workloads with sustained cardinality above ~100k entries, where controlled load-factor behavior matters.
- Runtime environments that must avoid COM-bound containers and require a Zero-COM internal core.
- Pipelines that require deterministic key semantics and reproducible error behavior across executions.
- Codebases that need explicit error contracts for invalid keys, missing keys, and duplicate inserts.
- Mutation-heavy workloads with significant insert/remove churn, where tombstone cleanup and rehash maintenance are relevant.

### When NOT to use it

- Data models that require non-String keys (numeric, object, or composite key types without external encoding).
- Projects that must support VBA 32-bit as a hard compatibility target.
- Flows that require strict contractual ordering guarantees beyond snapshot behavior.
- Small datasets where minimal code surface and simpler native structures are preferred over infrastructure-grade controls.
- Scenarios requiring built-in persistence, durability, or on-disk indexing semantics.
- Scenarios requiring concurrent multi-thread access or thread-safe mutation patterns.

## Architecture overview

### Core storage model

`dictHandler` uses an in-memory hash map with two primary arrays:

- `mBuckets() As Long`: bucket heads, sized to a power of two, initialized to `-1`.
- `mEntries() As Entry`: entry records (append-oriented for used slots), where each record contains key/value payload and chain metadata.

Power-of-two sizing is intentional: bucket lookup uses bit masking, avoiding modulo in the hot path.

### Indexing and entry layout

Bucket selection is computed as:

```vb
bucket = hash And (capacity - 1)
```

Each entry stores:

- `Key As String`
- `Value As Variant`
- `Hash As Long`
- `NextIndex As Long`
- `State As Byte` (`0=Unused`, `1=Live`, `2=Tombstone`)

This layout keeps chain traversal local to indices and avoids object indirection.

### Chaining and collision handling

Collisions are resolved with separate chaining. `mBuckets(bucket)` points to the first entry index in that bucket chain, and each entry links to the next via `NextIndex`.

Lookup walks only the chain for the selected bucket and validates both hash and binary key equality.

### Tombstone lifecycle

On remove, the entry is unlinked from the active chain, `Key/Value` are cleared, and state becomes tombstone. Tombstones remain in used-space accounting until compaction.

This preserves structural accounting under churn while avoiding immediate full compaction on every remove.

### RehashGrow and RehashClean

- **RehashGrow**: doubles capacity, then rebuilds bucket heads and `NextIndex` links for live entries.
- **RehashClean**: compacts live entries into a fresh contiguous region, resets tombstones, and rebuilds buckets.

Grow is triggered by used-load pressure; clean is triggered by tombstone ratio / used-load thresholds.

### Load factors

Two load views are tracked:

- **LiveLoadFactor** = `liveCount / bucketCount`
- **UsedLoadFactor** = `usedCount / bucketCount` (includes tombstone history)

Using both avoids blind spots where live density looks acceptable but tombstone pressure degrades operational behavior.

### Hash complexity

Hashing cost is `O(k)` where `k` is key length (`String`).
Table operations are average `O(1)` after hashing, but very long keys can dominate end-to-end cost.

### ASCII layout

```text
mBuckets (Long, size = power-of-two)

[0] ->  5  ----+
[1] -> -1      |
[2] -> 12 --+  |
[3] ->  9 -|---+
...          |    

mEntries (Entry UDT array)

idx  state   key         hash    next
---  -----   ----------  ------  ----
 5   Live    "SKU00017"  48123    3
 3   Live    "SKU10200"  12877   -1
 9   Live    "SKU90001"  77821   -1
12   Live    "SKU33010"  66310    4
 4   Tomb    ""              0    -1

Traversal example:
- bucket 0 head = 5
- entry 5 -> next 3 -> next -1
```

## Public API reference

### Add

**Signature**

```vb
Public Sub Add(ByVal key As Variant, ByVal value As Variant)
```

**Behavior**

- Inserts a new key/value pair.
- Fails if the key already exists.

**Errors**

- `Err 5` for invalid key type.
- `Err 457` for duplicate key.

**Complexity**

- Average `O(1)` table operation.
- Includes hashing cost `O(k)`, where `k` is key length.

**Notes**

- Key must be a `String` at runtime (binary semantics).
- Value is stored as `Variant` without key coercion.

### SetValue

**Signature**

```vb
Public Sub SetValue(ByVal key As Variant, ByVal value As Variant)
```

**Behavior**

- Upserts a key/value pair.
- Inserts when key is missing; overwrites when key exists.

**Errors**

- `Err 5` for invalid key type.

**Complexity**

- Average `O(1)` table operation.
- Includes hashing cost `O(k)`, where `k` is key length.

**Notes**

- Key must be a `String` at runtime.
- Overwrite preserves key identity and updates stored value.

### Exists

**Signature**

```vb
Public Function Exists(ByVal key As Variant) As Boolean
```

**Behavior**

- Returns `True` if key is present in live entries; otherwise `False`.

**Errors**

- `Err 5` for invalid key type.

**Complexity**

- Average `O(1)` table operation.
- Includes hashing cost `O(k)`, where `k` is key length.

**Notes**

- Validates key type before lookup.
- Uses binary key semantics.

### Item

**Signature**

```vb
Public Function Item(ByVal key As Variant) As Variant
```

**Behavior**

- Returns the value bound to the specified key.

**Errors**

- `Err 5` for invalid key type.
- `Err 5` for missing key.

**Complexity**

- Average `O(1)` table operation.
- Includes hashing cost `O(k)`, where `k` is key length.

**Notes**

- Missing-key access is explicit error, not fallback.
- Returned value is a `Variant` snapshot of stored payload.

### Remove

**Signature**

```vb
Public Sub Remove(ByVal key As Variant)
```

**Behavior**

- Removes the key from active lookup path.

**Errors**

- `Err 5` for invalid key type.
- `Err 5` for missing key.

**Complexity**

- Average `O(1)` table operation.
- Includes hashing cost `O(k)`, where `k` is key length.

**Notes**

- Removal updates internal state and may trigger maintenance.
- Semantics are explicit: missing key is an error.

### Clear

**Signature**

```vb
Public Sub Clear()
```

**Behavior**

- Resets the map to an empty default state.

**Errors**

- No explicit runtime error is raised by contract.

**Complexity**

- `O(capacity)` due to array reset.

**Notes**

- Clears all keys, values, and counters.

### Keys

**Signature**

```vb
Public Function Keys() As Variant
```

**Behavior**

- Returns a snapshot array containing live keys.

**Errors**

- No explicit runtime error is raised by contract.

**Complexity**

- `O(n)` over used entry region.

**Notes**

- Returns a 0-based array.
- Order reflects insertion order but is not contractual.
- Returns `Array()` when empty.

### Items

**Signature**

```vb
Public Function Items() As Variant
```

**Behavior**

- Returns a snapshot array containing live values.

**Errors**

- No explicit runtime error is raised by contract.

**Complexity**

- `O(n)` over used entry region.

**Notes**

- Returns a 0-based array.
- Order reflects insertion order but is not contractual.
- Returns `Array()` when empty.

### TryGet

**Signature**

```vb
Public Function TryGet(ByVal key As Variant, ByRef outValue As Variant) As Boolean
```

**Behavior**

- Attempts read by key without raising on missing key.
- Returns `True` and sets `outValue` when found; otherwise returns `False`.

**Errors**

- `Err 5` for invalid key type.

**Complexity**

- Average `O(1)` table operation.
- Includes hashing cost `O(k)`, where `k` is key length.

**Notes**

- On missing key, `outValue` is cleared to `Empty`.

### Count

**Signature**

```vb
Public Property Get Count() As Long
```

**Behavior**

- Returns number of live entries.

**Errors**

- No explicit runtime error is raised by contract.

**Complexity**

- `O(1)`.

**Notes**

- Excludes tombstone slots.

### Capacity

**Signature**

```vb
Public Property Get Capacity() As Long
```

**Behavior**

- Returns current bucket capacity.

**Errors**

- No explicit runtime error is raised by contract.

**Complexity**

- `O(1)`.

**Notes**

- Capacity is managed internally and remains power-of-two.

### LiveLoadFactor

**Signature**

```vb
Public Property Get LiveLoadFactor() As Double
```

**Behavior**

- Returns live density (`liveCount / bucketCount`).

**Errors**

- No explicit runtime error is raised by contract.

**Complexity**

- `O(1)`.

**Notes**

- Returns `0` when capacity is zero.

### UsedLoadFactor

**Signature**

```vb
Public Property Get UsedLoadFactor() As Double
```

**Behavior**

- Returns used density (`usedCount / bucketCount`).

**Errors**

- No explicit runtime error is raised by contract.

**Complexity**

- `O(1)`.

**Notes**

- Used count includes live plus historical tombstone region.

### TombstoneRatio

**Signature**

```vb
Public Property Get TombstoneRatio() As Double
```

**Behavior**

- Returns tombstone proportion inside the used region.

**Errors**

- No explicit runtime error is raised by contract.

**Complexity**

- `O(1)`.

**Notes**

- Returns `0` when used region is empty.

### API Contract Summary

- Keys are validated at runtime and must contain a String value (binary semantics).
Passing any non-String key raises Err 5.
- No implicit coercion of keys.
- Duplicate insert via Add raises Err 457.
- Missing key via Item/Remove raises Err 5.
- Hashing cost scales with key length.
- Keys()/Items() return 0-based snapshot arrays.
- Order of snapshots reflects insertion order but is not contractual.
=======
## What it is

`DictHandler_ZC` is a VBA 64-bit, Zero-COM hash map implementation centered on `src/dictHandler.cls`, designed for deterministic key/value storage with explicit runtime error semantics.

It provides a native associative container for environments where `Scripting.Dictionary`, `Collection`, or other COM-dependent containers are not acceptable due to deployment constraints, policy restrictions, or strict reproducibility requirements.

The module addresses a common gap in large Excel/VBA data pipelines: predictable dictionary-like behavior at high entry counts, while keeping control over hashing, chaining, load factors, and cleanup behavior.

Core implementation uses power-of-two bucket arrays, separate chaining, and tombstone-based lifecycle accounting, with maintenance paths (`RehashGrow`, `RehashClean`) that keep average lookup/update costs close to O(1) under sustained insert/remove workloads.

Keys are strictly `String` under binary comparison semantics, and values are stored as `Variant` without implicit coercion. This design preserves caller intent and avoids silent type conversion side effects.

Error behavior is explicit by contract: invalid or missing key operations raise `Err 5`, and duplicate inserts raise `Err 457`. This makes failure modes deterministic and testable in automation-heavy VBA projects.

Typical usage scenarios include high-volume ETL macros, JSON/object assembly layers, intermediate indexing for worksheet joins, and deterministic in-memory caches in 64-bit Office runtimes.

Keywords: VBA 64-bit, Zero-COM, deterministic hash map, separate chaining, tombstones, explicit errors, load-factor maintenance, large-scale key/value indexing.

Typical limits to keep in mind: only `String` keys are supported, hashing cost scales with key length (O(k)), and extremely long keys can dominate runtime even when table operations are otherwise efficient.

### Summary
A deterministic, Zero-COM, 64-bit VBA hash map for high-volume `String -> Variant` workloads with explicit error contracts and controlled rehash/tombstone behavior.

It is not intended as a drop-in replacement for every Scripting.Dictionary usage, but as a controlled infrastructure component for scenarios where strict key typing, deterministic behavior, and large in-memory datasets are required.

## Design goals

- **Zero-COM core**: implement dictionary behavior without `Scripting.Dictionary`, `Collection`, or external COM dependencies, so deployment is stable in restricted VBA environments.
- **Determinism**: ensure repeatable behavior for key validation, hashing, lookup/update semantics, and error paths under identical inputs.
- **Scalability**: support large in-memory datasets (100k-500k+ entries) with average O(1) map operations and bounded maintenance strategies.
- **Controlled load factors**: use explicit thresholds for grow/clean paths to limit chain growth, control tombstone pressure, and keep lookup latency stable.
- **Explicit error contract**: enforce predictable runtime errors (`Err 5`, `Err 457`, overflow guard) instead of silent fallbacks.
- **No implicit coercion**: accept only `String` keys and keep `Variant` payloads as provided, avoiding hidden type conversions.
- **Operational robustness under churn**: remain stable under mixed insert/remove patterns via tombstone accounting plus periodic compaction (`RehashClean`).
- **64-bit focus**: optimize for modern Office/VBA 64-bit runtimes, including numeric safety in capacity growth paths and large-array operation patterns.

## When to use it / When NOT to use it

### When to use it

- Large ETL or transformation workflows in Excel/VBA where in-memory key lookup is a core operation.
- Workloads with sustained cardinality above ~100k entries, where controlled load-factor behavior matters.
- Runtime environments that must avoid COM-bound containers and require a Zero-COM internal core.
- Pipelines that require deterministic key semantics and reproducible error behavior across executions.
- Codebases that need explicit error contracts for invalid keys, missing keys, and duplicate inserts.
- Mutation-heavy workloads with significant insert/remove churn, where tombstone cleanup and rehash maintenance are relevant.

### When NOT to use it

- Data models that require non-String keys (numeric, object, or composite key types without external encoding).
- Projects that must support VBA 32-bit as a hard compatibility target.
- Flows that require strict contractual ordering guarantees beyond snapshot behavior.
- Small datasets where minimal code surface and simpler native structures are preferred over infrastructure-grade controls.
- Scenarios requiring built-in persistence, durability, or on-disk indexing semantics.
- Scenarios requiring concurrent multi-thread access or thread-safe mutation patterns.

## Architecture overview

### Core storage model

`dictHandler` uses an in-memory hash map with two primary arrays:

- `mBuckets() As Long`: bucket heads, sized to a power of two, initialized to `-1`.
- `mEntries() As Entry`: entry records (append-oriented for used slots), where each record contains key/value payload and chain metadata.

Power-of-two sizing is intentional: bucket lookup uses bit masking, avoiding modulo in the hot path.

### Indexing and entry layout

Bucket selection is computed as:

```vb
bucket = hash And (capacity - 1)
```

Each entry stores:

- `Key As String`
- `Value As Variant`
- `Hash As Long`
- `NextIndex As Long`
- `State As Byte` (`0=Unused`, `1=Live`, `2=Tombstone`)

This layout keeps chain traversal local to indices and avoids object indirection.

### Chaining and collision handling

Collisions are resolved with separate chaining. `mBuckets(bucket)` points to the first entry index in that bucket chain, and each entry links to the next via `NextIndex`.

Lookup walks only the chain for the selected bucket and validates both hash and binary key equality.

### Tombstone lifecycle

On remove, the entry is unlinked from the active chain, `Key/Value` are cleared, and state becomes tombstone. Tombstones remain in used-space accounting until compaction.

This preserves structural accounting under churn while avoiding immediate full compaction on every remove.

### RehashGrow and RehashClean

- **RehashGrow**: doubles capacity, then rebuilds bucket heads and `NextIndex` links for live entries.
- **RehashClean**: compacts live entries into a fresh contiguous region, resets tombstones, and rebuilds buckets.

Grow is triggered by used-load pressure; clean is triggered by tombstone ratio / used-load thresholds.

### Load factors

Two load views are tracked:

- **LiveLoadFactor** = `liveCount / bucketCount`
- **UsedLoadFactor** = `usedCount / bucketCount` (includes tombstone history)

Using both avoids blind spots where live density looks acceptable but tombstone pressure degrades operational behavior.

### Hash complexity

Hashing cost is `O(k)` where `k` is key length (`String`).
Table operations are average `O(1)` after hashing, but very long keys can dominate end-to-end cost.

### ASCII layout

```text
mBuckets (Long, size = power-of-two)

[0] ->  5  ----+
[1] -> -1      |
[2] -> 12 --+  |
[3] ->  9 -|---+
...          |    

mEntries (Entry UDT array)

idx  state   key         hash    next
---  -----   ----------  ------  ----
 5   Live    "SKU00017"  48123    3
 3   Live    "SKU10200"  12877   -1
 9   Live    "SKU90001"  77821   -1
12   Live    "SKU33010"  66310    4
 4   Tomb    ""              0    -1

Traversal example:
- bucket 0 head = 5
- entry 5 -> next 3 -> next -1
```

## Public API reference

### Add

**Signature**

```vb
Public Sub Add(ByVal key As Variant, ByVal value As Variant)
```

**Behavior**

- Inserts a new key/value pair.
- Fails if the key already exists.

**Errors**

- `Err 5` for invalid key type.
- `Err 457` for duplicate key.

**Complexity**

- Average `O(1)` table operation.
- Includes hashing cost `O(k)`, where `k` is key length.

**Notes**

- Key must be a `String` at runtime (binary semantics).
- Value is stored as `Variant` without key coercion.

### SetValue

**Signature**

```vb
Public Sub SetValue(ByVal key As Variant, ByVal value As Variant)
```

**Behavior**

- Upserts a key/value pair.
- Inserts when key is missing; overwrites when key exists.

**Errors**

- `Err 5` for invalid key type.

**Complexity**

- Average `O(1)` table operation.
- Includes hashing cost `O(k)`, where `k` is key length.

**Notes**

- Key must be a `String` at runtime.
- Overwrite preserves key identity and updates stored value.

### Exists

**Signature**

```vb
Public Function Exists(ByVal key As Variant) As Boolean
```

**Behavior**

- Returns `True` if key is present in live entries; otherwise `False`.

**Errors**

- `Err 5` for invalid key type.

**Complexity**

- Average `O(1)` table operation.
- Includes hashing cost `O(k)`, where `k` is key length.

**Notes**

- Validates key type before lookup.
- Uses binary key semantics.

### Item

**Signature**

```vb
Public Function Item(ByVal key As Variant) As Variant
```

**Behavior**

- Returns the value bound to the specified key.

**Errors**

- `Err 5` for invalid key type.
- `Err 5` for missing key.

**Complexity**

- Average `O(1)` table operation.
- Includes hashing cost `O(k)`, where `k` is key length.

**Notes**

- Missing-key access is explicit error, not fallback.
- Returned value is a `Variant` snapshot of stored payload.

### Remove

**Signature**

```vb
Public Sub Remove(ByVal key As Variant)
```

**Behavior**

- Removes the key from active lookup path.

**Errors**

- `Err 5` for invalid key type.
- `Err 5` for missing key.

**Complexity**

- Average `O(1)` table operation.
- Includes hashing cost `O(k)`, where `k` is key length.

**Notes**

- Removal updates internal state and may trigger maintenance.
- Semantics are explicit: missing key is an error.

### Clear

**Signature**

```vb
Public Sub Clear()
```

**Behavior**

- Resets the map to an empty default state.

**Errors**

- No explicit runtime error is raised by contract.

**Complexity**

- `O(capacity)` due to array reset.

**Notes**

- Clears all keys, values, and counters.

### Keys

**Signature**

```vb
Public Function Keys() As Variant
```

**Behavior**

- Returns a snapshot array containing live keys.

**Errors**

- No explicit runtime error is raised by contract.

**Complexity**

- `O(n)` over used entry region.

**Notes**

- Returns a 0-based array.
- Order reflects insertion order but is not contractual.
- Returns `Array()` when empty.

### Items

**Signature**

```vb
Public Function Items() As Variant
```

**Behavior**

- Returns a snapshot array containing live values.

**Errors**

- No explicit runtime error is raised by contract.

**Complexity**

- `O(n)` over used entry region.

**Notes**

- Returns a 0-based array.
- Order reflects insertion order but is not contractual.
- Returns `Array()` when empty.

### TryGet

**Signature**

```vb
Public Function TryGet(ByVal key As Variant, ByRef outValue As Variant) As Boolean
```

**Behavior**

- Attempts read by key without raising on missing key.
- Returns `True` and sets `outValue` when found; otherwise returns `False`.

**Errors**

- `Err 5` for invalid key type.

**Complexity**

- Average `O(1)` table operation.
- Includes hashing cost `O(k)`, where `k` is key length.

**Notes**

- On missing key, `outValue` is cleared to `Empty`.

### Count

**Signature**

```vb
Public Property Get Count() As Long
```

**Behavior**

- Returns number of live entries.

**Errors**

- No explicit runtime error is raised by contract.

**Complexity**

- `O(1)`.

**Notes**

- Excludes tombstone slots.

### Capacity

**Signature**

```vb
Public Property Get Capacity() As Long
```

**Behavior**

- Returns current bucket capacity.

**Errors**

- No explicit runtime error is raised by contract.

**Complexity**

- `O(1)`.

**Notes**

- Capacity is managed internally and remains power-of-two.

### LiveLoadFactor

**Signature**

```vb
Public Property Get LiveLoadFactor() As Double
```

**Behavior**

- Returns live density (`liveCount / bucketCount`).

**Errors**

- No explicit runtime error is raised by contract.

**Complexity**

- `O(1)`.

**Notes**

- Returns `0` when capacity is zero.

### UsedLoadFactor

**Signature**

```vb
Public Property Get UsedLoadFactor() As Double
```

**Behavior**

- Returns used density (`usedCount / bucketCount`).

**Errors**

- No explicit runtime error is raised by contract.

**Complexity**

- `O(1)`.

**Notes**

- Used count includes live plus historical tombstone region.

### TombstoneRatio

**Signature**

```vb
Public Property Get TombstoneRatio() As Double
```

**Behavior**

- Returns tombstone proportion inside the used region.

**Errors**

- No explicit runtime error is raised by contract.

**Complexity**

- `O(1)`.

**Notes**

- Returns `0` when used region is empty.

### API Contract Summary

- Keys are validated at runtime and must contain a String value (binary semantics).
Passing any non-String key raises Err 5.
- No implicit coercion of keys.
- Duplicate insert via Add raises Err 457.
- Missing key via Item/Remove raises Err 5.
- Hashing cost scales with key length.
- Keys()/Items() return 0-based snapshot arrays.
- Order of snapshots reflects insertion order but is not contractual.
>>>>>>> da4b77c579d3393722f5f97ea5b921b3acdd3833

## Error model and guarantees

This module uses an explicit runtime error contract. Error paths are part of the API semantics and are intended to be handled by callers using standard VBA error control (`On Error` patterns). The implementation does not attempt to hide invalid usage through fallback values or silent conversions.

### Runtime errors

- **Err 5 (invalid key type)**: raised when a key argument is not a runtime `String` value. This applies to key-consuming operations such as `Add`, `SetValue`, `Exists`, `Item`, `Remove`, and `TryGet`.
- **Err 5 (missing key on access/removal)**: raised by `Item` and `Remove` when the requested key is not present in the live keyspace.
- **Err 457 (duplicate key on Add)**: raised by `Add` when the key already exists. `SetValue` should be used for overwrite/upsert behavior.
- **Err 6 (capacity overflow in RehashGrow)**: raised when capacity doubling cannot be represented safely within practical VBA `Long` array constraints during growth.

No additional undocumented error paths are part of the intended contract for normal use. In particular, the module does not implement permissive fallback behavior for these conditions.

### Semantics and negative guarantees on error handling

The component intentionally avoids implicit recovery mechanics:

- No silent fallback behavior is provided for invalid or missing keys.
- No implicit key coercion is performed; key validation is strict and runtime-typed.
- No implicit default values are returned for missing `Item` access.
- No forced full compaction is executed on every `Remove`; cleanup is maintenance-driven rather than per-operation compulsory.

This preserves observability of misuse and keeps operational cost predictable under large workloads.

### Behavioral guarantees

Under the declared usage model, the following properties are guaranteed:

- **Deterministic hashing behavior** for identical key sequences and execution paths.
- **Stable average O(1) lookup/update behavior** under configured load-factor maintenance thresholds.
- **Snapshot semantics** for `Keys()` and `Items()`: returned arrays are materialized snapshots, not live views.
- **Binary comparison semantics** for keys (`vbBinaryCompare` behavior).
- **Public API excludes tombstones**: tombstone/internal removed states are never surfaced as valid keys/items through public member calls.

These guarantees assume standard VBA single-thread execution and non-adversarial workloads consistent with the module design intent.

### Non-guarantees

- No contractual key/item ordering guarantee across snapshots.
- No cryptographic guarantees for hash behavior or collision properties.
- No thread safety guarantee for concurrent mutation/access.
- No compatibility guarantee for VBA 32-bit runtimes.
<<<<<<< HEAD
- No adversarial collision resistance guarantee against crafted key distributions.
=======
- No adversarial collision resistance guarantee against crafted key distributions.
>>>>>>> da4b77c579d3393722f5f97ea5b921b3acdd3833

## Performance characteristics

Performance behavior in `dictHandler` should be interpreted as a set of trends rather than fixed numbers. Internal benchmark scenarios were designed to stress realistic VBA workloads (large insert phases, random lookup patterns, partial removals, and cleanup cycles), and the observed behavior is primarily driven by cardinality, key length, and mutation patterns.

For insert-heavy phases, scaling from 100k to 500k entries generally preserves stable average operation cost while increasing total work proportionally to entry count. This is consistent with average `O(1)` table operations under maintained load factors. The dominant non-constant term is key hashing (`O(k)`), so key length contributes directly to insertion and lookup cost even when chain depth remains controlled.

Random lookup behavior remains stable when maintenance thresholds keep chain pressure bounded. Under well-distributed key sets and active grow/clean maintenance, random-access degradation tends to be limited and gradual rather than abrupt. In practical terms, lookup throughput changes with cardinality, but not with a collapse pattern expected from unmanaged chain inflation.

For remove-50% scenarios, behavior depends on whether cleanup is allowed to run after churn accumulates. Remove operations themselves remain average `O(1)`, but tombstones increase used-space pressure and can affect downstream operation cost if not compacted. `RehashClean` typically restores a healthier internal state by reducing tombstone ratio and re-densifying live entries. The effect is not “free” (it is linear in active structure size), but it reduces sustained degradation in mutation-heavy phases.

In internal compare-mode benchmark runs using `Scripting.Dictionary`, binary comparison paths usually show lower degradation than text comparison paths at high cardinality. This trend is expected because binary semantics avoid additional text-normalization behavior. The difference is workload-dependent but can become materially visible as key counts grow and lookup/update frequency rises.

Long keys are a first-order performance factor. Even with stable bucket behavior, very long string keys can dominate runtime due to repeated `O(k)` hashing cost. Under high cardinality, key-length effects can produce order-of-magnitude differences relative to short-key datasets, independent of table maintenance quality.

Operational robustness under churn is strongly linked to the tombstone lifecycle. Workloads with repeated insert/remove cycles show significantly lower long-run degradation when cleanup thresholds are respected than when tombstones are allowed to accumulate unchecked. This is a structural behavior trend, not a platform-specific timing claim.

Benchmark outcomes are environment-dependent. CPU class, memory bandwidth/pressure, Office build, VBA runtime behavior, and workbook context can all materially shift observed throughput. Internal benchmark modules are available in the repository (`modulos_Zero-COM_parcial/Mod_DictHandler_Benchmark.bas` and stress/validation test modules) and should be used in the target deployment environment for meaningful interpretation.

### Observed trends (internal benchmarks)

- Insert scaling from 100k to 500k remains close to linear in total work, with controlled per-operation degradation under active maintenance.
- Random lookup performance shows significantly lower degradation when load factors remain within configured thresholds.
- Remove-heavy phases show noticeable drift if tombstones accumulate; post-clean phases recover with materially better steady-state behavior.
- Binary key comparison paths generally exhibit lower degradation than text-comparison paths at larger cardinalities.
- Long-key scenarios can produce order-of-magnitude runtime differences compared to short-key scenarios, even with similar entry counts.

### Measurement considerations

- Distinguish cold runs from warm runs; first-pass execution may include one-time runtime effects that distort steady-state interpretation.
- Measure with representative key lengths; key-size distribution can dominate hash cost and mislead conclusions if synthetic keys are too short.
- Account for memory pressure in large runs; paging or allocator pressure can shift outcomes independently of hash-map logic.
- Keep benchmark shape consistent (insert/lookup/remove mix), since churn profile materially changes tombstone dynamics and cleanup frequency.
- Interpret results in VBA’s single-thread execution model; no concurrent execution hides or amortizes hotspot costs.
<<<<<<< HEAD
- Validate in the target Office/VBA version, because runtime differences across builds can affect relative trends.
=======
- Validate in the target Office/VBA version, because runtime differences across builds can affect relative trends.
>>>>>>> da4b77c579d3393722f5f97ea5b921b3acdd3833

## Installation and usage

`DictHandler_ZC` is organized to keep source, documentation, and validation assets separated:

- `/src`: production module(s), including `dictHandler.cls`.
- `/docs`: technical documentation (this README and related notes).
- `/tests`: optional test/benchmark modules when included in the repository snapshot.

### Importing into a VBA project

Use the standard VBA import flow; no custom installer is required.

1. Open the target workbook/add-in in Excel.
2. Open the VBA editor (`ALT+F11`).
3. In Project Explorer, select the target VBA project.
4. Use `File -> Import File...`.
5. Select `DictHandler_ZC/src/dictHandler.cls`.
6. Confirm the class appears in the project tree as `dictHandler`.
7. Save the workbook/add-in and run a smoke test (create instance, add/read key).

### Runtime requirements

- VBA 64-bit runtime.
- No external COM references required for core dictionary functionality.
- No special reference toggles in `Tools -> References` are required for `dictHandler.cls`.

### Environment assumptions

- No registry changes are required.
- No ActiveX controls are required.
- No dependency on `Scripting.Dictionary` or other COM dictionary containers for core operation.

### Minimal usage

```vb
Public Sub Demo_DictHandler_Minimal()
    Dim d As dictHandler
    Set d = New dictHandler

    d.Add "k1", 100
    Debug.Print d.Exists("k1")     ' True
    Debug.Print d.Item("k1")       ' 100

    d.Remove "k1"
    Debug.Print d.Count             ' 0
End Sub
```

### Optional validation modules

Benchmark and stress modules are optional and can be imported separately for characterization:

- Benchmark module: run the public benchmark entry procedure to evaluate insert/lookup/remove trends in your environment.
- Stress module: run the public stress entry procedure to validate churn, cleanup, and distribution behavior.

Typical flow:

1. Import the module(s) into the same VBA project as `dictHandler`.
2. Open Immediate Window (`Ctrl+G`).
3. Execute the module entry procedure (for example, benchmark runner or stress runner).
4. Review `Debug.Print` output and compare results across target machines/Office builds.

<<<<<<< HEAD
For reproducible interpretation, run tests in the same Office version, workbook profile, and memory conditions expected in production.
=======
For reproducible interpretation, run tests in the same Office version, workbook profile, and memory conditions expected in production.
>>>>>>> da4b77c579d3393722f5f97ea5b921b3acdd3833

## Versioning and compatibility policy

Current released version is **1.0.0**.

This project follows semantic versioning intent for public-facing behavior of `dictHandler` in VBA 64-bit environments:

- **MAJOR**: breaking API or contract changes.
- **MINOR**: backward-compatible feature additions or extensions.
- **PATCH**: bug fixes, robustness updates, and internal improvements that preserve public contracts.

Version policy applies to documented **public members** and their declared semantics. Within a given MAJOR line (for example, `1.x.y`), public API compatibility is expected to remain stable unless explicitly documented otherwise.

### Compatibility guarantees

Within the same MAJOR version:

- Public method/property names and callable signatures are expected to remain stable.
- Declared runtime error semantics are expected to remain stable.
- Declared key validation rules and snapshot semantics are expected to remain stable.

The following are **not** covered by strict compatibility guarantees:

- `Friend` debug/instrumentation members.
- Internal counters, thresholds, memory layout choices, and maintenance heuristics.
- Any internal helper procedures not part of the public API surface.

Internal implementation details are not contractual and may evolve across MINOR/PATCH releases as long as public contracts are preserved.

### Breaking change definition

A change is considered breaking (MAJOR) if it alters expected behavior for existing callers, including but not limited to:

- Changing public method or property signatures.
- Changing documented error semantics (for example, different error numbers/conditions).
- Changing key validation behavior (for example, relaxing or altering strict String runtime validation).
- Changing `Keys()` / `Items()` snapshot semantics in a way that breaks existing usage assumptions.

If any of the above changes are introduced, versioning policy requires a MAJOR increment.

### Performance and implementation caveats

Performance characteristics are operational observations, not contractual guarantees. Throughput and latency behavior depend on runtime, workload, key distribution, key length, memory pressure, and Office/VBA build characteristics.

Hash algorithm details are treated as implementation internals unless explicitly declared frozen in a future compatibility statement. Consumers should rely on documented external semantics, not hash identity or hash-code persistence assumptions.

### 64-bit scope policy

<<<<<<< HEAD
Compatibility policy is explicitly scoped to **VBA 64-bit** targets. No compatibility commitment is made for VBA 32-bit runtimes. Any future broadening of runtime support would be documented as a separate policy decision with explicit versioning notes.
=======
Compatibility policy is explicitly scoped to **VBA 64-bit** targets. No compatibility commitment is made for VBA 32-bit runtimes. Any future broadening of runtime support would be documented as a separate policy decision with explicit versioning notes.
>>>>>>> da4b77c579d3393722f5f97ea5b921b3acdd3833

## Limitations

This module intentionally adopts a constrained design to prioritize deterministic behavior, explicit contracts, and operational predictability in VBA 64-bit. The following limitations are structural characteristics of that design, not incidental defects.

Key space is strictly `String`-only at runtime. Key arguments are validated before map operations, and non-String keys are rejected by contract. This keeps equality and hashing semantics unambiguous but excludes native numeric/object key domains unless callers encode those keys to strings externally.

Hash computation cost is proportional to key length (`O(k)`). For short business keys this is typically small, but very long keys can dominate end-to-end operation cost even when table-level behavior remains average `O(1)`. The hash function is non-cryptographic and optimized for deterministic indexing, not security properties.

Because hashing is non-cryptographic, there is no adversarial collision hardening guarantee. Crafted key distributions may increase chain pressure beyond typical workload expectations. The implementation relies on internal load-factor maintenance and rehash policies, not on attack-resistant hashing strategies.

Capacity management uses power-of-two growth. When threshold conditions are met, capacity doubles (for example, `524,288 -> 1,048,576`). This strategy keeps index computation efficient but can produce stepwise memory growth, with temporary pressure during resize/rehash transitions.

Snapshot accessors (`Keys()` / `Items()`) allocate fresh arrays on each call. That allocation is linear in live entry count and can be expensive in allocation-sensitive or high-frequency snapshot patterns. Returned snapshots are detached views, which improves isolation but increases per-call memory and copy cost.

`RehashClean` is a linear compaction pass over the used region. It is effective for tombstone cleanup but not constant-time; large structures incur visible maintenance cost when compaction runs. This is a deliberate trade-off between long-run churn stability and per-clean execution cost.

Execution assumes VBA’s single-thread model. No concurrent safety guarantees are provided for shared mutable access. The design also provides no persistence layer (no on-disk state, journaling, or recovery semantics); data lifetime is in-memory and process-scoped.

<<<<<<< HEAD
Remove operations do not perform incremental full compaction on each call. Instead, removed entries transition through tombstone accounting until cleanup criteria are met. This avoids per-remove heavy maintenance but allows temporary tombstone accumulation by design.
=======
Remove operations do not perform incremental full compaction on each call. Instead, removed entries transition through tombstone accounting until cleanup criteria are met. This avoids per-remove heavy maintenance but allows temporary tombstone accumulation by design.
>>>>>>> da4b77c579d3393722f5f97ea5b921b3acdd3833
