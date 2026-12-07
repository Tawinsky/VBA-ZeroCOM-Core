# Architecture & Internal Design

This document details the low-level engineering decisions, memory layouts, cross-bitness ABI guarantees, and runtime ceilings across `VBA-ZeroCOM-Core`.

## 1. Two-Tier Dependency Philosophy

In enterprise Excel/VBA deployments, external COM libraries introduce two distinct failure modes:

1. **Compile-time TypeLib breakage (`MISSING:` references)** when moving workbooks or `.xlam` add-ins across Office versions.
2. **Runtime COM activation failures and marshalling overhead** when `scrrun.dll` (`Scripting.*`) is blocked by endpoint security or called millions of times across `IDispatch`.

`VBA-ZeroCOM-Core` addresses both through a strict two-tier boundary:

### Layer 0 — Strict Zero-COM (`dictHandler.cls`, `FileHandler.bas`)

* **Zero `CreateObject` calls** and **zero `IDispatch` late-binding**.
* `dictHandler.cls` operates entirely over contiguous native VBA arrays (`Long()` buckets + `Entry()` UDTs) and uses a single Win32 memory intrinsic (`RtlMoveMemory`) to read UTF-16 code units without temporary string allocations.
* `FileHandler.bas` invokes flat C exports in core Windows system DLLs (`kernel32.dll`, `shell32.dll`, `crypt32.dll`, `version.dll`) via `Declare PtrSafe` pointers (`StrPtr` / `VarPtr`).

### Layer 1 — Zero-Reference OS Transport (`NetHandler.bas`)

* Requires **zero VBA project references** (`Tools -> References` remains untouched).
* Wraps the Windows-native `WinHttp.WinHttpRequest.5.1` COM component (`winhttp.dll`) inside a managed singleton session.
* Why `WinHTTP` instead of raw Winsock (`ws2_32.dll`) + SChannel (`secur32.dll`)? Implementing manual TLS 1.2/1.3 handshakes and HTTP/1.1 chunked framing in pure VBA pointer arithmetic requires thousands of lines of crash-prone buffer management while calling the exact same OS SChannel stack that `winhttp.dll` already executes in native C++.

## 2. `dictHandler.cls` (`v1.1.0`) Internals

### Separate Chaining Over Contiguous Arrays

Instead of allocating individual heap objects per node (which causes severe COM reference-counting teardown pauses when freeing $>100\text{k}$ nodes in VBA), `dictHandler` stores all nodes inside a contiguous `Entry` UDT array:

* `mBuckets() As Long`: Sized to a power of two ($2^4 = 16$ initial capacity). Stores the 0-based index of the head `Entry` in each bucket, or `-1` (`SENTINEL_NONE`) when empty. Bucket lookup uses bitmasking (`hashCode And (mBucketCount - 1)`) rather than modulo division.
* `mEntries() As Entry`: Append-only slot region containing `Key As String`, `Value As Variant`, `Hash As Long`, `NextIndex As Long`, and `State As Byte` (`0 = UNUSED`, `1 = LIVE`, `2 = TOMBSTONE`).

### Zero-Allocation `Djb2Xor33` Hashing

Standard VBA hash functions iterate keys using `AscW(Mid$(keyText, i, 1))`, forcing `SysAllocStringLen` and `SysFreeString` on the COM heap for **every character of every lookup**.

`dictHandler` eliminates per-character allocations:

1. A module-level reusable buffer `mWordBuf() As Long` (initialized to 128 `Long` elements = 256 UTF-16 characters, doubling on demand) receives raw UTF-16 code units from `StrPtr(keyText)` in a single `RtlMoveMemory` call (`wordCount * 4` bytes).
2. Each 32-bit `Long` word unpacks two 16-bit UTF-16 code units (`ch1` in low word, `ch2` in high word) directly in CPU L1 cache without using VBA's 16-bit `Integer` type.

### Bit-Exact 32-bit vs. 64-bit Hash Parity

`Djb2Xor33` computes the recurrence:

$$
h_{k} = \left((h_{k-1} \times 33) \oplus c_k\right) \bmod 2^{31}
$$

On 32-bit VBA, multiplying a 31-bit `Long` by `33` overflows signed 32-bit `Long` (`Max = 2,147,483,647`), and `LongLong` is unavailable outside `#If Win64`.

* **x64 path (`#If Win64`):** Uses native 64-bit `LongLong` arithmetic masked with `&H7FFFFFFF`.
* **x86 path (`#Else`):** Splits `h32` into a 16-bit low limb (`lo16 = h32 And &HFFFF&`) and a 15-bit high limb (`hi15 = (h32 \ &H10000) And &H7FFF&`), multiplies both by `33&`, propagates carry (`lo16 \ &H10000`), recombines, XORs `ch`, and masks to 31 bits. Both platforms produce **bit-for-bit identical hashes and bucket placements** for any UTF-16 string.

### Tombstone & Load-Factor Maintenance Gates

* **Deletion (`Remove`):** Unlinks the entry from its singly linked bucket chain in $O(1)$ average time, clears `Key` and `Value` immediately (preventing object reference leaks), and marks the slot `STATE_TOMBSTONE`.
* **Compaction (`RehashClean`):** Triggered automatically during `Remove` or prior to insertion when `TombstoneRatio > 0.3` or `UsedLoadFactor > 0.9`. Compacts all `STATE_LIVE` entries into a dense `0 .. mLiveCount - 1` region and resets `mTombstones = 0`.
* **Growth (`RehashGrow`):** Triggered prior to insertion when `(mUsedCount + 1) / mBucketCount > 0.75`. Doubles `mBucketCount` using a `Double` pre-check to raise deterministic `Err 6` before signed 32-bit `Long` overflow.

## 3. `FileHandler.bas` (`v2.4.3`) Internals & Win32 ABI

### End-to-End Unicode Handle I/O & Lock-Tolerant Sharing

Built-in VBA file statements (`Open ... For Binary`, `Dir$`, `Kill`, `MkDir`, `FileCopy`) convert VBA's internal UTF-16 `BSTR` strings to the active Windows ANSI codepage (`CP_ACP`) before calling legacy `*A` Win32 APIs. Any path containing characters outside the local codepage fails with `Err 52`, `Err 53`, or `Err 76`.

`FileHandler` bypasses VBA's I/O runtime completely:

* **Streams & Concurrent Sharing:** `CreateFileW`, `GetFileSize`, `ReadFile`, `WriteFile`, and `CloseHandle` receive UTF-16 pointers directly via `StrPtr(resPath)`. Read streams negotiate `FILE_SHARE_READ Or FILE_SHARE_WRITE Or FILE_SHARE_DELETE` (`&H7`) so files concurrently held open in read/write mode by Excel or OneDrive sync never fail with `ERROR_SHARING_VIOLATION` (Win32 error `32`).
* **Non-Reentrant Cleanup Discipline:** Every stream procedure captures `Err.LastDllError` immediately after Win32 calls, closes open handles inside a deterministic `Cleanup:` block, and explicitly disarms the local VBA error trap (`On Error GoTo 0`) prior to re-raising `Err 6` or `Err 75`—preventing infinite `EH: <-> Cleanup:` re-entry loops.
* **Directory Traversal:** `ListFilesIO` uses `FindFirstFileW` / `FindNextFileW` with a fixed 592-byte `WIN32_FIND_DATAW` structure (`cFileName(0 To 519) As Byte`). `ExtractFindFileName` scans for the UTF-16 double-null terminator (`00 00`) on even byte offsets and copies the exact byte length once via `RtlMoveMemoryPtr`.

### Cross-Bitness ABI Packing (`SHFileOperationW`)

`FolderDeleteRecursiveIO` delegates silent recursive deletion to `shell32.dll!SHFileOperationW`. In the Windows SDK (`shellapi.h`), `SHFILEOPSTRUCTW` is compiled under `#include <pshpack1.h>` (1-byte alignment) on 32-bit x86, whereas 64-bit x64 uses natural 8-byte alignment:

* **x64 (`56 bytes`):** `fFlags` (`WORD`, 2 bytes) is followed by 2 bytes of natural padding before `fAnyOperationsAborted` (`BOOL`, 4 bytes), matching a standard VBA UDT where `fFlags` is declared `As Long`.
* **x86 (`30 bytes`):** `fFlags` is strictly 2 bytes at offset `16` with **zero padding** before `fAnyOperationsAborted` at offset `18`. Because VBA UDTs enforce 4-byte alignment on `Long` fields (which would shift subsequent fields by 2 bytes and corrupt stack/pointer reads) and `VBA-ZeroCOM-Core` avoids `Integer` types, the `#Else` branch populates an exact `packedOp(0 To 29) As Byte` array via `RtlMoveMemoryPtr` and passes `VarPtr(packedOp(0))` by value.

## 4. `NetHandler.bas` (`v2.4.1`) Internals

* **Singleton Session & Cookie Jar:** `mPersistentHTTP` maintains a single `WinHttp.WinHttpRequest.5.1` instance across calls so `Set-Cookie` headers negotiated during `HttpLoginNet` or initial handshakes persist automatically across subsequent `HttpExecuteNet`, `HttpUploadNet`, and `HttpDownloadFileNet` calls until `HttpResetSessionNet` is invoked.
* **TLS Hardening (`ConfigureRequest`):** Every request resets active state (`.Abort`), applies explicit resolve/connect/send/receive timeouts, enforces modern TLS protocols (`WinHttpRequestOption_SecureProtocols = &H2800`), and enforces strict certificate validation (`WinHttpRequestOption_SslErrorIgnoreFlags = 0`).
* **Zero-Allocation URL Encoding:** Static lookup tables (`mHexLut(0..255)` storing `"%00".."%FF"`, `mCharLut(0..255)`, and boolean RFC 3986 unreserved masks) are initialized once per session. `URLEncodeUTF8` and `URLEncodeAnsi` pre-count exact output length in pass 1 and overwrite a single preallocated `String$` buffer via `Mid$` statements in pass 2 with zero per-byte heap allocations.
* **Single-Buffer Binary Multipart Assembly (`HttpUploadNet`):** Instead of decoding files to UTF-16 `String`, concatenating boundaries, and re-encoding to UTF-8 (which triples peak RAM usage and corrupts binary files like `.xlsx`, `.pdf`, or `.zip`), `HttpUploadNet` reads raw file bytes via `FileHandler.StreamReadBinaryIO`, computes exact byte offsets for all boundary headers and `extraParams` fields, and copies segments into one `Byte()` payload via `RtlMoveMemoryPtr`.

## 5. Structural Ceilings vs. Process Memory Limits

While algorithmic and structural capacities are **100% identical** between 32-bit and 64-bit VBA, Windows process address space imposes different practical ceilings at runtime:

| Subsystem | Code / ABI Limit (x86 & x64) | Practical Runtime Ceiling on x86 Office | Practical Runtime Ceiling on x64 Office |
| :--- | :--- | :--- | :--- |
| **`dictHandler` Buckets** | $2^{30} = 1,073,741,824$ (`Long`) | ~150k–400k live entries before contiguous `ReDim` hits 2–4 GB heap fragmentation (`Err 7`) | Multi-million live entries (bounded by physical RAM) |
| **`FileHandler` Streams** | $2^{31} - 1 = 2,147,483,647$ bytes (~2 GB) | ~250–500 MB single UTF-8 file (requires contiguous `Byte()` + UTF-16 `String` simultaneously) | Up to 2 GB Win32 `Long` buffer limit (`Err 6` guard above 2 GB) |
| **`NetHandler` Uploads** | $2^{31} - 1$ bytes (`Byte()` buffer) | ~300–600 MB contiguous `Byte()` payload | Up to 2 GB `Byte()` buffer / server upload limit |

## 6. Memory Hygiene & Security Model

VBA strings (`BSTR`) are immutable-length buffers managed by the Windows Automation allocator (`oleaut32.dll`). Setting `secret = ""` or letting a local `String` go out of scope frees the descriptor to the OS heap cache **without erasing the underlying UTF-16 plaintext bytes**, leaving tokens, passwords, and session payloads recoverable in process memory dumps.

* **`FileHandler.SecureWipeString(ByRef targetString As String)`:** Calls `kernel32.dll!RtlFillMemory` directly on `StrPtr(targetString)` across `LenB(targetString)` bytes with `0` *in place* before reassigning `targetString = vbNullString`.
* **Caller Discipline:** Always pass variables directly (`SecureWipeString token`), never wrapped in parentheses (`SecureWipeString (token)`), because extra parentheses force VBA to pass a temporary `ByVal` copy and leave the caller's original `BSTR` untouched.
* `NetHandler` automatically scrubs request `payload` strings, login credentials/responses, and multipart buffers inside deterministic `Cleanup:` blocks, and `Erase`s transient `Byte()` arrays immediately after transmission.