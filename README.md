# VBA-ZeroCOM-Core

Deterministic data structures, native Win32 Unicode filesystem/stream I/O, and zero-reference HTTP transport for industrial **VBA7+ (32-bit & 64-bit)** applications on Windows.

`VBA-ZeroCOM-Core` eliminates external COM automation dependencies (`Scripting.Dictionary`, `Scripting.FileSystemObject`, `ADODB.Stream`, and `MSXML2`) that frequently fail under corporate Group Policy restrictions, broken TypeLib references, ANSI path limitations, and marshalling overhead in high-volume Excel/Access pipelines.

---

## Architectural Layers & Module Matrix

The library is structured into two explicit dependency tiers so projects can import either individual Layer 0 primitives or the full stack:

| Layer | Module | Version | Dependency Model | Replaces | Core Capabilities |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **Layer 0** *(Strict Zero-COM)* | [`src/dictHandler.cls`](src/dictHandler.cls) | `v1.1.1` | `VBE7.dll` / `kernel32.dll` (init/rehash only; zero P/Invoke in hot path). Standalone. | `Scripting.Dictionary` (`scrrun.dll`) | Deterministic `Djb2Xor33` hash map, zero-copy `SafeArray1D` word span, power-of-two buckets, tombstone compaction, bit-exact x86/x64 parity. |
| **Layer 0** *(Strict Zero-COM)* | [`src/FileHandler.bas`](src/FileHandler.bas) | `v2.4.3` | Win32 flat C APIs (`kernel32`, `shell32`, `crypt32`, `version`). Standalone. | `Scripting.FileSystemObject`, `ADODB.Stream`, VBA `Open`/`Dir`/`Kill` | End-to-end UTF-16 path & lock-tolerant stream I/O (`CreateFileW`), UTF-8/ANSI transcoding, Base64, OneDrive URL resolution, MotW ADS removal, physical BSTR RAM zeroing. |
| **Layer 1** *(Zero-Reference Transport)* | [`src/NetHandler.bas`](src/NetHandler.bas) | `v2.4.1` | Requires `FileHandler` + `dictHandler` + OS-native `winhttp.dll` (`WinHttpRequest.5.1`). | `MSXML2.XMLHTTP`, `MSXML2.ServerXMLHTTP`, TypeLib refs | Persistent cookie-aware HTTP/HTTPS session, TLS 1.2/1.3 enforcement, custom header injection, single-buffer binary `multipart/form-data` uploads, LUT-accelerated URL encoding. |

### Dependency Graph

```text
  [dictHandler.cls]          [FileHandler.bas]       <-- Layer 0: 100% Zero-COM (Standalone)
          \                         /
           \                       /
            v                     v
               [NetHandler.bas]                      <-- Layer 1: Zero-Reference OS Transport
```

---

## Why VBA-ZeroCOM-Core?

| Problem in Classic VBA | Legacy COM Approach | VBA-ZeroCOM-Core Approach |
| :--- | :--- | :--- |
| **Corporate EDR / GPO blocks** | `CreateObject("Scripting.Dictionary")` / `FSO` blocked when `scrrun.dll` is restricted | Native VBA memory arrays (`dictHandler`) and direct Win32 kernel calls (`FileHandler`) |
| **Unicode file & path corruption** | VBA `Open`, `Dir$`, and `Kill` convert paths to system ANSI (`CP_ACP`), failing on non-local scripts | End-to-end UTF-16 `StrPtr` handles via `CreateFileW`, `FindFirstFileW`, and `DeleteFileW` |
| **UTF-8 BOM & stream overhead** | `ADODB.Stream` adds COM marshalling overhead and forces BOM or intermediate buffers | Direct `WideCharToMultiByte` (`CP_UTF8`) + `WriteFile` with explicit BOM control and zero COM instantiation |
| **Per-character hashing & P/Invoke cost** | `Mid$` / `AscW` loops allocate a `BSTR` per character; per-key `RtlMoveMemory` incurs P/Invoke overhead | Zero-copy `SafeArray1D` `Long()` span mapped directly to `StrPtr(key)` (**zero heap allocs & zero API calls per lookup**) |
| **32-bit vs. 64-bit hash drift** | Overflow workarounds alter hash distribution across Office bitness | Split 16-bit limb arithmetic on x86 produces bit-identical hashes to x64 `LongLong` |
| **OneDrive `https://` workbook paths** | `ThisWorkbook.Path` returns cloud URLs that break local file I/O | `ResolveLocalPathIO` maps synced OneDrive Consumer/Commercial URLs back to local disk paths |
| **Plaintext credentials lingering in RAM** | Reassigning `str = ""` leaves the previous `BSTR` payload intact in process memory | `SecureWipeString` overwrites physical `BSTR` bytes via `RtlFillMemory` before freeing |
| **Multipart binary corruption** | Concatenating binary files into VBA `String` corrupts bytes via UTF-16 transcoding | `HttpUploadNet` assembles `multipart/form-data` payloads in a single contiguous `Byte()` buffer |

---

## Reproducible Benchmarks & Live Public Demos ([`demos/`](demos/README.md))

All benchmarks use Win32 `QueryPerformanceCounter` ($\mu\text{s}$ resolution) and deterministic PRNG datasets with zero `.xlsm` binary blobs required. Import any standalone `.bas` module from [`demos/`](demos/README.md) to measure throughput on your own hardware:

| Suite Module | Workload | Architectural Invariant & Verified Capability |
| :--- | :--- | :--- |
| [`Bench_01_HashEngine.bas`](demos/Bench_01_HashEngine.bas) | $50,000$ keys (Insert, 50/50 Hit-Miss, Upsert, 40% Churn) | Compares `dictHandler v1.1.1` (zero-copy `SafeArray1D` word span) vs. `Scripting.Dictionary` and `VBA.Collection` with exact checksum parity. |
| [`Bench_02_GridVsMemoryETL.bas`](demos/Bench_02_GridVsMemoryETL.bas) | $100,000$ orders joined against $2,000$ master SKUs | Contrasts per-cell `Range.Cells` + `.Find` COM marshalling against 2D `Variant()` RAM arrays backed by single-lookup `dictHandler.TryGet`. |
| [`Bench_03_UnicodeStreamIO.bas`](demos/Bench_03_UnicodeStreamIO.bas) | $50,000$-row multilingual UTF-8 CSV + CJK/Greek paths | Measures `CreateFileW` UTF-8 round-trip vs. `ADODB.Stream`, CJK/Greek filename fidelity vs. `VBA.Open`, and concurrent `&H7` lock sharing (zero `Error 32`). |
| [`Demo_01_PublicMacroETL.bas`](demos/Demo_01_PublicMacroETL.bas) | Live European Central Bank (ECB) 90-day EuroFX XML $\rightarrow$ $50\text{k}$ orders | Fetches live ECB XML over TLS, parses `<Cube>` nodes Zero-COM (no `MSXML2`), normalizes $50\text{k}$ multi-currency invoices to `EUR` in place, and dumps $350\text{k}$ cells. |
| [`Demo_02_RestAndMultipart.bas`](demos/Demo_02_RestAndMultipart.bas) | Live `postman-echo.com` REST + Binary Multipart + RAM Wipe | Audits LUT `URLEncodeUTF8`, Bearer auth headers, TLS Keep-Alive reuse, raw `0x89/0x00/0xFF` binary multipart upload, and `SecureWipeString`. |

---

## Platform & Runtime Support

| Environment | Status | Notes |
| :--- | :--- | :--- |
| **Windows + Office 64-bit (VBA7+)** | **Supported** | Full virtual address space; scales to multi-million entry maps and large buffers up to 2 GB ceiling. |
| **Windows + Office 32-bit (VBA7+)** | **Supported** | Bit-exact hash parity and ABI-exact Win32 struct packing (`SHFILEOPSTRUCTW` 30-byte layout). Practical dataset size bounded by 2–4 GB process address space. |
| **VBA6 and earlier (Office 2007-)** | **Unsupported** | Requires `PtrSafe` declarations and `LongPtr` pointers introduced in VBA7. |
| **macOS Office** | **Unsupported** | Relies on native Windows DLLs (`kernel32.dll`, `shell32.dll`, `crypt32.dll`, `version.dll`, `winhttp.dll`). |

---

## Installation (Critical VBE Rules)

No external references in `Tools -> References` are required.

1. Download or clone the repository (`.gitattributes` enforces `CRLF` line endings required by the VBA IDE).
2. Open the Visual Basic Editor (`Alt+F11`), right-click your VBAProject, and select **`Import File...`**.
3. Import the modules you need from `src/`:
   * **Hash map only:** `src/dictHandler.cls`
   * **Filesystem & UTF-8 streams only:** `src/FileHandler.bas`
   * **Full stack (including HTTP):** `src/dictHandler.cls`, `src/FileHandler.bas`, and `src/NetHandler.bas`

> **IMPORTANT — Do NOT Copy/Paste Module Text Manually:**
> Always use **`File -> Import File...`**. Copy-pasting source text into a blank VBE window strips hidden COM metadata headers (`VERSION 1.0 CLASS`, `Attribute VB_Name`, and `Attribute Item.VB_UserMemId = 0` on `dictHandler.Item`), breaking default-member syntax `dict("key")` and module naming.

> **Note on `Option Private Module`:**
> Both `FileHandler.bas` and `NetHandler.bas` declare `Option Private Module` at the top so their public routines remain callable across your entire VBA project or `.xlam` add-in without polluting Excel's `Alt+F8` Macro dialog. Remove that directive only if cross-project macro invocation is explicitly required.

---

## Quickstart

### 1. Deterministic Hash Map (`dictHandler`)

```vb
Public Sub DemoDictHandler()
    Dim skuStock As New dictHandler
    Dim stockQty As Variant

    ' Strict insert (raises Err 457 on duplicate key)
    skuStock.Add "SKU-1001", 42&
    skuStock.Add "SKU-1002", 15&

    ' Upsert (inserts or overwrites without raising on existing key)
    skuStock.SetValue "SKU-1001", 50&

    ' Default member syntax (enabled via VB_UserMemId = 0) or explicit .Item
    Debug.Print skuStock("SKU-1001")          ' Prints 50

    ' Non-throwing lookup for hot loops
    If skuStock.TryGet("SKU-9999", stockQty) Then
        Debug.Print stockQty
    Else
        Debug.Print "SKU not found"
    End If
End Sub
```

### 2. Unicode Streams, OneDrive Resolution & RAM Scrubbing (`FileHandler`)

```vb
Public Sub DemoFileHandler()
    Dim exportDir As String
    Dim csvPath As String
    Dim apiSecret As String

    ' Safely resolves synced OneDrive https:// paths to local disk
    exportDir = FileHandler.ResolveLocalPathIO(ThisWorkbook.Path) & "\exports"
    If Not FileHandler.FolderCreateIO(exportDir) Then Exit Sub

    csvPath = exportDir & "\catalog_utf8.csv"
    FileHandler.StreamWriteUTF8IO csvPath, "sku;title" & vbCrLf & "A-01;Piñón Ibérico", includeBOM:=False

    Debug.Print FileHandler.StreamReadUTF8IO(csvPath)

    ' Physically zero sensitive BSTR bytes in RAM before releasing variable
    apiSecret = " Bearer_Prod_Secret_99812 "
    FileHandler.SecureWipeString apiSecret
End Sub
```

### 3. Authenticated REST & Binary Multipart Upload (`NetHandler`)

```vb
Public Sub DemoNetHandler()
    Dim headers As New dictHandler
    Dim extraFields As New dictHandler
    Dim apiToken As String
    Dim endpoint As String
    Dim jsonResp As String

    apiToken = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9..."
    headers.Add "Authorization", "Bearer " & apiToken

    endpoint = "https://api.example.com/v1/items?filter=" & NetHandler.URLEncodeUTF8("status=active&region=EU")
    jsonResp = NetHandler.HttpGetTextNet(endpoint, useAnsi:=False, customHeaders:=headers)
    Debug.Print jsonResp

    ' Binary-safe multipart/form-data upload without UTF-16 corruption
    extraFields.Add "batch_mode", "strict"
    Debug.Print NetHandler.HttpUploadNet( _
        urlPath:="https://api.example.com/v1/import", _
        fieldName:="dataset", _
        fileData:="C:\Data\batch_01.csv", _
        isRawContent:=False, _
        extraParams:=extraFields, _
        fileMimeType:="text/csv")

    ' Scrub token from RAM and clear headers
    headers.Clear
    FileHandler.SecureWipeString apiToken
End Sub
```

---

## Documentation Index

* [**Architecture & Internals (`docs/ARCHITECTURE.md`)**](docs/ARCHITECTURE.md) — Memory layout, 32-bit/64-bit ABI alignment, zero-copy `SafeArray1D` hashing, capacity ceilings, and security model.
* [**`dictHandler` API Reference (`docs/API_DictHandler.md`)**](docs/API_DictHandler.md) — Complete method/property contracts, error codes, load-factor thresholds, and complexity guarantees.
* [**`FileHandler` API Reference (`docs/API_FileHandler.md`)**](docs/API_FileHandler.md) — All 20 Win32 stream, encoding, filesystem, cloud-path, Mark-of-the-Web, and RAM hygiene procedures.
* [**`NetHandler` API Reference (`docs/API_NetHandler.md`)**](docs/API_NetHandler.md) — Session lifecycle, TLS hardening, multipart binary uploads, URL encoders, and JSON error envelopes.
* [**End-to-End Examples (`docs/EXAMPLES.md`)**](docs/EXAMPLES.md) — Production patterns for in-memory ETL joins, deduplication, frequency aggregation, Unicode batch file pipelines, and authenticated REST workflows.
* [**Benchmarks & Live Demos (`demos/README.md`)**](demos/README.md) — Standalone, reproducible microsecond benchmarks and live ECB / REST workflows.

---

## License

Released under the [MIT License](LICENSE). Copyright (c) Tawinsky.