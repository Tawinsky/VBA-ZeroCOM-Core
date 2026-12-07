# `NetHandler` API Reference (`v2.4.1`)

* **Source File:** [`src/NetHandler.bas`](../src/NetHandler.bas)
* **Module Type:** Standard Module (`Option Private Module`)
* **Architectural Tier:** Layer 1 — Zero-Reference OS Transport
* **Project Dependencies:** [`FileHandler.bas`](API_FileHandler.md) + [`dictHandler.cls`](API_DictHandler.md)
* **System Dependencies:** `winhttp.dll` (`WinHttp.WinHttpRequest.5.1` via late binding) + `kernel32.dll` (`RtlMoveMemory`)
* **Supported Runtimes:** Windows VBA7+ (32-bit and 64-bit)

---

## 1. Overview & Behavioral Contracts

`NetHandler` provides a zero-reference HTTP/HTTPS client and binary-safe `multipart/form-data` upload engine without requiring compile-time `MSXML2` or `WinHTTP` TypeLib references in `Tools -> References`.

### Core Guarantees
* **Persistent Singleton Cookie Jar:** All requests share a managed module-level `WinHttp.WinHttpRequest.5.1` instance (`GetSession`), automatically preserving session cookies (`Set-Cookie`) across login, query, upload, and binary download calls until `HttpResetSessionNet` is invoked.
* **Uniform TLS Hardening:** Every request enforces modern TLS protocols (`WinHttpRequestOption_SecureProtocols = &H2800`), strict SSL certificate verification (`WinHttpRequestOption_SslErrorIgnoreFlags = 0`), automatic redirects, and explicit resolve/connect/send/receive timeouts.
* **Single-Buffer Binary Multipart Uploads:** `HttpUploadNet` reads local files as raw bytes via `FileHandler.StreamReadBinaryIO` and assembles boundary headers, form fields, and binary file payloads into a single contiguous `Byte()` array via `RtlMoveMemoryPtr`—preventing UTF-16 transcoding corruption on `.xlsx`, `.pdf`, `.zip`, or image uploads and eliminating $3\times$ RAM spikes.
* **Zero-Allocation URL Encoding:** Static lookup tables (`mHexLut`, `mCharLut`, and RFC 3986 unreserved masks) encode arbitrary UTF-8 query parameters in $O(n)$ time with zero per-byte `BSTR` heap allocations.
* **Automatic RAM Hygiene:** Sensitive request payloads, login credentials, and multipart text headers are scrubbed in place via `FileHandler.SecureWipeString` inside guaranteed `Cleanup:` blocks, and transient `Byte()` buffers are immediately `Erase`d.

---

## 2. Error & Status Model

| Procedure | Success Return | Non-2xx / Network Failure Return |
| :--- | :--- | :--- |
| `HttpExecuteNet`, `HttpGetTextNet`, `HttpGetRequestNet` | Decoded response body (`UTF-8` by default, or `CP_ACP` when `useAnsi:=True`) for HTTP `200..299` (`vbNullString` on `204` or empty body). | Structured, properly escaped JSON error envelope: `{"error":"http_<code>","message":"<StatusText>"}` on non-2xx HTTP status, or `{"error":"net_err","message":"<Err.Description>"}` on transport/DNS/TLS failure. |
| `HttpGetBinaryNet` | 0-based `Byte()` array for HTTP `200..299`. | Unallocated `Byte()` array. |
| `HttpDownloadFileNet` | Writes binary stream to resolved local path and returns `True` on HTTP `200..299`. | Returns `False` (no partial file written on non-2xx status). |
| `HttpLoginNet` | Returns `True` when response is non-empty, non-error, and omits `checkString`. | Returns `False`; scrubs credential payload and HTML response from RAM. |
| `HttpUploadNet` | Server response text (UTF-8 decoded) on HTTP `200..299`. | `vbNullString` on missing file, transport error, or non-2xx status. |

---

## 3. Section 1 — Core HTTP Engine

### `HttpExecuteNet`
```vb
Public Function HttpExecuteNet( _
    ByVal method As String, _
    ByVal urlPath As String, _
    Optional ByVal payload As String = vbNullString, _
    Optional ByVal useAnsi As Boolean = False, _
    Optional ByVal customTimeout As Long = 0, _
    Optional ByVal customHeaders As dictHandler = Nothing, _
    Optional ByVal contentType As String = vbNullString) As String
```
Central HTTP/HTTPS orchestrator supporting `GET`, `POST`, `PUT`, `PATCH`, `DELETE`, and custom verbs.
* **`payload`**: Optional request body encoded to UTF-8 bytes prior to transmission and physically wiped from RAM (`SecureWipeString payload`) in `Cleanup:`. Note: If the caller wants to retain a string variable in memory, pass a copy or expression; passing a variable directly scrubs its buffer after send.
* **`useAnsi`**: Decodes response bytes via `FileHandler.AnsiBytesToStringIO` (`CP_ACP`) when `True`, or `FileHandler.UTF8BytesToStringIO` (`CP_UTF8`) when `False` (default).
* **`customTimeout`**: Custom receive timeout in milliseconds (defaults to `60,000 ms` when $\le 0$; resolve = `5,000 ms`, connect = `5,000 ms`, send = `30,000 ms`).
* **`customHeaders`**: Optional `dictHandler` mapping header names to header values (e.g., `"Authorization" -> "Bearer ..."`).
* **`contentType`**: Explicit `Content-Type` override when `Len(payload) > 0`. When omitted (`vbNullString`), auto-detects `application/json; charset=utf-8` (if trimmed payload starts with `{` or `[`) versus `application/x-www-form-urlencoded` (if payload contains `=`).

---

## 4. Section 2 — High-Level Convenience API

### `HttpGetTextNet`
```vb
Public Function HttpGetTextNet( _
    ByVal urlPath As String, _
    Optional ByVal useAnsi As Boolean = False, _
    Optional ByVal customHeaders As dictHandler = Nothing) As String
```
Executes a `GET` request via `HttpExecuteNet` with optional ANSI decoding and custom headers.

---

### `HttpGetRequestNet`
```vb
Public Function HttpGetRequestNet(ByVal urlPath As String) As String
```
Minimal UTF-8 `GET` wrapper (`HttpExecuteNet("GET", urlPath)`).

---

### `HttpGetBinaryNet`
```vb
Public Function HttpGetBinaryNet( _
    ByVal urlPath As String, _
    Optional ByVal customHeaders As dictHandler = Nothing) As Byte()
```
Fetches raw binary bytes (images, PDFs, ZIPs, Excel workbooks) directly into a 0-based `Byte()` array in RAM while preserving active session cookies and TLS hardening. Returns an unallocated `Byte()` array on failure.

---

### `HttpDownloadFileNet`
```vb
Public Function HttpDownloadFileNet( _
    ByVal urlPath As String, _
    ByVal localPath As String, _
    Optional ByVal customHeaders As dictHandler = Nothing) As Boolean
```
Downloads a binary resource using the active cookie/TLS session, resolves OneDrive paths via `FileHandler.ResolveLocalPathIO`, and persists bytes to disk via `FileHandler.StreamWriteBinaryIO`. Scrubs transient download buffers in `Cleanup:`.

---

### `HttpLoginNet`
```vb
Public Function HttpLoginNet( _
    ByVal urlLogin As String, _
    ByVal userField As String, _
    ByVal passField As String, _
    ByVal userVal As String, _
    ByVal passVal As String, _
    Optional ByVal checkString As String = "user_pass") As Boolean
```
Helper for cookie-based HTML form portals (`application/x-www-form-urlencoded`). Submits URL-encoded credentials via `POST`, retains session cookies in the singleton `WinHttpRequest` jar, checks that the returned HTML does not still contain `checkString` (e.g., the login password `<input>` name), and physically wipes both the credential payload and response HTML from RAM.

---

## 5. Section 3 — Universal Binary Multipart Upload Engine

### `HttpUploadNet`
```vb
Public Function HttpUploadNet( _
    ByVal urlPath As String, _
    ByVal fieldName As String, _
    ByVal fileData As String, _
    Optional ByVal isRawContent As Boolean = False, _
    Optional ByVal extraParams As dictHandler = Nothing, _
    Optional ByVal customFileName As String = vbNullString, _
    Optional ByVal fileMimeType As String = "text/csv", _
    Optional ByVal includeAjaxHeader As Boolean = True, _
    Optional ByVal customHeaders As dictHandler = Nothing) As String
```
Uploads either a local file (`isRawContent:=False`) or an in-memory UTF-8 text payload (`isRawContent:=True`) using RFC 7578 `multipart/form-data`.
* **`fieldName`**: Form field name expected by the endpoint (e.g., `"file"` or `"dataset"`).
* **`fileData`**: Local Unicode path / OneDrive URL when `isRawContent = False`, or raw text content when `isRawContent = True`.
* **`extraParams`**: Optional `dictHandler` of additional form fields appended as discrete multipart parts.
* **`customFileName`**: Overrides the `filename="..."` disposition attribute (defaults to extracted filename from path, or `"upload.csv"` when `isRawContent = True`).
* **`fileMimeType`**: Part `Content-Type` header (defaults to `"text/csv"`; pass `"application/octet-stream"` for arbitrary binaries).
* **`includeAjaxHeader`**: Injects `X-Requested-With: XMLHttpRequest` when `True` (default).
* **`customHeaders`**: Optional `dictHandler` for `Authorization` or API-key headers.

---

## 6. Section 4 — Session Management & URL Translators

### `GetSession` / `HttpResetSessionNet`
```vb
Public Function GetSession() As Object
Public Sub HttpResetSessionNet()
```
* `GetSession`: Lazily instantiates and returns the singleton `WinHttp.WinHttpRequest.5.1` transport object (useful for inspecting `.Status` or `.GetAllResponseHeaders()` after binary/upload calls).
* `HttpResetSessionNet`: Aborts any in-flight transport operation and destroys the singleton instance, purging all session cookies and pooled connections from process memory.

---

### `URLEncodeUTF8`
```vb
Public Function URLEncodeUTF8(ByVal strSource As String) As String
```
Converts `strSource` to UTF-8 bytes and percent-encodes all bytes outside the RFC 3986 unreserved character set (`A-Z`, `a-z`, `0-9`, `-`, `.`, `_`, `~`) using precomputed static lookup tables (`%XX` uppercase hex). Runs in strict $O(n)$ time with a single preallocated output `BSTR` and zero per-character heap allocations.