# `NetHandler` API Reference (`v2.4.1`)

* **Source File:** [`src/NetHandler.bas`](../src/NetHandler.bas)
* **Module Type:** Standard Module (`Option Private Module`)
* **Architectural Tier:** Layer 1 — Zero-Reference OS Transport
* **Project Dependencies:** [`dictHandler.cls`](API_DictHandler.md) (`v1.1.0+`) and [`FileHandler.bas`](API_FileHandler.md) (`v2.4.0+`)
* **System Dependencies:** `winhttp.dll` (`WinHttp.WinHttpRequest.5.1` via late-binding) and `kernel32.dll` (`RtlMoveMemory`)
* **Supported Runtimes:** Windows VBA7+ (32-bit and 64-bit)

---

## 1. Overview & Behavioral Contracts

`NetHandler` provides a persistent, cookie-aware HTTP/HTTPS client and binary `multipart/form-data` uploader without requiring `MSXML2` or any compile-time TypeLib references in `Tools -> References`.

### Core Guarantees
* **Persistent Session Singleton:** A single `WinHttpRequest.5.1` instance (`mPersistentHTTP`) preserves TCP keep-alive state and session cookies across sequential requests (`Login` $\rightarrow$ `Query` $\rightarrow$ `Upload` $\rightarrow$ `Download`) until `HttpResetSessionNet` is called.
* **Enforced Modern TLS & Strict Certificates:** All requests configure `WinHttpRequestOption_SecureProtocols = &H2800` (TLS 1.1 / 1.2 / 1.3) and `WinHttpRequestOption_SslErrorIgnoreFlags = 0` (rejecting self-signed or expired certificates).
* **Default Timeouts:** Resolve = `5,000 ms`, Connect = `5,000 ms`, Send = `30,000 ms`, Receive = `60,000 ms` (overridable per call in `HttpExecuteNet`).
* **Automatic Memory Scrubbing:** Request payloads, login credentials, and multipart buffers are scrubbed via `FileHandler.SecureWipeString` and `Erase` inside `Cleanup:` blocks.

---

## 2. Error & Response Model

`NetHandler` never propagates unhandled COM/network runtime exceptions to callers; instead, each procedure returns a deterministic transport contract:

| Procedure | Success (`HTTP 2xx`) | Non-2xx HTTP Status | Network / Timeout / TLS Failure |
| :--- | :--- | :--- | :--- |
| `HttpExecuteNet`, `HttpGetTextNet`, `HttpGetRequestNet` | Decoded response body (`String`) | Escaped JSON envelope: `{"error":"http_<code>","message":"<StatusText>"}` | Escaped JSON envelope: `{"error":"net_err","message":"<Err.Description>"}` |
| `HttpLoginNet` | `True` (when response is non-empty, not a `net_err`/`http_` envelope, and omits `checkString`) | `False` | `False` |
| `HttpDownloadFileNet` | Writes file via `StreamWriteBinaryIO` and returns `True` | `False` | `False` |
| `HttpGetBinaryNet` | Raw `Byte()` payload | Unallocated `Byte()` array | Unallocated `Byte()` array |
| `HttpUploadNet` | UTF-8 decoded response body (`String`) | `vbNullString` | `vbNullString` |

---

## 3. Section 1 — Core Orchestrator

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
Master synchronous HTTP/HTTPS dispatcher.
* **Parameters:**
  * `method`: Uppercase HTTP verb (`"GET"`, `"POST"`, `"PUT"`, `"PATCH"`, `"DELETE"`).
  * `urlPath`: Fully qualified `http://` or `https://` target URL.
  * `payload`: Optional request body string. Encoded to UTF-8 bytes prior to `.Send`, and **physically wiped from RAM** (`SecureWipeString` on local copy; note `ByVal` keeps caller variable intact unless caller also wipes its own variable).
  * `useAnsi`: Decodes response bytes via `AnsiBytesToStringIO` (`CP_ACP`) when `True`, or `UTF8BytesToStringIO` (`CP_UTF8`) when `False` (default).
  * `customTimeout`: Custom receive timeout in milliseconds (`<= 0` uses default `60,000 ms`).
  * `customHeaders`: Optional `dictHandler` mapping header names to header values (e.g., `"Authorization"` $\rightarrow$ `"Bearer ..."`).
  * `contentType`: Explicit `Content-Type` header when sending a non-empty `payload`. When omitted, auto-detects `application/json; charset=utf-8` if `payload` starts with `{` or `[`, `application/x-www-form-urlencoded` if `payload` contains `=`, or falls back to `application/json; charset=utf-8`.
* **Returns:** Decoded response body for `HTTP 200..299` (`vbNullString` on `204 No Content` or empty body), or a valid escaped JSON error object.

---

## 4. Section 2 — High-Level Convenience API

### `HttpGetTextNet` / `HttpGetRequestNet`
```vb
Public Function HttpGetTextNet(ByVal urlPath As String, Optional ByVal useAnsi As Boolean = False, Optional ByVal customHeaders As dictHandler = Nothing) As String
Public Function HttpGetRequestNet(ByVal urlPath As String) As String
```
* `HttpGetTextNet`: Executes a `GET` request with optional ANSI decoding and custom headers.
* `HttpGetRequestNet`: Minimal backward-compatible `GET` wrapper (`UTF-8`, default headers).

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
Convenience helper for traditional cookie/session web portals using HTML `application/x-www-form-urlencoded` login forms. URL-encodes credentials, posts to `urlLogin`, retains session cookies in `mPersistentHTTP`, wipes intermediate credential/response strings from RAM, and returns `True` if the returned HTML does not contain `checkString` (the login form input marker).

---

### `HttpDownloadFileNet`
```vb
Public Function HttpDownloadFileNet(ByVal urlPath As String, ByVal localPath As String, Optional ByVal customHeaders As dictHandler = Nothing) As Boolean
```
Downloads a binary resource over the active session (preserving cookies and custom headers), resolves OneDrive paths via `FileHandler.ResolveLocalPathIO`, and writes the payload to disk via `FileHandler.StreamWriteBinaryIO`. Returns `True` on `HTTP 200..299` and successful disk write.

---

### `HttpGetBinaryNet`
```vb
Public Function HttpGetBinaryNet(ByVal urlPath As String, Optional ByVal customHeaders As dictHandler = Nothing) As Byte()
```
Fetches raw response bytes into RAM (`Byte()`) on `HTTP 200..299` without disk I/O (ideal for hashing, PDFs, or images). Returns an unallocated `Byte()` array on non-2xx status or transport error.

---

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
    Optional ByVal includeAjaxHeader As Boolean = True) As String
```
Binary-safe `multipart/form-data` uploader. Assembles RFC 7578 multipart boundaries, raw file bytes, and additional form fields in a **single preallocated `Byte()` buffer** via `RtlMoveMemoryPtr`—preventing UTF-16 transcoding corruption on binary files (`.xlsx`, `.pdf`, `.zip`, `.png`) and avoiding $3\times$ RAM spikes.
* **Parameters:**
  * `urlPath`: Target upload endpoint.
  * `fieldName`: Multipart form field name for the file part (e.g., `"file"`).
  * `fileData`: Local/OneDrive file path when `isRawContent = False`, or raw text content to upload as a virtual file when `isRawContent = True`.
  * `isRawContent`: Switches `fileData` interpretation between disk path (`False`) and in-memory UTF-8 string (`True`).
  * `extraParams`: Optional `dictHandler` of additional form fields appended as separate multipart parts.
  * `customFileName`: Overrides the `filename="..."` attribute in `Content-Disposition` (defaults to `"upload.csv"` when `isRawContent = True`, or the extracted filename from `fileData` supporting both `\` and `/` separators).
  * `fileMimeType`: MIME type declared for the file part (default `"text/csv"`; pass `"application/octet-stream"`, `"application/pdf"`, etc. for binaries).
  * `includeAjaxHeader`: Sends `X-Requested-With: XMLHttpRequest` when `True` (default).
* **Returns:** UTF-8 decoded server response body on `HTTP 200..299`, or `vbNullString` on failure.

---

## 5. Section 3 — Session Management

### `GetSession`
```vb
Public Function GetSession() As Object
```
Returns the lazily initialized `WinHttp.WinHttpRequest.5.1` singleton instance. Exposed publicly so advanced callers can inspect `.Status`, `.StatusText`, or `.GetAllResponseHeaders()` after binary/upload operations.

---

### `HttpResetSessionNet`
```vb
Public Sub HttpResetSessionNet()
```
Aborts any in-flight request and destroys `mPersistentHTTP` (`Set mPersistentHTTP = Nothing`), purging all session cookies, keep-alive sockets, and cached credentials.

---

## 6. Section 4 — Network Encoding Utilities

### `URLEncodeUTF8`
```vb
Public Function URLEncodeUTF8(ByVal strSource As String) As String
```
RFC 3986 percent-encoder backed by static lookup tables (`mHexLut(0..255)` and `mUnreservedUtf8(0..255)`). Converts `strSource` to UTF-8 bytes, preserves unreserved characters (`A-Z`, `a-z`, `0-9`, `-`, `.`, `_`, `~`, plus `*`), and encodes all other bytes as uppercase `%XX` in $O(n)$ time with **zero per-byte `BSTR` heap allocations**.