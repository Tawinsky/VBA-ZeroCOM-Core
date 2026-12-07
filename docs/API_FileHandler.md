# `FileHandler` API Reference (`v2.4.3`)

* **Source File:** [`src/FileHandler.bas`](../src/FileHandler.bas)
* **Module Type:** Standard Module (`Option Private Module`)
* **Architectural Tier:** Layer 0 — Strict Zero-COM
* **System Dependencies:** `kernel32.dll`, `shell32.dll`, `crypt32.dll`, `version.dll` (Standalone)
* **Supported Runtimes:** Windows VBA7+ (32-bit and 64-bit)

---

## 1. Overview & Behavioral Contracts

`FileHandler` replaces `Scripting.FileSystemObject`, `ADODB.Stream`, and legacy ANSI-bound VBA file statements (`Open`, `Dir$`, `Kill`, `MkDir`, `FileCopy`) with direct Win32 Unicode (`*W`) APIs.

### Core Guarantees
* **100% UTF-16 Path Fidelity:** Every stream and filesystem call passes raw UTF-16 `BSTR` pointers (`StrPtr`) directly to Win32 `*W` kernel functions, supporting filenames outside the active system ANSI codepage (`CP_ACP`).
* **Concurrent Lock-Tolerant Reads:** Read operations open files with `FILE_SHARE_READ Or FILE_SHARE_WRITE Or FILE_SHARE_DELETE` (`&H7`), allowing UTF-8 and binary reads even when the target CSV/file is concurrently held open in read/write mode by Excel, OneDrive sync, or endpoint scanners.
* **Transparent OneDrive Path Resolution:** High-level stream and file operations invoke `ResolveLocalPathIO` automatically so synced OneDrive `https://` URLs resolve to local disk paths when available.
* **Deterministic Handle Closure & Non-Reentrant Cleanup:** All `CreateFileW` handles close inside guaranteed `Cleanup:` blocks that disarm local error traps (`On Error GoTo 0`) prior to propagating any Win32 I/O exception.
* **Zero `Integer` ABI Compliance:** Cross-bitness Win32 structures (`WIN32_FIND_DATAW`, `SHFILEOPSTRUCTW`) avoid 16-bit VBA `Integer` variables while preserving exact 1-byte packing on 32-bit Office (`30` bytes) and 8-byte alignment on 64-bit Office (`56` bytes).

---

## 2. Error Model

| Category | Procedures | Error Behavior |
| :--- | :--- | :--- |
| **Stream Persistence** | `StreamWriteUTF8IO`, `StreamReadUTF8IO`, `StreamWriteBinaryIO`, `StreamReadBinaryIO` | Disarms local error handling (`On Error GoTo 0`), closes open Win32 handles, erases transient buffers, and raises **`Err 75`** (*Path/File access error* including captured `Err.LastDllError`) on Win32 open/read/write failure, or **`Err 6`** (*Overflow*) if a target file exceeds the $2^{31} - 1$ byte (~2 GB) single-buffer ceiling. Note: Reading a *non-existent* file returns `vbNullString` / unallocated `Byte()` without raising. |
| **Boolean Filesystem Ops** | `FileExistsIO`, `FolderExistsIO`, `FolderCreateIO`, `FileCopyIO`, `FolderDeleteRecursiveIO` | Non-throwing; return `True` on success and `False` on missing paths, access denial, or invalid arguments. |
| **Idempotent Void Ops** | `FileDeleteIO`, `UnblockLocalFile`, `FileMoveIO`, `SecureWipeString` | Non-throwing; safely no-op if the target file, Alternate Data Stream, or string buffer is absent/empty. |

---

## 3. Section 1 — Unicode Stream & File Persistence

### `StreamWriteUTF8IO`
```vb
Public Sub StreamWriteUTF8IO(ByVal filePath As String, ByVal fileContent As String, Optional ByVal includeBOM As Boolean = False)
```
Encodes `fileContent` as UTF-8 and writes it to `filePath` via `CreateFileW` (`CREATE_ALWAYS`, `FILE_SHARE_READ`) and `WriteFile`, overwriting any existing file.
* **`includeBOM`**: When `True`, writes the 3-byte UTF-8 Byte Order Mark (`EF BB BF`) prior to the payload. Defaults to `False`.
* **Raises:** `Err 75` if the path cannot be opened or written (e.g., locked for writing by another process).

---

### `StreamReadUTF8IO`
```vb
Public Function StreamReadUTF8IO(ByVal filePath As String) As String
```
Reads `filePath` into memory via `StreamReadBinaryIO` (`FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE`) and decodes its UTF-8 bytes into a VBA UTF-16 `String`.
* **Returns:** Decoded text, or `vbNullString` if the file does not exist or has 0 bytes.
* **Raises:** `Err 6` if file size $\ge 2\text{ GB}$; `Err 75` on exclusive-lock or Win32 read failure.

---

### `StreamWriteBinaryIO`
```vb
Public Sub StreamWriteBinaryIO(ByVal filePath As String, ByRef abytData() As Byte)
```
Writes `abytData` directly to `filePath` via `CreateFileW` (`CREATE_ALWAYS`, `FILE_SHARE_READ`) and `WriteFile`. Supports any array lower bound (`LBound`); writes an empty 0-byte file if `abytData` is unallocated.
* **Raises:** `Err 75` on Win32 open/write failure.

---

### `StreamReadBinaryIO`
```vb
Public Function StreamReadBinaryIO(ByVal filePath As String) As Byte()
```
Reads an entire file into a 0-based `Byte()` array (`0 To fileSize - 1`) using `CreateFileW` (`OPEN_EXISTING`, `FILE_SHARE_READ Or FILE_SHARE_WRITE Or FILE_SHARE_DELETE`) and `ReadFile`.
* **Returns:** 0-based `Byte()` array, or an unallocated `Byte()` array if the file does not exist or is 0 bytes.
* **Raises:** `Err 6` if file size $\ge 2\text{ GB}$; `Err 75` on Win32 open/read failure.

---

## 4. Section 2 — Encoding & Base64 Translation

### `StringToUTF8BytesIO`
```vb
Public Function StringToUTF8BytesIO(ByVal strSource As String) As Byte()
```
Converts a UTF-16 VBA `String` into a 0-based UTF-8 `Byte()` array via `WideCharToMultiByte(CP_UTF8)`. Returns an unallocated `Byte()` array when `Len(strSource) = 0`. Complexity: $O(n)$.

---

### `UTF8BytesToStringIO`
```vb
Public Function UTF8BytesToStringIO(ByRef abytSource() As Byte) As String
```
Decodes a UTF-8 `Byte()` array (any `LBound`) into a UTF-16 VBA `String` via `MultiByteToWideChar(CP_UTF8)`. Safely returns `vbNullString` on unallocated arrays. Complexity: $O(n)$.

---

### `AnsiBytesToStringIO`
```vb
Public Function AnsiBytesToStringIO(ByRef abytSource() As Byte) As String
```
Decodes a system ANSI codepage (`CP_ACP`) `Byte()` array into a UTF-16 VBA `String` via `MultiByteToWideChar(CP_ACP)`. Useful for legacy ERP/SQL endpoints emitting Windows-1252 / ISO-8859-1 responses. Complexity: $O(n)$.

---

### `EncodeBase64IO`
```vb
Public Function EncodeBase64IO(ByVal strSource As String) As String
```
Encodes `strSource` as UTF-8 bytes and returns a single-line Base64 string (`CRYPT_STRING_BASE64 Or CRYPT_STRING_NOCRLF`) via `crypt32.dll!CryptBinaryToStringW` using an $O(1)$ `Left$` slice without scanning for null terminators. Scrubs intermediate UTF-8 bytes on exit.

---

## 5. Section 3 — Unicode Filesystem Operations

### `FileExistsIO` / `FolderExistsIO`
```vb
Public Function FileExistsIO(ByVal filePath As String) As Boolean
Public Function FolderExistsIO(ByVal folderPath As String) As Boolean
```
Query `GetFileAttributesW` directly. `FileExistsIO` returns `True` strictly for files (excluding directories); `FolderExistsIO` returns `True` strictly for directories. Note: Call `ResolveLocalPathIO` first if testing raw OneDrive `https://` URLs directly with these two predicates.

---

### `FolderCreateIO`
```vb
Public Function FolderCreateIO(ByVal folderPath As String) As Boolean
```
Recursively creates `folderPath` and all missing intermediate parent directories via `CreateDirectoryW`. Correctly preserves drive roots (`C:\`) and UNC share roots (`\\server\share\`). Resolves OneDrive URLs automatically. Returns `True` if the directory already exists or was created.

---

### `FileDeleteIO`
```vb
Public Sub FileDeleteIO(ByVal filePath As String)
```
Resolves OneDrive paths and deletes the target file via `DeleteFileW` if it exists.

---

### `UnblockLocalFile`
```vb
Public Sub UnblockLocalFile(ByVal filePath As String)
```
Removes the Windows *Mark of the Web* (`:Zone.Identifier` NTFS Alternate Data Stream) from downloaded templates, add-ins, or installers via `DeleteFileW(StrPtr(resPath & ":Zone.Identifier"))`.

---

### `FileMoveIO` / `FileCopyIO`
```vb
Public Sub FileMoveIO(ByVal sourcePath As String, ByVal destPath As String)
Public Function FileCopyIO(ByVal sourcePath As String, ByVal destPath As String, Optional ByVal overwrite As Boolean = True) As Boolean
```
* `FileMoveIO`: Resolves both paths and moves/renames `sourcePath` to `destPath` via `MoveFileW` if the source exists.
* `FileCopyIO`: Copies `sourcePath` to `destPath` via `CopyFileW`, honoring `overwrite` (default `True`), and returns `True` on Win32 success.

---

### `FolderDeleteRecursiveIO`
```vb
Public Function FolderDeleteRecursiveIO(ByVal folderPath As String) As Boolean
```
Silently deletes a directory tree and all nested files/subfolders without Recycle Bin prompts or UI dialogs (`FOF_NOCONFIRMATION Or FOF_SILENT Or FOF_NOERRORUI`) via `SHFileOperationW`. Returns `True` when `SHFileOperationW` returns `0`.

---

### `ListFilesIO`
```vb
Public Function ListFilesIO(ByVal folderPath As String, Optional ByVal searchPattern As String = "*", Optional ByVal includeSubfolders As Boolean = False) As Variant
```
Enumerates full file paths inside `folderPath` via `FindFirstFileW` / `FindNextFileW`.
* **`searchPattern`**: Standard Win32 file wildcard (e.g., `"*.csv"`, `"report_*.xlsx"`). Subdirectory traversal always uses `"*"` so subfolder names are never filtered out by file extensions.
* **Returns:** 0-based `String()` array wrapped in `Variant`, or `Array()` (`UBound < LBound`) when the folder is missing or contains no matching files.

---

## 6. Section 4 — Cloud Path Resolution, Metadata & RAM Hygiene

### `ResolveLocalPathIO`
```vb
Public Function ResolveLocalPathIO(ByVal rawPath As String) As String
```
Maps OneDrive `http://` / `https://` URLs (returned by `Workbook.Path` / `Workbook.FullName` when AutoSave is active) onto local filesystem paths by probing `%OneDrive%`, `%OneDriveConsumer%`, and `%OneDriveCommercial%`. Returns the verified local path if found on disk, or `rawPath` unchanged otherwise.

---

### `GetFileVersionIO`
```vb
Public Function GetFileVersionIO(ByVal filePath As String) As String
```
Extracts the `Major.Minor.Build.Revision` binary version resource (`VS_FIXEDFILEINFO`) from `.exe` or `.dll` files via `version.dll`. Returns `vbNullString` if the file lacks a Win32 version resource.

---

### `SecureWipeString`
```vb
Public Sub SecureWipeString(ByRef targetString As String)
```
Physically overwrites all `LenB(targetString)` UTF-16 bytes at `StrPtr(targetString)` with `0` via `kernel32.dll!RtlFillMemory` before setting `targetString = vbNullString`.
> **Caller Warning:** Pass the string variable directly (`FileHandler.SecureWipeString secret`), **never** enclosed in parentheses (`FileHandler.SecureWipeString (secret)`), which forces VBA to pass a temporary `ByVal` copy and leaves the original `BSTR` intact in RAM.