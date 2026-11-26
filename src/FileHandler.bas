Attribute VB_Name = "FileHandler"
Option Explicit
Option Private Module

''' =====================================================================
''' FileHandler
''' Zero-COM Win32 filesystem, Unicode stream, and RAM hygiene primitives
''' for VBA7+ (32-bit & 64-bit)
'''
''' Author: Tawinsky
''' License: MIT
''' Version: 2.4.2
''' Date: 2026-02-14
'''
''' Description:
'''   Native Win32 API wrapper replacing Scripting.FileSystemObject (scrrun.dll)
'''   and ADODB.Stream (msado15.dll). Provides end-to-end Unicode path and
'''   stream I/O (CreateFileW/ReadFile/WriteFile), recursive directory
'''   creation and enumeration, Base64 encoding, OneDrive local path
'''   resolution, Mark-of-the-Web removal, and physical RAM buffer zeroing.
'''
''' Design Goals:
'''   - Zero-COM (no FSO, ADODB, or external COM object instantiation)
'''   - 100% Unicode path support across all filesystem and stream operations
'''   - ABI-exact compatibility across 32-bit (x86) and 64-bit (x64) VBA7+
'''   - Deterministic handle closure and error propagation on I/O failures
'''   - Physical RAM sanitization for sensitive strings (SecureWipeString)
'''
''' Internal Architecture:
'''   - Streams: Win32 CreateFileW / GetFileSize / ReadFile / WriteFile /
'''              CloseHandle with guaranteed handle cleanup on error
'''   - Encoding: WideCharToMultiByte / MultiByteToWideChar (CP_UTF8 / CP_ACP)
'''   - Filesystem: Kernel32 *W attributes/copy/move/delete/mkdir/find +
'''                 Shell32 recursive delete (30-byte packed buffer on x86,
'''                 56-byte UDT on x64)
'''   - Security: RtlFillMemory physical zeroing of BSTR memory in place
'''               and NTFS Zone.Identifier ADS removal via DeleteFileW
'''
''' Error Convention:
'''   - Stream operations (StreamWriteUTF8IO, StreamReadUTF8IO,
'''     StreamWriteBinaryIO, StreamReadBinaryIO) close Win32 handles
'''     deterministically and raise explicit errors (Err 6 for >2 GB files,
'''     Err 75 on Win32 open/read/write failure with LastDllError details).
'''   - Boolean filesystem predicates/operations return False on failure.
'''
''' Complexity & Capacity:
'''   - Encoding/Stream I/O: O(n) in byte length
'''   - Directory Enumeration (ListFilesIO): O(n) amortized dynamic array
'''   - Single-buffer ceiling: 2 GB (2,147,483,647 bytes, signed 32-bit Long)
'''     on both x86 and x64; practical x86 limit is lower due to 2-4 GB
'''     process virtual address space.
'''
''' Limitations:
'''   - Single-shot in-memory buffers (not chunked streaming for >2 GB files)
'''   - ResolveLocalPathIO supports standard OneDrive consumer/commercial roots
'''   - Not thread-safe (VBA single-thread context)
'''
''' Change Log:
'''   - 2.4.2: Added Win32 Unicode UnblockLocalFile (removes Zone.Identifier
'''            ADS via DeleteFileW); sanitized markdown escape artifacts.
'''   - 2.4.1: Optimized ExtractFindFileName to copy exact UTF-16 byte length
'''            via RtlMoveMemoryPtr without full 520-byte BSTR duplication;
'''            optimized EncodeBase64IO with O(1) Left$ slice.
'''   - 2.4.0: Replaced VBA Open/Get/Put (ANSI path bound) with native Win32
'''            CreateFileW/ReadFile/WriteFile for 100% Unicode stream I/O;
'''            added StreamReadBinaryIO, FolderCreateIO, and ListFilesIO;
'''            normalized all public signatures to PascalCase.
'''   - 2.3.0: Fixed 32-bit SHFILEOPSTRUCT 1-byte packing alignment via 30-byte
'''            packed buffer, removed Integer usage, and enforced deterministic
'''            handle cleanup + error propagation.
''' =====================================================================

' =====================================================================
' WIN32 API DECLARATIONS & STRUCTURES
' =====================================================================

' --- Memory Hygiene & Low-Level Copy ---
Private Declare PtrSafe Sub RtlFillMemory Lib "kernel32" (ByVal Destination As LongPtr, ByVal Length As Long, ByVal Fill As Byte)
Private Declare PtrSafe Sub RtlMoveMemory Lib "kernel32" (ByRef Destination As Any, ByVal Source As LongPtr, ByVal Length As Long)
Private Declare PtrSafe Sub RtlMoveMemoryPtr Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As LongPtr, ByRef Source As Any, ByVal Length As Long)

' --- Character Set Conversion ---
Private Declare PtrSafe Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long
Private Declare PtrSafe Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long) As Long

' --- Unicode File Handles & Stream I/O ---
Private Declare PtrSafe Function CreateFileW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As LongPtr, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As LongPtr) As LongPtr
Private Declare PtrSafe Function ReadFile Lib "kernel32" (ByVal hFile As LongPtr, ByRef lpBuffer As Any, ByVal nNumberOfBytesToRead As Long, ByRef lpNumberOfBytesRead As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare PtrSafe Function WriteFile Lib "kernel32" (ByVal hFile As LongPtr, ByRef lpBuffer As Any, ByVal nNumberOfBytesToWrite As Long, ByRef lpNumberOfBytesWritten As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare PtrSafe Function GetFileSize Lib "kernel32" (ByVal hFile As LongPtr, ByRef lpFileSizeHigh As Long) As Long
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long

' --- Unicode Filesystem Operations ---
Private Declare PtrSafe Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long
Private Declare PtrSafe Function CreateDirectoryW Lib "kernel32" (ByVal lpPathName As LongPtr, ByVal lpSecurityAttributes As LongPtr) As Long
Private Declare PtrSafe Function CopyFileW Lib "kernel32" (ByVal lpExistingFileName As LongPtr, ByVal lpNewFileName As LongPtr, ByVal bFailIfExists As Long) As Long
Private Declare PtrSafe Function DeleteFileW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long
Private Declare PtrSafe Function MoveFileW Lib "kernel32" (ByVal lpExistingFileName As LongPtr, ByVal lpNewFileName As LongPtr) As Long
Private Declare PtrSafe Function FindFirstFileW Lib "kernel32" (ByVal lpFileName As LongPtr, ByRef lpFindFileData As WIN32_FIND_DATAW) As LongPtr
Private Declare PtrSafe Function FindNextFileW Lib "kernel32" (ByVal hFindFile As LongPtr, ByRef lpFindFileData As WIN32_FIND_DATAW) As Long
Private Declare PtrSafe Function FindClose Lib "kernel32" (ByVal hFindFile As LongPtr) As Long

' --- File Version & Cryptography ---
Private Declare PtrSafe Function GetFileVersionInfoSizeW Lib "version.dll" (ByVal lptstrFilename As LongPtr, ByRef lpdwHandle As Long) As Long
Private Declare PtrSafe Function GetFileVersionInfoW Lib "version.dll" (ByVal lptstrFilename As LongPtr, ByVal dwHandle As Long, ByVal dwLen As Long, ByVal lpData As LongPtr) As Long
Private Declare PtrSafe Function VerQueryValueW Lib "version.dll" (ByVal pBlock As LongPtr, ByVal lpSubBlock As LongPtr, ByRef lplpBuffer As LongPtr, ByRef puLen As Long) As Long
Private Declare PtrSafe Function CryptBinaryToStringW Lib "crypt32.dll" (ByRef pbBinary As Any, ByVal cbBinary As Long, ByVal dwFlags As Long, ByVal pszString As LongPtr, ByRef pcchString As Long) As Long

' --- Shell File Operations (ABI-Exact x64 UDT / x86 1-Byte Packed Layout) ---
#If Win64 Then
    Private Type SHFILEOPSTRUCT
        hWnd As LongPtr
        wFunc As Long
        pFrom As LongPtr
        pTo As LongPtr
        fFlags As Long
        fAnyOperationsAborted As Long
        hNameMappings As LongPtr
        lpszProgressTitle As LongPtr
    End Type
    Private Declare PtrSafe Function SHFileOperationW Lib "shell32.dll" (ByRef lpFileOp As SHFILEOPSTRUCT) As Long
#Else
    ' Win32 x86 shellapi.h compiles SHFILEOPSTRUCTW with #include <pshpack1.h> (30 bytes).
    ' VBA UDTs enforce 4-byte alignment, so a 30-byte packed buffer is passed by pointer.
    Private Declare PtrSafe Function SHFileOperationW Lib "shell32.dll" (ByVal lpFileOp As LongPtr) As Long
#End If

Private Type FILETIME
    dwLowDateTime As Long
    dwHighDateTime As Long
End Type

' Exact 592-byte layout on both x86 and x64 (no pointer fields, 4-byte aligned)
Private Type WIN32_FIND_DATAW
    dwFileAttributes As Long
    ftCreationTime As FILETIME
    ftLastAccessTime As FILETIME
    ftLastWriteTime As FILETIME
    nFileSizeHigh As Long
    nFileSizeLow As Long
    dwReserved0 As Long
    dwReserved1 As Long
    cFileName(0 To 519) As Byte
    cAlternateFileName(0 To 27) As Byte
End Type

Private Type VS_FIXEDFILEINFO
    dwSignature As Long
    dwStrucVersion As Long
    dwFileVersionMS As Long
    dwFileVersionLS As Long
    dwProductVersionMS As Long
    dwProductVersionLS As Long
    dwFileFlagsMask As Long
    dwFileFlags As Long
    dwFileOS As Long
    dwFileType As Long
    dwFileSubtype As Long
    dwFileDateMS As Long
    dwFileDateLS As Long
End Type

' =====================================================================
' CONSTANTS
' =====================================================================

Private Const CP_UTF8 As Long = 65001
Private Const CP_ACP As Long = 0

Private Const INVALID_HANDLE_VALUE As LongPtr = -1
Private Const GENERIC_READ As Long = &H80000000
Private Const GENERIC_WRITE As Long = &H40000000
Private Const FILE_SHARE_READ As Long = &H1
Private Const CREATE_ALWAYS As Long = 2
Private Const OPEN_EXISTING As Long = 3
Private Const FILE_ATTRIBUTE_NORMAL As Long = &H80
Private Const INVALID_FILE_SIZE As Long = -1

Private Const INVALID_FILE_ATTRIBUTES As Long = -1
Private Const FILE_ATTRIBUTE_DIRECTORY As Long = &H10

Private Const FO_DELETE As Long = &H3
Private Const FOF_SILENT As Long = &H4
Private Const FOF_NOCONFIRMATION As Long = &H10
Private Const FOF_NOERRORUI As Long = &H400

Private Const CRYPT_STRING_BASE64 As Long = &H1
Private Const CRYPT_STRING_NOCRLF As Long = &H40000000

' =====================================================================
' SECTION 1: UNICODE STREAM & FILE PERSISTENCE (WIN32 HANDLE I/O)
' =====================================================================

''' ---------------------------------------------------------------------
''' StreamWriteUTF8IO
''' ---------------------------------------------------------------------
''' Summary:
'''   Writes a Unicode string to disk encoded as UTF-8 via CreateFileW/WriteFile,
'''   optionally prepending a UTF-8 BOM (EF BB BF).
''' Parameters:
'''   filePath    - Target file path (Unicode local path or OneDrive URL).
'''   fileContent - String payload to encode and write.
'''   includeBOM  - Prepends EF BB BF header when True.
''' Raises:
'''   Err 75 on Win32 file creation or write failure.
''' ---------------------------------------------------------------------
Public Sub StreamWriteUTF8IO(ByVal filePath As String, ByVal fileContent As String, Optional ByVal includeBOM As Boolean = False)
    Dim hFile As LongPtr
    Dim abytData() As Byte
    Dim abytBOM(0 To 2) As Byte
    Dim resPath As String
    Dim bytesToWrite As Long
    Dim bytesWritten As Long
    Dim errNum As Long
    Dim errSrc As String
    Dim errDesc As String

    hFile = INVALID_HANDLE_VALUE
    On Error GoTo EH

    abytData = StringToUTF8BytesIO(fileContent)
    resPath = ResolveLocalPathIO(filePath)

    hFile = CreateFileW(StrPtr(resPath), GENERIC_WRITE, 0&, 0&, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, 0&)
    If hFile = INVALID_HANDLE_VALUE Then
        Err.Raise 75, "FileHandler.StreamWriteUTF8IO", "Unable to open file for writing (Win32 error " & Err.LastDllError & "): " & resPath
    End If

    If includeBOM Then
        abytBOM(0) = &HEF
        abytBOM(1) = &HBB
        abytBOM(2) = &HBF
        If WriteFile(hFile, abytBOM(0), 3&, bytesWritten, 0&) = 0 Or bytesWritten <> 3& Then
            Err.Raise 75, "FileHandler.StreamWriteUTF8IO", "Failed writing UTF-8 BOM (Win32 error " & Err.LastDllError & ")"
        End If
    End If

    bytesToWrite = ByteArrayLength(abytData)
    If bytesToWrite > 0 Then
        If WriteFile(hFile, abytData(LBound(abytData)), bytesToWrite, bytesWritten, 0&) = 0 Or bytesWritten <> bytesToWrite Then
            Err.Raise 75, "FileHandler.StreamWriteUTF8IO", "Failed writing UTF-8 payload (Win32 error " & Err.LastDllError & ")"
        End If
    End If

Cleanup:
    If hFile <> INVALID_HANDLE_VALUE Then
        CloseHandle hFile
        hFile = INVALID_HANDLE_VALUE
    End If
    Erase abytData
    If errNum <> 0 Then
        Err.Raise errNum, errSrc, errDesc
    End If
    Exit Sub

EH:
    errNum = Err.Number
    errSrc = IIf(Len(Err.Source) > 0, Err.Source, "FileHandler.StreamWriteUTF8IO")
    errDesc = Err.Description
    Resume Cleanup
End Sub

''' ---------------------------------------------------------------------
''' StreamReadUTF8IO
''' ---------------------------------------------------------------------
''' Summary:
'''   Reads a UTF-8 file from disk into a native VBA Unicode String via CreateFileW/ReadFile.
''' Parameters:
'''   filePath - Source file path (Unicode local path or OneDrive URL).
''' Returns:
'''   Decoded string content, or vbNullString if file does not exist or is empty.
''' Raises:
'''   Err 6 if file exceeds 2 GB; Err 75 on Win32 read failure.
''' ---------------------------------------------------------------------
Public Function StreamReadUTF8IO(ByVal filePath As String) As String
    Dim abytBuffer() As Byte
    abytBuffer = StreamReadBinaryIO(filePath)
    If HasBytes(abytBuffer) Then
        StreamReadUTF8IO = UTF8BytesToStringIO(abytBuffer)
    End If
    Erase abytBuffer
End Function

''' ---------------------------------------------------------------------
''' StreamWriteBinaryIO
''' ---------------------------------------------------------------------
''' Summary:
'''   Writes a raw byte array to disk via CreateFileW/WriteFile, replacing any existing file.
''' Parameters:
'''   filePath - Target file path (Unicode local path or OneDrive URL).
'''   abytData - Byte buffer to persist.
''' Raises:
'''   Err 75 on Win32 file creation or write failure.
''' ---------------------------------------------------------------------
Public Sub StreamWriteBinaryIO(ByVal filePath As String, ByRef abytData() As Byte)
    Dim hFile As LongPtr
    Dim resPath As String
    Dim bytesToWrite As Long
    Dim bytesWritten As Long
    Dim errNum As Long
    Dim errSrc As String
    Dim errDesc As String

    hFile = INVALID_HANDLE_VALUE
    On Error GoTo EH

    resPath = ResolveLocalPathIO(filePath)

    hFile = CreateFileW(StrPtr(resPath), GENERIC_WRITE, 0&, 0&, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, 0&)
    If hFile = INVALID_HANDLE_VALUE Then
        Err.Raise 75, "FileHandler.StreamWriteBinaryIO", "Unable to open binary file for writing (Win32 error " & Err.LastDllError & "): " & resPath
    End If

    bytesToWrite = ByteArrayLength(abytData)
    If bytesToWrite > 0 Then
        If WriteFile(hFile, abytData(LBound(abytData)), bytesToWrite, bytesWritten, 0&) = 0 Or bytesWritten <> bytesToWrite Then
            Err.Raise 75, "FileHandler.StreamWriteBinaryIO", "Failed writing binary payload (Win32 error " & Err.LastDllError & ")"
        End If
    End If

Cleanup:
    If hFile <> INVALID_HANDLE_VALUE Then
        CloseHandle hFile
        hFile = INVALID_HANDLE_VALUE
    End If
    If errNum <> 0 Then
        Err.Raise errNum, errSrc, errDesc
    End If
    Exit Sub

EH:
    errNum = Err.Number
    errSrc = IIf(Len(Err.Source) > 0, Err.Source, "FileHandler.StreamWriteBinaryIO")
    errDesc = Err.Description
    Resume Cleanup
End Sub

''' ---------------------------------------------------------------------
''' StreamReadBinaryIO
''' ---------------------------------------------------------------------
''' Summary:
'''   Reads a file from disk into a 0-based Byte array via CreateFileW/ReadFile.
''' Parameters:
'''   filePath - Source file path (Unicode local path or OneDrive URL).
''' Returns:
'''   0-based Byte() array, or unallocated array if file is missing or empty.
''' Raises:
'''   Err 6 if file exceeds 2 GB; Err 75 on Win32 open/read failure.
''' ---------------------------------------------------------------------
Public Function StreamReadBinaryIO(ByVal filePath As String) As Byte()
    Dim hFile As LongPtr
    Dim abytBuffer() As Byte
    Dim resPath As String
    Dim sizeLow As Long
    Dim sizeHigh As Long
    Dim bytesRead As Long
    Dim errNum As Long
    Dim errSrc As String
    Dim errDesc As String

    hFile = INVALID_HANDLE_VALUE
    On Error GoTo EH

    resPath = ResolveLocalPathIO(filePath)
    If Not FileExistsIO(resPath) Then Exit Function

    hFile = CreateFileW(StrPtr(resPath), GENERIC_READ, FILE_SHARE_READ, 0&, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, 0&)
    If hFile = INVALID_HANDLE_VALUE Then
        Err.Raise 75, "FileHandler.StreamReadBinaryIO", "Unable to open file for reading (Win32 error " & Err.LastDllError & "): " & resPath
    End If

    sizeLow = GetFileSize(hFile, sizeHigh)
    If sizeLow = INVALID_FILE_SIZE And Err.LastDllError <> 0 Then
        Err.Raise 75, "FileHandler.StreamReadBinaryIO", "GetFileSize failed (Win32 error " & Err.LastDllError & ")"
    End If

    If sizeHigh <> 0 Or sizeLow < 0 Then
        Err.Raise 6, "FileHandler.StreamReadBinaryIO", "File exceeds 2 GB single-buffer ceiling: " & resPath
    End If

    If sizeLow > 0 Then
        ReDim abytBuffer(0 To sizeLow - 1)
        If ReadFile(hFile, abytBuffer(0), sizeLow, bytesRead, 0&) = 0 Or bytesRead <> sizeLow Then
            Err.Raise 75, "FileHandler.StreamReadBinaryIO", "Failed reading file payload (Win32 error " & Err.LastDllError & ")"
        End If
        StreamReadBinaryIO = abytBuffer
    End If

Cleanup:
    If hFile <> INVALID_HANDLE_VALUE Then
        CloseHandle hFile
        hFile = INVALID_HANDLE_VALUE
    End If
    Erase abytBuffer
    If errNum <> 0 Then
        Err.Raise errNum, errSrc, errDesc
    End If
    Exit Function

EH:
    errNum = Err.Number
    errSrc = IIf(Len(Err.Source) > 0, Err.Source, "FileHandler.StreamReadBinaryIO")
    errDesc = Err.Description
    Resume Cleanup
End Function

' =====================================================================
' SECTION 2: ENCODING & BASE64 TRANSLATION
' =====================================================================

''' ---------------------------------------------------------------------
''' StringToUTF8BytesIO
''' ---------------------------------------------------------------------
''' Summary:
'''   Converts a VBA UTF-16 String into a 0-based UTF-8 Byte array.
''' Parameters:
'''   strSource - Input Unicode string.
''' Returns:
'''   0-based Byte() array, or unallocated array if input is empty.
''' ---------------------------------------------------------------------
Public Function StringToUTF8BytesIO(ByVal strSource As String) As Byte()
    Dim lngSize As Long
    Dim abytBuffer() As Byte

    If Len(strSource) = 0 Then Exit Function

    lngSize = WideCharToMultiByte(CP_UTF8, 0, StrPtr(strSource), Len(strSource), 0, 0, 0, 0)
    If lngSize > 0 Then
        ReDim abytBuffer(0 To lngSize - 1)
        Call WideCharToMultiByte(CP_UTF8, 0, StrPtr(strSource), Len(strSource), VarPtr(abytBuffer(0)), lngSize, 0, 0)
        StringToUTF8BytesIO = abytBuffer
    End If
End Function

''' ---------------------------------------------------------------------
''' UTF8BytesToStringIO
''' ---------------------------------------------------------------------
''' Summary:
'''   Decodes a UTF-8 Byte array into a VBA UTF-16 String.
''' Parameters:
'''   abytSource - Input UTF-8 Byte array (any lower bound).
''' Returns:
'''   Decoded Unicode string, or vbNullString if buffer is empty.
''' ---------------------------------------------------------------------
Public Function UTF8BytesToStringIO(ByRef abytSource() As Byte) As String
    Dim lngSize As Long
    Dim strOutput As String
    Dim lngBufLen As Long

    lngBufLen = ByteArrayLength(abytSource)
    If lngBufLen <= 0 Then Exit Function

    lngSize = MultiByteToWideChar(CP_UTF8, 0, VarPtr(abytSource(LBound(abytSource))), lngBufLen, 0, 0)
    If lngSize > 0 Then
        strOutput = String$(lngSize, 0)
        Call MultiByteToWideChar(CP_UTF8, 0, VarPtr(abytSource(LBound(abytSource))), lngBufLen, StrPtr(strOutput), lngSize)
        UTF8BytesToStringIO = strOutput
    End If
End Function

''' ---------------------------------------------------------------------
''' AnsiBytesToStringIO
''' ---------------------------------------------------------------------
''' Summary:
'''   Decodes a system-codepage (CP_ACP) Byte array into a VBA UTF-16 String.
''' Parameters:
'''   abytSource - Input ANSI Byte array (any lower bound).
''' Returns:
'''   Decoded Unicode string, or vbNullString if buffer is empty.
''' ---------------------------------------------------------------------
Public Function AnsiBytesToStringIO(ByRef abytSource() As Byte) As String
    Dim lngSize As Long
    Dim strOutput As String
    Dim lngBufLen As Long

    lngBufLen = ByteArrayLength(abytSource)
    If lngBufLen <= 0 Then Exit Function

    lngSize = MultiByteToWideChar(CP_ACP, 0, VarPtr(abytSource(LBound(abytSource))), lngBufLen, 0, 0)
    If lngSize > 0 Then
        strOutput = String$(lngSize, 0)
        Call MultiByteToWideChar(CP_ACP, 0, VarPtr(abytSource(LBound(abytSource))), lngBufLen, StrPtr(strOutput), lngSize)
        AnsiBytesToStringIO = strOutput
    End If
End Function

''' ---------------------------------------------------------------------
''' EncodeBase64IO
''' ---------------------------------------------------------------------
''' Summary:
'''   Encodes a string as UTF-8 Base64 without line breaks via Crypt32 API.
''' Parameters:
'''   strSource - Plaintext string to encode.
''' Returns:
'''   Single-line Base64 encoded string.
''' ---------------------------------------------------------------------
Public Function EncodeBase64IO(ByVal strSource As String) As String
    Dim abytData() As Byte
    Dim lngSize As Long
    Dim strOutput As String
    Dim lngOutLen As Long

    If Len(strSource) = 0 Then Exit Function

    abytData = StringToUTF8BytesIO(strSource)
    lngSize = ByteArrayLength(abytData)
    If lngSize <= 0 Then Exit Function

    If CryptBinaryToStringW(abytData(0), lngSize, CRYPT_STRING_BASE64 Or CRYPT_STRING_NOCRLF, 0&, lngOutLen) <> 0 Then
        If lngOutLen > 1 Then
            strOutput = String$(lngOutLen - 1, 0)
            If CryptBinaryToStringW(abytData(0), lngSize, CRYPT_STRING_BASE64 Or CRYPT_STRING_NOCRLF, StrPtr(strOutput), lngOutLen) <> 0 Then
                If lngOutLen > 0 Then
                    EncodeBase64IO = Left$(strOutput, lngOutLen)
                End If
            End If
        End If
    End If

    Erase abytData
End Function

' =====================================================================
' SECTION 3: UNICODE FILESYSTEM OPERATIONS
' =====================================================================

''' ---------------------------------------------------------------------
''' FileExistsIO
''' ---------------------------------------------------------------------
''' Summary:
'''   Checks whether a file exists (excluding directories) via GetFileAttributesW.
''' ---------------------------------------------------------------------
Public Function FileExistsIO(ByVal filePath As String) As Boolean
    Dim lngAttr As Long
    If Len(filePath) = 0 Then Exit Function
    lngAttr = GetFileAttributesW(StrPtr(filePath))
    FileExistsIO = (lngAttr <> INVALID_FILE_ATTRIBUTES And (lngAttr And FILE_ATTRIBUTE_DIRECTORY) = 0)
End Function

''' ---------------------------------------------------------------------
''' FolderExistsIO
''' ---------------------------------------------------------------------
''' Summary:
'''   Checks whether a directory exists via GetFileAttributesW.
''' ---------------------------------------------------------------------
Public Function FolderExistsIO(ByVal folderPath As String) As Boolean
    Dim lngAttr As Long
    If Len(folderPath) = 0 Then Exit Function
    lngAttr = GetFileAttributesW(StrPtr(folderPath))
    FolderExistsIO = (lngAttr <> INVALID_FILE_ATTRIBUTES And (lngAttr And FILE_ATTRIBUTE_DIRECTORY) <> 0)
End Function

''' ---------------------------------------------------------------------
''' FolderCreateIO
''' ---------------------------------------------------------------------
''' Summary:
'''   Creates a directory and all missing intermediate parent directories via CreateDirectoryW.
'''   Supports local drive paths and UNC network shares.
''' Parameters:
'''   folderPath - Target directory path to create.
''' Returns:
'''   True if the directory exists or was created successfully.
''' ---------------------------------------------------------------------
Public Function FolderCreateIO(ByVal folderPath As String) As Boolean
    Dim cleanPath As String
    Dim pos As Long
    Dim startPos As Long
    Dim subPath As String

    cleanPath = NormalizeDirectoryPath(ResolveLocalPathIO(folderPath))
    If Len(cleanPath) = 0 Then Exit Function
    If FolderExistsIO(cleanPath) Then
        FolderCreateIO = True
        Exit Function
    End If

    ' Determine root boundary so drive letters (C:\) and UNC shares (\\srv\share\) are skipped
    If Left$(cleanPath, 2) = "\\" Then
        pos = InStr(3, cleanPath, "\")
        If pos > 0 Then
            pos = InStr(pos + 1, cleanPath, "\")
        End If
        If pos = 0 Then Exit Function
        startPos = pos + 1
    ElseIf Mid$(cleanPath, 2, 2) = ":\" Then
        startPos = 4
    Else
        startPos = 1
    End If

    pos = InStr(startPos, cleanPath, "\")
    Do While pos > 0
        subPath = Left$(cleanPath, pos - 1)
        If Len(subPath) > 0 Then
            If Not FolderExistsIO(subPath) Then
                Call CreateDirectoryW(StrPtr(subPath), 0&)
            End If
        End If
        pos = InStr(pos + 1, cleanPath, "\")
    Loop

    If Not FolderExistsIO(cleanPath) Then
        Call CreateDirectoryW(StrPtr(cleanPath), 0&)
    End If

    FolderCreateIO = FolderExistsIO(cleanPath)
End Function

''' ---------------------------------------------------------------------
''' FileDeleteIO
''' ---------------------------------------------------------------------
''' Summary:
'''   Deletes a file if it exists via DeleteFileW.
''' ---------------------------------------------------------------------
Public Sub FileDeleteIO(ByVal filePath As String)
    Dim resPath As String
    resPath = ResolveLocalPathIO(filePath)
    If FileExistsIO(resPath) Then DeleteFileW StrPtr(resPath)
End Sub

''' ---------------------------------------------------------------------
''' UnblockLocalFile
''' ---------------------------------------------------------------------
''' Summary:
'''   Removes the Windows Mark of the Web (Zone.Identifier Alternate Data Stream)
'''   from a local file via Win32 DeleteFileW (Unicode-safe, Zero-COM).
''' Parameters:
'''   filePath - Local path or OneDrive URL of the file to unblock.
''' ---------------------------------------------------------------------
Public Sub UnblockLocalFile(ByVal filePath As String)
    Dim resPath As String
    resPath = ResolveLocalPathIO(filePath)
    If FileExistsIO(resPath) Then
        DeleteFileW StrPtr(resPath & ":Zone.Identifier")
    End If
End Sub

''' ---------------------------------------------------------------------
''' FileMoveIO
''' ---------------------------------------------------------------------
''' Summary:
'''   Moves or renames a file if the source exists via MoveFileW.
''' ---------------------------------------------------------------------
Public Sub FileMoveIO(ByVal sourcePath As String, ByVal destPath As String)
    Dim src As String
    Dim dst As String
    src = ResolveLocalPathIO(sourcePath)
    dst = ResolveLocalPathIO(destPath)
    If FileExistsIO(src) Then MoveFileW StrPtr(src), StrPtr(dst)
End Sub

''' ---------------------------------------------------------------------
''' FileCopyIO
''' ---------------------------------------------------------------------
''' Summary:
'''   Copies a file via CopyFileW. Returns True if the Win32 call succeeds.
''' ---------------------------------------------------------------------
Public Function FileCopyIO(ByVal sourcePath As String, ByVal destPath As String, Optional ByVal overwrite As Boolean = True) As Boolean
    Dim src As String
    Dim dst As String
    src = ResolveLocalPathIO(sourcePath)
    dst = ResolveLocalPathIO(destPath)
    FileCopyIO = (CopyFileW(StrPtr(src), StrPtr(dst), IIf(overwrite, 0&, 1&)) <> 0)
End Function

''' ---------------------------------------------------------------------
''' FolderDeleteRecursiveIO
''' ---------------------------------------------------------------------
''' Summary:
'''   Recursively deletes a folder and all its contents silently via SHFileOperationW.
''' Parameters:
'''   folderPath - Directory path to delete.
''' Returns:
'''   True when the shell operation completes with exit code 0.
''' ---------------------------------------------------------------------
Public Function FolderDeleteRecursiveIO(ByVal folderPath As String) As Boolean
    Dim cleanPath As String
    Dim pathNulls As String
    Dim flags As Long

    cleanPath = NormalizeDirectoryPath(ResolveLocalPathIO(folderPath))
    If Len(cleanPath) = 0 Then Exit Function

    pathNulls = cleanPath & vbNullChar & vbNullChar
    flags = FOF_NOCONFIRMATION Or FOF_SILENT Or FOF_NOERRORUI

    #If Win64 Then
        Dim fileOp As SHFILEOPSTRUCT
        With fileOp
            .wFunc = FO_DELETE
            .pFrom = StrPtr(pathNulls)
            .fFlags = flags
        End With
        FolderDeleteRecursiveIO = (SHFileOperationW(fileOp) = 0)
    #Else
        ' Exact 30-byte packed struct layout for x86 SHFILEOPSTRUCTW:
        '   Offset  0 (4B): hwnd = 0
        '   Offset  4 (4B): wFunc = FO_DELETE
        '   Offset  8 (4B): pFrom = StrPtr(pathNulls)
        '   Offset 12 (4B): pTo = 0
        '   Offset 16 (2B): fFlags (16-bit Win32 WORD via low 2 bytes of Long)
        '   Offset 18 (4B): fAnyOperationsAborted = 0
        '   Offset 22 (4B): hNameMappings = 0
        '   Offset 26 (4B): lpszProgressTitle = 0
        Dim packedOp(0 To 29) As Byte
        Dim wFuncVal As Long
        Dim pFromVal As LongPtr

        wFuncVal = FO_DELETE
        pFromVal = StrPtr(pathNulls)

        RtlMoveMemoryPtr VarPtr(packedOp(4)), wFuncVal, 4
        RtlMoveMemoryPtr VarPtr(packedOp(8)), pFromVal, 4
        RtlMoveMemoryPtr VarPtr(packedOp(16)), flags, 2

        FolderDeleteRecursiveIO = (SHFileOperationW(VarPtr(packedOp(0))) = 0)
    #End If
End Function

''' ---------------------------------------------------------------------
''' ListFilesIO
''' ---------------------------------------------------------------------
''' Summary:
'''   Enumerates full file paths in a directory using Unicode FindFirstFileW/FindNextFileW.
''' Parameters:
'''   folderPath        - Root directory to scan.
'''   searchPattern     - Win32 wildcard filter (default "*").
'''   includeSubfolders - Traverses subdirectories recursively when True.
''' Returns:
'''   0-based String() Variant array of full paths, or Array() when none found.
''' ---------------------------------------------------------------------
Public Function ListFilesIO(ByVal folderPath As String, Optional ByVal searchPattern As String = "*", Optional ByVal includeSubfolders As Boolean = False) As Variant
    Dim cleanRoot As String
    Dim results() As String
    Dim hitCount As Long
    Dim capacity As Long

    cleanRoot = NormalizeDirectoryPath(ResolveLocalPathIO(folderPath))
    If Len(cleanRoot) = 0 Or Not FolderExistsIO(cleanRoot) Then
        ListFilesIO = Array()
        Exit Function
    End If

    If Len(searchPattern) = 0 Then searchPattern = "*"

    capacity = 64
    ReDim results(0 To capacity - 1)
    hitCount = 0

    CollectFilesRecursive cleanRoot, searchPattern, includeSubfolders, results, hitCount, capacity

    If hitCount = 0 Then
        ListFilesIO = Array()
    Else
        ReDim Preserve results(0 To hitCount - 1)
        ListFilesIO = results
    End If
End Function

' =====================================================================
' SECTION 4: CLOUD PATH RESOLUTION, METADATA & RAM HYGIENE
' =====================================================================

''' ---------------------------------------------------------------------
''' ResolveLocalPathIO
''' ---------------------------------------------------------------------
''' Summary:
'''   Translates synced OneDrive HTTPS URLs (e.g., ThisWorkbook.Path) into local
'''   filesystem paths when a matching file or folder exists locally.
''' Parameters:
'''   rawPath - Input local path or OneDrive HTTPS URL.
''' Returns:
'''   Resolved local path if matched on disk; otherwise rawPath unchanged.
''' ---------------------------------------------------------------------
Public Function ResolveLocalPathIO(ByVal rawPath As String) As String
    ResolveLocalPathIO = rawPath
    If Left$(LCase$(rawPath), 4) <> "http" Then Exit Function

    Dim root As String
    root = Environ$("OneDrive")
    If Len(root) = 0 Then root = Environ$("OneDriveConsumer")
    If Len(root) = 0 Then root = Environ$("OneDriveCommercial")
    If Len(root) = 0 Or Not FolderExistsIO(root) Then Exit Function

    Dim parts() As String
    Dim i As Long
    Dim cand As String

    parts = Split(Replace$(rawPath, "\", "/"), "/")
    If UBound(parts) >= 4 Then
        cand = root
        For i = 4 To UBound(parts)
            cand = cand & "\" & parts(i)
        Next i
        If FolderExistsIO(cand) Or FileExistsIO(cand) Then
            ResolveLocalPathIO = cand
        End If
    End If
End Function

''' ---------------------------------------------------------------------
''' GetFileVersionIO
''' ---------------------------------------------------------------------
''' Summary:
'''   Reads the Win32 VS_FIXEDFILEINFO version string (Major.Minor.Build.Revision)
'''   from an executable or DLL binary.
''' Parameters:
'''   filePath - Target binary path.
''' Returns:
'''   Version string (e.g., "16.0.17328.20142") or vbNullString if unavailable.
''' ---------------------------------------------------------------------
Public Function GetFileVersionIO(ByVal filePath As String) As String
    Dim sPath As String
    Dim lSize As Long
    Dim lHandle As Long
    Dim abytData() As Byte
    Dim pVal As LongPtr
    Dim lLen As Long
    Dim udtVer As VS_FIXEDFILEINFO

    sPath = ResolveLocalPathIO(filePath)
    lSize = GetFileVersionInfoSizeW(StrPtr(sPath), lHandle)
    If lSize <= 0 Then Exit Function

    ReDim abytData(0 To lSize - 1)
    If GetFileVersionInfoW(StrPtr(sPath), 0, lSize, VarPtr(abytData(0))) = 0 Then Exit Function

    If VerQueryValueW(VarPtr(abytData(0)), StrPtr("\"), pVal, lLen) <> 0 Then
        If lLen >= LenB(udtVer) Then
            RtlMoveMemory udtVer, pVal, LenB(udtVer)
            GetFileVersionIO = HiWord(udtVer.dwFileVersionMS) & "." & LoWord(udtVer.dwFileVersionMS) & "." & _
                               HiWord(udtVer.dwFileVersionLS) & "." & LoWord(udtVer.dwFileVersionLS)
        End If
    End If
End Function

''' ---------------------------------------------------------------------
''' SecureWipeString
''' ---------------------------------------------------------------------
''' Summary:
'''   Overwrites the underlying BSTR buffer of a String with zeros in place
'''   before resetting the variable to vbNullString.
''' Parameters:
'''   targetString - Mutable String reference to scrub from RAM.
''' ---------------------------------------------------------------------
Public Sub SecureWipeString(ByRef targetString As String)
    Dim lngByteLength As Long
    lngByteLength = LenB(targetString)
    If lngByteLength > 0 Then
        RtlFillMemory StrPtr(targetString), lngByteLength, 0
        targetString = vbNullString
    End If
End Sub

' =====================================================================
' PRIVATE HELPERS
' =====================================================================

Private Sub CollectFilesRecursive(ByVal currentFolder As String, ByVal searchPattern As String, ByVal includeSubfolders As Boolean, ByRef results() As String, ByRef hitCount As Long, ByRef capacity As Long)
    Dim fd As WIN32_FIND_DATAW
    Dim hFind As LongPtr
    Dim query As String
    Dim entryName As String

    ' 1. Match files in currentFolder against searchPattern
    query = currentFolder & "\" & searchPattern
    hFind = FindFirstFileW(StrPtr(query), fd)
    If hFind <> INVALID_HANDLE_VALUE Then
        Do
            If (fd.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
                entryName = ExtractFindFileName(fd.cFileName)
                If Len(entryName) > 0 Then
                    If hitCount >= capacity Then
                        capacity = capacity * 2
                        ReDim Preserve results(0 To capacity - 1)
                    End If
                    results(hitCount) = currentFolder & "\" & entryName
                    hitCount = hitCount + 1
                End If
            End If
        Loop While FindNextFileW(hFind, fd) <> 0
        FindClose hFind
    End If

    ' 2. Traverse subdirectories using "*" wildcard so folder names are not filtered out
    If includeSubfolders Then
        query = currentFolder & "\*"
        hFind = FindFirstFileW(StrPtr(query), fd)
        If hFind <> INVALID_HANDLE_VALUE Then
            Do
                If (fd.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY) <> 0 Then
                    entryName = ExtractFindFileName(fd.cFileName)
                    If entryName <> "." And entryName <> ".." And Len(entryName) > 0 Then
                        CollectFilesRecursive currentFolder & "\" & entryName, searchPattern, True, results, hitCount, capacity
                    End If
                End If
            Loop While FindNextFileW(hFind, fd) <> 0
            FindClose hFind
        End If
    End If
End Sub

Private Function ExtractFindFileName(ByRef rawBuffer() As Byte) As String
    Dim i As Long
    Dim outName As String

    ' Scan UTF-16 null terminator directly in rawBuffer to avoid copying all 520 bytes
    For i = 0 To 518 Step 2
        If rawBuffer(i) = 0 And rawBuffer(i + 1) = 0 Then Exit For
    Next i

    If i > 0 Then
        outName = String$(i \ 2, 0)
        RtlMoveMemoryPtr StrPtr(outName), rawBuffer(0), i
        ExtractFindFileName = outName
    End If
End Function

Private Function NormalizeDirectoryPath(ByVal rawPath As String) As String
    Dim cleanPath As String
    cleanPath = Replace$(Trim$(rawPath), "/", "\")
    Do While Len(cleanPath) > 3 And Right$(cleanPath, 1) = "\"
        cleanPath = Left$(cleanPath, Len(cleanPath) - 1)
    Loop
    NormalizeDirectoryPath = cleanPath
End Function

Private Function HasBytes(ByRef abytData() As Byte) As Boolean
    HasBytes = (ByteArrayLength(abytData) > 0)
End Function

Private Function ByteArrayLength(ByRef abytData() As Byte) As Long
    On Error GoTo Unallocated
    ByteArrayLength = UBound(abytData) - LBound(abytData) + 1
    Exit Function
Unallocated:
    ByteArrayLength = 0
End Function

Private Function HiWord(ByVal dw As Long) As Long
    HiWord = (dw And &HFFFF0000) \ &H10000
    If HiWord < 0 Then HiWord = HiWord + 65536
End Function

Private Function LoWord(ByVal dw As Long) As Long
    LoWord = dw And &HFFFF&
End Function

''' ========================= GOVERNANCE =========================
''' This module is designed for:
'''   - VBA7+ (32-bit and 64-bit Office runtimes)
'''   - Zero-COM environments (100% Win32 API, zero FSO/ADODB/VBA Open)
'''
''' Notes:
'''   - Declares Option Private Module to keep procedures internal to
'''     host add-ins/projects; remove if public macro exposure is desired.
'''
''' Not supported:
'''   - Single-buffer files larger than 2 GB (2,147,483,647 bytes)
'''   - Complex multi-tenant SharePoint URLs outside standard OneDrive roots
'''
''' Thread safety: Not thread-safe (VBA single-thread context)
''' =============================================================

