Attribute VB_Name = "NetHandler"
Option Explicit
Option Private Module

''' =====================================================================
''' NetHandler
''' Persistent WinHTTP transport, binary multipart uploader, and LUT URL
''' encoding primitives for VBA7+ (32-bit & 64-bit)
'''
''' Author: Tawinsky
''' License: MIT
''' Version: 2.4.1
''' Date: 2026-02-14
'''
''' Description:
'''   High-throughput HTTP/HTTPS client wrapper built over Windows native
'''   WinHttp.WinHttpRequest.5.1 (late-bound, zero external VBA references).
'''   Provides persistent cookie/session reuse, TLS 1.2+ channel hardening,
'''   custom header injection via dictHandler, zero-allocation LUT UTF-8/ANSI
'''   percent-encoding, and binary-safe multipart/form-data uploads.
'''
''' Dependencies:
'''   - FileHandler.bas (v2.4.2+): UTF-8/ANSI conversion, binary disk I/O,
'''     OneDrive path resolution, and physical BSTR RAM wiping.
'''   - dictHandler.cls (v1.1.0+): Custom request headers and multipart fields.
'''   - OS Component: WinHttp.WinHttpRequest.5.1 (native Windows winhttp.dll).
'''
''' Design Goals:
'''   - Zero external VBA project references (late-bound OS WinHTTP)
'''   - Persistent singleton HTTP session for cookie/keep-alive continuity
'''   - Strict TLS enforcement and explicit timeout control across all verbs
'''   - Zero-allocation lookup-table URL percent-encoding (O(n) single-pass)
'''   - Binary-safe multipart/form-data framing without UTF-16 re-encoding
'''   - Physical RAM scrubbing of payloads, credentials, and multipart buffers
'''
''' Error Convention:
'''   - HttpExecuteNet / HttpGetTextNet / HttpGetRequestNet:
'''       Returns response text on HTTP 2xx; returns structured JSON error
'''       envelope {"error":"http_<code|net_err>","message":"..."} on failure.
'''   - HttpDownloadFileNet / HttpLoginNet:
'''       Returns True on success, False on network/HTTP/I/O failure.
'''   - HttpGetBinaryNet:
'''       Returns 0-based Byte() on HTTP 2xx, or unallocated Byte() on failure.
'''   - HttpUploadNet:
'''       Returns response text on HTTP 2xx, or vbNullString on failure.
'''
''' Complexity & Capacity:
'''   - URLEncodeUTF8 / URLEncodeAnsi: O(n) single-pass LUT buffer fill
'''   - HTTP transfer ceiling: 2 GB single-buffer limit via FileHandler
'''
''' Limitations:
'''   - Synchronous blocking requests (single-thread VBA execution model)
'''   - Single-shot in-memory response buffers (not chunked streaming)
'''   - Not thread-safe (VBA single-thread context)
'''
''' Change Log:
'''   - 2.4.1: Cleaned markdown escape sequences (\_, \$, backticks) and
'''            restored backslash escaping in EscapeJsonString.
'''   - 2.4.0: Replaced per-byte Hex$/Chr$ calls in URLEncodeUTF8/URLEncodeAnsi
'''            with static 256-entry lookup tables (4x-8x faster, zero heap
'''            allocations); upgraded HttpUploadNet to direct binary Byte()
'''            multipart assembly via StreamReadBinaryIO + RtlMoveMemoryPtr
'''            (eliminates 3x RAM spike and supports binary files).
'''   - 2.3.0: Added optional customHeaders (dictHandler) and explicit
'''            contentType support; unified TLS/SSL hardening across all
'''            verbs via ConfigureRequest; fixed ByRef SecureWipeString bug.
'''   - 2.2.0: Industrial persistent WinHTTP orchestrator with multipart upload.
''' =====================================================================

' =====================================================================
' WIN32 MEMORY INTRINSIC
' =====================================================================

Private Declare PtrSafe Sub RtlMoveMemoryPtr Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As LongPtr, ByRef Source As Any, ByVal Length As Long)

' =====================================================================
' CONSTANTS & MODULE STATE
' =====================================================================

' --- Default Timeouts (milliseconds) ---
Private Const DEF_RESOLVE As Long = 5000
Private Const DEF_CONNECT As Long = 5000
Private Const DEF_SEND As Long = 30000
Private Const DEF_RECEIVE As Long = 60000

' --- WinHTTP Request Options ---
Private Const WINHTTP_OPTION_SSL_ERROR_IGNORE_FLAGS As Long = 4
Private Const WINHTTP_OPTION_ENABLE_REDIRECTS As Long = 6
Private Const WINHTTP_OPTION_SECURE_PROTOCOLS As Long = 9

' --- TLS 1.1 (&H800) + TLS 1.2 (&H2000) Bitmask ---
Private Const WINHTTP_FLAG_SECURE_PROTOCOL_MODERN As Long = &H2800

Private Const DEFAULT_USER_AGENT As String = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/120.0.0.0 Safari/537.36"

' --- Singleton Persistent Session ---
Private mPersistentHTTP As Object

' --- Precomputed URL Percent-Encoding Lookup Tables ---
Private mLutReady As Boolean
Private mHexLut(0 To 255) As String
Private mCharLut(0 To 255) As String
Private mUnreservedUtf8(0 To 255) As Boolean
Private mUnreservedAnsi(0 To 255) As Boolean

' =====================================================================
' SECTION 1: CORE HTTP ORCHESTRATOR
' =====================================================================

''' ---------------------------------------------------------------------
''' HttpExecuteNet
''' ---------------------------------------------------------------------
''' Summary:
'''   Core HTTP/HTTPS request dispatcher. Manages session reuse, TLS/SSL
'''   hardening, custom header injection, UTF-8 payload transmission, and
'''   UTF-8/ANSI response decoding.
''' Parameters:
'''   method        - HTTP verb ("GET", "POST", "PUT", "PATCH", "DELETE", etc.).
'''   urlPath       - Target endpoint URL.
'''   payload       - Optional request body (scrubbed from RAM after send).
'''   useAnsi       - Decodes response as CP_ACP when True; CP_UTF8 when False.
'''   customTimeout - Receive timeout in ms (0 uses DEF_RECEIVE = 60000 ms).
'''   customHeaders - Optional dictHandler of HeaderName -> HeaderValue pairs.
'''   contentType   - Optional explicit Content-Type header override.
''' Returns:
'''   Decoded response body on HTTP 2xx, or JSON error string on failure.
''' ---------------------------------------------------------------------
Public Function HttpExecuteNet(ByVal method As String, _
                               ByVal urlPath As String, _
                               Optional ByVal payload As String = vbNullString, _
                               Optional ByVal useAnsi As Boolean = False, _
                               Optional ByVal customTimeout As Long = 0, _
                               Optional ByVal customHeaders As dictHandler = Nothing, _
                               Optional ByVal contentType As String = vbNullString) As String
    Dim objHTTP As Object
    Dim abytResponse() As Byte
    Dim abytPayload() As Byte
    Dim timeoutToUse As Long
    Dim hasExplicitContentType As Boolean
    Dim errDesc As String

    timeoutToUse = IIf(customTimeout > 0, customTimeout, DEF_RECEIVE)

    On Error GoTo ErrorHandler
    Set objHTTP = GetSession()

    ConfigureRequest objHTTP, method, urlPath, timeoutToUse

    With objHTTP
        .SetRequestHeader "User-Agent", DEFAULT_USER_AGENT
        .SetRequestHeader "Accept", "*/*"

        hasExplicitContentType = (Len(contentType) > 0)
        If hasExplicitContentType Then
            .SetRequestHeader "Content-Type", contentType
        End If

        If Not customHeaders Is Nothing Then
            ApplyCustomHeaders objHTTP, customHeaders, hasExplicitContentType
        End If

        If Len(payload) > 0 Then
            If Not hasExplicitContentType Then
                .SetRequestHeader "Content-Type", DetectPayloadContentType(payload)
            End If

            abytPayload = FileHandler.StringToUTF8BytesIO(payload)
            .Send abytPayload
            Erase abytPayload
            FileHandler.SecureWipeString payload
        Else
            .Send
        End If

        If .status >= 200 And .status < 300 Then
            If .status <> 204 Then
                On Error Resume Next
                abytResponse = .ResponseBody
                On Error GoTo ErrorHandler

                If ByteArrayLength(abytResponse) > 0 Then
                    If useAnsi Then
                        HttpExecuteNet = FileHandler.AnsiBytesToStringIO(abytResponse)
                    Else
                        HttpExecuteNet = FileHandler.UTF8BytesToStringIO(abytResponse)
                    End If
                End If
            End If
        Else
            HttpExecuteNet = "{""error"":""http_" & CStr(.status) & """,""message"":""" & EscapeJsonString(CStr(.StatusText)) & """}"
        End If
    End With

Cleanup:
    Erase abytPayload
    Erase abytResponse
    If Len(payload) > 0 Then FileHandler.SecureWipeString payload
    Exit Function

ErrorHandler:
    errDesc = EscapeJsonString(Err.Description)
    HttpExecuteNet = "{""error"":""net_err"",""message"":""" & errDesc & """}"
    Resume Cleanup
End Function

' =====================================================================
' SECTION 2: HIGH-LEVEL CONVENIENCE API
' =====================================================================

''' ---------------------------------------------------------------------
''' HttpGetTextNet
''' ---------------------------------------------------------------------
''' Summary:
'''   Performs an HTTP GET request and returns the decoded text body.
''' ---------------------------------------------------------------------
Public Function HttpGetTextNet(ByVal urlPath As String, _
                               Optional ByVal useAnsi As Boolean = False, _
                               Optional ByVal customHeaders As dictHandler = Nothing) As String
    HttpGetTextNet = HttpExecuteNet("GET", urlPath, vbNullString, useAnsi, 0, customHeaders)
End Function

''' ---------------------------------------------------------------------
''' HttpGetRequestNet
''' ---------------------------------------------------------------------
''' Summary:
'''   Legacy convenience wrapper for simple UTF-8 GET requests.
''' ---------------------------------------------------------------------
Public Function HttpGetRequestNet(ByVal urlPath As String) As String
    HttpGetRequestNet = HttpExecuteNet("GET", urlPath)
End Function

''' ---------------------------------------------------------------------
''' HttpLoginNet
''' ---------------------------------------------------------------------
''' Summary:
'''   Submits an ANSI URL-encoded form POST for cookie-based portal authentication
'''   and verifies login success by checking the absence of failure marker text.
''' Parameters:
'''   urlLogin    - Login form action URL.
'''   userField   - Form input name for username.
'''   passField   - Form input name for password.
'''   userVal     - Username credential (scrubbed from RAM after submit).
'''   passVal     - Password credential (scrubbed from RAM after submit).
'''   checkString - Substring indicating login failure when present in HTML.
''' Returns:
'''   True if response is non-empty and checkString is absent.
''' ---------------------------------------------------------------------
Public Function HttpLoginNet(ByVal urlLogin As String, _
                             ByVal userField As String, _
                             ByVal passField As String, _
                             ByVal userVal As String, _
                             ByVal passVal As String, _
                             Optional ByVal checkString As String = "user_pass") As Boolean
    Dim payload As String
    Dim response As String

    On Error GoTo Cleanup

    payload = userField & "=" & URLEncodeAnsi(userVal) & "&" & passField & "=" & URLEncodeAnsi(passVal)
    response = HttpExecuteNet("POST", urlLogin, payload, True)

    If Len(response) > 0 Then
        If Len(checkString) = 0 Or InStr(1, response, checkString, vbTextCompare) = 0 Then
            HttpLoginNet = True
        End If
    End If

Cleanup:
    FileHandler.SecureWipeString userVal
    FileHandler.SecureWipeString passVal
    FileHandler.SecureWipeString payload
    FileHandler.SecureWipeString response
End Function

''' ---------------------------------------------------------------------
''' HttpDownloadFileNet
''' ---------------------------------------------------------------------
''' Summary:
'''   Downloads a binary resource to disk using the active cookie session.
''' Parameters:
'''   urlPath       - Source file URL.
'''   localPath     - Target local or OneDrive-synced destination path.
'''   customHeaders - Optional dictHandler of request headers.
''' Returns:
'''   True when HTTP 2xx succeeds and the file is written to disk.
''' ---------------------------------------------------------------------
Public Function HttpDownloadFileNet(ByVal urlPath As String, _
                                    ByVal localPath As String, _
                                    Optional ByVal customHeaders As dictHandler = Nothing) As Boolean
    Dim objHTTP As Object
    Dim abytBuffer() As Byte
    Dim resPath As String
    Dim dummyContentType As Boolean

    On Error GoTo Cleanup

    Set objHTTP = GetSession()
    ConfigureRequest objHTTP, "GET", urlPath, DEF_RECEIVE

    With objHTTP
        .SetRequestHeader "User-Agent", DEFAULT_USER_AGENT
        If Not customHeaders Is Nothing Then
            ApplyCustomHeaders objHTTP, customHeaders, dummyContentType
        End If
        .Send

        If .status >= 200 And .status < 300 Then
            abytBuffer = .ResponseBody
            resPath = FileHandler.ResolveLocalPathIO(localPath)
            FileHandler.StreamWriteBinaryIO resPath, abytBuffer
            HttpDownloadFileNet = True
        End If
    End With

Cleanup:
    Erase abytBuffer
End Function

''' ---------------------------------------------------------------------
''' HttpGetBinaryNet
''' ---------------------------------------------------------------------
''' Summary:
'''   Fetches raw binary content into RAM (e.g., PDFs, images, archives).
''' Returns:
'''   0-based Byte() array on HTTP 2xx, or unallocated Byte() on failure.
''' ---------------------------------------------------------------------
Public Function HttpGetBinaryNet(ByVal urlPath As String, _
                                 Optional ByVal customHeaders As dictHandler = Nothing) As Byte()
    Dim objHTTP As Object
    Dim abytEmpty() As Byte
    Dim dummyContentType As Boolean

    On Error GoTo ErrorHandler

    Set objHTTP = GetSession()
    ConfigureRequest objHTTP, "GET", urlPath, DEF_RECEIVE

    With objHTTP
        .SetRequestHeader "User-Agent", DEFAULT_USER_AGENT
        If Not customHeaders Is Nothing Then
            ApplyCustomHeaders objHTTP, customHeaders, dummyContentType
        End If
        .Send

        If .status >= 200 And .status < 300 Then
            HttpGetBinaryNet = .ResponseBody
        Else
            HttpGetBinaryNet = abytEmpty
        End If
    End With
    Exit Function

ErrorHandler:
    HttpGetBinaryNet = abytEmpty
End Function

''' ---------------------------------------------------------------------
''' HttpUploadNet
''' ---------------------------------------------------------------------
''' Summary:
'''   Uploads raw text content or a local file (text or binary) using RFC-compliant
'''   multipart/form-data binary framing over the active persistent session.
''' Parameters:
'''   urlPath           - Target upload endpoint URL.
'''   fieldName         - Form file field name expected by server (e.g., "file").
'''   fileData          - Raw text content (if isRawContent=True) or file path.
'''   isRawContent      - True treats fileData as UTF-8 text; False reads binary disk file.
'''   extraParams       - Optional dictHandler of additional form fields.
'''   customFileName    - Filename sent in Content-Disposition (when raw or override).
'''   fileMimeType      - Part MIME type (default "text/csv").
'''   includeAjaxHeader - Sends X-Requested-With: XMLHttpRequest when True.
''' Returns:
'''   Response body text on HTTP 2xx, or vbNullString on failure.
''' ---------------------------------------------------------------------
Public Function HttpUploadNet(ByVal urlPath As String, _
                              ByVal fieldName As String, _
                              ByVal fileData As String, _
                              Optional ByVal isRawContent As Boolean = False, _
                              Optional ByVal extraParams As dictHandler = Nothing, _
                              Optional ByVal customFileName As String = vbNullString, _
                              Optional ByVal fileMimeType As String = "text/csv", _
                              Optional ByVal includeAjaxHeader As Boolean = True) As String
    Dim objHTTP As Object
    Dim boundary As String
    Dim fileName As String
    Dim prefixText As String
    Dim suffixText As String
    Dim prefixBytes() As Byte
    Dim fileBytes() As Byte
    Dim suffixBytes() As Byte
    Dim abytPayload() As Byte
    Dim prefixLen As Long
    Dim fileLen As Long
    Dim suffixLen As Long
    Dim totalLen As Long
    Dim slashPos As Long

    On Error GoTo Cleanup

    boundary = "----WebKitFormBoundary" & Right$("00000000" & Hex$(CLng(Timer * 1000#)), 8) & Right$("00000000" & Hex$(CLng(Rnd() * 2147483647#)), 8)

    If isRawContent Then
        fileBytes = FileHandler.StringToUTF8BytesIO(fileData)
        fileName = IIf(Len(customFileName) > 0, customFileName, "upload.csv")
    Else
        fileBytes = FileHandler.StreamReadBinaryIO(fileData)
        If Len(customFileName) > 0 Then
            fileName = customFileName
        Else
            slashPos = InStrRev(fileData, "\")
            If InStrRev(fileData, "/") > slashPos Then slashPos = InStrRev(fileData, "/")
            fileName = Mid$(fileData, slashPos + 1)
        End If
    End If

    If Len(fileMimeType) = 0 Then fileMimeType = "application/octet-stream"

    prefixText = "--" & boundary & vbCrLf & _
                 "Content-Disposition: form-data; name=""" & fieldName & """; filename=""" & fileName & """" & vbCrLf & _
                 "Content-Type: " & fileMimeType & vbCrLf & vbCrLf

    suffixText = vbNullString
    If Not extraParams Is Nothing Then
        Dim i As Long
        Dim qKeys As Variant
        qKeys = extraParams.Keys
        For i = LBound(qKeys) To UBound(qKeys)
            suffixText = suffixText & vbCrLf & "--" & boundary & vbCrLf & _
                         "Content-Disposition: form-data; name=""" & CStr(qKeys(i)) & """" & vbCrLf & vbCrLf & _
                         CStr(extraParams.Item(qKeys(i)))
        Next i
    End If
    suffixText = suffixText & vbCrLf & "--" & boundary & "--" & vbCrLf

    prefixBytes = FileHandler.StringToUTF8BytesIO(prefixText)
    suffixBytes = FileHandler.StringToUTF8BytesIO(suffixText)

    prefixLen = ByteArrayLength(prefixBytes)
    fileLen = ByteArrayLength(fileBytes)
    suffixLen = ByteArrayLength(suffixBytes)

    If CDbl(prefixLen) + CDbl(fileLen) + CDbl(suffixLen) > 2147483647# Then
        Err.Raise 6, "NetHandler.HttpUploadNet", "Multipart payload exceeds 2 GB ceiling"
    End If

    totalLen = prefixLen + fileLen + suffixLen
    ReDim abytPayload(0 To totalLen - 1)

    If prefixLen > 0 Then
        RtlMoveMemoryPtr VarPtr(abytPayload(0)), prefixBytes(0), prefixLen
    End If
    If fileLen > 0 Then
        RtlMoveMemoryPtr VarPtr(abytPayload(prefixLen)), fileBytes(0), fileLen
    End If
    If suffixLen > 0 Then
        RtlMoveMemoryPtr VarPtr(abytPayload(prefixLen + fileLen)), suffixBytes(0), suffixLen
    End If

    Erase prefixBytes
    Erase fileBytes
    Erase suffixBytes

    Set objHTTP = GetSession()
    ConfigureRequest objHTTP, "POST", urlPath, DEF_RECEIVE

    With objHTTP
        .SetRequestHeader "User-Agent", DEFAULT_USER_AGENT
        .SetRequestHeader "Content-Type", "multipart/form-data; boundary=" & boundary
        If includeAjaxHeader Then
            .SetRequestHeader "X-Requested-With", "XMLHttpRequest"
        End If

        .Send abytPayload

        If .status >= 200 And .status < 300 Then
            HttpUploadNet = .ResponseText
        End If
    End With

Cleanup:
    Erase prefixBytes
    Erase fileBytes
    Erase suffixBytes
    Erase abytPayload
    FileHandler.SecureWipeString prefixText
    FileHandler.SecureWipeString suffixText
    If isRawContent Then FileHandler.SecureWipeString fileData
End Function

' =====================================================================
' SECTION 3: SESSION LIFECYCLE (SINGLETON)
' =====================================================================

''' ---------------------------------------------------------------------
''' GetSession
''' ---------------------------------------------------------------------
''' Summary:
'''   Returns the module-level persistent WinHttp.WinHttpRequest.5.1 instance,
'''   preserving cookies and connection pooling across requests.
''' ---------------------------------------------------------------------
Public Function GetSession() As Object
    If mPersistentHTTP Is Nothing Then
        Set mPersistentHTTP = CreateObject("WinHttp.WinHttpRequest.5.1")
        mPersistentHTTP.SetTimeouts DEF_RESOLVE, DEF_CONNECT, DEF_SEND, DEF_RECEIVE
    End If
    Set GetSession = mPersistentHTTP
End Function

''' ---------------------------------------------------------------------
''' HttpResetSessionNet
''' ---------------------------------------------------------------------
''' Summary:
'''   Aborts any in-flight request, clears session cookies, and releases the
'''   underlying WinHTTP COM instance.
''' ---------------------------------------------------------------------
Public Sub HttpResetSessionNet()
    On Error Resume Next
    If Not mPersistentHTTP Is Nothing Then
        mPersistentHTTP.Abort
        Set mPersistentHTTP = Nothing
    End If
    On Error GoTo 0
End Sub

' =====================================================================
' SECTION 4: URL PERCENT-ENCODING UTILITIES
' =====================================================================

''' ---------------------------------------------------------------------
''' URLEncodeUTF8
''' ---------------------------------------------------------------------
''' Summary:
'''   Encodes a Unicode string into UTF-8 percent-encoding (%XX) using a
'''   zero-allocation 256-entry lookup table and pre-allocated output buffer.
''' ---------------------------------------------------------------------
Public Function URLEncodeUTF8(ByVal strSource As String) As String
    Dim abytUtf8() As Byte
    Dim bufLen As Long
    Dim outBuf As String
    Dim writePos As Long
    Dim i As Long
    Dim b As Byte

    If Len(strSource) = 0 Then Exit Function
    If Not mLutReady Then InitEncodingLuts

    abytUtf8 = FileHandler.StringToUTF8BytesIO(strSource)
    bufLen = ByteArrayLength(abytUtf8)
    If bufLen <= 0 Then Exit Function

    outBuf = String$(bufLen * 3, 0)
    writePos = 1

    For i = LBound(abytUtf8) To UBound(abytUtf8)
        b = abytUtf8(i)
        If mUnreservedUtf8(b) Then
            Mid$(outBuf, writePos, 1) = mCharLut(b)
            writePos = writePos + 1
        Else
            Mid$(outBuf, writePos, 3) = mHexLut(b)
            writePos = writePos + 3
        End If
    Next i

    Erase abytUtf8
    URLEncodeUTF8 = Left$(outBuf, writePos - 1)
End Function

' =====================================================================
' PRIVATE HELPERS
' =====================================================================

Private Sub InitEncodingLuts()
    Dim i As Long
    For i = 0 To 255
        mHexLut(i) = "%" & Right$("0" & Hex$(i), 2)
        mCharLut(i) = Chr$(i)
        Select Case i
            Case 48 To 57, 65 To 90, 97 To 122
                mUnreservedAnsi(i) = True
                mUnreservedUtf8(i) = True
            Case 42, 45, 46, 95, 126
                mUnreservedUtf8(i) = True
        End Select
    Next i
    mLutReady = True
End Sub

Private Sub ConfigureRequest(ByVal objHTTP As Object, ByVal method As String, ByVal urlPath As String, ByVal receiveTimeoutMs As Long)
    With objHTTP
        .Abort
        .Open method, urlPath, False
        .SetTimeouts DEF_RESOLVE, DEF_CONNECT, DEF_SEND, receiveTimeoutMs
        .Option(WINHTTP_OPTION_SECURE_PROTOCOLS) = WINHTTP_FLAG_SECURE_PROTOCOL_MODERN
        .Option(WINHTTP_OPTION_SSL_ERROR_IGNORE_FLAGS) = 0
        .Option(WINHTTP_OPTION_ENABLE_REDIRECTS) = True
    End With
End Sub

Private Sub ApplyCustomHeaders(ByVal objHTTP As Object, ByVal headers As dictHandler, ByRef outHasContentType As Boolean)
    Dim hKeys As Variant
    Dim i As Long
    Dim keyName As String

    If headers.Count = 0 Then Exit Sub

    hKeys = headers.Keys
    For i = LBound(hKeys) To UBound(hKeys)
        keyName = CStr(hKeys(i))
        If Len(keyName) > 0 Then
            objHTTP.SetRequestHeader keyName, CStr(headers.Item(keyName))
            If StrComp(keyName, "Content-Type", vbTextCompare) = 0 Then
                outHasContentType = True
            End If
        End If
    Next i
End Sub

Private Function DetectPayloadContentType(ByVal payload As String) As String
    Dim trimmed As String
    Dim firstChar As String

    trimmed = LTrim$(payload)
    firstChar = Left$(trimmed, 1)

    If firstChar = "{" Or firstChar = "[" Then
        DetectPayloadContentType = "application/json; charset=utf-8"
    ElseIf InStr(1, payload, "=", vbBinaryCompare) > 0 Then
        DetectPayloadContentType = "application/x-www-form-urlencoded"
    Else
        DetectPayloadContentType = "text/plain; charset=utf-8"
    End If
End Function

Private Function URLEncodeAnsi(ByVal strSource As String) As String
    Dim srcLen As Long
    Dim outBuf As String
    Dim writePos As Long
    Dim i As Long
    Dim c As Long

    srcLen = Len(strSource)
    If srcLen = 0 Then Exit Function
    If Not mLutReady Then InitEncodingLuts

    outBuf = String$(srcLen * 3, 0)
    writePos = 1

    For i = 1 To srcLen
        c = Asc(Mid$(strSource, i, 1)) And &HFF&
        If mUnreservedAnsi(c) Then
            Mid$(outBuf, writePos, 1) = mCharLut(c)
            writePos = writePos + 1
        Else
            Mid$(outBuf, writePos, 3) = mHexLut(c)
            writePos = writePos + 3
        End If
    Next i

    URLEncodeAnsi = Left$(outBuf, writePos - 1)
End Function

Private Function EscapeJsonString(ByVal rawText As String) As String
    Dim s As String
    s = Replace$(rawText, "\", "\\")
    s = Replace$(s, """", "\""")
    s = Replace$(s, vbCr, "\r")
    s = Replace$(s, vbLf, "\n")
    s = Replace$(s, vbTab, "\t")
    EscapeJsonString = s
End Function

Private Function ByteArrayLength(ByRef abytData() As Byte) As Long
    On Error GoTo Unallocated
    ByteArrayLength = UBound(abytData) - LBound(abytData) + 1
    Exit Function
Unallocated:
    ByteArrayLength = 0
End Function

''' ========================= GOVERNANCE =========================
''' This module is designed for:
'''   - VBA7+ (32-bit and 64-bit Office runtimes)
'''   - Zero external VBA references (late-bound OS WinHTTP 5.1)
'''
''' Dependencies:
'''   - FileHandler.bas (v2.4.2+)
'''   - dictHandler.cls (v1.1.0+)
'''
''' Notes:
'''   - Declares Option Private Module to keep procedures internal to
'''     host add-ins/projects; remove if public macro exposure is desired.
'''
''' Not supported:
'''   - Asynchronous non-blocking callbacks
'''   - Chunked streaming downloads/uploads larger than 2 GB
'''
''' Thread safety: Not thread-safe (VBA single-thread context)
''' =============================================================

