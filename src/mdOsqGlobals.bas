Attribute VB_Name = "mdOsqGlobals"
'=========================================================================
'
' OledbSqlite
' Shared helpers: memory, strings, GUIDs, error management and tracing
'
' Memory comes from CoTaskMemAlloc, so out arrays can go to the consumer.
' Strings convert between VB, UTF-16 pointers and UTF-8 (SQLite). GUIDs
' parse from text with or without braces and convert to the 16-byte blobs
' of GUID columns. QuoteIdentifier and QuoteString build SQL literals.
'
' Errors: PushError saves Err (number, source, description, line) before
' cleanup, PopRaiseError raises it again and PopComError turns it into an
' HRESULT with IErrorInfo for the OLE DB consumer. TraceLog writes to the
' file of SqliteStartTrace. GetConnStrOption parses connection strings by OLE DB
' rules: keys case-insensitive, the last of repeated keys wins, values
' quoted with " or ' and a doubled quote inside is a literal one.
'
'=========================================================================
Option Explicit
DefObj A-Z
'Private Const STR_MODULE_NAME As String = "mdOsqGlobals"

'=========================================================================
' API
'=========================================================================

'--- for WideCharToMultiByte/MultiByteToWideChar
Private Const CP_UTF8                       As Long = 65001
'--- for FormatMessage
Private Const FORMAT_MESSAGE_FROM_SYSTEM    As Long = &H1000
Private Const FORMAT_MESSAGE_IGNORE_INSERTS As Long = &H200

'=========================================================================
' Constants and member variables
'=========================================================================

Public Const LIB_NAME                       As String = "OledbSqlite"
Public Const STR_PASSWORD_KEYS              As String = "password|pwd"
#If Win64 Then
Public Const PTR_SIZE                       As Long = 8
Public Const NULL_PTR                       As LongPtr = 0
#Else
Public Const PTR_SIZE                       As Long = 4
Public Const NULL_PTR                       As Long = 0
#End If

Private m_sTraceFile                As String
Private m_lTraceIndent              As Long

'=========================================================================
' Error management
'=========================================================================

Public Function PushError() As Variant
    PushError = Array(Err.Number, Err.Source, Err.Description, Erl)
End Function

Public Sub PopRaiseError(LocalErr As Variant, sModule As String, sFunction As String)
    Err.Raise LocalErr(0), GetErrorSource(sModule, sFunction, LocalErr(3)) & vbCrLf & LocalErr(1), LocalErr(2)
End Sub

Public Sub PopPrintError(LocalErr As Variant, sModule As String, sFunction As String)
    LogError "Critical error: " & LocalErr(2) & " &H" & Hex$(LocalErr(0)) & " [" & GetErrorSource(sModule, sFunction, LocalErr(3)) & "]"
End Sub

Public Function PopComError(LocalErr As Variant, sModule As String, sFunction As String) As Long
    '--- turns the trapped error into an HRESULT and IErrorInfo for the OLE DB consumer
    PopComError = LocalErr(0)
    If PopComError >= 0 Then
        PopComError = E_FAIL
    End If
    TraceLog "  error &H" & Hex$(PopComError) & ": " & LocalErr(2) & " [" & GetErrorSource(sModule, sFunction, LocalErr(3)) & "]"
    SetComError CStr(LocalErr(2)), GetErrorSource(sModule, sFunction, LocalErr(3))
End Function

Public Function GetErrorSource(sModule As String, sFunction As String, Optional ByVal ErrLine As Long) As String
    GetErrorSource = LIB_NAME & "." & sModule _
        & IIf(LenB(sFunction) <> 0, "." & sFunction, vbNullString) _
        & IIf(ErrLine = 0, vbNullString, "(" & ErrLine & ")")
End Function

Public Sub LogError(sMessage As String)
    Debug.Print sMessage
    TraceLog sMessage
End Sub

'=========================================================================
' Functions
'=========================================================================

'--- tracing

Public Sub TraceStart(sFile As String)
    m_sTraceFile = sFile
    m_lTraceIndent = 0
End Sub

Public Function TraceEnabled() As Boolean
    TraceEnabled = LenB(m_sTraceFile) <> 0
End Function

Public Sub TraceLog(sText As String)
    Dim nFile           As Integer

    If LenB(m_sTraceFile) = 0 Then
        Exit Sub
    End If
    On Error GoTo QH
    nFile = FreeFile
    Open m_sTraceFile For Append As #nFile
    Print #nFile, Format$(Timer, "0.000") & " " & Space$(m_lTraceIndent * 2) & sText
    Close #nFile
QH:
End Sub

'--- error info for OLE DB consumers

Public Sub SetComError(sDescription As String, sSource As String)
    Dim pCreate         As ICreateErrorInfo
    Dim pInfo           As IErrorInfo

    If CreateErrorInfo(pCreate) < 0 Then
        Exit Sub
    End If
    Call pCreate.SetDescription(StrPtr(sDescription))
    Call pCreate.SetSource(StrPtr(sSource))
    Set pInfo = pCreate
    Call SetErrorInfo(0, pInfo)
End Sub

Public Sub ClearComError()
    Call SetErrorInfo(0, Nothing)
End Sub

Public Function GetComErrorDescription() As String
    Dim pInfo           As IErrorInfo
    Dim sText           As String

    If GetErrorInfo(0, pInfo) <> S_OK Then
        Exit Function
    End If
    If pInfo Is Nothing Then
        Exit Function
    End If
    Call pInfo.GetDescription(VarPtr(sText))
    GetComErrorDescription = sText
End Function

Public Function GetSystemMessage(ByVal lCode As Long) As String
    Dim sBuffer         As String
    Dim lSize           As Long

    sBuffer = String$(1024, 0)
    lSize = FormatMessage(FORMAT_MESSAGE_FROM_SYSTEM Or FORMAT_MESSAGE_IGNORE_INSERTS, 0, lCode, 0, StrPtr(sBuffer), Len(sBuffer), 0)
    GetSystemMessage = Replace(Replace(Left$(sBuffer, lSize), vbCr, vbNullString), vbLf, vbNullString)
End Function

'--- raw memory

Public Function AllocMem(ByVal lSize As Long) As LongPtr
    If lSize <= 0 Then
        lSize = 1
    End If
    AllocMem = CoTaskMemAlloc(lSize)
    If AllocMem = 0 Then
        On Error GoTo 0
        Err.Raise E_OUTOFMEMORY, , "Out of memory"
    End If
    Call ZeroMemory(ByVal AllocMem, lSize)
End Function

Public Sub FreeMem(ByVal lPtr As LongPtr)
    If lPtr <> NULL_PTR Then
        Call CoTaskMemFree(lPtr)
    End If
End Sub

'--- strings

Public Function AllocWStr(sText As String) As LongPtr
    Dim lSize           As Long

    lSize = LenB(sText)
    AllocWStr = CoTaskMemAlloc(lSize + 2)
    If AllocWStr = NULL_PTR Then
        On Error GoTo 0
        Err.Raise E_OUTOFMEMORY, , "Out of memory"
    End If
    Call CopyMemory(ByVal AllocWStr, ByVal StrPtr(sText), lSize)
    Call PokeInt(AllocWStr + lSize, 0)
End Function

'--- UTF-16 zero-terminated (Bytes -1) or of Bytes length (NULs included) in one allocation, an empty one stays vbNullString
Public Function ToString(ByVal lPtr As LongPtr, Optional ByVal Bytes As Long = -1) As String
    If lPtr = NULL_PTR Or Bytes = 0 Then
        Exit Function
    End If
    If Bytes < 0 Then
        If PeekInt(lPtr) <> 0 Then
            Call SysReAllocString(ToString, ByVal lPtr)
        End If
    ElseIf Bytes >= 2 Then
        Call SysReAllocStringLen(ToString, ByVal lPtr, Bytes \ 2)
    End If
End Function

'--- UTF-8 zero-terminated (Bytes -1) or of Bytes length (NULs included) converted straight into the BSTR of the result
Public Function Utf8ToString(ByVal lPtr As LongPtr, Optional ByVal Bytes As Long = -1) As String
    Dim lChars          As Long

    If lPtr = NULL_PTR Or Bytes = 0 Then
        Exit Function
    End If
    If Bytes < 0 Then
        Bytes = lstrlenA(lPtr)
        If Bytes = 0 Then
            Exit Function
        End If
    End If
    lChars = MultiByteToWideChar(CP_UTF8, 0, ByVal lPtr, Bytes, ByVal 0&, 0)
    If lChars = 0 Then
        Exit Function
    End If
    Call SysReAllocStringLen(Utf8ToString, ByVal 0&, lChars)
    Call MultiByteToWideChar(CP_UTF8, 0, ByVal lPtr, Bytes, ByVal StrPtr(Utf8ToString), lChars)
End Function

Public Function ToUtf8Array(sText As String) As Byte()
    Dim baRetVal()      As Byte
    Dim lSize           As Long

    lSize = WideCharToMultiByte(CP_UTF8, 0, StrPtr(sText), Len(sText), ByVal 0, 0, 0, 0)
    ReDim baRetVal(0 To lSize) As Byte
    If lSize > 0 Then
        Call WideCharToMultiByte(CP_UTF8, 0, StrPtr(sText), Len(sText), baRetVal(0), lSize, 0, 0)
    End If
    ToUtf8Array = baRetVal
End Function

'--- GUIDs

Public Function GuidFromString(sGuid As String) As VBGUID
    Call CLSIDFromString(StrPtr(sGuid), GuidFromString)
End Function

Public Function GuidFromPtr(ByVal lPtr As LongPtr) As VBGUID
    If lPtr <> NULL_PTR Then
        Call CopyMemory(GuidFromPtr, ByVal lPtr, 16)
    End If
End Function

Public Function GuidToString(uGuid As VBGUID) As String
    Dim sBuffer         As String

    sBuffer = String$(40, 0)
    GuidToString = Left$(sBuffer, StringFromGUID2(uGuid, StrPtr(sBuffer), 40) - 1)
End Function

'--- GUID text with or without braces, any case, False when sText is not one
Public Function TryParseGuid(sText As String, uGuid As VBGUID) As Boolean
    Dim sValue          As String

    sValue = Trim$(sText)
    If Len(sValue) = 36 Then
        sValue = "{" & sValue & "}"
    End If
    If Len(sValue) = 38 Then
        TryParseGuid = (IIDFromString(StrPtr(sValue), uGuid) >= 0)
    End If
End Function

'--- the 16 bytes of the GUID struct, the order of SQL Server's uniqueidentifier as binary(16)
Public Function GuidToArray(uGuid As VBGUID) As Byte()
    Dim baGuid()        As Byte

    ReDim baGuid(0 To 15) As Byte
    Call CopyMemory(baGuid(0), uGuid, 16)
    GuidToArray = baGuid
End Function

Public Function IsEqualGuid(uFirst As VBGUID, uSecond As VBGUID) As Boolean
    Dim aFirst(0 To 3)  As Long
    Dim aSecond(0 To 3) As Long

    Call CopyMemory(aFirst(0), uFirst, 16)
    Call CopyMemory(aSecond(0), uSecond, 16)
    IsEqualGuid = aFirst(0) = aSecond(0) And aFirst(1) = aSecond(1) And aFirst(2) = aSecond(2) And aFirst(3) = aSecond(3)
End Function

'--- misc

Public Function QuoteIdentifier(sName As String) As String
    QuoteIdentifier = """" & Replace(sName, """", """""") & """"
End Function

Public Function QuoteString(sText As String) As String
    QuoteString = "'" & Replace(sText, "'", "''") & "'"
End Function

'--- value of a key from an OLE DB init string, sKeys are |-separated lower case aliases without spaces and underscores, keys
'--- compare the same way (Journal Mode, JournalMode and journal_mode are journalmode), the last pair wins, values may be
'--- quoted with "" or '' and a doubled quote inside is a literal one, empty when missing
Public Function GetConnStrOption(sConnStr As String, sKeys As String) As String
    Dim lPos            As Long
    Dim sKey            As String
    Dim sValue          As String
    Dim lValueStart     As Long
    Dim lValueEnd       As Long

    lPos = 1
    Do While pvParseConnStrPair(sConnStr, lPos, sKey, sValue, lValueStart, lValueEnd)
        If InStr("|" & sKeys & "|", "|" & sKey & "|") > 0 Then
            GetConnStrOption = sValue
        End If
    Loop
End Function

'--- sConnStr with the values of sKeys (matched as in GetConnStrOption) replaced by *** for traces
Public Function MaskConnStrOption(sConnStr As String, sKeys As String) As String
    Dim lPos            As Long
    Dim lCopied         As Long
    Dim sKey            As String
    Dim sValue          As String
    Dim lValueStart     As Long
    Dim lValueEnd       As Long

    lPos = 1
    lCopied = 1
    Do While pvParseConnStrPair(sConnStr, lPos, sKey, sValue, lValueStart, lValueEnd)
        If InStr("|" & sKeys & "|", "|" & sKey & "|") > 0 Then
            MaskConnStrOption = MaskConnStrOption & Mid$(sConnStr, lCopied, lValueStart - lCopied) & "***"
            lCopied = lValueEnd
        End If
    Loop
    MaskConnStrOption = MaskConnStrOption & Mid$(sConnStr, lCopied)
End Function

'--- the pair at lPos with its value as written in lValueStart to lValueEnd (exclusive), lPos moves past its ;
'--- False when no = is left, a pair without = before the key is skipped
Private Function pvParseConnStrPair(sConnStr As String, lPos As Long, sKey As String, sValue As String, lValueStart As Long, lValueEnd As Long) As Boolean
    Dim lEnd            As Long
    Dim lSemi           As Long
    Dim sQuote          As String

    If lPos > Len(sConnStr) Then
        Exit Function
    End If
    lEnd = InStr(lPos, sConnStr, "=")
    If lEnd = 0 Then
        Exit Function
    End If
    sKey = Mid$(sConnStr, lPos, lEnd - lPos)
    lSemi = InStrRev(sKey, ";")
    If lSemi > 0 Then
        sKey = Mid$(sKey, lSemi + 1)
    End If
    sKey = Replace(Replace(LCase$(sKey), " ", vbNullString), "_", vbNullString)
    lPos = lEnd + 1
    Do While Mid$(sConnStr, lPos, 1) = " "
        lPos = lPos + 1
    Loop
    lValueStart = lPos
    sQuote = Mid$(sConnStr, lPos, 1)
    If sQuote = """" Or sQuote = "'" Then
        sValue = vbNullString
        Do
            lEnd = InStr(lPos + 1, sConnStr, sQuote)
            If lEnd = 0 Then
                lEnd = Len(sConnStr) + 1
            End If
            sValue = sValue & Mid$(sConnStr, lPos + 1, lEnd - lPos - 1)
            lPos = lEnd + 1
            If Mid$(sConnStr, lPos, 1) <> sQuote Then
                Exit Do
            End If
            sValue = sValue & sQuote
        Loop
        lValueEnd = lPos
        lEnd = InStr(lPos, sConnStr, ";")
    Else
        lEnd = InStr(lPos, sConnStr, ";")
        If lEnd = 0 Then
            sValue = Trim$(Mid$(sConnStr, lPos))
            lValueEnd = Len(sConnStr) + 1
        Else
            sValue = Trim$(Mid$(sConnStr, lPos, lEnd - lPos))
            lValueEnd = lEnd
        End If
    End If
    If lEnd = 0 Then
        lPos = Len(sConnStr) + 1
    Else
        lPos = lEnd + 1
    End If
    pvParseConnStrPair = True
End Function
