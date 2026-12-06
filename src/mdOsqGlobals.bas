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
' file of StartTrace. GetConnStrOption parses connection strings by OLE DB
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

Private Declare Function lstrlenA Lib "kernel32" (ByVal lpString As LongPtr) As Long
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, lpMultiByteStr As Any, ByVal cchMultiByte As Long, ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long
Private Declare Function FormatMessage Lib "kernel32" Alias "FormatMessageW" (ByVal dwFlags As Long, ByVal lpSource As LongPtr, ByVal dwMessageId As Long, ByVal dwLanguageId As Long, ByVal lpBuffer As LongPtr, ByVal nSize As Long, ByVal Args As LongPtr) As Long
Private Declare Function CoTaskMemAlloc Lib "ole32" (ByVal cb As LongPtr) As LongPtr
Private Declare Sub CoTaskMemFree Lib "ole32" (ByVal pv As LongPtr)
Private Declare Function CLSIDFromString Lib "ole32" (ByVal lpsz As LongPtr, pclsid As Any) As Long
Private Declare Function StringFromGUID2 Lib "ole32" (rguid As Any, ByVal lpsz As LongPtr, ByVal cchMax As Long) As Long
Private Declare Function IIDFromString Lib "ole32" (ByVal lpsz As LongPtr, lpiid As Any) As Long
Private Declare Function CreateErrorInfo Lib "oleaut32" (pperrinfo As ICreateErrorInfo) As Long
Private Declare Function SetErrorInfo Lib "oleaut32" (ByVal dwReserved As Long, ByVal perrinfo As IErrorInfo) As Long
Private Declare Function GetErrorInfo Lib "oleaut32" (ByVal dwReserved As Long, pperrinfo As IErrorInfo) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Public Const LIB_NAME                       As String = "OledbSqlite"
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
    Call ApiZeroMemory(AllocMem, lSize)
End Function

Public Sub FreeMem(ByVal lPtr As LongPtr)
    If lPtr <> NULL_PTR Then
        Call CoTaskMemFree(lPtr)
    End If
End Sub

'--- strings

Public Function AllocWStr(sText As String) As LongPtr
    AllocWStr = AllocMem(LenB(sText) + 2)
    Call ApiCopyMemory(AllocWStr, StrPtr(sText), LenB(sText))
End Function

'--- one allocation straight from the zero-terminated source, an empty one stays vbNullString
Public Function StrFromPtrW(ByVal lPtr As LongPtr) As String
    If lPtr = NULL_PTR Then
        Exit Function
    End If
    If PeekInt(lPtr) <> 0 Then
        Call ApiSysReAllocString(VarPtr(StrFromPtrW), lPtr)
    End If
End Function

'--- one allocation straight from the source
Public Function StrFromPtrWLen(ByVal lPtr As LongPtr, ByVal lBytes As Long) As String
    If lPtr = NULL_PTR Or lBytes <= 0 Then
        Exit Function
    End If
    Call ApiSysReAllocStringLen(VarPtr(StrFromPtrWLen), lPtr, lBytes \ 2)
End Function

Public Function StrFromPtrUtf8(ByVal lPtr As LongPtr) As String
    Dim lLen            As Long
    Dim lSize           As Long

    If lPtr = NULL_PTR Then
        Exit Function
    End If
    lLen = lstrlenA(lPtr)
    If lLen = 0 Then
        Exit Function
    End If
    lSize = ApiMultiByteToWideChar(CP_UTF8, 0, lPtr, lLen, 0, 0)
    Call ApiSysReAllocStringLen(VarPtr(StrFromPtrUtf8), 0, lSize)
    Call ApiMultiByteToWideChar(CP_UTF8, 0, lPtr, lLen, StrPtr(StrFromPtrUtf8), lSize)
End Function

'--- lBytes of UTF-8 (NULs included) converted straight into the BSTR of the result
Public Function StrFromPtrUtf8Len(ByVal lPtr As LongPtr, ByVal lBytes As Long) As String
    Dim lChars          As Long

    If lPtr = NULL_PTR Or lBytes <= 0 Then
        Exit Function
    End If
    lChars = ApiMultiByteToWideChar(CP_UTF8, 0, lPtr, lBytes, 0, 0)
    Call ApiSysReAllocStringLen(VarPtr(StrFromPtrUtf8Len), 0, lChars)
    Call ApiMultiByteToWideChar(CP_UTF8, 0, lPtr, lBytes, StrPtr(StrFromPtrUtf8Len), lChars)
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
        Call ApiCopyMemory(VarPtr(GuidFromPtr), lPtr, 16)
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
Public Function GetGuidBytes(uGuid As VBGUID) As Byte()
    Dim baGuid()        As Byte

    ReDim baGuid(0 To 15) As Byte
    Call ApiCopyMemory(VarPtr(baGuid(0)), VarPtr(uGuid), 16)
    GetGuidBytes = baGuid
End Function

Public Function IsEqualGuid(uFirst As VBGUID, uSecond As VBGUID) As Boolean
    Dim aFirst(0 To 3)  As Long
    Dim aSecond(0 To 3) As Long

    Call ApiCopyMemory(VarPtr(aFirst(0)), VarPtr(uFirst), 16)
    Call ApiCopyMemory(VarPtr(aSecond(0)), VarPtr(uSecond), 16)
    IsEqualGuid = aFirst(0) = aSecond(0) And aFirst(1) = aSecond(1) And aFirst(2) = aSecond(2) And aFirst(3) = aSecond(3)
End Function

'--- misc

Public Function QuoteIdentifier(sName As String) As String
    QuoteIdentifier = """" & Replace(sName, """", """""") & """"
End Function

Public Function QuoteString(sText As String) As String
    QuoteString = "'" & Replace(sText, "'", "''") & "'"
End Function

'--- value of a key from an OLE DB init string, sKeys are |-separated lower case aliases, the last pair wins
'--- values may be quoted with "" or '' and a doubled quote inside is a literal one, empty when missing
Public Function GetConnStrOption(sConnStr As String, sKeys As String) As String
    Dim lPos            As Long
    Dim lEnd            As Long
    Dim sKey            As String
    Dim lSemi           As Long
    Dim sQuote          As String
    Dim sValue          As String

    lPos = 1
    Do While lPos <= Len(sConnStr)
        lEnd = InStr(lPos, sConnStr, "=")
        If lEnd = 0 Then
            Exit Do
        End If
        '--- pairs without = before the key are skipped
        sKey = Mid$(sConnStr, lPos, lEnd - lPos)
        lSemi = InStrRev(sKey, ";")
        If lSemi > 0 Then
            sKey = Mid$(sKey, lSemi + 1)
        End If
        sKey = LCase$(Trim$(sKey))
        lPos = lEnd + 1
        Do While Mid$(sConnStr, lPos, 1) = " "
            lPos = lPos + 1
        Loop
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
            lEnd = InStr(lPos, sConnStr, ";")
        Else
            lEnd = InStr(lPos, sConnStr, ";")
            If lEnd = 0 Then
                sValue = Trim$(Mid$(sConnStr, lPos))
            Else
                sValue = Trim$(Mid$(sConnStr, lPos, lEnd - lPos))
            End If
        End If
        If InStr("|" & sKeys & "|", "|" & sKey & "|") > 0 Then
            GetConnStrOption = sValue
        End If
        If lEnd = 0 Then
            Exit Do
        End If
        lPos = lEnd + 1
    Loop
End Function
