Attribute VB_Name = "mdOsqTypes"
'=========================================================================
'
' OledbSqlite
' OLE DB data types: SQLite declared types mapping and conversions through
' the system data conversion library (msdadc.dll)
'
' InitColumnType maps a declared type by substring (INT, CHAR, TEXT,
' DATE, GUID ...) to a DBTYPE with size, precision and flags; TEXT is a
' long column unless TextColumnSize is set, columns without a declared
' type take the type of a sample value. SetBindingValue writes a value
' into the consumer's buffer, a fast path for I4, R8, DATE, CY, BOOL, I2,
' I8 and WSTR, else IDataConvert. GetBindingValue reads a bound value for
' writes and parameters. Dates are stored in the DateTime Format of the
' connection: ISO 8601 text (default, numbers read as VB date serials),
' Unix seconds, Julian days, .NET ticks, invariant or current culture
' text, ISO text is read in all of them. GUIDs are 16-byte blobs in SQL
' Server's binary(16) order, or text with Binary GUID=False, and either
' form is read.
'
'=========================================================================
Option Explicit
DefObj A-Z
'Private Const STR_MODULE_NAME As String = "mdOsqTypes"

'=========================================================================
' Public enums
'=========================================================================

Public Enum UcsOsqValueFlags
    ucsVflRc6Compat = 1
    ucsVflTextGuid = 2
    ucsVflDateUnixEpoch = &H10
    ucsVflDateJulianDay = &H20
    ucsVflDateTicks = &H30
    ucsVflDateInvariant = &H40
    ucsVflDateCurrent = &H50
    ucsVflDateMask = &H70
End Enum

Public Type UcsOsqColumn
    Name                        As String
    DeclType                    As String
    DbType                      As Long
    Size                        As LongPtr
    Flags                       As Long
    Precision                   As Byte
    Scale                       As Byte
    BaseSchema                  As String
    BaseTable                   As String
    BaseColumn                  As String
    IsKey                       As Boolean
    IsAutoIncrement             As Boolean
    DefaultValue                As Variant
    IsUnique                    As Boolean
    IdPropid                    As Long
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const DBCONVERTFLAGS_ALL        As Long = DBCONVERTFLAGS_PARAMETER Or DBCONVERTFLAGS_ISLONG Or DBCONVERTFLAGS_ISFIXEDLENGTH Or DBCONVERTFLAGS_FROMVARIANT
Private Const VT_I8                     As Long = 20
Private Const DBL_UNIX_EPOCH            As Double = 25569
Private Const DBL_JULIAN_EPOCH          As Double = 2415018.5
Private Const DBL_TICKS_EPOCH           As Double = 693593
Private Const LNG_LONG_TEXT_SIZE        As Long = &H3FFFFFFF
Private Const LNG_LONG_BLOB_SIZE        As Long = &H7FFFFFFF
Private Const LNG_UNTYPED_TEXT_SIZE     As Long = 4000

Private m_pDataConvert              As IDataConvert

'=========================================================================
' Functions
'=========================================================================

Public Function GetDataConvert() As IDataConvert
    Const CLSCTX_INPROC_SERVER                  As Long = 1
    Dim uClsid          As VBGUID
    Dim uIid            As VBGUID
    Dim hResult         As Long

    If m_pDataConvert Is Nothing Then
        uClsid = GuidFromString(STR_CLSID_OLEDB_CONVERSIONLIBRARY)
        uIid = GuidFromString(STR_IID_IDataConvert)
        hResult = CoCreateInstance(uClsid, 0, CLSCTX_INPROC_SERVER, uIid, m_pDataConvert)
        If hResult < 0 Then
            On Error GoTo 0
            Err.Raise hResult, , "Cannot create OLE DB data conversion library"
        End If
    End If
    Set GetDataConvert = m_pDataConvert
End Function

Public Function CanConvertType(ByVal lFromType As Long, ByVal lToType As Long, ByVal lFlags As Long) As Long
    lFromType = lFromType And &HFFFF&
    lToType = lToType And &HFFFF&
    If (lFlags And Not DBCONVERTFLAGS_ALL) <> 0 Then
        CanConvertType = DB_E_BADCONVERTFLAG
        Exit Function
    End If
    If (lFlags And DBCONVERTFLAGS_FROMVARIANT) <> 0 Then
        lFromType = DBTYPE_VARIANT
    End If
    CanConvertType = GetDataConvert().CanConvert(lFromType And Not DBTYPE_BYREF, lToType And Not DBTYPE_BYREF)
End Function

'--- reads one accessor binding from consumer memory into a Variant, returns the DBSTATUS
Public Function GetBindingValue(uBinding As DBBINDING, ByVal lDataPtr As LongPtr, vValue As Variant) As Long
    Dim lStatus         As Long
    Dim lType           As Long
    Dim lSrcPtr         As LongPtr
    Dim bByRef          As Boolean
    Dim lLen            As LongPtr
    Dim lDstLen         As LongPtr
    Dim lCvtStatus      As Long
    Dim lUnkPtr         As LongPtr
    Dim baData()        As Byte

    vValue = Empty
    If (uBinding.dwPart And DBPART_STATUS) <> 0 Then
        lStatus = PeekLong(lDataPtr + uBinding.obStatus)
    End If
    Select Case lStatus
    Case DBSTATUS_S_OK
    Case DBSTATUS_S_ISNULL, DBSTATUS_S_DEFAULT, DBSTATUS_S_IGNORE
        vValue = Null
        Exit Function
    Case Else
        GetBindingValue = DBSTATUS_E_BADSTATUS
        Exit Function
    End Select
    If (uBinding.dwPart And DBPART_VALUE) = 0 Then
        GetBindingValue = DBSTATUS_E_UNAVAILABLE
        Exit Function
    End If
    lType = uBinding.wType And &HFFFF&
    lSrcPtr = lDataPtr + uBinding.obValue
    bByRef = (lType And DBTYPE_BYREF) <> 0
    If bByRef Then
        lSrcPtr = PeekPtr(lSrcPtr)
        lType = lType And Not DBTYPE_BYREF
        If lSrcPtr = NULL_PTR Then
            vValue = Null
            Exit Function
        End If
    End If
    If (uBinding.dwPart And DBPART_LENGTH) <> 0 Then
        lLen = PeekPtr(lDataPtr + uBinding.obLength)
        '--- a length past the buffer of a by-value binding is bad data (as in ADO's stale filter buffers), never read past it
        If lLen < 0 Or (Not bByRef And lLen > uBinding.cbMaxLen And (lType = DBTYPE_WSTR Or lType = DBTYPE_STR Or lType = DBTYPE_BYTES)) Then
            GetBindingValue = DBSTATUS_E_CANTCONVERTVALUE
            Exit Function
        End If
    ElseIf lType = DBTYPE_WSTR Then
        lLen = lstrlenW(lSrcPtr) * 2
    ElseIf lType = DBTYPE_STR Then
        lLen = lstrlenA(lSrcPtr)
    ElseIf lType = DBTYPE_BYTES Then
        lLen = uBinding.cbMaxLen
    End If
    Select Case lType
    Case DBTYPE_WSTR
        vValue = ToString(lSrcPtr, Bytes:=lLen)
    Case DBTYPE_GUID
        vValue = GuidToString(GuidFromPtr(lSrcPtr))
    Case DBTYPE_VARIANT
        Call VariantCopy(vValue, ByVal lSrcPtr)
    Case DBTYPE_IUNKNOWN
        '--- storage object (the cursor engine's long values): the bytes of its stream, released as the consumer hands it over
        lUnkPtr = PeekPtr(lSrcPtr)
        If lUnkPtr = NULL_PTR Then
            vValue = Null
        ElseIf pvReadStream(lUnkPtr, baData) Then
            vValue = baData
        Else
            GetBindingValue = DBSTATUS_E_CANTCONVERTVALUE
        End If
        UnkRelease lUnkPtr
    Case Else
        If GetDataConvert().DataConvert(lType, DBTYPE_VARIANT, lLen, VarPtr(lDstLen), lSrcPtr, VarPtr(vValue), 16, DBSTATUS_S_OK, VarPtr(lCvtStatus), uBinding.bPrecision, uBinding.bScale, DBDATACONVERT_DEFAULT) < 0 Then
            vValue = Empty
            GetBindingValue = DBSTATUS_E_CANTCONVERTVALUE
        End If
    End Select
End Function

'--- maps a generic OLE DB type name (DBTYPE_XXX) or a common SQL type name to a DBTYPE
Public Function GetTypeFromName(sName As String) As Long
    Select Case UCase$(sName)
    Case "DBTYPE_I1", "TINYINT"
        GetTypeFromName = DBTYPE_I1
    Case "DBTYPE_I2", "SMALLINT"
        GetTypeFromName = DBTYPE_I2
    Case "DBTYPE_I4", "INT", "INTEGER"
        GetTypeFromName = DBTYPE_I4
    Case "DBTYPE_I8", "BIGINT"
        GetTypeFromName = DBTYPE_I8
    Case "DBTYPE_UI1"
        GetTypeFromName = DBTYPE_UI1
    Case "DBTYPE_UI2"
        GetTypeFromName = DBTYPE_UI2
    Case "DBTYPE_UI4"
        GetTypeFromName = DBTYPE_UI4
    Case "DBTYPE_UI8"
        GetTypeFromName = DBTYPE_UI8
    Case "DBTYPE_R4", "REAL"
        GetTypeFromName = DBTYPE_R4
    Case "DBTYPE_R8", "FLOAT", "DOUBLE"
        GetTypeFromName = DBTYPE_R8
    Case "DBTYPE_CY", "MONEY"
        GetTypeFromName = DBTYPE_CY
    Case "DBTYPE_DECIMAL"
        GetTypeFromName = DBTYPE_DECIMAL
    Case "DBTYPE_NUMERIC", "NUMERIC", "DECIMAL"
        GetTypeFromName = DBTYPE_NUMERIC
    Case "DBTYPE_BOOL", "BIT", "BOOLEAN"
        GetTypeFromName = DBTYPE_BOOL
    Case "DBTYPE_DATE"
        GetTypeFromName = DBTYPE_DATE
    Case "DBTYPE_DBDATE", "DATE"
        GetTypeFromName = DBTYPE_DBDATE
    Case "DBTYPE_DBTIME", "TIME"
        GetTypeFromName = DBTYPE_DBTIME
    Case "DBTYPE_DBTIMESTAMP", "DATETIME", "TIMESTAMP"
        GetTypeFromName = DBTYPE_DBTIMESTAMP
    Case "DBTYPE_GUID", "UNIQUEIDENTIFIER"
        GetTypeFromName = DBTYPE_GUID
    Case "DBTYPE_BYTES", "DBTYPE_VARBINARY", "DBTYPE_BINARY", "DBTYPE_LONGVARBINARY", "BLOB", "BINARY", "VARBINARY"
        GetTypeFromName = DBTYPE_BYTES
    Case "DBTYPE_STR", "DBTYPE_CHAR", "DBTYPE_VARCHAR", "DBTYPE_LONGVARCHAR"
        GetTypeFromName = DBTYPE_STR
    Case "DBTYPE_BSTR"
        GetTypeFromName = DBTYPE_BSTR
    Case "DBTYPE_VARIANT", vbNullString
        GetTypeFromName = DBTYPE_VARIANT
    Case Else
        GetTypeFromName = DBTYPE_WSTR
    End Select
End Function

'--- sets DbType/Size/Flags/Precision/Scale from the declared type, untyped columns use the type of a sample value,
'--- with Rc6Compat numbers are Double (SQLite's integers are numbers too), text is short, DBTYPE_VARIANT without a sample
Public Sub InitColumnType(uCol As UcsOsqColumn, ByVal lValueType As Long, ByVal lTextSize As Long, Optional ByVal Rc6Compat As Boolean, _
            Optional ByVal IntegerAsBigInt As Boolean)
    Dim sDecl           As String
    Dim lSize           As Long

    sDecl = UCase$(uCol.DeclType)
    If LenB(sDecl) = 0 Then
        Select Case lValueType
        Case SQLITE_INTEGER
            sDecl = IIf(Rc6Compat, "REAL", "BIGINT")
        Case SQLITE_FLOAT
            sDecl = "REAL"
        Case SQLITE_BLOB
            sDecl = "BLOB"
        Case SQLITE_TEXT
            sDecl = IIf(Rc6Compat, "VARCHAR(" & IIf(lTextSize > 0, lTextSize, LNG_UNTYPED_TEXT_SIZE) & ")", "TEXT")
        Case Else
            If Rc6Compat Then
                pvSetColumn uCol, DBTYPE_VARIANT, 16, 0
                Exit Sub
            End If
            sDecl = "TEXT"
        End Select
    End If
    lSize = pvGetDeclSize(sDecl)
    If pvHasAny(sDecl, "UNIQUEIDENTIFIER|GUID") Then
        pvSetColumn uCol, DBTYPE_GUID, 16, 0
    ElseIf pvHasAny(sDecl, "BIGINT|INT64|INT8|UNSIGNED BIG INT") Then
        pvSetColumn uCol, DBTYPE_I8, 8, 19
    ElseIf pvHasAny(sDecl, "SHORTDATE") Then
        pvSetColumn uCol, DBTYPE_DBDATE, 6, 0
    ElseIf pvHasAny(sDecl, "TIME") And Not pvHasAny(sDecl, "DATE|STAMP") Then
        pvSetColumn uCol, DBTYPE_DBTIME, 6, 0
    ElseIf pvHasAny(sDecl, "DATE|TIME") Then
        pvSetColumn uCol, DBTYPE_DATE, 8, 0
    ElseIf pvHasAny(sDecl, "BOOL|BIT") Then
        pvSetColumn uCol, DBTYPE_BOOL, 2, 0
    ElseIf pvHasAny(sDecl, "TINYINT") Then
        pvSetColumn uCol, DBTYPE_UI1, 1, 3
    ElseIf pvHasAny(sDecl, "SMALLINT|INT2") Then
        pvSetColumn uCol, DBTYPE_I2, 2, 5
    ElseIf pvHasAny(sDecl, "INT") Then
        If IntegerAsBigInt Then
            pvSetColumn uCol, DBTYPE_I8, 8, 19
        Else
            pvSetColumn uCol, DBTYPE_I4, 4, 10
        End If
    ElseIf pvHasAny(sDecl, "MONEY|CURRENCY") Then
        pvSetColumn uCol, DBTYPE_CY, 8, 19, DecimalScale:=4
    ElseIf pvHasAny(sDecl, "REAL|FLOA|DOUB|DECIMAL|NUMERIC") Then
        pvSetColumn uCol, DBTYPE_R8, 8, 15
    ElseIf pvHasAny(sDecl, "BLOB|BINARY") Then
        If lSize > 0 Then
            pvSetColumn uCol, DBTYPE_BYTES, lSize, 0
        Else
            pvSetColumn uCol, DBTYPE_BYTES, LNG_LONG_BLOB_SIZE, 0
            uCol.Flags = uCol.Flags Or DBCOLUMNFLAGS_ISLONG
        End If
    ElseIf pvHasAny(sDecl, "CHAR") And lSize > 0 Then
        pvSetColumn uCol, DBTYPE_WSTR, lSize, 0
    ElseIf lTextSize > 0 Then
        pvSetColumn uCol, DBTYPE_WSTR, lTextSize, 0
    Else
        pvSetColumn uCol, DBTYPE_WSTR, LNG_LONG_TEXT_SIZE, 0
        uCol.Flags = uCol.Flags Or DBCOLUMNFLAGS_ISLONG
    End If
End Sub

'--- name, type and size of a column of a metadata rowset (columns rowset, schema rowsets)
Public Sub InitMetaColumn(uCol As UcsOsqColumn, sName As String, ByVal lType As Long, Optional ByVal Size As Long = 128)
    With uCol
        .Name = sName
        .DbType = lType
        .Flags = DBCOLUMNFLAGS_ISNULLABLE Or DBCOLUMNFLAGS_MAYBENULL
        Select Case lType
        Case DBTYPE_WSTR
            .Size = Size
        Case DBTYPE_GUID
            .Size = 16
        Case DBTYPE_DATE, DBTYPE_UI8
            .Size = 8
        Case DBTYPE_UI4, DBTYPE_I4
            .Size = 4
        Case DBTYPE_IUNKNOWN
            .Size = PTR_SIZE
        Case DBTYPE_VARIANT
            .Size = 16
        Case Else
            .Size = 2
        End Select
        If lType <> DBTYPE_WSTR Then
            .Flags = .Flags Or DBCOLUMNFLAGS_ISFIXEDLENGTH
        End If
    End With
End Sub

'--- writes a Variant into consumer memory through one accessor binding, returns the DBSTATUS
Public Function SetBindingValue(uBinding As DBBINDING, ByVal lDataPtr As LongPtr, vValue As Variant) As Long
    Dim lType           As Long
    Dim lLen            As LongPtr
    Dim lStatus         As Long
    Dim lValuePtr       As LongPtr
    Dim oStream         As cOsqStream
    Dim lStreamPtr      As LongPtr
    Dim uGuid           As VBGUID
    Dim lSize           As LongPtr
    Dim lBufferPtr      As LongPtr

    lType = uBinding.wType And &HFFFF&
    lValuePtr = lDataPtr + uBinding.obValue
    If IsNull(vValue) Or IsEmpty(vValue) Then
        lStatus = DBSTATUS_S_ISNULL
        If (uBinding.dwPart And DBPART_VALUE) <> 0 And lType = DBTYPE_VARIANT Then
            Call ZeroMemory(ByVal lValuePtr, 16)
            Call PokeInt(lValuePtr, vbNull)
        End If
    ElseIf lType = DBTYPE_VARIANT Then
        If (uBinding.dwPart And DBPART_VALUE) <> 0 Then
            Call ZeroMemory(ByVal lValuePtr, 16)
            Call VariantCopy(ByVal lValuePtr, vValue)
        End If
        lLen = 16
    ElseIf lType = DBTYPE_IUNKNOWN Then
        '--- storage object: the consumer reads the value through the stream and releases it
        Set oStream = New cOsqStream
        lStreamPtr = oStream.frInit(vValue)
        lLen = oStream.frSize
        If (uBinding.dwPart And DBPART_VALUE) <> 0 Then
            Call PokePtr(lValuePtr, lStreamPtr)
        Else
            UnkRelease lStreamPtr
        End If
    ElseIf lType = DBTYPE_GUID And VarType(vValue) = vbString Then
        lLen = 16
        If Not TryParseGuid(CStr(vValue), uGuid) Then
            lStatus = DBSTATUS_E_CANTCONVERTVALUE
        ElseIf (uBinding.dwPart And DBPART_VALUE) <> 0 Then
            Call CopyMemory(ByVal lValuePtr, uGuid, 16)
        End If
    ElseIf (uBinding.dwPart And DBPART_VALUE) <> 0 And pvIsFastType(lType, PeekInt(VarPtr(vValue))) Then
        lStatus = pvSetFastValue(lType, lValuePtr, uBinding.cbMaxLen, VarPtr(vValue), lLen)
    ElseIf (lType And DBTYPE_BYREF) <> 0 Then
        '--- client owned memory: the consumer frees the buffer with IMalloc
        lType = lType And Not DBTYPE_BYREF
        If GetDataConvert().GetConversionSize(DBTYPE_VARIANT, lType, 0, VarPtr(lSize), VarPtr(vValue)) < 0 Then
            lStatus = DBSTATUS_E_CANTCONVERTVALUE
        Else
            lBufferPtr = AllocMem(lSize + 2)
            If GetDataConvert().DataConvert(DBTYPE_VARIANT, lType, 16, VarPtr(lLen), VarPtr(vValue), lBufferPtr, lSize + 2, DBSTATUS_S_OK, VarPtr(lStatus), uBinding.bPrecision, uBinding.bScale, DBDATACONVERT_DEFAULT) < 0 Then
                FreeMem lBufferPtr
                lBufferPtr = NULL_PTR
                If lStatus = DBSTATUS_S_OK Then
                    lStatus = DBSTATUS_E_CANTCONVERTVALUE
                End If
            End If
            If (uBinding.dwPart And DBPART_VALUE) <> 0 Then
                Call PokePtr(lValuePtr, lBufferPtr)
            Else
                FreeMem lBufferPtr
            End If
        End If
    ElseIf (uBinding.dwPart And DBPART_VALUE) <> 0 Then
        If GetDataConvert().DataConvert(DBTYPE_VARIANT, lType, 16, VarPtr(lLen), VarPtr(vValue), lValuePtr, uBinding.cbMaxLen, DBSTATUS_S_OK, VarPtr(lStatus), uBinding.bPrecision, uBinding.bScale, DBDATACONVERT_DEFAULT) < 0 Then
            If lStatus = DBSTATUS_S_OK Then
                lStatus = DBSTATUS_E_CANTCONVERTVALUE
            End If
        End If
    Else
        If GetDataConvert().GetConversionSize(DBTYPE_VARIANT, lType, 0, VarPtr(lLen), VarPtr(vValue)) < 0 Then
            lStatus = DBSTATUS_E_CANTCONVERTVALUE
        End If
    End If
    If (uBinding.dwPart And DBPART_LENGTH) <> 0 Then
        Call PokePtr(lDataPtr + uBinding.obLength, lLen)
    End If
    If (uBinding.dwPart And DBPART_STATUS) <> 0 Then
        Call PokeLong(lDataPtr + uBinding.obStatus, lStatus)
    End If
    SetBindingValue = lStatus
End Function

'--- ISO 8601 text (yyyy-mm-dd[ hh:nn[:ss[.fff]]], T separator, Z suffix or hh:nn[:ss]) to Date, Null when invalid
Public Function ParseIsoDate(sText As String) As Variant
    Dim sValue          As String
    Dim lYear           As Long
    Dim lMonth          As Long
    Dim lDay            As Long
    Dim sTime           As String
    Dim lHour           As Long
    Dim lMinute         As Long
    Dim lSecond         As Long

    ParseIsoDate = Null
    sValue = Trim$(sText)
    If Right$(sValue, 1) = "Z" Or Right$(sValue, 1) = "z" Then
        sValue = Left$(sValue, Len(sValue) - 1)
    End If
    If Mid$(sValue, 3, 1) = ":" Then
        sTime = sValue
    Else
        If Not (Mid$(sValue, 5, 1) = "-" And Mid$(sValue, 8, 1) = "-") Then
            Exit Function
        End If
        If Not (pvIsDigits(Left$(sValue, 4)) And pvIsDigits(Mid$(sValue, 6, 2)) And pvIsDigits(Mid$(sValue, 9, 2))) Then
            Exit Function
        End If
        lYear = Left$(sValue, 4)
        lMonth = Mid$(sValue, 6, 2)
        lDay = Mid$(sValue, 9, 2)
        If lYear < 100 Or lMonth < 1 Or lMonth > 12 Or lDay < 1 Or lDay > Day(DateSerial(lYear, lMonth + 1, 0)) Then
            Exit Function
        End If
        If Len(sValue) > 10 Then
            If Mid$(sValue, 11, 1) <> " " And Mid$(sValue, 11, 1) <> "T" And Mid$(sValue, 11, 1) <> "t" Then
                Exit Function
            End If
            sTime = Mid$(sValue, 12)
        End If
    End If
    If LenB(sTime) <> 0 Then
        If Not (Mid$(sTime, 3, 1) = ":" And pvIsDigits(Left$(sTime, 2)) And pvIsDigits(Mid$(sTime, 4, 2))) Then
            Exit Function
        End If
        lHour = Left$(sTime, 2)
        lMinute = Mid$(sTime, 4, 2)
        If Len(sTime) > 5 Then
            If Not (Mid$(sTime, 6, 1) = ":" And pvIsDigits(Mid$(sTime, 7, 2))) Then
                Exit Function
            End If
            lSecond = Mid$(sTime, 7, 2)
            If Len(sTime) > 8 Then
                If Mid$(sTime, 9, 1) <> "." Or Not pvIsDigits(Mid$(sTime, 10)) Then
                    Exit Function
                End If
            End If
        End If
        If lHour > 23 Or lMinute > 59 Or lSecond > 59 Then
            Exit Function
        End If
    End If
    If lYear = 0 Then
        ParseIsoDate = TimeSerial(lHour, lMinute, lSecond)
    Else
        ParseIsoDate = DateSerial(lYear, lMonth, lDay) + TimeSerial(lHour, lMinute, lSecond)
    End If
End Function

'--- number text (sign, digits, one decimal point, exponent) to Double, Null when it is not a number or past the Double range
Public Function ParseNumberText(sText As String) As Variant
    Dim lPos            As Long
    Dim sChar           As String
    Dim bDigits         As Boolean
    Dim bDot            As Boolean
    Dim lExpPos         As Long
    Dim lIntDigits      As Long
    Dim lExponent       As Long

    ParseNumberText = Null
    For lPos = 1 To Len(sText)
        sChar = Mid$(sText, lPos, 1)
        If sChar Like "#" Then
            bDigits = True
            If Not bDot And lExpPos = 0 Then
                lIntDigits = lIntDigits + 1
            End If
        ElseIf sChar = "." And Not bDot And lExpPos = 0 Then
            bDot = True
        ElseIf (sChar = "e" Or sChar = "E") And bDigits And lExpPos = 0 Then
            lExpPos = lPos
            bDigits = False
        ElseIf Not ((sChar = "-" Or sChar = "+") And lPos = lExpPos + 1) Then
            Exit Function
        End If
    Next
    If Not bDigits Then
        Exit Function
    End If
    '--- Val raises Overflow past the Double range
    If lExpPos > 0 Then
        If Len(sText) - lExpPos > 4 Then
            Exit Function
        End If
        lExponent = Val(Mid$(sText, lExpPos + 1))
    End If
    If lIntDigits + lExponent > 300 Or lExponent < -300 Then
        Exit Function
    End If
    ParseNumberText = Val(sText)
End Function
'--- value bound for a column of lDbType: GUID text becomes its 16-byte blob (or text), dates their DateTime Format (DBTIME
'--- dates hh:nn:ss text), text streams (byte arrays) their string, other values stay as they are
Public Function GetColumnBindValue(vValue As Variant, ByVal lDbType As Long, ByVal eFlags As UcsOsqValueFlags) As Variant
    Dim uGuid           As VBGUID
    Dim baData()        As Byte

    Select Case lDbType
    Case DBTYPE_WSTR, DBTYPE_BSTR
        If VarType(vValue) = vbByte + vbArray Then
            baData = vValue
            GetColumnBindValue = CStr(baData)
            Exit Function
        End If
    Case DBTYPE_STR
        If VarType(vValue) = vbByte + vbArray Then
            GetColumnBindValue = StrConv(vValue, vbUnicode)
            Exit Function
        End If
    Case DBTYPE_GUID
        If VarType(vValue) = vbString Then
            If TryParseGuid(CStr(vValue), uGuid) Then
                If (eFlags And ucsVflTextGuid) <> 0 Then
                    GetColumnBindValue = GuidToString(uGuid)
                Else
                    GetColumnBindValue = GuidToArray(uGuid)
                End If
                Exit Function
            End If
        End If
    Case DBTYPE_DBDATE
        If VarType(vValue) = vbDate Then
            GetColumnBindValue = GetDateStorageValue(vValue, eFlags, DateOnly:=True)
            Exit Function
        End If
    Case DBTYPE_DATE, DBTYPE_DBTIMESTAMP, DBTYPE_VARIANT
        If VarType(vValue) = vbDate Then
            GetColumnBindValue = GetDateStorageValue(vValue, eFlags)
            Exit Function
        End If
    Case DBTYPE_DBTIME
        If VarType(vValue) = vbDate Then
            GetColumnBindValue = Format$(vValue, "hh\:nn\:ss")
            Exit Function
        End If
    End Select
    GetColumnBindValue = vValue
End Function

'--- a Date as stored in the DateTime Format of eFlags (no time zone, whole seconds): ISO 8601 text, Unix seconds, Julian
'--- days, .NET ticks (integers as Decimal), invariant (mm/dd/yyyy) or current culture text, DateOnly drops the time of day
Public Function GetDateStorageValue(ByVal dValue As Date, ByVal eFlags As UcsOsqValueFlags, Optional ByVal DateOnly As Boolean) As Variant
    Dim dblDays         As Double
    Dim dblSeconds      As Double

    If DateOnly Then
        dValue = DateSerial(Year(dValue), Month(dValue), Day(dValue))
    End If
    '--- days since 1899-12-30 on a real number line, before it the time of day is a positive fraction of a negative day number
    dblDays = CDbl(dValue)
    dblSeconds = Round((Fix(dblDays) + Abs(dblDays - Fix(dblDays))) * 86400#)
    Select Case eFlags And ucsVflDateMask
    Case ucsVflDateUnixEpoch
        GetDateStorageValue = CDec(dblSeconds - DBL_UNIX_EPOCH * 86400#)
    Case ucsVflDateJulianDay
        GetDateStorageValue = dblSeconds / 86400# + DBL_JULIAN_EPOCH
    Case ucsVflDateTicks
        GetDateStorageValue = CDec(dblSeconds + DBL_TICKS_EPOCH * 86400#) * 10000000
    Case ucsVflDateInvariant
        GetDateStorageValue = Format$(dValue, IIf(DateOnly, "mm\/dd\/yyyy", "mm\/dd\/yyyy hh\:nn\:ss"))
    Case ucsVflDateCurrent
        GetDateStorageValue = CStr(dValue)
    Case Else
        GetDateStorageValue = Format$(dValue, IIf(DateOnly, "yyyy-mm-dd", "yyyy-mm-dd hh\:nn\:ss"))
    End Select
End Function

'--- Date of a stored number in the DateTime Format of eFlags (VB date serials for the text formats), Null out of range
Public Function GetDateFromNumber(ByVal dblValue As Double, ByVal eFlags As UcsOsqValueFlags) As Variant
    Select Case eFlags And ucsVflDateMask
    Case ucsVflDateUnixEpoch
        GetDateFromNumber = pvGetDate(dblValue / 86400# + DBL_UNIX_EPOCH)
    Case ucsVflDateJulianDay
        GetDateFromNumber = pvGetDate(dblValue - DBL_JULIAN_EPOCH)
    Case ucsVflDateTicks
        GetDateFromNumber = pvGetDate(dblValue / 864000000000# - DBL_TICKS_EPOCH)
    Case Else
        If dblValue > -657435 And dblValue < 2958466 Then
            GetDateFromNumber = CDate(dblValue)
        Else
            GetDateFromNumber = Null
        End If
    End Select
End Function

'--- Date of stored text: ISO 8601 in every DateTime Format, else the invariant or current culture text of eFlags, Null when none
Public Function GetDateFromText(sText As String, ByVal eFlags As UcsOsqValueFlags) As Variant
    GetDateFromText = ParseIsoDate(sText)
    If Not IsNull(GetDateFromText) Then
        Exit Function
    End If
    Select Case eFlags And ucsVflDateMask
    Case ucsVflDateInvariant
        '--- mm/dd/yyyy[ hh:nn[:ss]] rearranged as yyyy-mm-dd
        If Mid$(sText, 3, 1) = "/" And Mid$(sText, 6, 1) = "/" Then
            GetDateFromText = ParseIsoDate(Mid$(sText, 7, 4) & "-" & Left$(sText, 2) & "-" & Mid$(sText, 4, 2) & Mid$(sText, 11))
        End If
    Case ucsVflDateCurrent
        If IsDate(sText) Then
            GetDateFromText = CDate(sText)
        End If
    End Select
End Function

'--- Currency holding the raw bits of an int64 (sqlite3_column_int64 on x86) to a VT_I8 Variant
Public Function MakeI8Variant(ByVal cyRaw As Currency) As Variant
    MakeI8Variant = cyRaw
    Call CopyMemory(MakeI8Variant, VT_I8, 2)
End Function

'--- Date of days since 1899-12-30 on a real number line rounded to whole seconds, Null outside the range of Date
Private Function pvGetDate(ByVal dblDays As Double) As Variant
    Dim dblDay          As Double
    Dim lSeconds        As Long

    dblDay = Int(dblDays)
    If dblDay < -657434 Or dblDay > 2958465 Then
        pvGetDate = Null
        Exit Function
    End If
    lSeconds = Round((dblDays - dblDay) * 86400#)
    pvGetDate = DateAdd("s", lSeconds, CDate(dblDay))
End Function

'--- destination types written directly when the Variant already holds the matching VARTYPE
Private Function pvIsFastType(ByVal lType As Long, ByVal lVt As Long) As Boolean
    Select Case lType
    Case DBTYPE_I4
        pvIsFastType = (lVt = vbLong)
    Case DBTYPE_R8
        pvIsFastType = (lVt = vbDouble)
    Case DBTYPE_DATE
        pvIsFastType = (lVt = vbDate)
    Case DBTYPE_CY
        pvIsFastType = (lVt = vbCurrency)
    Case DBTYPE_BOOL
        pvIsFastType = (lVt = vbBoolean)
    Case DBTYPE_I2
        pvIsFastType = (lVt = vbInteger)
    Case DBTYPE_I8
        pvIsFastType = (lVt = VT_I8)
    Case DBTYPE_WSTR, DBTYPE_BSTR
        pvIsFastType = (lVt = vbString)
    End Select
End Function

Private Function pvSetFastValue(ByVal lType As Long, ByVal lValuePtr As LongPtr, ByVal lMaxLen As LongPtr, ByVal lVariantPtr As LongPtr, lLen As LongPtr) As Long
    Dim lStrPtr         As LongPtr
    Dim lCopy           As LongPtr

    Select Case lType
    Case DBTYPE_I4
        Call CopyMemory(ByVal lValuePtr, ByVal lVariantPtr + 8, 4)
        lLen = 4
    Case DBTYPE_BOOL, DBTYPE_I2
        Call CopyMemory(ByVal lValuePtr, ByVal lVariantPtr + 8, 2)
        lLen = 2
    Case DBTYPE_WSTR
        lStrPtr = PeekPtr(lVariantPtr + 8)
        If lStrPtr <> NULL_PTR Then
            lLen = PeekLong(lStrPtr - 4)
        End If
        lCopy = lLen
        If lCopy + 2 > lMaxLen Then
            lCopy = (lMaxLen - 2) And Not 1
            pvSetFastValue = DBSTATUS_S_TRUNCATED
        End If
        If lCopy >= 0 Then
            Call CopyMemory(ByVal lValuePtr, ByVal lStrPtr, lCopy)
            Call PokeInt(lValuePtr + lCopy, 0)
        End If
    Case DBTYPE_BSTR
        '--- the consumer frees the copy, the length part of a BSTR is the size of the pointer
        lStrPtr = PeekPtr(lVariantPtr + 8)
        If lStrPtr <> NULL_PTR Then
            lLen = PeekLong(lStrPtr - 4)
        End If
        Call PokePtr(lValuePtr, SysAllocStringLen(ByVal lStrPtr, lLen \ 2))
        lLen = PTR_SIZE
    Case Else
        Call CopyMemory(ByVal lValuePtr, ByVal lVariantPtr + 8, 8)
        lLen = 8
    End Select
End Function

'--- the bytes of an ISequentialStream storage object, False when it cannot be read
Private Function pvReadStream(ByVal lUnkPtr As LongPtr, baData() As Byte) As Boolean
    Const LNG_CHUNK     As Long = 65536
    Dim uIid            As VBGUID
    Dim pStream         As ISequentialStream
    Dim lSize           As Long
    Dim lRead           As Long

    uIid = GuidFromString(STR_IID_ISequentialStream)
    If UnkQueryInterface(lUnkPtr, VarPtr(uIid), VarPtr(pStream)) < 0 Then
        Exit Function
    End If
    Do
        ReDim Preserve baData(0 To lSize + LNG_CHUNK - 1) As Byte
        lRead = 0
        If pStream.Read(VarPtr(baData(lSize)), LNG_CHUNK, VarPtr(lRead)) < 0 Then
            Exit Function
        End If
        lSize = lSize + lRead
    Loop While lRead > 0
    If lSize > 0 Then
        ReDim Preserve baData(0 To lSize - 1) As Byte
    Else
        baData = vbNullString
    End If
    pvReadStream = True
End Function

Private Sub pvSetColumn(uCol As UcsOsqColumn, ByVal lDbType As Long, ByVal lSize As Long, ByVal lPrecision As Long, Optional ByVal DecimalScale As Long)
    With uCol
        .DbType = lDbType
        .Size = lSize
        .Precision = lPrecision
        .Scale = DecimalScale
        .Flags = DBCOLUMNFLAGS_ISNULLABLE Or DBCOLUMNFLAGS_MAYBENULL
        If lDbType <> DBTYPE_WSTR And lDbType <> DBTYPE_BYTES Then
            .Flags = .Flags Or DBCOLUMNFLAGS_ISFIXEDLENGTH
        End If
    End With
End Sub

Private Function pvHasAny(sText As String, sList As String) As Boolean
    Dim vItem           As Variant

    For Each vItem In Split(sList, "|")
        If InStr(sText, vItem) > 0 Then
            pvHasAny = True
            Exit Function
        End If
    Next
End Function

'--- first number in parentheses, e.g. 50 for VARCHAR(50) or 10 for NUMERIC(10,2)
Private Function pvGetDeclSize(sDecl As String) As Long
    Dim lPos            As Long
    Dim lEnd            As Long
    Dim sSize           As String

    lPos = InStr(sDecl, "(")
    If lPos = 0 Then
        Exit Function
    End If
    lEnd = lPos + 1
    Do While Mid$(sDecl, lEnd, 1) Like "#"
        lEnd = lEnd + 1
    Loop
    sSize = Trim$(Mid$(sDecl, lPos + 1, lEnd - lPos - 1))
    If LenB(sSize) <> 0 And Len(sSize) < 10 Then
        pvGetDeclSize = sSize
    End If
End Function

Private Function pvIsDigits(sText As String) As Boolean
    If LenB(sText) <> 0 Then
        pvIsDigits = Not (sText Like "*[!0-9]*")
    End If
End Function
