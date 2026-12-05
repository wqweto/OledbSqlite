Attribute VB_Name = "mdOsqTypes"
'=========================================================================
'
' OledbSqlite
' OLE DB data types: SQLite declared types mapping and conversions through
' the system data conversion library (msdadc.dll)
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "mdOsqTypes"

'=========================================================================
' API
'=========================================================================

Private Declare Function CoCreateInstance Lib "ole32" (rclsid As Any, ByVal pUnkOuter As LongPtr, ByVal dwClsContext As Long, riid As Any, ppv As Any) As Long
Private Declare Function VariantCopyFromPtr Lib "oleaut32" Alias "VariantCopy" (pvargDest As Variant, ByVal pvargSrc As LongPtr) As Long
Private Declare Function lstrlenW Lib "kernel32" (ByVal lpString As LongPtr) As Long
Private Declare Function lstrlenA Lib "kernel32" (ByVal lpString As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const DBCONVERTFLAGS_ALL        As Long = DBCONVERTFLAGS_PARAMETER Or DBCONVERTFLAGS_ISLONG Or DBCONVERTFLAGS_ISFIXEDLENGTH Or DBCONVERTFLAGS_FROMVARIANT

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
    Dim lLen            As LongPtr
    Dim lDstLen         As LongPtr
    Dim lCvtStatus      As Long

    vValue = Empty
    If (uBinding.dwPart And DBPART_STATUS) <> 0 Then
        lStatus = DerefLong(lDataPtr + uBinding.obStatus)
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
    If (lType And DBTYPE_BYREF) <> 0 Then
        lSrcPtr = DerefPtr(lSrcPtr)
        lType = lType And Not DBTYPE_BYREF
        If lSrcPtr = 0 Then
            vValue = Null
            Exit Function
        End If
    End If
    If (uBinding.dwPart And DBPART_LENGTH) <> 0 Then
        lLen = DerefPtr(lDataPtr + uBinding.obLength)
    ElseIf lType = DBTYPE_WSTR Then
        lLen = lstrlenW(lSrcPtr) * 2
    ElseIf lType = DBTYPE_STR Then
        lLen = lstrlenA(lSrcPtr)
    ElseIf lType = DBTYPE_BYTES Then
        lLen = uBinding.cbMaxLen
    End If
    Select Case lType
    Case DBTYPE_WSTR
        vValue = StrFromPtrWLen(lSrcPtr, lLen)
    Case DBTYPE_VARIANT
        Call VariantCopyFromPtr(vValue, lSrcPtr)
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