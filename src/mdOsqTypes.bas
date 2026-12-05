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
