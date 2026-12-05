Attribute VB_Name = "mdOsqDataSource"
'=========================================================================
'
' OledbSqlite
' Vtable thunks of the data source object (cOsqDataSource)
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "mdOsqDataSource"

'=========================================================================
' API
'=========================================================================

Private Declare Function vbaObjSetAddref Lib "msvbvm60" Alias "__vbaObjSetAddref" (oDest As Any, ByVal lSrc As LongPtr) As Long

'=========================================================================
' Functions
'=========================================================================

Public Sub RegisterDataSourceVtables()
    ComRegisterInterface ucsIfcDBInitialize, STR_IID_IDBInitialize, "IDBInitialize", _
        pvAddr(AddressOf pvInitialize), _
        pvAddr(AddressOf pvUninitialize)
    ComRegisterInterface ucsIfcDBProperties, STR_IID_IDBProperties, "IDBProperties", _
        pvAddr(AddressOf pvGetProperties), _
        pvAddr(AddressOf pvGetPropertyInfo), _
        pvAddr(AddressOf pvSetProperties)
    ComRegisterInterface ucsIfcDBInfo, STR_IID_IDBInfo, "IDBInfo", _
        pvAddr(AddressOf pvGetKeywords), _
        pvAddr(AddressOf pvGetLiteralInfo)
    ComRegisterInterface ucsIfcDBCreateSession, STR_IID_IDBCreateSession, "IDBCreateSession", _
        pvAddr(AddressOf pvCreateSession)
    ComRegisterInterface ucsIfcPersist, STR_IID_IPersist, "IPersist", _
        pvAddr(AddressOf pvGetClassID)
End Sub

Private Function pvAddr(ByVal lPfn As LongPtr) As LongPtr
    pvAddr = lPfn
End Function

Private Function pvGetOwner(ByVal This As LongPtr) As cOsqDataSource
    Call vbaObjSetAddref(pvGetOwner, ComGetOwner(This))
End Function

'=========================================================================
' Interface IDBInitialize
'=========================================================================

Private Function pvInitialize(ByVal This As LongPtr) As Long
    pvInitialize = ComTrace("IDBInitialize.Initialize", pvGetOwner(This).frInitialize())
End Function

Private Function pvUninitialize(ByVal This As LongPtr) As Long
    pvUninitialize = ComTrace("IDBInitialize.Uninitialize", pvGetOwner(This).frUninitialize())
End Function

'=========================================================================
' Interface IDBProperties
'=========================================================================

Private Function pvGetProperties(ByVal This As LongPtr, ByVal cPropertyIDSets As Long, ByVal rgPropertyIDSets As LongPtr, ByVal pcPropertySets As LongPtr, ByVal prgPropertySets As LongPtr) As Long
    pvGetProperties = ComTrace("IDBProperties.GetProperties" & ComTraceIdSets(cPropertyIDSets, rgPropertyIDSets), _
        pvGetOwner(This).frGetProperties(cPropertyIDSets, rgPropertyIDSets, pcPropertySets, prgPropertySets))
End Function

Private Function pvGetPropertyInfo(ByVal This As LongPtr, ByVal cPropertyIDSets As Long, ByVal rgPropertyIDSets As LongPtr, ByVal pcPropertyInfoSets As LongPtr, ByVal prgPropertyInfoSets As LongPtr, ByVal ppDescBuffer As LongPtr) As Long
    pvGetPropertyInfo = ComTrace("IDBProperties.GetPropertyInfo" & ComTraceIdSets(cPropertyIDSets, rgPropertyIDSets), _
        pvGetOwner(This).frGetPropertyInfo(cPropertyIDSets, rgPropertyIDSets, pcPropertyInfoSets, prgPropertyInfoSets, ppDescBuffer))
End Function

Private Function pvSetProperties(ByVal This As LongPtr, ByVal cPropertySets As Long, ByVal rgPropertySets As LongPtr) As Long
    pvSetProperties = ComTrace("IDBProperties.SetProperties", pvGetOwner(This).frSetProperties(cPropertySets, rgPropertySets))
End Function

'=========================================================================
' Interface IDBInfo
'=========================================================================

Private Function pvGetKeywords(ByVal This As LongPtr, ByVal ppwszKeywords As LongPtr) As Long
    pvGetKeywords = ComTrace("IDBInfo.GetKeywords", pvGetOwner(This).frGetKeywords(ppwszKeywords))
End Function

Private Function pvGetLiteralInfo(ByVal This As LongPtr, ByVal cLiterals As Long, ByVal rgLiterals As LongPtr, ByVal pcLiteralInfo As LongPtr, ByVal prgLiteralInfo As LongPtr, ByVal ppCharBuffer As LongPtr) As Long
    pvGetLiteralInfo = ComTrace("IDBInfo.GetLiteralInfo(" & cLiterals & ")", _
        pvGetOwner(This).frGetLiteralInfo(cLiterals, rgLiterals, pcLiteralInfo, prgLiteralInfo, ppCharBuffer))
End Function

'=========================================================================
' Interface IDBCreateSession
'=========================================================================

Private Function pvCreateSession(ByVal This As LongPtr, ByVal pUnkOuter As LongPtr, ByVal riid As LongPtr, ByVal ppDBSession As LongPtr) As Long
    pvCreateSession = ComTrace("IDBCreateSession.CreateSession(" & GetIidName(riid) & ")", _
        pvGetOwner(This).frCreateSession(pUnkOuter, riid, ppDBSession))
End Function

'=========================================================================
' Interface IPersist
'=========================================================================

Private Function pvGetClassID(ByVal This As LongPtr, ByVal pClassID As LongPtr) As Long
    pvGetClassID = ComTrace("IPersist.GetClassID", pvGetOwner(This).frGetClassID(pClassID))
End Function
