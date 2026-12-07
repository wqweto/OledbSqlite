Attribute VB_Name = "mdOsqClassFactory"
'=========================================================================
'
' OledbSqlite
' Vtable thunks of the class factory of the provider (cOsqClassFactory)
'
' IClassFactory (CreateInstance and LockServer). RegisterProviderClass
' registers it with CoRegisterClassObject under the CLSID of the ProgID
' OledbSqlite.Provider (the Provider class, so registered by regsvr32 or a
' manifest), which IPersist.GetClassID of the data source returns. ADO looks up the
' ProgID of this CLSID and creates a data source of it for cn.Provider,
' cn.ConnectionString and cn.Open with that ProgID. The registration is
' revoked with the last data source, because COM releasing it on
' CoUninitialize after the VB runtime has shut down would crash. COM
' holding the factory does not keep the VB project alive: the keep-alive
' Provider of mdOsqCom does, while any provider object lives.
'
' Every thunk calls <owner>.frXxx(...) and, only when TraceEnabled(), logs
' the result with ComTrace(<interface.method>, hResult), so no trace text is
' built otherwise. An error handler turns a VB error into an HRESULT and
' IErrorInfo (ComThunkError), so no error reaches the consumer's C code and
' no dialog shows. The owner is found from This through the object header.
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "mdOsqClassFactory"

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_PROGID_PROVIDER       As String = "OledbSqlite.Provider"

Private m_lCookie                   As Long
Private m_uClsid                    As VBGUID
Private m_lDataSources              As Long

'=========================================================================
' Functions
'=========================================================================

Public Sub RegisterClassFactoryVtables()
    ComRegisterInterface ucsIfcClassFactory, STR_IID_IClassFactory, "IClassFactory", _
        pvAddr(AddressOf pvCreateInstance), _
        pvAddr(AddressOf pvLockServer)
End Sub

'--- while data sources live, the DLL itself stays loaded through the keep-alive Provider of mdOsqCom
Public Sub RegisterProviderClass()
    Const CLSCTX_INPROC_SERVER                  As Long = 1
    Const REGCLS_MULTIPLEUSE                    As Long = 1
    Dim oFactory        As cOsqClassFactory
    Dim lUnkPtr         As LongPtr
    Dim hResult         As Long

    If m_lCookie <> 0 Then
        Exit Sub
    End If
    '--- without the Provider class (e.g. in the test EXE) GetClassID keeps failing
    If CLSIDFromProgID(StrPtr(STR_PROGID_PROVIDER), m_uClsid) < 0 Then
        Exit Sub
    End If
    Set oFactory = New cOsqClassFactory
    lUnkPtr = oFactory.frGetUnknown()
    hResult = CoRegisterClassObject(m_uClsid, lUnkPtr, CLSCTX_INPROC_SERVER, REGCLS_MULTIPLEUSE, m_lCookie)
    If TraceEnabled() Then
        TraceLog "CoRegisterClassObject -> " & GetHResultName(hResult)
    End If
    UnkRelease lUnkPtr
End Sub

'--- the CLSID of OledbSqlite.Provider while the class factory is registered under it
Public Function GetProviderClsid(uClsid As VBGUID) As Boolean
    If m_lCookie = 0 Then
        Exit Function
    End If
    uClsid = m_uClsid
    GetProviderClsid = True
End Function

Public Sub AddDataSourceRef()
    m_lDataSources = m_lDataSources + 1
End Sub

'--- called from Class_Terminate of a data source so no error handler
Public Sub ReleaseDataSourceRef()
    m_lDataSources = m_lDataSources - 1
    If m_lDataSources = 0 And m_lCookie <> 0 Then
        Call CoRevokeClassObject(m_lCookie)
        m_lCookie = 0
        If TraceEnabled() Then
            TraceLog "CoRevokeClassObject"
        End If
    End If
End Sub

Private Function pvAddr(ByVal lFuncPtr As LongPtr) As LongPtr
    pvAddr = lFuncPtr
End Function

Private Function pvGetOwner(ByVal This As LongPtr) As cOsqClassFactory
    Call VbaObjSetAddref(pvGetOwner, ComGetOwner(This))
End Function

'=========================================================================
' Interface IClassFactory
'=========================================================================

Private Function pvCreateInstance(ByVal This As LongPtr, ByVal pUnkOuter As LongPtr, ByVal riid As LongPtr, ByVal ppvObject As LongPtr) As Long
    On Error GoTo EH
    pvCreateInstance = pvGetOwner(This).frCreateInstance(pUnkOuter, riid, ppvObject)
    If TraceEnabled() Then
        ComTrace "IClassFactory.CreateInstance(" & GetIidName(riid) & ")", pvCreateInstance
    End If
    Exit Function
EH:
    pvCreateInstance = ComThunkError(STR_MODULE_NAME, "pvCreateInstance")
End Function

Private Function pvLockServer(ByVal This As LongPtr, ByVal fLock As Long) As Long
    On Error GoTo EH
    pvLockServer = pvGetOwner(This).frLockServer(fLock)
    If TraceEnabled() Then
        ComTrace "IClassFactory.LockServer(" & fLock & ")", pvLockServer
    End If
    Exit Function
EH:
    pvLockServer = ComThunkError(STR_MODULE_NAME, "pvLockServer")
End Function
