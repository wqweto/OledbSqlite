VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cOsqClassFactory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=========================================================================
'
' OledbSqlite
' Class factory of OledbSqlite.Provider, creates uninitialized data sources
' for OLE DB interfaces and Provider objects for any other
'
' ADO creates one from the CLSID of IPersist.GetClassID when it builds
' cn.Provider and cn.ConnectionString. See RegisterProviderClass.
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "cOsqClassFactory"

'=========================================================================
' Constants and member variables
'=========================================================================

Private m_lHeaderPtr                As LongPtr

'=========================================================================
' Error management
'=========================================================================

Private Function ComError(sFunction As String) As Long
    ComError = PopComError(PushError, STR_MODULE_NAME, sFunction)
End Function

'=========================================================================
' Methods
'=========================================================================

'--- returns the factory with one reference
Friend Function frGetUnknown() As LongPtr
    frGetUnknown = ComGetInterface(m_lHeaderPtr, ucsIfcClassFactory)
End Function

'--- IClassFactory

Friend Function frCreateInstance(ByVal lUnkOuterPtr As LongPtr, ByVal lIidPtr As LongPtr, ByVal lObjectPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frCreateInstance"
    Dim uIid            As VBGUID
    Dim oDataSource     As cOsqDataSource
#If OSQ_DLL Then
    Dim oProvider       As Provider
#End If

    On Error GoTo EH
    If lObjectPtr = NULL_PTR Or lIidPtr = NULL_PTR Then
        frCreateInstance = E_POINTER
        Exit Function
    End If
    Call PokePtr(lObjectPtr, NULL_PTR)
    If lUnkOuterPtr <> NULL_PTR Then
        frCreateInstance = CLASS_E_NOAGGREGATION
        Exit Function
    End If
    Call CopyMemory(uIid, ByVal lIidPtr, 16)
    '--- OLE DB consumers ask for a data source interface, New Provider and CreateObject for IUnknown or IDispatch
    If Not IsEqualGuid(uIid, GuidFromString(STR_IID_IUnknown)) Then
        Set oDataSource = New cOsqDataSource
        frCreateInstance = oDataSource.frQueryInterface(lIidPtr, lObjectPtr)
        If frCreateInstance <> E_NOINTERFACE Then
            Exit Function
        End If
    End If
#If OSQ_DLL Then
    Set oProvider = New Provider
    frCreateInstance = UnkQueryInterface(ObjPtr(oProvider), lIidPtr, lObjectPtr)
#Else
    frCreateInstance = E_NOINTERFACE
#End If
    Exit Function
EH:
    frCreateInstance = ComError(FUNC_NAME)
End Function

Friend Function frLockServer(ByVal lLock As Long) As Long
    frLockServer = S_OK
End Function

'=========================================================================
' Base class events
'=========================================================================

Private Sub Class_Initialize()
    m_lHeaderPtr = ComCreateObject(ObjPtr(Me), Array(ucsIfcClassFactory))
End Sub

Private Sub Class_Terminate()
    ComDestroyObject m_lHeaderPtr
End Sub
