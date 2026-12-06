Attribute VB_Name = "mdOsqSession"
'=========================================================================
'
' OledbSqlite
' Vtable thunks of the session object (cOsqSession)
'
' IOpenRowset, IGetDataSource, ISessionProperties, IDBCreateCommand,
' ITransactionLocal (with ITransaction) and IDBSchemaRowset.
'
' Every thunk is ComTrace(<interface.method>, <owner>.frXxx(...)) with an
' error handler that turns a VB error into an HRESULT and IErrorInfo
' (ComThunkError), so no error reaches the consumer's C code and no dialog
' shows. The owner is found from This through the header of the object.
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "mdOsqSession"

'=========================================================================
' Functions
'=========================================================================

Public Sub RegisterSessionVtables()
    ComRegisterInterface ucsIfcOpenRowset, STR_IID_IOpenRowset, "IOpenRowset", _
        pvAddr(AddressOf pvOpenRowset)
    ComRegisterInterface ucsIfcGetDataSource, STR_IID_IGetDataSource, "IGetDataSource", _
        pvAddr(AddressOf pvGetDataSource)
    ComRegisterInterface ucsIfcSessionProperties, STR_IID_ISessionProperties, "ISessionProperties", _
        pvAddr(AddressOf pvGetProperties), _
        pvAddr(AddressOf pvSetProperties)
    ComRegisterInterface ucsIfcDBCreateCommand, STR_IID_IDBCreateCommand, "IDBCreateCommand", _
        pvAddr(AddressOf pvCreateCommand)
    ComRegisterInterface ucsIfcTransactionLocal, STR_IID_ITransactionLocal & "|" & STR_IID_ITransaction, "ITransactionLocal", _
        pvAddr(AddressOf pvCommit), _
        pvAddr(AddressOf pvAbort), _
        pvAddr(AddressOf pvGetTransactionInfo), _
        pvAddr(AddressOf pvGetOptionsObject), _
        pvAddr(AddressOf pvStartTransaction)
    ComRegisterInterface ucsIfcDBSchemaRowset, STR_IID_IDBSchemaRowset, "IDBSchemaRowset", _
        pvAddr(AddressOf pvGetRowset), _
        pvAddr(AddressOf pvGetSchemas)
End Sub

Private Function pvAddr(ByVal lFuncPtr As LongPtr) As LongPtr
    pvAddr = lFuncPtr
End Function

Private Function pvGetOwner(ByVal This As LongPtr) As cOsqSession
    Call ApiVbaObjSetAddref(VarPtr(pvGetOwner), ComGetOwner(This))
End Function

'=========================================================================
' Interface IOpenRowset
'=========================================================================

Private Function pvOpenRowset(ByVal This As LongPtr, ByVal pUnkOuter As LongPtr, ByVal pTableID As LongPtr, ByVal pIndexID As LongPtr, ByVal riid As LongPtr, ByVal cPropertySets As Long, ByVal rgPropertySets As LongPtr, ByVal ppRowset As LongPtr) As Long
    On Error GoTo EH
    pvOpenRowset = ComTrace("IOpenRowset.OpenRowset(" & GetIidName(riid) & ")", _
        pvGetOwner(This).frOpenRowset(pUnkOuter, pTableID, pIndexID, riid, cPropertySets, rgPropertySets, ppRowset))
    Exit Function
EH:
    pvOpenRowset = ComThunkError(STR_MODULE_NAME, "pvOpenRowset")
End Function

'=========================================================================
' Interface IGetDataSource
'=========================================================================

Private Function pvGetDataSource(ByVal This As LongPtr, ByVal riid As LongPtr, ByVal ppDataSource As LongPtr) As Long
    On Error GoTo EH
    pvGetDataSource = ComTrace("IGetDataSource.GetDataSource(" & GetIidName(riid) & ")", pvGetOwner(This).frGetDataSource(riid, ppDataSource))
    Exit Function
EH:
    pvGetDataSource = ComThunkError(STR_MODULE_NAME, "pvGetDataSource")
End Function

'=========================================================================
' Interface ISessionProperties
'=========================================================================

Private Function pvGetProperties(ByVal This As LongPtr, ByVal cPropertyIDSets As Long, ByVal rgPropertyIDSets As LongPtr, ByVal pcPropertySets As LongPtr, ByVal prgPropertySets As LongPtr) As Long
    On Error GoTo EH
    pvGetProperties = ComTrace("ISessionProperties.GetProperties" & ComTraceIdSets(cPropertyIDSets, rgPropertyIDSets), _
        pvGetOwner(This).frGetProperties(cPropertyIDSets, rgPropertyIDSets, pcPropertySets, prgPropertySets))
    Exit Function
EH:
    pvGetProperties = ComThunkError(STR_MODULE_NAME, "pvGetProperties")
End Function

Private Function pvSetProperties(ByVal This As LongPtr, ByVal cPropertySets As Long, ByVal rgPropertySets As LongPtr) As Long
    On Error GoTo EH
    pvSetProperties = ComTrace("ISessionProperties.SetProperties", pvGetOwner(This).frSetProperties(cPropertySets, rgPropertySets))
    Exit Function
EH:
    pvSetProperties = ComThunkError(STR_MODULE_NAME, "pvSetProperties")
End Function

'=========================================================================
' Interface IDBCreateCommand
'=========================================================================

Private Function pvCreateCommand(ByVal This As LongPtr, ByVal pUnkOuter As LongPtr, ByVal riid As LongPtr, ByVal ppCommand As LongPtr) As Long
    On Error GoTo EH
    pvCreateCommand = ComTrace("IDBCreateCommand.CreateCommand(" & GetIidName(riid) & ")", pvGetOwner(This).frCreateCommand(pUnkOuter, riid, ppCommand))
    Exit Function
EH:
    pvCreateCommand = ComThunkError(STR_MODULE_NAME, "pvCreateCommand")
End Function

'=========================================================================
' Interface ITransactionLocal
'=========================================================================

Private Function pvCommit(ByVal This As LongPtr, ByVal fRetaining As Long, ByVal grfTC As Long, ByVal grfRM As Long) As Long
    On Error GoTo EH
    pvCommit = ComTrace("ITransaction.Commit", pvGetOwner(This).frCommit(fRetaining, grfTC, grfRM))
    Exit Function
EH:
    pvCommit = ComThunkError(STR_MODULE_NAME, "pvCommit")
End Function

Private Function pvAbort(ByVal This As LongPtr, ByVal pboidReason As LongPtr, ByVal fRetaining As Long, ByVal fAsync As Long) As Long
    On Error GoTo EH
    pvAbort = ComTrace("ITransaction.Abort", pvGetOwner(This).frAbort(pboidReason, fRetaining, fAsync))
    Exit Function
EH:
    pvAbort = ComThunkError(STR_MODULE_NAME, "pvAbort")
End Function

Private Function pvGetTransactionInfo(ByVal This As LongPtr, ByVal pInfo As LongPtr) As Long
    On Error GoTo EH
    pvGetTransactionInfo = ComTrace("ITransaction.GetTransactionInfo", pvGetOwner(This).frGetTransactionInfo(pInfo))
    Exit Function
EH:
    pvGetTransactionInfo = ComThunkError(STR_MODULE_NAME, "pvGetTransactionInfo")
End Function

Private Function pvGetOptionsObject(ByVal This As LongPtr, ByVal ppOptions As LongPtr) As Long
    On Error GoTo EH
    pvGetOptionsObject = ComTrace("ITransactionLocal.GetOptionsObject", pvGetOwner(This).frGetOptionsObject(ppOptions))
    Exit Function
EH:
    pvGetOptionsObject = ComThunkError(STR_MODULE_NAME, "pvGetOptionsObject")
End Function

Private Function pvStartTransaction(ByVal This As LongPtr, ByVal isoLevel As Long, ByVal isoFlags As Long, ByVal pOtherOptions As LongPtr, ByVal pulTransactionLevel As LongPtr) As Long
    On Error GoTo EH
    pvStartTransaction = ComTrace("ITransactionLocal.StartTransaction(&H" & Hex$(isoLevel) & ")", _
        pvGetOwner(This).frStartTransaction(isoLevel, isoFlags, pOtherOptions, pulTransactionLevel))
    Exit Function
EH:
    pvStartTransaction = ComThunkError(STR_MODULE_NAME, "pvStartTransaction")
End Function

'=========================================================================
' Interface IDBSchemaRowset
'=========================================================================

Private Function pvGetRowset(ByVal This As LongPtr, ByVal pUnkOuter As LongPtr, ByVal rguidSchema As LongPtr, ByVal cRestrictions As Long, ByVal rgRestrictions As LongPtr, ByVal riid As LongPtr, ByVal cPropertySets As Long, ByVal rgPropertySets As LongPtr, ByVal ppRowset As LongPtr) As Long
    On Error GoTo EH
    pvGetRowset = ComTrace("IDBSchemaRowset.GetRowset(" & IIf(rguidSchema <> 0, GuidToString(GuidFromPtr(rguidSchema)), "NULL") & ", " & cRestrictions & ")", _
        pvGetOwner(This).frGetRowset(pUnkOuter, rguidSchema, cRestrictions, rgRestrictions, riid, cPropertySets, rgPropertySets, ppRowset))
    Exit Function
EH:
    pvGetRowset = ComThunkError(STR_MODULE_NAME, "pvGetRowset")
End Function

Private Function pvGetSchemas(ByVal This As LongPtr, ByVal pcSchemas As LongPtr, ByVal prgSchemas As LongPtr, ByVal prgRestrictionSupport As LongPtr) As Long
    On Error GoTo EH
    pvGetSchemas = ComTrace("IDBSchemaRowset.GetSchemas", pvGetOwner(This).frGetSchemas(pcSchemas, prgSchemas, prgRestrictionSupport))
    Exit Function
EH:
    pvGetSchemas = ComThunkError(STR_MODULE_NAME, "pvGetSchemas")
End Function
