Attribute VB_Name = "mdOsqCommand"
'=========================================================================
'
' OledbSqlite
' Vtable thunks of the command object (cOsqCommand)
'
' ICommand, ICommandText, ICommandProperties, ICommandWithParameters and
' ICommandPrepare.
'
' Every thunk is ComTrace(<interface.method>, <owner>.frXxx(...)) with an
' error handler that turns a VB error into an HRESULT and IErrorInfo
' (ComThunkError), so no error reaches the consumer's C code and no dialog
' shows. The owner is found from This through the header of the object.
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "mdOsqCommand"

'=========================================================================
' Functions
'=========================================================================

Public Sub RegisterCommandVtables()
    ComRegisterInterface ucsIfcCommandText, STR_IID_ICommandText & "|" & STR_IID_ICommand, "ICommandText", _
        pvAddr(AddressOf pvCancel), _
        pvAddr(AddressOf pvExecute), _
        pvAddr(AddressOf pvGetDBSession), _
        pvAddr(AddressOf pvGetCommandText), _
        pvAddr(AddressOf pvSetCommandText)
    ComRegisterInterface ucsIfcCommandProperties, STR_IID_ICommandProperties, "ICommandProperties", _
        pvAddr(AddressOf pvGetProperties), _
        pvAddr(AddressOf pvSetProperties)
    ComRegisterInterface ucsIfcCommandWithParameters, STR_IID_ICommandWithParameters, "ICommandWithParameters", _
        pvAddr(AddressOf pvGetParameterInfo), _
        pvAddr(AddressOf pvMapParameterNames), _
        pvAddr(AddressOf pvSetParameterInfo)
    ComRegisterInterface ucsIfcCommandPrepare, STR_IID_ICommandPrepare, "ICommandPrepare", _
        pvAddr(AddressOf pvPrepare), _
        pvAddr(AddressOf pvUnprepare)
    ComRegisterInterface ucsIfcCommandAccessor, STR_IID_IAccessor, "IAccessor(cmd)", _
        pvAddr(AddressOf pvAddRefAccessor), _
        pvAddr(AddressOf pvCreateAccessor), _
        pvAddr(AddressOf pvGetBindings), _
        pvAddr(AddressOf pvReleaseAccessor)
    ComRegisterInterface ucsIfcCommandColumnsInfo, STR_IID_IColumnsInfo, "IColumnsInfo(cmd)", _
        pvAddr(AddressOf pvGetColumnInfo), _
        pvAddr(AddressOf pvMapColumnIDs)
    ComRegisterInterface ucsIfcCommandConvertType, STR_IID_IConvertType, "IConvertType(cmd)", _
        pvAddr(AddressOf pvCanConvert)
End Sub

Private Function pvAddr(ByVal lFuncPtr As LongPtr) As LongPtr
    pvAddr = lFuncPtr
End Function

Private Function pvGetOwner(ByVal This As LongPtr) As cOsqCommand
    Call ApiVbaObjSetAddref(VarPtr(pvGetOwner), ComGetOwner(This))
End Function

'=========================================================================
' Interface ICommandText
'=========================================================================

Private Function pvCancel(ByVal This As LongPtr) As Long
    On Error GoTo EH
    pvCancel = ComTrace("ICommand.Cancel", pvGetOwner(This).frCancel())
    Exit Function
EH:
    pvCancel = ComThunkError(STR_MODULE_NAME, "pvCancel")
End Function

Private Function pvExecute(ByVal This As LongPtr, ByVal pUnkOuter As LongPtr, ByVal riid As LongPtr, ByVal pParams As LongPtr, ByVal pcRowsAffected As LongPtr, ByVal ppRowset As LongPtr) As Long
    On Error GoTo EH
    pvExecute = ComTrace("ICommand.Execute(" & GetIidName(riid) & ")", pvGetOwner(This).frExecute(pUnkOuter, riid, pParams, pcRowsAffected, ppRowset))
    Exit Function
EH:
    pvExecute = ComThunkError(STR_MODULE_NAME, "pvExecute")
End Function

Private Function pvGetDBSession(ByVal This As LongPtr, ByVal riid As LongPtr, ByVal ppSession As LongPtr) As Long
    On Error GoTo EH
    pvGetDBSession = ComTrace("ICommand.GetDBSession(" & GetIidName(riid) & ")", pvGetOwner(This).frGetDBSession(riid, ppSession))
    Exit Function
EH:
    pvGetDBSession = ComThunkError(STR_MODULE_NAME, "pvGetDBSession")
End Function

Private Function pvGetCommandText(ByVal This As LongPtr, ByVal pguidDialect As LongPtr, ByVal ppwszCommand As LongPtr) As Long
    On Error GoTo EH
    pvGetCommandText = ComTrace("ICommandText.GetCommandText", pvGetOwner(This).frGetCommandText(pguidDialect, ppwszCommand))
    Exit Function
EH:
    pvGetCommandText = ComThunkError(STR_MODULE_NAME, "pvGetCommandText")
End Function

Private Function pvSetCommandText(ByVal This As LongPtr, ByVal rguidDialect As LongPtr, ByVal pwszCommand As LongPtr) As Long
    On Error GoTo EH
    pvSetCommandText = ComTrace("ICommandText.SetCommandText(" & StrFromPtrW(pwszCommand) & ")", pvGetOwner(This).frSetCommandText(rguidDialect, pwszCommand))
    Exit Function
EH:
    pvSetCommandText = ComThunkError(STR_MODULE_NAME, "pvSetCommandText")
End Function

'=========================================================================
' Interface ICommandProperties
'=========================================================================

Private Function pvGetProperties(ByVal This As LongPtr, ByVal cPropertyIDSets As Long, ByVal rgPropertyIDSets As LongPtr, ByVal pcPropertySets As LongPtr, ByVal prgPropertySets As LongPtr) As Long
    On Error GoTo EH
    pvGetProperties = ComTrace("ICommandProperties.GetProperties" & ComTraceIdSets(cPropertyIDSets, rgPropertyIDSets), _
        pvGetOwner(This).frGetProperties(cPropertyIDSets, rgPropertyIDSets, pcPropertySets, prgPropertySets))
    Exit Function
EH:
    pvGetProperties = ComThunkError(STR_MODULE_NAME, "pvGetProperties")
End Function

Private Function pvSetProperties(ByVal This As LongPtr, ByVal cPropertySets As Long, ByVal rgPropertySets As LongPtr) As Long
    On Error GoTo EH
    pvSetProperties = ComTrace("ICommandProperties.SetProperties", pvGetOwner(This).frSetProperties(cPropertySets, rgPropertySets))
    Exit Function
EH:
    pvSetProperties = ComThunkError(STR_MODULE_NAME, "pvSetProperties")
End Function

'=========================================================================
' Interface ICommandWithParameters
'=========================================================================

Private Function pvGetParameterInfo(ByVal This As LongPtr, ByVal pcParams As LongPtr, ByVal prgParamInfo As LongPtr, ByVal ppNamesBuffer As LongPtr) As Long
    On Error GoTo EH
    pvGetParameterInfo = ComTrace("ICommandWithParameters.GetParameterInfo", pvGetOwner(This).frGetParameterInfo(pcParams, prgParamInfo, ppNamesBuffer))
    Exit Function
EH:
    pvGetParameterInfo = ComThunkError(STR_MODULE_NAME, "pvGetParameterInfo")
End Function

Private Function pvMapParameterNames(ByVal This As LongPtr, ByVal cParamNames As LongPtr, ByVal rgParamNames As LongPtr, ByVal rgParamOrdinals As LongPtr) As Long
    On Error GoTo EH
    pvMapParameterNames = ComTrace("ICommandWithParameters.MapParameterNames", pvGetOwner(This).frMapParameterNames(cParamNames, rgParamNames, rgParamOrdinals))
    Exit Function
EH:
    pvMapParameterNames = ComThunkError(STR_MODULE_NAME, "pvMapParameterNames")
End Function

Private Function pvSetParameterInfo(ByVal This As LongPtr, ByVal cParams As LongPtr, ByVal rgParamOrdinals As LongPtr, ByVal rgParamBindInfo As LongPtr) As Long
    On Error GoTo EH
    pvSetParameterInfo = ComTrace("ICommandWithParameters.SetParameterInfo(" & cParams & ")", pvGetOwner(This).frSetParameterInfo(cParams, rgParamOrdinals, rgParamBindInfo))
    Exit Function
EH:
    pvSetParameterInfo = ComThunkError(STR_MODULE_NAME, "pvSetParameterInfo")
End Function

'=========================================================================
' Interface ICommandPrepare
'=========================================================================

Private Function pvPrepare(ByVal This As LongPtr, ByVal cExpectedRuns As Long) As Long
    On Error GoTo EH
    pvPrepare = ComTrace("ICommandPrepare.Prepare", pvGetOwner(This).frPrepare(cExpectedRuns))
    Exit Function
EH:
    pvPrepare = ComThunkError(STR_MODULE_NAME, "pvPrepare")
End Function

Private Function pvUnprepare(ByVal This As LongPtr) As Long
    On Error GoTo EH
    pvUnprepare = ComTrace("ICommandPrepare.Unprepare", pvGetOwner(This).frUnprepare())
    Exit Function
EH:
    pvUnprepare = ComThunkError(STR_MODULE_NAME, "pvUnprepare")
End Function

'=========================================================================
' Interface IAccessor
'=========================================================================

Private Function pvAddRefAccessor(ByVal This As LongPtr, ByVal hAccessor As LongPtr, ByVal pcRefCount As LongPtr) As Long
    On Error GoTo EH
    pvAddRefAccessor = ComTrace("IAccessor(cmd).AddRefAccessor", pvGetOwner(This).frAccessors.frAddRefAccessor(hAccessor, pcRefCount))
    Exit Function
EH:
    pvAddRefAccessor = ComThunkError(STR_MODULE_NAME, "pvAddRefAccessor")
End Function

Private Function pvCreateAccessor(ByVal This As LongPtr, ByVal dwAccessorFlags As Long, ByVal cBindings As LongPtr, ByVal rgBindings As LongPtr, ByVal cbRowSize As LongPtr, ByVal phAccessor As LongPtr, ByVal rgStatus As LongPtr) As Long
    On Error GoTo EH
    pvCreateAccessor = ComTrace("IAccessor(cmd).CreateAccessor(&H" & Hex$(dwAccessorFlags) & ", " & cBindings & ")", _
        pvGetOwner(This).frCreateAccessor(dwAccessorFlags, cBindings, rgBindings, cbRowSize, phAccessor, rgStatus))
    Exit Function
EH:
    pvCreateAccessor = ComThunkError(STR_MODULE_NAME, "pvCreateAccessor")
End Function

Private Function pvGetBindings(ByVal This As LongPtr, ByVal hAccessor As LongPtr, ByVal pdwAccessorFlags As LongPtr, ByVal pcBindings As LongPtr, ByVal prgBindings As LongPtr) As Long
    On Error GoTo EH
    pvGetBindings = ComTrace("IAccessor(cmd).GetBindings", pvGetOwner(This).frAccessors.frGetBindings(hAccessor, pdwAccessorFlags, pcBindings, prgBindings))
    Exit Function
EH:
    pvGetBindings = ComThunkError(STR_MODULE_NAME, "pvGetBindings")
End Function

Private Function pvReleaseAccessor(ByVal This As LongPtr, ByVal hAccessor As LongPtr, ByVal pcRefCount As LongPtr) As Long
    On Error GoTo EH
    pvReleaseAccessor = ComTrace("IAccessor(cmd).ReleaseAccessor", pvGetOwner(This).frAccessors.frReleaseAccessor(hAccessor, pcRefCount))
    Exit Function
EH:
    pvReleaseAccessor = ComThunkError(STR_MODULE_NAME, "pvReleaseAccessor")
End Function

'=========================================================================
' Interface IColumnsInfo
'=========================================================================

Private Function pvGetColumnInfo(ByVal This As LongPtr, ByVal pcColumns As LongPtr, ByVal prgInfo As LongPtr, ByVal ppStringsBuffer As LongPtr) As Long
    On Error GoTo EH
    pvGetColumnInfo = ComTrace("IColumnsInfo(cmd).GetColumnInfo", pvGetOwner(This).frGetColumnInfo(pcColumns, prgInfo, ppStringsBuffer))
    Exit Function
EH:
    pvGetColumnInfo = ComThunkError(STR_MODULE_NAME, "pvGetColumnInfo")
End Function

Private Function pvMapColumnIDs(ByVal This As LongPtr, ByVal cColumnIDs As LongPtr, ByVal rgColumnIDs As LongPtr, ByVal rgColumns As LongPtr) As Long
    On Error GoTo EH
    pvMapColumnIDs = ComTrace("IColumnsInfo(cmd).MapColumnIDs", pvGetOwner(This).frMapColumnIDs(cColumnIDs, rgColumnIDs, rgColumns))
    Exit Function
EH:
    pvMapColumnIDs = ComThunkError(STR_MODULE_NAME, "pvMapColumnIDs")
End Function

'=========================================================================
' Interface IConvertType
'=========================================================================

Private Function pvCanConvert(ByVal This As LongPtr, ByVal wFromType As Long, ByVal wToType As Long, ByVal dwConvertFlags As Long) As Long
    On Error GoTo EH
    pvCanConvert = ComTrace("IConvertType(cmd).CanConvert(" & wFromType & ", " & wToType & ", &H" & Hex$(dwConvertFlags) & ")", _
        CanConvertType(wFromType, wToType, dwConvertFlags))
    Exit Function
EH:
    pvCanConvert = ComThunkError(STR_MODULE_NAME, "pvCanConvert")
End Function
