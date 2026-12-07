Attribute VB_Name = "mdOsqCommand"
'=========================================================================
'
' OledbSqlite
' Vtable thunks of the command object (cOsqCommand)
'
' ICommand, ICommandText, ICommandProperties, ICommandWithParameters and
' ICommandPrepare.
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
    pvCancel = pvGetOwner(This).frCancel()
    If TraceEnabled() Then
        ComTrace "ICommand.Cancel", pvCancel
    End If
    Exit Function
EH:
    pvCancel = ComThunkError(STR_MODULE_NAME, "pvCancel")
End Function

Private Function pvExecute(ByVal This As LongPtr, ByVal pUnkOuter As LongPtr, ByVal riid As LongPtr, ByVal pParams As LongPtr, ByVal pcRowsAffected As LongPtr, ByVal ppRowset As LongPtr) As Long
    On Error GoTo EH
    pvExecute = pvGetOwner(This).frExecute(pUnkOuter, riid, pParams, pcRowsAffected, ppRowset)
    If TraceEnabled() Then
        ComTrace "ICommand.Execute(" & GetIidName(riid) & ")", pvExecute
    End If
    Exit Function
EH:
    pvExecute = ComThunkError(STR_MODULE_NAME, "pvExecute")
End Function

Private Function pvGetDBSession(ByVal This As LongPtr, ByVal riid As LongPtr, ByVal ppSession As LongPtr) As Long
    On Error GoTo EH
    pvGetDBSession = pvGetOwner(This).frGetDBSession(riid, ppSession)
    If TraceEnabled() Then
        ComTrace "ICommand.GetDBSession(" & GetIidName(riid) & ")", pvGetDBSession
    End If
    Exit Function
EH:
    pvGetDBSession = ComThunkError(STR_MODULE_NAME, "pvGetDBSession")
End Function

Private Function pvGetCommandText(ByVal This As LongPtr, ByVal pguidDialect As LongPtr, ByVal ppwszCommand As LongPtr) As Long
    On Error GoTo EH
    pvGetCommandText = pvGetOwner(This).frGetCommandText(pguidDialect, ppwszCommand)
    If TraceEnabled() Then
        ComTrace "ICommandText.GetCommandText", pvGetCommandText
    End If
    Exit Function
EH:
    pvGetCommandText = ComThunkError(STR_MODULE_NAME, "pvGetCommandText")
End Function

Private Function pvSetCommandText(ByVal This As LongPtr, ByVal rguidDialect As LongPtr, ByVal pwszCommand As LongPtr) As Long
    On Error GoTo EH
    pvSetCommandText = pvGetOwner(This).frSetCommandText(rguidDialect, pwszCommand)
    If TraceEnabled() Then
        ComTrace "ICommandText.SetCommandText(" & StrFromPtrW(pwszCommand) & ")", pvSetCommandText
    End If
    Exit Function
EH:
    pvSetCommandText = ComThunkError(STR_MODULE_NAME, "pvSetCommandText")
End Function

'=========================================================================
' Interface ICommandProperties
'=========================================================================

Private Function pvGetProperties(ByVal This As LongPtr, ByVal cPropertyIDSets As Long, ByVal rgPropertyIDSets As LongPtr, ByVal pcPropertySets As LongPtr, ByVal prgPropertySets As LongPtr) As Long
    On Error GoTo EH
    pvGetProperties = pvGetOwner(This).frGetProperties(cPropertyIDSets, rgPropertyIDSets, pcPropertySets, prgPropertySets)
    If TraceEnabled() Then
        ComTrace "ICommandProperties.GetProperties" & ComTraceIdSets(cPropertyIDSets, rgPropertyIDSets), pvGetProperties
    End If
    Exit Function
EH:
    pvGetProperties = ComThunkError(STR_MODULE_NAME, "pvGetProperties")
End Function

Private Function pvSetProperties(ByVal This As LongPtr, ByVal cPropertySets As Long, ByVal rgPropertySets As LongPtr) As Long
    On Error GoTo EH
    pvSetProperties = pvGetOwner(This).frSetProperties(cPropertySets, rgPropertySets)
    If TraceEnabled() Then
        ComTrace "ICommandProperties.SetProperties", pvSetProperties
    End If
    Exit Function
EH:
    pvSetProperties = ComThunkError(STR_MODULE_NAME, "pvSetProperties")
End Function

'=========================================================================
' Interface ICommandWithParameters
'=========================================================================

Private Function pvGetParameterInfo(ByVal This As LongPtr, ByVal pcParams As LongPtr, ByVal prgParamInfo As LongPtr, ByVal ppNamesBuffer As LongPtr) As Long
    On Error GoTo EH
    pvGetParameterInfo = pvGetOwner(This).frGetParameterInfo(pcParams, prgParamInfo, ppNamesBuffer)
    If TraceEnabled() Then
        ComTrace "ICommandWithParameters.GetParameterInfo", pvGetParameterInfo
    End If
    Exit Function
EH:
    pvGetParameterInfo = ComThunkError(STR_MODULE_NAME, "pvGetParameterInfo")
End Function

Private Function pvMapParameterNames(ByVal This As LongPtr, ByVal cParamNames As LongPtr, ByVal rgParamNames As LongPtr, ByVal rgParamOrdinals As LongPtr) As Long
    On Error GoTo EH
    pvMapParameterNames = pvGetOwner(This).frMapParameterNames(cParamNames, rgParamNames, rgParamOrdinals)
    If TraceEnabled() Then
        ComTrace "ICommandWithParameters.MapParameterNames", pvMapParameterNames
    End If
    Exit Function
EH:
    pvMapParameterNames = ComThunkError(STR_MODULE_NAME, "pvMapParameterNames")
End Function

Private Function pvSetParameterInfo(ByVal This As LongPtr, ByVal cParams As LongPtr, ByVal rgParamOrdinals As LongPtr, ByVal rgParamBindInfo As LongPtr) As Long
    On Error GoTo EH
    pvSetParameterInfo = pvGetOwner(This).frSetParameterInfo(cParams, rgParamOrdinals, rgParamBindInfo)
    If TraceEnabled() Then
        ComTrace "ICommandWithParameters.SetParameterInfo(" & cParams & ")", pvSetParameterInfo
    End If
    Exit Function
EH:
    pvSetParameterInfo = ComThunkError(STR_MODULE_NAME, "pvSetParameterInfo")
End Function

'=========================================================================
' Interface ICommandPrepare
'=========================================================================

Private Function pvPrepare(ByVal This As LongPtr, ByVal cExpectedRuns As Long) As Long
    On Error GoTo EH
    pvPrepare = pvGetOwner(This).frPrepare(cExpectedRuns)
    If TraceEnabled() Then
        ComTrace "ICommandPrepare.Prepare", pvPrepare
    End If
    Exit Function
EH:
    pvPrepare = ComThunkError(STR_MODULE_NAME, "pvPrepare")
End Function

Private Function pvUnprepare(ByVal This As LongPtr) As Long
    On Error GoTo EH
    pvUnprepare = pvGetOwner(This).frUnprepare()
    If TraceEnabled() Then
        ComTrace "ICommandPrepare.Unprepare", pvUnprepare
    End If
    Exit Function
EH:
    pvUnprepare = ComThunkError(STR_MODULE_NAME, "pvUnprepare")
End Function

'=========================================================================
' Interface IAccessor
'=========================================================================

Private Function pvAddRefAccessor(ByVal This As LongPtr, ByVal hAccessor As LongPtr, ByVal pcRefCount As LongPtr) As Long
    On Error GoTo EH
    pvAddRefAccessor = pvGetOwner(This).frAccessors.frAddRefAccessor(hAccessor, pcRefCount)
    If TraceEnabled() Then
        ComTrace "IAccessor(cmd).AddRefAccessor", pvAddRefAccessor
    End If
    Exit Function
EH:
    pvAddRefAccessor = ComThunkError(STR_MODULE_NAME, "pvAddRefAccessor")
End Function

Private Function pvCreateAccessor(ByVal This As LongPtr, ByVal dwAccessorFlags As Long, ByVal cBindings As LongPtr, ByVal rgBindings As LongPtr, ByVal cbRowSize As LongPtr, ByVal phAccessor As LongPtr, ByVal rgStatus As LongPtr) As Long
    On Error GoTo EH
    pvCreateAccessor = pvGetOwner(This).frCreateAccessor(dwAccessorFlags, cBindings, rgBindings, cbRowSize, phAccessor, rgStatus)
    If TraceEnabled() Then
        ComTrace "IAccessor(cmd).CreateAccessor(&H" & Hex$(dwAccessorFlags) & ", " & cBindings & ")", pvCreateAccessor
    End If
    Exit Function
EH:
    pvCreateAccessor = ComThunkError(STR_MODULE_NAME, "pvCreateAccessor")
End Function

Private Function pvGetBindings(ByVal This As LongPtr, ByVal hAccessor As LongPtr, ByVal pdwAccessorFlags As LongPtr, ByVal pcBindings As LongPtr, ByVal prgBindings As LongPtr) As Long
    On Error GoTo EH
    pvGetBindings = pvGetOwner(This).frAccessors.frGetBindings(hAccessor, pdwAccessorFlags, pcBindings, prgBindings)
    If TraceEnabled() Then
        ComTrace "IAccessor(cmd).GetBindings", pvGetBindings
    End If
    Exit Function
EH:
    pvGetBindings = ComThunkError(STR_MODULE_NAME, "pvGetBindings")
End Function

Private Function pvReleaseAccessor(ByVal This As LongPtr, ByVal hAccessor As LongPtr, ByVal pcRefCount As LongPtr) As Long
    On Error GoTo EH
    pvReleaseAccessor = pvGetOwner(This).frAccessors.frReleaseAccessor(hAccessor, pcRefCount)
    If TraceEnabled() Then
        ComTrace "IAccessor(cmd).ReleaseAccessor", pvReleaseAccessor
    End If
    Exit Function
EH:
    pvReleaseAccessor = ComThunkError(STR_MODULE_NAME, "pvReleaseAccessor")
End Function

'=========================================================================
' Interface IColumnsInfo
'=========================================================================

Private Function pvGetColumnInfo(ByVal This As LongPtr, ByVal pcColumns As LongPtr, ByVal prgInfo As LongPtr, ByVal ppStringsBuffer As LongPtr) As Long
    On Error GoTo EH
    pvGetColumnInfo = pvGetOwner(This).frGetColumnInfo(pcColumns, prgInfo, ppStringsBuffer)
    If TraceEnabled() Then
        ComTrace "IColumnsInfo(cmd).GetColumnInfo", pvGetColumnInfo
    End If
    Exit Function
EH:
    pvGetColumnInfo = ComThunkError(STR_MODULE_NAME, "pvGetColumnInfo")
End Function

Private Function pvMapColumnIDs(ByVal This As LongPtr, ByVal cColumnIDs As LongPtr, ByVal rgColumnIDs As LongPtr, ByVal rgColumns As LongPtr) As Long
    On Error GoTo EH
    pvMapColumnIDs = pvGetOwner(This).frMapColumnIDs(cColumnIDs, rgColumnIDs, rgColumns)
    If TraceEnabled() Then
        ComTrace "IColumnsInfo(cmd).MapColumnIDs", pvMapColumnIDs
    End If
    Exit Function
EH:
    pvMapColumnIDs = ComThunkError(STR_MODULE_NAME, "pvMapColumnIDs")
End Function

'=========================================================================
' Interface IConvertType
'=========================================================================

Private Function pvCanConvert(ByVal This As LongPtr, ByVal wFromType As Long, ByVal wToType As Long, ByVal dwConvertFlags As Long) As Long
    On Error GoTo EH
    pvCanConvert = CanConvertType(wFromType, wToType, dwConvertFlags)
    If TraceEnabled() Then
        ComTrace "IConvertType(cmd).CanConvert(" & wFromType & ", " & wToType & ", &H" & Hex$(dwConvertFlags) & ")", pvCanConvert
    End If
    Exit Function
EH:
    pvCanConvert = ComThunkError(STR_MODULE_NAME, "pvCanConvert")
End Function
