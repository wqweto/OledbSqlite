Attribute VB_Name = "mdOsqView"
'=========================================================================
'
' OledbSqlite
' Vtable thunks of the view object (cOsqView)
'
' IViewChapter, IViewFilter and IViewSort.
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
Private Const STR_MODULE_NAME As String = "mdOsqView"

'=========================================================================
' Functions
'=========================================================================

Public Sub RegisterViewVtables()
    ComRegisterInterface ucsIfcViewChapter, STR_IID_IViewChapter, "IViewChapter", _
        pvAddr(AddressOf pvGetSpecification), _
        pvAddr(AddressOf pvOpenViewChapter)
    ComRegisterInterface ucsIfcViewFilter, STR_IID_IViewFilter, "IViewFilter", _
        pvAddr(AddressOf pvGetFilter), _
        pvAddr(AddressOf pvGetFilterBindings), _
        pvAddr(AddressOf pvSetFilter)
    ComRegisterInterface ucsIfcViewSort, STR_IID_IViewSort, "IViewSort", _
        pvAddr(AddressOf pvGetSortOrder), _
        pvAddr(AddressOf pvSetSortOrder)
    ComRegisterInterface ucsIfcViewAccessor, STR_IID_IAccessor, "IAccessor(view)", _
        pvAddr(AddressOf pvAddRefAccessor), _
        pvAddr(AddressOf pvCreateAccessor), _
        pvAddr(AddressOf pvGetBindings), _
        pvAddr(AddressOf pvReleaseAccessor)
    ComRegisterInterface ucsIfcViewColumnsInfo, STR_IID_IColumnsInfo, "IColumnsInfo(view)", _
        pvAddr(AddressOf pvGetColumnInfo), _
        pvAddr(AddressOf pvMapColumnIDs)
End Sub

Private Function pvAddr(ByVal lFuncPtr As LongPtr) As LongPtr
    pvAddr = lFuncPtr
End Function

Private Function pvGetOwner(ByVal This As LongPtr) As cOsqView
    Call ApiVbaObjSetAddref(VarPtr(pvGetOwner), ComGetOwner(This))
End Function

'=========================================================================
' Interface IViewChapter
'=========================================================================

Private Function pvGetSpecification(ByVal This As LongPtr, ByVal riid As LongPtr, ByVal ppRowset As LongPtr) As Long
    On Error GoTo EH
    pvGetSpecification = pvGetOwner(This).frGetSpecification(riid, ppRowset)
    If TraceEnabled() Then
        ComTrace "IViewChapter.GetSpecification(" & GetIidName(riid) & ")", pvGetSpecification
    End If
    Exit Function
EH:
    pvGetSpecification = ComThunkError(STR_MODULE_NAME, "pvGetSpecification")
End Function

Private Function pvOpenViewChapter(ByVal This As LongPtr, ByVal hSource As LongPtr, ByVal phViewChapter As LongPtr) As Long
    On Error GoTo EH
    pvOpenViewChapter = pvGetOwner(This).frOpenViewChapter(hSource, phViewChapter)
    If TraceEnabled() Then
        ComTrace "IViewChapter.OpenViewChapter(ch " & hSource & ")" & IIf(phViewChapter <> 0, " = " & PeekPtr(phViewChapter), vbNullString), pvOpenViewChapter
    End If
    Exit Function
EH:
    pvOpenViewChapter = ComThunkError(STR_MODULE_NAME, "pvOpenViewChapter")
End Function

'=========================================================================
' Interface IViewFilter
'=========================================================================

Private Function pvGetFilter(ByVal This As LongPtr, ByVal hAccessor As LongPtr, ByVal pcRows As LongPtr, ByVal pCompareOps As LongPtr, ByVal pCriteriaData As LongPtr) As Long
    On Error GoTo EH
    pvGetFilter = pvGetOwner(This).frGetFilter(hAccessor, pcRows, pCompareOps, pCriteriaData)
    If TraceEnabled() Then
        ComTrace "IViewFilter.GetFilter(acc " & hAccessor & ")", pvGetFilter
    End If
    Exit Function
EH:
    pvGetFilter = ComThunkError(STR_MODULE_NAME, "pvGetFilter")
End Function

Private Function pvGetFilterBindings(ByVal This As LongPtr, ByVal pcBindings As LongPtr, ByVal prgBindings As LongPtr) As Long
    On Error GoTo EH
    pvGetFilterBindings = pvGetOwner(This).frGetFilterBindings(pcBindings, prgBindings)
    If TraceEnabled() Then
        ComTrace "IViewFilter.GetFilterBindings", pvGetFilterBindings
    End If
    Exit Function
EH:
    pvGetFilterBindings = ComThunkError(STR_MODULE_NAME, "pvGetFilterBindings")
End Function

Private Function pvSetFilter(ByVal This As LongPtr, ByVal hAccessor As LongPtr, ByVal cRows As LongPtr, ByVal CompareOps As LongPtr, ByVal pCriteriaData As LongPtr) As Long
    On Error GoTo EH
    pvSetFilter = pvGetOwner(This).frSetFilter(hAccessor, cRows, CompareOps, pCriteriaData)
    If TraceEnabled() Then
        ComTrace "IViewFilter.SetFilter(acc " & hAccessor & ", " & cRows & ")", pvSetFilter
    End If
    Exit Function
EH:
    pvSetFilter = ComThunkError(STR_MODULE_NAME, "pvSetFilter")
End Function

'=========================================================================
' Interface IViewSort
'=========================================================================

Private Function pvGetSortOrder(ByVal This As LongPtr, ByVal pcValues As LongPtr, ByVal prgColumns As LongPtr, ByVal prgOrders As LongPtr) As Long
    On Error GoTo EH
    pvGetSortOrder = pvGetOwner(This).frGetSortOrder(pcValues, prgColumns, prgOrders)
    If TraceEnabled() Then
        ComTrace "IViewSort.GetSortOrder", pvGetSortOrder
    End If
    Exit Function
EH:
    pvGetSortOrder = ComThunkError(STR_MODULE_NAME, "pvGetSortOrder")
End Function

Private Function pvSetSortOrder(ByVal This As LongPtr, ByVal cValues As LongPtr, ByVal rgColumns As LongPtr, ByVal rgOrders As LongPtr) As Long
    On Error GoTo EH
    pvSetSortOrder = pvGetOwner(This).frSetSortOrder(cValues, rgColumns, rgOrders)
    If TraceEnabled() Then
        ComTrace "IViewSort.SetSortOrder(" & cValues & ")", pvSetSortOrder
    End If
    Exit Function
EH:
    pvSetSortOrder = ComThunkError(STR_MODULE_NAME, "pvSetSortOrder")
End Function

'=========================================================================
' Interface IAccessor
'=========================================================================

Private Function pvAddRefAccessor(ByVal This As LongPtr, ByVal hAccessor As LongPtr, ByVal pcRefCount As LongPtr) As Long
    On Error GoTo EH
    pvAddRefAccessor = pvGetOwner(This).frAccessors.frAddRefAccessor(hAccessor, pcRefCount)
    If TraceEnabled() Then
        ComTrace "IAccessor(view).AddRefAccessor", pvAddRefAccessor
    End If
    Exit Function
EH:
    pvAddRefAccessor = ComThunkError(STR_MODULE_NAME, "pvAddRefAccessor")
End Function

Private Function pvCreateAccessor(ByVal This As LongPtr, ByVal dwAccessorFlags As Long, ByVal cBindings As LongPtr, ByVal rgBindings As LongPtr, ByVal cbRowSize As LongPtr, ByVal phAccessor As LongPtr, ByVal rgStatus As LongPtr) As Long
    On Error GoTo EH
    pvCreateAccessor = pvGetOwner(This).frCreateAccessor(dwAccessorFlags, cBindings, rgBindings, cbRowSize, phAccessor, rgStatus)
    If TraceEnabled() Then
        ComTrace "IAccessor(view).CreateAccessor(&H" & Hex$(dwAccessorFlags) & ComTraceBindings(cBindings, rgBindings) & ", cb " & cbRowSize & ")" & IIf(phAccessor <> 0, " = " & PeekPtr(phAccessor), vbNullString), pvCreateAccessor
    End If
    Exit Function
EH:
    pvCreateAccessor = ComThunkError(STR_MODULE_NAME, "pvCreateAccessor")
End Function

Private Function pvGetBindings(ByVal This As LongPtr, ByVal hAccessor As LongPtr, ByVal pdwAccessorFlags As LongPtr, ByVal pcBindings As LongPtr, ByVal prgBindings As LongPtr) As Long
    On Error GoTo EH
    pvGetBindings = pvGetOwner(This).frAccessors.frGetBindings(hAccessor, pdwAccessorFlags, pcBindings, prgBindings)
    If TraceEnabled() Then
        ComTrace "IAccessor(view).GetBindings", pvGetBindings
    End If
    Exit Function
EH:
    pvGetBindings = ComThunkError(STR_MODULE_NAME, "pvGetBindings")
End Function

Private Function pvReleaseAccessor(ByVal This As LongPtr, ByVal hAccessor As LongPtr, ByVal pcRefCount As LongPtr) As Long
    On Error GoTo EH
    pvReleaseAccessor = pvGetOwner(This).frAccessors.frReleaseAccessor(hAccessor, pcRefCount)
    If TraceEnabled() Then
        ComTrace "IAccessor(view).ReleaseAccessor(" & hAccessor & ")", pvReleaseAccessor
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
        ComTrace "IColumnsInfo(view).GetColumnInfo", pvGetColumnInfo
    End If
    Exit Function
EH:
    pvGetColumnInfo = ComThunkError(STR_MODULE_NAME, "pvGetColumnInfo")
End Function

Private Function pvMapColumnIDs(ByVal This As LongPtr, ByVal cColumnIDs As LongPtr, ByVal rgColumnIDs As LongPtr, ByVal rgColumns As LongPtr) As Long
    On Error GoTo EH
    pvMapColumnIDs = pvGetOwner(This).frMapColumnIDs(cColumnIDs, rgColumnIDs, rgColumns)
    If TraceEnabled() Then
        ComTrace "IColumnsInfo(view).MapColumnIDs(" & cColumnIDs & ")", pvMapColumnIDs
    End If
    Exit Function
EH:
    pvMapColumnIDs = ComThunkError(STR_MODULE_NAME, "pvMapColumnIDs")
End Function
