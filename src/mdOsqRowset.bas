Attribute VB_Name = "mdOsqRowset"
'=========================================================================
'
' OledbSqlite
' Vtable thunks of the rowset object (cOsqRowset)
'
' IRowset, IRowsetLocate and IRowsetScroll share one vtable: a forward-only
' rowset exposes it under IRowset only (ucsIfcRowset alias). IRowsetChange
' and IRowsetUpdate share one too, immediate mode exposes IRowsetChange only.
' IRowsetIndex and IRowsetCurrentIndex share one for the integrated index.
' IRowsetFind is exposed by keyset rowsets.
'
' Every thunk is ComTrace(<interface.method>, <owner>.frXxx(...)) with an
' error handler that turns a VB error into an HRESULT and IErrorInfo
' (ComThunkError), so no error reaches the consumer's C code and no dialog
' shows. The owner is found from This through the header of the object.
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "mdOsqRowset"

'=========================================================================
' Functions
'=========================================================================

Public Sub RegisterRowsetVtables()
    '--- ADO computes RecordCount through IRowsetExactScroll, else it walks all bookmarks
    ComRegisterInterface ucsIfcRowsetScroll, STR_IID_IRowsetExactScroll & "|" & STR_IID_IRowsetScroll & "|" & STR_IID_IRowsetLocate & "|" & STR_IID_IRowset, "IRowsetScroll", _
        pvAddr(AddressOf pvAddRefRows), _
        pvAddr(AddressOf pvGetData), _
        pvAddr(AddressOf pvGetNextRows), _
        pvAddr(AddressOf pvReleaseRows), _
        pvAddr(AddressOf pvRestartPosition), _
        pvAddr(AddressOf pvCompare), _
        pvAddr(AddressOf pvGetRowsAt), _
        pvAddr(AddressOf pvGetRowsByBookmark), _
        pvAddr(AddressOf pvHash), _
        pvAddr(AddressOf pvGetApproximatePosition), _
        pvAddr(AddressOf pvGetRowsAtRatio), _
        pvAddr(AddressOf pvGetExactPosition)
    ComRegisterAlias ucsIfcRowset, ucsIfcRowsetScroll, STR_IID_IRowset, "IRowset"
    ComRegisterInterface ucsIfcRowsetAccessor, STR_IID_IAccessor, "IAccessor", _
        pvAddr(AddressOf pvAddRefAccessor), _
        pvAddr(AddressOf pvCreateAccessor), _
        pvAddr(AddressOf pvGetBindings), _
        pvAddr(AddressOf pvReleaseAccessor)
    ComRegisterInterface ucsIfcRowsetColumnsInfo, STR_IID_IColumnsInfo, "IColumnsInfo", _
        pvAddr(AddressOf pvGetColumnInfo), _
        pvAddr(AddressOf pvMapColumnIDs)
    ComRegisterInterface ucsIfcRowsetColumnsRowset, STR_IID_IColumnsRowset, "IColumnsRowset", _
        pvAddr(AddressOf pvGetAvailableColumns), _
        pvAddr(AddressOf pvGetColumnsRowset)
    ComRegisterInterface ucsIfcRowsetConvertType, STR_IID_IConvertType, "IConvertType", _
        pvAddr(AddressOf pvCanConvert)
    ComRegisterInterface ucsIfcRowsetInfo, STR_IID_IRowsetInfo, "IRowsetInfo", _
        pvAddr(AddressOf pvGetProperties), _
        pvAddr(AddressOf pvGetReferencedRowset), _
        pvAddr(AddressOf pvGetSpecification)
    ComRegisterInterface ucsIfcRowsetIdentity, STR_IID_IRowsetIdentity, "IRowsetIdentity", _
        pvAddr(AddressOf pvIsSameRow)
    ComRegisterInterface ucsIfcRowsetUpdate, STR_IID_IRowsetUpdate & "|" & STR_IID_IRowsetChange, "IRowsetUpdate", _
        pvAddr(AddressOf pvDeleteRows), _
        pvAddr(AddressOf pvSetData), _
        pvAddr(AddressOf pvInsertRow), _
        pvAddr(AddressOf pvGetOriginalData), _
        pvAddr(AddressOf pvGetPendingRows), _
        pvAddr(AddressOf pvGetRowStatus), _
        pvAddr(AddressOf pvUndo), _
        pvAddr(AddressOf pvUpdate)
    ComRegisterAlias ucsIfcRowsetChange, ucsIfcRowsetUpdate, STR_IID_IRowsetChange, "IRowsetChange"
    ComRegisterInterface ucsIfcRowsetResynch, STR_IID_IRowsetResynch, "IRowsetResynch", _
        pvAddr(AddressOf pvGetVisibleData), _
        pvAddr(AddressOf pvResynchRows)
    ComRegisterInterface ucsIfcRowsetIndex, STR_IID_IRowsetCurrentIndex & "|" & STR_IID_IRowsetIndex, "IRowsetCurrentIndex", _
        pvAddr(AddressOf pvGetIndexInfo), _
        pvAddr(AddressOf pvSeek), _
        pvAddr(AddressOf pvSetRange), _
        pvAddr(AddressOf pvGetIndex), _
        pvAddr(AddressOf pvSetIndex)
    ComRegisterInterface ucsIfcRowsetFind, STR_IID_IRowsetFind, "IRowsetFind", _
        pvAddr(AddressOf pvFindNextRow)
    ComRegisterInterface ucsIfcRowsetView, STR_IID_IRowsetView, "IRowsetView", _
        pvAddr(AddressOf pvCreateView), _
        pvAddr(AddressOf pvGetView)
    ComRegisterInterface ucsIfcChapteredRowset, STR_IID_IChapteredRowset, "IChapteredRowset", _
        pvAddr(AddressOf pvAddRefChapter), _
        pvAddr(AddressOf pvReleaseChapter)
    ComRegisterInterface ucsIfcConnectionPointContainer, STR_IID_IConnectionPointContainer, "IConnectionPointContainer", _
        pvAddr(AddressOf pvEnumConnectionPoints), _
        pvAddr(AddressOf pvFindConnectionPoint)
End Sub

Private Function pvAddr(ByVal lFuncPtr As LongPtr) As LongPtr
    pvAddr = lFuncPtr
End Function

Private Function pvGetOwner(ByVal This As LongPtr) As cOsqRowset
    Call ApiVbaObjSetAddref(VarPtr(pvGetOwner), ComGetOwner(This))
End Function

'=========================================================================
' Interface IRowset
'=========================================================================

Private Function pvAddRefRows(ByVal This As LongPtr, ByVal cRows As LongPtr, ByVal rghRows As LongPtr, ByVal rgRefCounts As LongPtr, ByVal rgRowStatus As LongPtr) As Long
    On Error GoTo EH
    pvAddRefRows = pvGetOwner(This).frAddRefRows(cRows, rghRows, rgRefCounts, rgRowStatus)
    If TraceEnabled() Then
        ComTrace "IRowset.AddRefRows(" & cRows & ")", pvAddRefRows
    End If
    Exit Function
EH:
    pvAddRefRows = ComThunkError(STR_MODULE_NAME, "pvAddRefRows")
End Function

Private Function pvGetData(ByVal This As LongPtr, ByVal hRow As LongPtr, ByVal hAccessor As LongPtr, ByVal pData As LongPtr) As Long
    On Error GoTo EH
    pvGetData = pvGetOwner(This).frGetData(hRow, hAccessor, pData)
    If TraceEnabled() Then
        ComTrace "IRowset.GetData(row " & hRow & ", acc " & hAccessor & ")", pvGetData
    End If
    Exit Function
EH:
    pvGetData = ComThunkError(STR_MODULE_NAME, "pvGetData")
End Function

Private Function pvGetNextRows(ByVal This As LongPtr, ByVal hReserved As LongPtr, ByVal lRowsOffset As LongPtr, ByVal cRows As LongPtr, ByVal pcRowsObtained As LongPtr, ByVal prghRows As LongPtr) As Long
    On Error GoTo EH
    pvGetNextRows = pvGetOwner(This).frGetNextRows(hReserved, lRowsOffset, cRows, pcRowsObtained, prghRows)
    If TraceEnabled() Then
        ComTrace "IRowset.GetNextRows(" & IIf(hReserved <> 0, "ch " & hReserved & ", ", vbNullString) & lRowsOffset & ", " & cRows & ")", pvGetNextRows
    End If
    Exit Function
EH:
    pvGetNextRows = ComThunkError(STR_MODULE_NAME, "pvGetNextRows")
End Function

Private Function pvReleaseRows(ByVal This As LongPtr, ByVal cRows As LongPtr, ByVal rghRows As LongPtr, ByVal rgRowOptions As LongPtr, ByVal rgRefCounts As LongPtr, ByVal rgRowStatus As LongPtr) As Long
    On Error GoTo EH
    pvReleaseRows = pvGetOwner(This).frReleaseRows(cRows, rghRows, rgRowOptions, rgRefCounts, rgRowStatus)
    If TraceEnabled() Then
        ComTrace "IRowset.ReleaseRows(" & cRows & ")", pvReleaseRows
    End If
    Exit Function
EH:
    pvReleaseRows = ComThunkError(STR_MODULE_NAME, "pvReleaseRows")
End Function

Private Function pvRestartPosition(ByVal This As LongPtr, ByVal hReserved As LongPtr) As Long
    On Error GoTo EH
    pvRestartPosition = ComTrace("IRowset.RestartPosition", pvGetOwner(This).frRestartPosition(hReserved))
    Exit Function
EH:
    pvRestartPosition = ComThunkError(STR_MODULE_NAME, "pvRestartPosition")
End Function

'=========================================================================
' Interface IRowsetLocate
'=========================================================================

Private Function pvCompare(ByVal This As LongPtr, ByVal hReserved As LongPtr, ByVal cbBookmark1 As LongPtr, ByVal pBookmark1 As LongPtr, ByVal cbBookmark2 As LongPtr, ByVal pBookmark2 As LongPtr, ByVal pComparison As LongPtr) As Long
    On Error GoTo EH
    pvCompare = pvGetOwner(This).frCompare(hReserved, cbBookmark1, pBookmark1, cbBookmark2, pBookmark2, pComparison)
    If TraceEnabled() Then
        ComTrace "IRowsetLocate.Compare", pvCompare
    End If
    Exit Function
EH:
    pvCompare = ComThunkError(STR_MODULE_NAME, "pvCompare")
End Function

Private Function pvGetRowsAt(ByVal This As LongPtr, ByVal hReserved1 As LongPtr, ByVal hReserved2 As LongPtr, ByVal cbBookmark As LongPtr, ByVal pBookmark As LongPtr, ByVal lRowsOffset As LongPtr, ByVal cRows As LongPtr, ByVal pcRowsObtained As LongPtr, ByVal prghRows As LongPtr) As Long
    On Error GoTo EH
    pvGetRowsAt = pvGetOwner(This).frGetRowsAt(hReserved1, hReserved2, cbBookmark, pBookmark, lRowsOffset, cRows, pcRowsObtained, prghRows)
    If TraceEnabled() Then
        ComTrace "IRowsetLocate.GetRowsAt(" & IIf(hReserved2 <> 0, "ch " & hReserved2 & ", ", vbNullString) & ComTraceBookmark(cbBookmark, pBookmark) & ", " & lRowsOffset & ", " & cRows & ")", pvGetRowsAt
    End If
    Exit Function
EH:
    pvGetRowsAt = ComThunkError(STR_MODULE_NAME, "pvGetRowsAt")
End Function

Private Function pvGetRowsByBookmark(ByVal This As LongPtr, ByVal hReserved As LongPtr, ByVal cRows As LongPtr, ByVal rgcbBookmarks As LongPtr, ByVal rgpBookmarks As LongPtr, ByVal rghRows As LongPtr, ByVal rgRowStatus As LongPtr) As Long
    On Error GoTo EH
    pvGetRowsByBookmark = pvGetOwner(This).frGetRowsByBookmark(hReserved, cRows, rgcbBookmarks, rgpBookmarks, rghRows, rgRowStatus)
    If TraceEnabled() Then
        ComTrace "IRowsetLocate.GetRowsByBookmark(" & cRows & ")", pvGetRowsByBookmark
    End If
    Exit Function
EH:
    pvGetRowsByBookmark = ComThunkError(STR_MODULE_NAME, "pvGetRowsByBookmark")
End Function

Private Function pvHash(ByVal This As LongPtr, ByVal hReserved As LongPtr, ByVal cBookmarks As LongPtr, ByVal rgcbBookmarks As LongPtr, ByVal rgpBookmarks As LongPtr, ByVal rgHashedValues As LongPtr, ByVal rgBookmarkStatus As LongPtr) As Long
    On Error GoTo EH
    pvHash = ComTrace("IRowsetLocate.Hash(" & cBookmarks & ")", pvGetOwner(This).frHash(hReserved, cBookmarks, rgcbBookmarks, rgpBookmarks, rgHashedValues, rgBookmarkStatus))
    Exit Function
EH:
    pvHash = ComThunkError(STR_MODULE_NAME, "pvHash")
End Function

'=========================================================================
' Interface IRowsetScroll
'=========================================================================

Private Function pvGetApproximatePosition(ByVal This As LongPtr, ByVal hReserved As LongPtr, ByVal cbBookmark As LongPtr, ByVal pBookmark As LongPtr, ByVal pulPosition As LongPtr, ByVal pcRows As LongPtr) As Long
    On Error GoTo EH
    pvGetApproximatePosition = pvGetOwner(This).frGetApproximatePosition(hReserved, cbBookmark, pBookmark, pulPosition, pcRows)
    If TraceEnabled() Then
        ComTrace "IRowsetScroll.GetApproximatePosition(" & IIf(hReserved <> 0, "ch " & hReserved & ", ", vbNullString) & ComTraceBookmark(cbBookmark, pBookmark) & ")", pvGetApproximatePosition
    End If
    Exit Function
EH:
    pvGetApproximatePosition = ComThunkError(STR_MODULE_NAME, "pvGetApproximatePosition")
End Function

Private Function pvGetRowsAtRatio(ByVal This As LongPtr, ByVal hReserved1 As LongPtr, ByVal hReserved2 As LongPtr, ByVal ulNumerator As LongPtr, ByVal ulDenominator As LongPtr, ByVal cRows As LongPtr, ByVal pcRowsObtained As LongPtr, ByVal prghRows As LongPtr) As Long
    On Error GoTo EH
    pvGetRowsAtRatio = ComTrace("IRowsetScroll.GetRowsAtRatio(" & ulNumerator & "/" & ulDenominator & ", " & cRows & ")", _
        pvGetOwner(This).frGetRowsAtRatio(hReserved1, hReserved2, ulNumerator, ulDenominator, cRows, pcRowsObtained, prghRows))
    Exit Function
EH:
    pvGetRowsAtRatio = ComThunkError(STR_MODULE_NAME, "pvGetRowsAtRatio")
End Function

'=========================================================================
' Interface IRowsetExactScroll
'=========================================================================

Private Function pvGetExactPosition(ByVal This As LongPtr, ByVal hReserved As LongPtr, ByVal cbBookmark As LongPtr, ByVal pBookmark As LongPtr, ByVal pulPosition As LongPtr, ByVal pcRows As LongPtr) As Long
    On Error GoTo EH
    pvGetExactPosition = pvGetOwner(This).frGetApproximatePosition(hReserved, cbBookmark, pBookmark, pulPosition, pcRows)
    If TraceEnabled() Then
        ComTrace "IRowsetExactScroll.GetExactPosition(" & IIf(hReserved <> 0, "ch " & hReserved & ", ", vbNullString) & ComTraceBookmark(cbBookmark, pBookmark) & ")", pvGetExactPosition
    End If
    Exit Function
EH:
    pvGetExactPosition = ComThunkError(STR_MODULE_NAME, "pvGetExactPosition")
End Function

'=========================================================================
' Interface IAccessor
'=========================================================================

Private Function pvAddRefAccessor(ByVal This As LongPtr, ByVal hAccessor As LongPtr, ByVal pcRefCount As LongPtr) As Long
    On Error GoTo EH
    pvAddRefAccessor = ComTrace("IAccessor.AddRefAccessor", pvGetOwner(This).frAccessors.frAddRefAccessor(hAccessor, pcRefCount))
    Exit Function
EH:
    pvAddRefAccessor = ComThunkError(STR_MODULE_NAME, "pvAddRefAccessor")
End Function

Private Function pvCreateAccessor(ByVal This As LongPtr, ByVal dwAccessorFlags As Long, ByVal cBindings As LongPtr, ByVal rgBindings As LongPtr, ByVal cbRowSize As LongPtr, ByVal phAccessor As LongPtr, ByVal rgStatus As LongPtr) As Long
    On Error GoTo EH
    pvCreateAccessor = pvGetOwner(This).frCreateAccessor(dwAccessorFlags, cBindings, rgBindings, cbRowSize, phAccessor, rgStatus)
    If TraceEnabled() Then
        ComTrace "IAccessor.CreateAccessor(&H" & Hex$(dwAccessorFlags) & ComTraceBindings(cBindings, rgBindings) & ", row " & cbRowSize & ")" & IIf(phAccessor <> 0, " = " & PeekPtr(phAccessor), vbNullString), pvCreateAccessor
    End If
    Exit Function
EH:
    pvCreateAccessor = ComThunkError(STR_MODULE_NAME, "pvCreateAccessor")
End Function

Private Function pvGetBindings(ByVal This As LongPtr, ByVal hAccessor As LongPtr, ByVal pdwAccessorFlags As LongPtr, ByVal pcBindings As LongPtr, ByVal prgBindings As LongPtr) As Long
    On Error GoTo EH
    pvGetBindings = ComTrace("IAccessor.GetBindings", pvGetOwner(This).frAccessors.frGetBindings(hAccessor, pdwAccessorFlags, pcBindings, prgBindings))
    Exit Function
EH:
    pvGetBindings = ComThunkError(STR_MODULE_NAME, "pvGetBindings")
End Function

Private Function pvReleaseAccessor(ByVal This As LongPtr, ByVal hAccessor As LongPtr, ByVal pcRefCount As LongPtr) As Long
    On Error GoTo EH
    pvReleaseAccessor = ComTrace("IAccessor.ReleaseAccessor(" & hAccessor & ")", pvGetOwner(This).frAccessors.frReleaseAccessor(hAccessor, pcRefCount))
    Exit Function
EH:
    pvReleaseAccessor = ComThunkError(STR_MODULE_NAME, "pvReleaseAccessor")
End Function

'=========================================================================
' Interface IColumnsInfo
'=========================================================================

Private Function pvGetColumnInfo(ByVal This As LongPtr, ByVal pcColumns As LongPtr, ByVal prgInfo As LongPtr, ByVal ppStringsBuffer As LongPtr) As Long
    On Error GoTo EH
    pvGetColumnInfo = ComTrace("IColumnsInfo.GetColumnInfo", pvGetOwner(This).frGetColumnInfo(pcColumns, prgInfo, ppStringsBuffer))
    Exit Function
EH:
    pvGetColumnInfo = ComThunkError(STR_MODULE_NAME, "pvGetColumnInfo")
End Function

Private Function pvMapColumnIDs(ByVal This As LongPtr, ByVal cColumnIDs As LongPtr, ByVal rgColumnIDs As LongPtr, ByVal rgColumns As LongPtr) As Long
    On Error GoTo EH
    pvMapColumnIDs = ComTrace("IColumnsInfo.MapColumnIDs(" & cColumnIDs & ")", pvGetOwner(This).frMapColumnIDs(cColumnIDs, rgColumnIDs, rgColumns))
    Exit Function
EH:
    pvMapColumnIDs = ComThunkError(STR_MODULE_NAME, "pvMapColumnIDs")
End Function

'=========================================================================
' Interface IColumnsRowset
'=========================================================================

Private Function pvGetAvailableColumns(ByVal This As LongPtr, ByVal pcOptColumns As LongPtr, ByVal prgOptColumns As LongPtr) As Long
    On Error GoTo EH
    pvGetAvailableColumns = ComTrace("IColumnsRowset.GetAvailableColumns", pvGetOwner(This).frGetAvailableColumns(pcOptColumns, prgOptColumns))
    Exit Function
EH:
    pvGetAvailableColumns = ComThunkError(STR_MODULE_NAME, "pvGetAvailableColumns")
End Function

Private Function pvGetColumnsRowset(ByVal This As LongPtr, ByVal pUnkOuter As LongPtr, ByVal cOptColumns As LongPtr, ByVal rgOptColumns As LongPtr, ByVal riid As LongPtr, ByVal cPropertySets As Long, ByVal rgPropertySets As LongPtr, ByVal ppColRowset As LongPtr) As Long
    On Error GoTo EH
    pvGetColumnsRowset = ComTrace("IColumnsRowset.GetColumnsRowset(" & cOptColumns & ", " & GetIidName(riid) & ")", _
        pvGetOwner(This).frGetColumnsRowset(pUnkOuter, cOptColumns, rgOptColumns, riid, cPropertySets, rgPropertySets, ppColRowset))
    Exit Function
EH:
    pvGetColumnsRowset = ComThunkError(STR_MODULE_NAME, "pvGetColumnsRowset")
End Function

'=========================================================================
' Interface IConvertType
'=========================================================================

Private Function pvCanConvert(ByVal This As LongPtr, ByVal wFromType As Long, ByVal wToType As Long, ByVal dwConvertFlags As Long) As Long
    On Error GoTo EH
    pvCanConvert = CanConvertType(wFromType, wToType, dwConvertFlags)
    If TraceEnabled() Then
        ComTrace "IConvertType.CanConvert(" & (wFromType And &HFFFF&) & ", " & (wToType And &HFFFF&) & ", &H" & Hex$(dwConvertFlags) & ")", pvCanConvert
    End If
    Exit Function
EH:
    pvCanConvert = ComThunkError(STR_MODULE_NAME, "pvCanConvert")
End Function

'=========================================================================
' Interface IRowsetInfo
'=========================================================================

Private Function pvGetProperties(ByVal This As LongPtr, ByVal cPropertyIDSets As Long, ByVal rgPropertyIDSets As LongPtr, ByVal pcPropertySets As LongPtr, ByVal prgPropertySets As LongPtr) As Long
    On Error GoTo EH
    pvGetProperties = ComTrace("IRowsetInfo.GetProperties" & ComTraceIdSets(cPropertyIDSets, rgPropertyIDSets), _
        pvGetOwner(This).frGetProperties(cPropertyIDSets, rgPropertyIDSets, pcPropertySets, prgPropertySets))
    Exit Function
EH:
    pvGetProperties = ComThunkError(STR_MODULE_NAME, "pvGetProperties")
End Function

Private Function pvGetReferencedRowset(ByVal This As LongPtr, ByVal iOrdinal As LongPtr, ByVal riid As LongPtr, ByVal ppReferencedRowset As LongPtr) As Long
    On Error GoTo EH
    pvGetReferencedRowset = ComTrace("IRowsetInfo.GetReferencedRowset(" & iOrdinal & ")", pvGetOwner(This).frGetReferencedRowset(iOrdinal, riid, ppReferencedRowset))
    Exit Function
EH:
    pvGetReferencedRowset = ComThunkError(STR_MODULE_NAME, "pvGetReferencedRowset")
End Function

Private Function pvGetSpecification(ByVal This As LongPtr, ByVal riid As LongPtr, ByVal ppSpecification As LongPtr) As Long
    On Error GoTo EH
    pvGetSpecification = ComTrace("IRowsetInfo.GetSpecification(" & GetIidName(riid) & ")", pvGetOwner(This).frGetSpecification(riid, ppSpecification))
    Exit Function
EH:
    pvGetSpecification = ComThunkError(STR_MODULE_NAME, "pvGetSpecification")
End Function

'=========================================================================
' Interface IRowsetIdentity
'=========================================================================

Private Function pvIsSameRow(ByVal This As LongPtr, ByVal hThisRow As LongPtr, ByVal hThatRow As LongPtr) As Long
    On Error GoTo EH
    pvIsSameRow = pvGetOwner(This).frIsSameRow(hThisRow, hThatRow)
    If TraceEnabled() Then
        ComTrace "IRowsetIdentity.IsSameRow(" & hThisRow & ", " & hThatRow & ")", pvIsSameRow
    End If
    Exit Function
EH:
    pvIsSameRow = ComThunkError(STR_MODULE_NAME, "pvIsSameRow")
End Function

'=========================================================================
' Interface IRowsetChange
'=========================================================================

Private Function pvDeleteRows(ByVal This As LongPtr, ByVal hReserved As LongPtr, ByVal cRows As LongPtr, ByVal rghRows As LongPtr, ByVal rgRowStatus As LongPtr) As Long
    On Error GoTo EH
    pvDeleteRows = ComTrace("IRowsetChange.DeleteRows(" & cRows & ")", pvGetOwner(This).frDeleteRows(hReserved, cRows, rghRows, rgRowStatus))
    Exit Function
EH:
    pvDeleteRows = ComThunkError(STR_MODULE_NAME, "pvDeleteRows")
End Function

Private Function pvSetData(ByVal This As LongPtr, ByVal hRow As LongPtr, ByVal hAccessor As LongPtr, ByVal pData As LongPtr) As Long
    On Error GoTo EH
    pvSetData = ComTrace("IRowsetChange.SetData(row " & hRow & ", acc " & hAccessor & ")", pvGetOwner(This).frSetData(hRow, hAccessor, pData))
    Exit Function
EH:
    pvSetData = ComThunkError(STR_MODULE_NAME, "pvSetData")
End Function

Private Function pvInsertRow(ByVal This As LongPtr, ByVal hReserved As LongPtr, ByVal hAccessor As LongPtr, ByVal pData As LongPtr, ByVal phRow As LongPtr) As Long
    On Error GoTo EH
    pvInsertRow = ComTrace("IRowsetChange.InsertRow(acc " & hAccessor & ")", pvGetOwner(This).frInsertRow(hReserved, hAccessor, pData, phRow))
    Exit Function
EH:
    pvInsertRow = ComThunkError(STR_MODULE_NAME, "pvInsertRow")
End Function

'=========================================================================
' Interface IRowsetUpdate
'=========================================================================

Private Function pvGetOriginalData(ByVal This As LongPtr, ByVal hRow As LongPtr, ByVal hAccessor As LongPtr, ByVal pData As LongPtr) As Long
    On Error GoTo EH
    pvGetOriginalData = ComTrace("IRowsetUpdate.GetOriginalData(row " & hRow & ", acc " & hAccessor & ")", pvGetOwner(This).frGetOriginalData(hRow, hAccessor, pData))
    Exit Function
EH:
    pvGetOriginalData = ComThunkError(STR_MODULE_NAME, "pvGetOriginalData")
End Function

Private Function pvGetPendingRows(ByVal This As LongPtr, ByVal hReserved As LongPtr, ByVal dwRowStatus As Long, ByVal pcPendingRows As LongPtr, ByVal prgPendingRows As LongPtr, ByVal prgPendingStatus As LongPtr) As Long
    On Error GoTo EH
    pvGetPendingRows = ComTrace("IRowsetUpdate.GetPendingRows(&H" & Hex$(dwRowStatus) & ")", _
        pvGetOwner(This).frGetPendingRows(hReserved, dwRowStatus, pcPendingRows, prgPendingRows, prgPendingStatus))
    Exit Function
EH:
    pvGetPendingRows = ComThunkError(STR_MODULE_NAME, "pvGetPendingRows")
End Function

Private Function pvGetRowStatus(ByVal This As LongPtr, ByVal hReserved As LongPtr, ByVal cRows As LongPtr, ByVal rghRows As LongPtr, ByVal rgPendingStatus As LongPtr) As Long
    On Error GoTo EH
    pvGetRowStatus = ComTrace("IRowsetUpdate.GetRowStatus(" & cRows & ")", pvGetOwner(This).frGetRowStatus(hReserved, cRows, rghRows, rgPendingStatus))
    Exit Function
EH:
    pvGetRowStatus = ComThunkError(STR_MODULE_NAME, "pvGetRowStatus")
End Function

Private Function pvUndo(ByVal This As LongPtr, ByVal hReserved As LongPtr, ByVal cRows As LongPtr, ByVal rghRows As LongPtr, ByVal pcRowsUndone As LongPtr, ByVal prgRowsUndone As LongPtr, ByVal prgRowStatus As LongPtr) As Long
    On Error GoTo EH
    pvUndo = ComTrace("IRowsetUpdate.Undo(" & cRows & ")", pvGetOwner(This).frUndo(hReserved, cRows, rghRows, pcRowsUndone, prgRowsUndone, prgRowStatus))
    Exit Function
EH:
    pvUndo = ComThunkError(STR_MODULE_NAME, "pvUndo")
End Function

Private Function pvUpdate(ByVal This As LongPtr, ByVal hReserved As LongPtr, ByVal cRows As LongPtr, ByVal rghRows As LongPtr, ByVal pcRows As LongPtr, ByVal prgRows As LongPtr, ByVal prgRowStatus As LongPtr) As Long
    On Error GoTo EH
    pvUpdate = ComTrace("IRowsetUpdate.Update(" & cRows & ")", pvGetOwner(This).frUpdate(hReserved, cRows, rghRows, pcRows, prgRows, prgRowStatus))
    Exit Function
EH:
    pvUpdate = ComThunkError(STR_MODULE_NAME, "pvUpdate")
End Function

'=========================================================================
' Interface IRowsetFind
'=========================================================================

Private Function pvFindNextRow(ByVal This As LongPtr, ByVal hChapter As LongPtr, ByVal hAccessor As LongPtr, ByVal pFindValue As LongPtr, ByVal CompareOp As Long, _
            ByVal cbBookmark As LongPtr, ByVal pBookmark As LongPtr, ByVal lRowsOffset As LongPtr, ByVal cRows As LongPtr, ByVal pcRowsObtained As LongPtr, _
            ByVal prghRows As LongPtr) As Long
    On Error GoTo EH
    pvFindNextRow = ComTrace("IRowsetFind.FindNextRow(chap " & hChapter & ", op " & CompareOp & ", bmk " & cbBookmark & ", offset " & lRowsOffset & ", " & cRows & ")", _
        pvGetOwner(This).frFindNextRow(hChapter, hAccessor, pFindValue, CompareOp, cbBookmark, pBookmark, lRowsOffset, cRows, pcRowsObtained, prghRows))
    Exit Function
EH:
    pvFindNextRow = ComThunkError(STR_MODULE_NAME, "pvFindNextRow")
End Function

'=========================================================================
' Interface IRowsetResynch
'=========================================================================

Private Function pvGetVisibleData(ByVal This As LongPtr, ByVal hRow As LongPtr, ByVal hAccessor As LongPtr, ByVal pData As LongPtr) As Long
    On Error GoTo EH
    pvGetVisibleData = ComTrace("IRowsetResynch.GetVisibleData(row " & hRow & ", acc " & hAccessor & ")", pvGetOwner(This).frGetVisibleData(hRow, hAccessor, pData))
    Exit Function
EH:
    pvGetVisibleData = ComThunkError(STR_MODULE_NAME, "pvGetVisibleData")
End Function

Private Function pvResynchRows(ByVal This As LongPtr, ByVal cRows As LongPtr, ByVal rghRows As LongPtr, ByVal pcRowsResynched As LongPtr, ByVal prghRowsResynched As LongPtr, ByVal prgRowStatus As LongPtr) As Long
    On Error GoTo EH
    pvResynchRows = ComTrace("IRowsetResynch.ResynchRows(" & cRows & ")", pvGetOwner(This).frResynchRows(cRows, rghRows, pcRowsResynched, prghRowsResynched, prgRowStatus))
    Exit Function
EH:
    pvResynchRows = ComThunkError(STR_MODULE_NAME, "pvResynchRows")
End Function

'=========================================================================
' Interface IRowsetCurrentIndex
'=========================================================================

Private Function pvGetIndexInfo(ByVal This As LongPtr, ByVal pcKeyColumns As LongPtr, ByVal prgIndexColumnDesc As LongPtr, ByVal pcIndexPropertySets As LongPtr, ByVal prgIndexPropertySets As LongPtr) As Long
    On Error GoTo EH
    pvGetIndexInfo = ComTrace("IRowsetIndex.GetIndexInfo", pvGetOwner(This).frGetIndexInfo(pcKeyColumns, prgIndexColumnDesc, pcIndexPropertySets, prgIndexPropertySets))
    Exit Function
EH:
    pvGetIndexInfo = ComThunkError(STR_MODULE_NAME, "pvGetIndexInfo")
End Function

Private Function pvSeek(ByVal This As LongPtr, ByVal hAccessor As LongPtr, ByVal cKeyValues As LongPtr, ByVal pData As LongPtr, ByVal dwSeekOptions As Long) As Long
    On Error GoTo EH
    pvSeek = ComTrace("IRowsetIndex.Seek(acc " & hAccessor & ", " & cKeyValues & ", &H" & Hex$(dwSeekOptions) & ")", pvGetOwner(This).frSeek(hAccessor, cKeyValues, pData, dwSeekOptions))
    Exit Function
EH:
    pvSeek = ComThunkError(STR_MODULE_NAME, "pvSeek")
End Function

Private Function pvSetRange(ByVal This As LongPtr, ByVal hAccessor As LongPtr, ByVal cStartKeyColumns As LongPtr, ByVal pStartData As LongPtr, ByVal cEndKeyColumns As LongPtr, ByVal pEndData As LongPtr, ByVal dwRangeOptions As Long) As Long
    On Error GoTo EH
    pvSetRange = ComTrace("IRowsetIndex.SetRange(" & cStartKeyColumns & ", " & cEndKeyColumns & ", &H" & Hex$(dwRangeOptions) & ")", E_NOTIMPL)
    Exit Function
EH:
    pvSetRange = ComThunkError(STR_MODULE_NAME, "pvSetRange")
End Function

Private Function pvGetIndex(ByVal This As LongPtr, ByVal ppIndexID As LongPtr) As Long
    On Error GoTo EH
    pvGetIndex = ComTrace("IRowsetCurrentIndex.GetIndex", pvGetOwner(This).frGetIndex(ppIndexID))
    Exit Function
EH:
    pvGetIndex = ComThunkError(STR_MODULE_NAME, "pvGetIndex")
End Function

Private Function pvSetIndex(ByVal This As LongPtr, ByVal pIndexID As LongPtr) As Long
    On Error GoTo EH
    pvSetIndex = ComTrace("IRowsetCurrentIndex.SetIndex", pvGetOwner(This).frSetIndex(pIndexID))
    Exit Function
EH:
    pvSetIndex = ComThunkError(STR_MODULE_NAME, "pvSetIndex")
End Function

'=========================================================================
' Interface IRowsetView
'=========================================================================

Private Function pvCreateView(ByVal This As LongPtr, ByVal pUnkOuter As LongPtr, ByVal riid As LongPtr, ByVal ppView As LongPtr) As Long
    On Error GoTo EH
    pvCreateView = ComTrace("IRowsetView.CreateView(" & GetIidName(riid) & ")", pvGetOwner(This).frCreateView(pUnkOuter, riid, ppView))
    Exit Function
EH:
    pvCreateView = ComThunkError(STR_MODULE_NAME, "pvCreateView")
End Function

Private Function pvGetView(ByVal This As LongPtr, ByVal hChapter As LongPtr, ByVal riid As LongPtr, ByVal phChapterSource As LongPtr, ByVal ppView As LongPtr) As Long
    On Error GoTo EH
    pvGetView = ComTrace("IRowsetView.GetView(ch " & hChapter & ", " & GetIidName(riid) & ")", pvGetOwner(This).frGetView(hChapter, riid, phChapterSource, ppView))
    Exit Function
EH:
    pvGetView = ComThunkError(STR_MODULE_NAME, "pvGetView")
End Function

'=========================================================================
' Interface IChapteredRowset
'=========================================================================

Private Function pvAddRefChapter(ByVal This As LongPtr, ByVal hChapter As LongPtr, ByVal pcRefCount As LongPtr) As Long
    On Error GoTo EH
    pvAddRefChapter = ComTrace("IChapteredRowset.AddRefChapter(ch " & hChapter & ")", pvGetOwner(This).frAddRefChapter(hChapter, pcRefCount))
    Exit Function
EH:
    pvAddRefChapter = ComThunkError(STR_MODULE_NAME, "pvAddRefChapter")
End Function

Private Function pvReleaseChapter(ByVal This As LongPtr, ByVal hChapter As LongPtr, ByVal pcRefCount As LongPtr) As Long
    On Error GoTo EH
    pvReleaseChapter = ComTrace("IChapteredRowset.ReleaseChapter(ch " & hChapter & ")", pvGetOwner(This).frReleaseChapter(hChapter, pcRefCount))
    Exit Function
EH:
    pvReleaseChapter = ComThunkError(STR_MODULE_NAME, "pvReleaseChapter")
End Function

'=========================================================================
' Interface IConnectionPointContainer
'=========================================================================

Private Function pvEnumConnectionPoints(ByVal This As LongPtr, ByVal ppEnum As LongPtr) As Long
    On Error GoTo EH
    pvEnumConnectionPoints = ComTrace("IConnectionPointContainer.EnumConnectionPoints", pvGetOwner(This).frEnumConnectionPoints(ppEnum))
    Exit Function
EH:
    pvEnumConnectionPoints = ComThunkError(STR_MODULE_NAME, "pvEnumConnectionPoints")
End Function

Private Function pvFindConnectionPoint(ByVal This As LongPtr, ByVal riid As LongPtr, ByVal ppCP As LongPtr) As Long
    On Error GoTo EH
    pvFindConnectionPoint = ComTrace("IConnectionPointContainer.FindConnectionPoint(" & GetIidName(riid) & ")", pvGetOwner(This).frFindConnectionPoint(riid, ppCP))
    Exit Function
EH:
    pvFindConnectionPoint = ComThunkError(STR_MODULE_NAME, "pvFindConnectionPoint")
End Function
