Attribute VB_Name = "mdOsqStream"
'=========================================================================
'
' OledbSqlite
' Vtable thunks of the stream object (cOsqStream)
'
' ISequentialStream (Read and Write).
'
' Every thunk is ComTrace(<interface.method>, <owner>.frXxx(...)) with an
' error handler that turns a VB error into an HRESULT and IErrorInfo
' (ComThunkError), so no error reaches the consumer's C code and no dialog
' shows. The owner is found from This through the header of the object.
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "mdOsqStream"

'=========================================================================
' Functions
'=========================================================================

Public Sub RegisterStreamVtables()
    ComRegisterInterface ucsIfcSequentialStream, STR_IID_ISequentialStream, "ISequentialStream", _
        pvAddr(AddressOf pvRead), _
        pvAddr(AddressOf pvWrite)
End Sub

Private Function pvAddr(ByVal lFuncPtr As LongPtr) As LongPtr
    pvAddr = lFuncPtr
End Function

Private Function pvGetOwner(ByVal This As LongPtr) As cOsqStream
    Call ApiVbaObjSetAddref(VarPtr(pvGetOwner), ComGetOwner(This))
End Function

'=========================================================================
' Interface ISequentialStream
'=========================================================================

Private Function pvRead(ByVal This As LongPtr, ByVal pv As LongPtr, ByVal cb As Long, ByVal pcbRead As LongPtr) As Long
    On Error GoTo EH
    pvRead = ComTrace("ISequentialStream.Read(" & cb & ")", pvGetOwner(This).frRead(pv, cb, pcbRead))
    Exit Function
EH:
    pvRead = ComThunkError(STR_MODULE_NAME, "pvRead")
End Function

Private Function pvWrite(ByVal This As LongPtr, ByVal pv As LongPtr, ByVal cb As Long, ByVal pcbWritten As LongPtr) As Long
    On Error GoTo EH
    pvWrite = ComTrace("ISequentialStream.Write(" & cb & ")", pvGetOwner(This).frWrite(pv, cb, pcbWritten))
    Exit Function
EH:
    pvWrite = ComThunkError(STR_MODULE_NAME, "pvWrite")
End Function
