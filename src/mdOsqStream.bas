Attribute VB_Name = "mdOsqStream"
'=========================================================================
'
' OledbSqlite
' Vtable thunks of the stream object (cOsqStream)
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "mdOsqStream"

'=========================================================================
' API
'=========================================================================

Private Declare Function vbaObjSetAddref Lib "msvbvm60" Alias "__vbaObjSetAddref" (oDest As Any, ByVal lSrc As LongPtr) As Long

'=========================================================================
' Functions
'=========================================================================

Public Sub RegisterStreamVtables()
    ComRegisterInterface ucsIfcSequentialStream, STR_IID_ISequentialStream, "ISequentialStream", _
        pvAddr(AddressOf pvRead), _
        pvAddr(AddressOf pvWrite)
End Sub

Private Function pvAddr(ByVal lPfn As LongPtr) As LongPtr
    pvAddr = lPfn
End Function

Private Function pvGetOwner(ByVal This As LongPtr) As cOsqStream
    Call vbaObjSetAddref(pvGetOwner, ComGetOwner(This))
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
