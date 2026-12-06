VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cOsqStream"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=========================================================================
'
' OledbSqlite
' Read-only ISequentialStream over a copy of a long column value, returned
' for DBTYPE_IUNKNOWN bindings (storage objects)
'
' The cursor engine binds long (ISLONG) columns this way on rs.Resync and
' reads 512 bytes at a time until it gets less. Text is copied as UTF-16,
' the length reported is in bytes, Write returns STG_E_ACCESSDENIED.
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "cOsqStream"

'=========================================================================
' Constants and member variables
'=========================================================================

Private m_lHeaderPtr                As LongPtr
Private m_baData()                  As Byte
Private m_lSize                     As Long
Private m_lPos                      As Long

'=========================================================================
' Error management
'=========================================================================

Private Function ComError(sFunction As String) As Long
    ComError = PopComError(PushError, STR_MODULE_NAME, sFunction)
End Function

'=========================================================================
' Properties
'=========================================================================

Friend Property Get frSize() As Long
    frSize = m_lSize
End Property

'=========================================================================
' Methods
'=========================================================================

'--- text is streamed as UTF-16, byte arrays as they are, returns the stream with one reference
Friend Function frInit(vValue As Variant) As LongPtr
    If VarType(vValue) = vbString Or VarType(vValue) = vbArray + vbByte Then
        m_baData = vValue
    Else
        m_baData = CStr(vValue)
    End If
    m_lSize = UBound(m_baData) + 1
    frInit = ComGetInterface(m_lHeaderPtr, ucsIfcSequentialStream)
End Function

'--- ISequentialStream

Friend Function frRead(ByVal lBufferPtr As LongPtr, ByVal lCount As Long, ByVal lReadPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frRead"
    Const STG_E_INVALIDPOINTER                  As Long = &H80030009
    Dim lCopy           As Long

    On Error GoTo EH
    If lReadPtr <> NULL_PTR Then
        Call PokeLong(lReadPtr, 0)
    End If
    If lBufferPtr = NULL_PTR Then
        frRead = STG_E_INVALIDPOINTER
        Exit Function
    End If
    lCopy = m_lSize - m_lPos
    If lCopy > lCount Then
        lCopy = lCount
    End If
    If lCopy > 0 Then
        Call ApiCopyMemory(lBufferPtr, VarPtr(m_baData(m_lPos)), lCopy)
        m_lPos = m_lPos + lCopy
    End If
    If lReadPtr <> NULL_PTR Then
        Call PokeLong(lReadPtr, lCopy)
    End If
    Exit Function
EH:
    frRead = ComError(FUNC_NAME)
End Function

Friend Function frWrite(ByVal lBufferPtr As LongPtr, ByVal lCount As Long, ByVal lWrittenPtr As LongPtr) As Long
    Const STG_E_ACCESSDENIED                    As Long = &H80030005

    If lWrittenPtr <> NULL_PTR Then
        Call PokeLong(lWrittenPtr, 0)
    End If
    frWrite = STG_E_ACCESSDENIED
End Function

'=========================================================================
' Base class events
'=========================================================================

Private Sub Class_Initialize()
    m_lHeaderPtr = ComCreateObject(ObjPtr(Me), Array(ucsIfcSequentialStream))
End Sub

Private Sub Class_Terminate()
    ComDestroyObject m_lHeaderPtr
End Sub
