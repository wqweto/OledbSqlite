Attribute VB_Name = "mdGlobals"
'=========================================================================
'
' OledbSqlite RC6 replacement
' Helpers of the replacement classes: errors re-raised with the call chain
' in Err.Source and RC6's message for a locked database, and Printf
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "mdGlobals"

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const ERR_DB_LOCKED             As String = "*database*is locked*"
Private Const ERR_TOO_BUSY              As String = "Too busy to execute SQL-Statement"

'=========================================================================
' Functions
'=========================================================================

Public Function PushError() As Variant
    PushError = Array(Err.Number, Err.Source, Err.Description, Erl)
End Function

'--- re-raises an error from PushError with sModule.sFunction before its source, a locked database gets RC6's message
Public Sub PopRaiseError(vErr As Variant, sModule As String, sFunction As String)
    Dim sSource         As String
    Dim sDescription    As String

    sSource = sModule & "." & sFunction
    If vErr(3) <> 0 Then
        sSource = sSource & "(" & vErr(3) & ")"
    End If
    sDescription = vErr(2)
    If sDescription Like ERR_DB_LOCKED Then
        sDescription = ERR_TOO_BUSY
    End If
    On Error GoTo 0
    Err.Raise vErr(0), sSource & vbCrLf & vErr(1), sDescription
End Sub

Public Function Printf(ByVal sText As String, ParamArray A() As Variant) As String
    Const LNG_PRIVATE   As Long = &HE1B6& '-- U+E000 to U+F8FF - Private Use Area (PUA)
    Dim lIdx            As Long

    For lIdx = UBound(A) To LBound(A) Step -1
        sText = Replace(sText, "%" & (lIdx - LBound(A) + 1), Replace(A(lIdx), "%", ChrW$(LNG_PRIVATE)))
    Next
    Printf = Replace(sText, ChrW$(LNG_PRIVATE), "%")
End Function
