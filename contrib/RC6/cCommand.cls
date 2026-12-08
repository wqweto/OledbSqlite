VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cCommand"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'=========================================================================
'
' OledbSqlite RC6 replacement
' RC6's cCommand, a prepared statement with positional parameters, over
' an ADODB.Command. SetXxx(1, ...) is the first ? of the SQL, missing
' parameters before it are appended as NULL. A template with the members
' one application used, see README.md
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "cCommand"

'=========================================================================
' Constants and member variables
'=========================================================================

Private m_oCmd                      As ADODB.Command

'=========================================================================
' Error management
'=========================================================================

Private Sub RaiseError(sFunction As String)
    PopRaiseError PushError, STR_MODULE_NAME, sFunction
End Sub

'=========================================================================
' Methods
'=========================================================================

Public Sub SetText(ByVal lIdx As Long, sValue As String)
    pvSetParam lIdx, adVarWChar, sValue
End Sub

Public Sub SetBlob(ByVal lIdx As Long, baValue() As Byte)
    pvSetParam lIdx, adLongVarBinary, baValue
End Sub

Public Sub SetInt32(ByVal lIdx As Long, ByVal lValue As Long)
    pvSetParam lIdx, adInteger, lValue
End Sub

Public Sub SetDouble(ByVal lIdx As Long, ByVal dblValue As Double)
    pvSetParam lIdx, adDouble, dblValue
End Sub

Public Sub SetDate(ByVal lIdx As Long, ByVal dValue As Date)
    pvSetParam lIdx, adDate, dValue
End Sub

Public Sub SetBoolean(ByVal lIdx As Long, ByVal bValue As Boolean)
    pvSetParam lIdx, adBoolean, bValue
End Sub

Public Sub SetNull(ByVal lIdx As Long)
    pvSetParam lIdx, adEmpty, Null
End Sub

Public Function Execute() As Boolean
    Const FUNC_NAME     As String = "Execute"

    On Error GoTo EH
    m_oCmd.Execute , , adCmdText Or adExecuteNoRecords
    '--- success
    Execute = True
    Exit Function
EH:
    RaiseError FUNC_NAME
End Function

Friend Sub frInit(oConn As ADODB.Connection, sSql As String)
    Const FUNC_NAME     As String = "frInit"

    On Error GoTo EH
    Set m_oCmd = New ADODB.Command
    Set m_oCmd.ActiveConnection = oConn
    m_oCmd.CommandType = adCmdText
    m_oCmd.CommandText = sSql
    m_oCmd.CommandTimeout = 0
    Exit Sub
EH:
    RaiseError FUNC_NAME
End Sub

'--- eType adEmpty keeps the type the parameter has
Private Sub pvSetParam(ByVal lIdx As Long, ByVal eType As DataTypeEnum, vValue As Variant)
    Dim lSize           As Long

    Do While m_oCmd.Parameters.Count < lIdx
        m_oCmd.Parameters.Append m_oCmd.CreateParameter(, adVarWChar, adParamInput, 1, Null)
    Loop
    With m_oCmd.Parameters(lIdx - 1)
        If eType <> adEmpty Then
            .Type = eType
        End If
        Select Case eType
        Case adVarWChar
            lSize = Len(vValue)
        Case adLongVarBinary
            lSize = UBound(vValue) - LBound(vValue) + 1
        End Select
        If lSize > 0 Then
            .Size = lSize
        End If
        .Value = vValue
    End With
End Sub
