VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cRecordset"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'=========================================================================
'
' OledbSqlite RC6 replacement
' RC6's cRecordset over a disconnected client-side ADODB.Recordset, so
' the whole result is in memory as in RC6. Bookmark is the absolute
' position, NULLs read as Empty unless MapDbNullToEmpty of the connection
' is False. A template with the members one application used, see
' README.md
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "cRecordset"

'=========================================================================
' Public enums
'=========================================================================

Public Enum FieldType
    SQLite_INTEGER = 1
    SQLite_DOUBLE = 2
    SQLite_TEXT = 3
    SQLite_BLOB = 4
    SQLite_NULL = 5
    VB_DATE_AutoConverted = 6
    VB_Boolean_AutoConverted = 7
    VB_ShortDate_AutoConverted = 8
    VB_Time_AutoConverted = 9
End Enum

'=========================================================================
' Constants and member variables
'=========================================================================

Private m_oRs                       As ADODB.Recordset
Private m_oActiveConn               As cConnection
Private m_oFields                   As cFields
Private m_bMapDbNullToEmpty         As Boolean

'=========================================================================
' Error management
'=========================================================================

Private Sub RaiseError(sFunction As String)
    PopRaiseError PushError, STR_MODULE_NAME, sFunction
End Sub

'=========================================================================
' Properties
'=========================================================================

Property Get Fields() As cFields
Attribute Fields.VB_UserMemId = 0
    If m_oFields Is Nothing Then
        Set m_oFields = New cFields
        m_oFields.frInit m_oRs.Fields, m_bMapDbNullToEmpty
    End If
    Set Fields = m_oFields
End Property

Property Get RecordCount() As Long
    RecordCount = m_oRs.RecordCount
End Property

Property Get EOF() As Boolean
    EOF = m_oRs.EOF
End Property

Property Get BOF() As Boolean
    BOF = m_oRs.BOF
End Property

Property Get AbsolutePosition() As Long
    AbsolutePosition = m_oRs.AbsolutePosition
End Property

Property Let AbsolutePosition(ByVal lValue As Long)
    m_oRs.AbsolutePosition = lValue
End Property

Property Get Bookmark() As Long
    Bookmark = m_oRs.AbsolutePosition
End Property

Property Let Bookmark(ByVal lValue As Long)
    m_oRs.AbsolutePosition = lValue
End Property

Property Get ActiveConnection() As cConnection
    Set ActiveConnection = m_oActiveConn
End Property

Property Set ActiveConnection(oValue As cConnection)
    Set m_oActiveConn = oValue
End Property

'=========================================================================
' Methods
'=========================================================================

Public Sub OpenRecordset(sSql As String, Optional Cnn As cConnection, Optional ByVal ReadOnly As Boolean)
    Const FUNC_NAME     As String = "OpenRecordset"
    Dim oConn           As cConnection

    On Error GoTo EH
    If Cnn Is Nothing Then
        Set oConn = m_oActiveConn
    Else
        Set oConn = Cnn
    End If
    Set m_oRs = oConn.frOpenAdoRecordset(sSql, ReadOnly)
    Set m_oFields = Nothing
    m_bMapDbNullToEmpty = oConn.MapDbNullToEmpty
    Exit Sub
EH:
    RaiseError FUNC_NAME
End Sub

Public Sub MoveFirst()
    m_oRs.MoveFirst
End Sub

Public Sub MoveNext()
    m_oRs.MoveNext
End Sub

Public Sub AddNew()
    m_oRs.AddNew
End Sub

Public Function FindFirst(sCriterion As String) As Boolean
    Const FUNC_NAME     As String = "FindFirst"
    Dim lPos            As Long

    On Error GoTo EH
    lPos = m_oRs.AbsolutePosition
    m_oRs.Find sCriterion, , adSearchForward, adBookmarkFirst
    If m_oRs.EOF Then
        pvRestorePosition lPos
    Else
        FindFirst = True
    End If
    Exit Function
EH:
    RaiseError FUNC_NAME
End Function

Public Function FindNext(sCriterion As String) As Boolean
    Const FUNC_NAME     As String = "FindNext"
    Dim lPos            As Long

    On Error GoTo EH
    If m_oRs.EOF Then
        Exit Function
    End If
    lPos = m_oRs.AbsolutePosition
    m_oRs.Find sCriterion, 1, adSearchForward
    If m_oRs.EOF Then
        pvRestorePosition lPos
    Else
        FindNext = True
    End If
    Exit Function
EH:
    RaiseError FUNC_NAME
End Function

Public Function GetRows( _
            Optional ByVal RowCount As Long, _
            Optional ByVal StartIdxZeroBased As Long, _
            Optional FieldListCommaSeparated As String) As Variant
    Const FUNC_NAME     As String = "GetRows"
    Dim lPos            As Long
    Dim vRetVal         As Variant
    Dim aNames()        As String
    Dim aFields()       As Variant
    Dim lIdx            As Long

    On Error GoTo EH
    If StartIdxZeroBased >= m_oRs.RecordCount Then
        GetRows = Array()
        Exit Function
    End If
    If RowCount <= 0 Then
        RowCount = adGetRowsRest
    End If
    lPos = m_oRs.AbsolutePosition
    m_oRs.AbsolutePosition = StartIdxZeroBased + 1
    If LenB(FieldListCommaSeparated) = 0 Then
        vRetVal = m_oRs.GetRows(RowCount)
    Else
        '--- ADO needs the field names in a Variant array
        aNames = Split(FieldListCommaSeparated, ",")
        ReDim aFields(0 To UBound(aNames)) As Variant
        For lIdx = 0 To UBound(aNames)
            aFields(lIdx) = aNames(lIdx)
        Next
        vRetVal = m_oRs.GetRows(RowCount, , aFields)
    End If
    If m_bMapDbNullToEmpty Then
        pvMapNullsToEmpty vRetVal
    End If
    GetRows = vRetVal
    pvRestorePosition lPos
    Exit Function
EH:
    RaiseError FUNC_NAME
End Function

Private Sub pvRestorePosition(ByVal lPos As Long)
    If lPos > 0 Then
        m_oRs.AbsolutePosition = lPos
    ElseIf lPos = adPosEOF Then
        If Not m_oRs.EOF Then
            m_oRs.MoveLast
            m_oRs.MoveNext
        End If
    End If
End Sub

Private Sub pvMapNullsToEmpty(vRows As Variant)
    Dim lJdx            As Long
    Dim lIdx            As Long

    For lJdx = 0 To UBound(vRows, 2)
        For lIdx = 0 To UBound(vRows, 1)
            If IsNull(vRows(lIdx, lJdx)) Then
                vRows(lIdx, lJdx) = Empty
            End If
        Next
    Next
End Sub
