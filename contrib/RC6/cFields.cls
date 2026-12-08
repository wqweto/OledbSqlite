VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cFields"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'=========================================================================
'
' OledbSqlite RC6 replacement
' RC6's cFields over the fields of an ADODB.Recordset. Item takes a name
' (case-insensitive) or a zero-based index, a repeated column name is
' reachable by index only, as in ADO. A template with the members one
' application used, see README.md
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "cFields"

'=========================================================================
' Constants and member variables
'=========================================================================

Private m_cFields                   As Collection

'=========================================================================
' Properties
'=========================================================================

Property Get Item(Index As Variant) As cField
Attribute Item.VB_UserMemId = 0
    If VarType(Index) = vbString Then
        Set Item = m_cFields.Item(Index)
    Else
        Set Item = m_cFields.Item(Index + 1)
    End If
End Property

Property Get Count() As Long
    Count = m_cFields.Count
End Property

Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
    Set NewEnum = m_cFields.[_NewEnum]
End Property

'=========================================================================
' Methods
'=========================================================================

Public Function Exists(FieldName As String) As Boolean
    Exists = pvHasName(FieldName)
End Function

Friend Sub frInit(oFields As ADODB.Fields, ByVal bMapDbNullToEmpty As Boolean)
    Dim oFld            As ADODB.Field
    Dim oItem           As cField

    Set m_cFields = New Collection
    For Each oFld In oFields
        Set oItem = New cField
        oItem.frInit oFld, bMapDbNullToEmpty
        If LenB(oFld.Name) = 0 Then
            m_cFields.Add oItem
        ElseIf pvHasName(oFld.Name) Then
            m_cFields.Add oItem
        Else
            m_cFields.Add oItem, Key:=oFld.Name
        End If
    Next
End Sub

'--- a loop instead of a trapped Item(key) error, so it works with Break on All Errors
Private Function pvHasName(sName As String) As Boolean
    Dim oItem           As cField

    For Each oItem In m_cFields
        If StrComp(oItem.Name, sName, vbTextCompare) = 0 Then
            pvHasName = True
            Exit Function
        End If
    Next
End Function
