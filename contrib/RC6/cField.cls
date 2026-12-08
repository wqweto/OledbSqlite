VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cField"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'=========================================================================
'
' OledbSqlite RC6 replacement
' RC6's cField over an ADODB.Field. ColumnType and OriginalDataType come
' from the ADO type, because the client cursor engine drops the provider's
' field properties of the same names. A template with the members one
' application used, see README.md
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "cField"

'=========================================================================
' Constants and member variables
'=========================================================================

Private m_oFld                      As ADODB.Field
Private m_bMapDbNullToEmpty         As Boolean

'=========================================================================
' Properties
'=========================================================================

Property Get Value() As Variant
Attribute Value.VB_UserMemId = 0
    Value = m_oFld.Value
    If m_bMapDbNullToEmpty Then
        If IsNull(Value) Then
            Value = Empty
        End If
    End If
End Property

Property Let Value(vValue As Variant)
    If Not m_bMapDbNullToEmpty Then
        m_oFld.Value = vValue
    ElseIf IsEmpty(vValue) Then
        m_oFld.Value = Null
    Else
        m_oFld.Value = vValue
    End If
End Property

Property Get OriginalValue() As Variant
    OriginalValue = m_oFld.OriginalValue
    If m_bMapDbNullToEmpty Then
        If IsNull(OriginalValue) Then
            OriginalValue = Empty
        End If
    End If
End Property

Property Get Name() As String
    Name = m_oFld.Name
End Property

Property Get DefinedSize() As Long
    DefinedSize = m_oFld.DefinedSize
End Property

Property Get ActualSize() As Long
    ActualSize = m_oFld.ActualSize
End Property

Property Get ColumnType() As FieldType
    Select Case m_oFld.Type
    Case adDate, adDBTimeStamp
        ColumnType = VB_DATE_AutoConverted
    Case adDBDate
        ColumnType = VB_ShortDate_AutoConverted
    Case adDBTime
        ColumnType = VB_Time_AutoConverted
    Case adBoolean
        ColumnType = VB_Boolean_AutoConverted
    Case adSmallInt, adInteger, adTinyInt, adUnsignedTinyInt, adUnsignedSmallInt, adUnsignedInt, adBigInt, adUnsignedBigInt
        ColumnType = SQLite_INTEGER
    Case adSingle, adDouble, adCurrency, adDecimal, adNumeric
        ColumnType = SQLite_DOUBLE
    Case adBinary, adVarBinary, adLongVarBinary
        ColumnType = SQLite_BLOB
    Case Else
        ColumnType = SQLite_TEXT
    End Select
End Property

Property Get OriginalDataType() As String
    Select Case ColumnType
    Case VB_DATE_AutoConverted
        OriginalDataType = "DATETIME"
    Case VB_ShortDate_AutoConverted
        OriginalDataType = "SHORTDATE"
    Case VB_Time_AutoConverted
        OriginalDataType = "TIME"
    Case VB_Boolean_AutoConverted
        OriginalDataType = "BOOLEAN"
    Case SQLite_INTEGER
        OriginalDataType = "INTEGER"
    Case SQLite_DOUBLE
        OriginalDataType = "REAL"
    Case SQLite_BLOB
        OriginalDataType = "BLOB"
    Case Else
        OriginalDataType = "TEXT"
    End Select
End Property

'=========================================================================
' Methods
'=========================================================================

Friend Sub frInit(oFld As ADODB.Field, ByVal bMapDbNullToEmpty As Boolean)
    Set m_oFld = oFld
    m_bMapDbNullToEmpty = bMapDbNullToEmpty
End Sub
