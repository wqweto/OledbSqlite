VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Provider"
Attribute VB_GlobalNameSpace = True
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'=========================================================================
'
' OledbSqlite
' The public class of the DLL, GlobalMultiUse so its methods are called
' without an object
'
' The methods forward to mdOsqProvider, which documents the connection
' string of SqliteOpenConnection.
'
' Its ProgID OledbSqlite.Provider is the provider's too: the data sources
' return its CLSID from IPersist.GetClassID, so cn.Provider shows it, and
' RegisterProviderClass puts the class factory of the provider
' (cOsqClassFactory) under it while connections are open, which creates
' data sources for OLE DB interfaces and this class for any other.
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "Provider"

'=========================================================================
' Methods
'=========================================================================

Public Function SqliteOpenConnection(sConnStr As String) As ADODB.Connection
    Set SqliteOpenConnection = mdOsqProvider.SqliteOpenConnection(sConnStr)
End Function

Public Sub SqliteStartTrace(sFileName As String)
    mdOsqProvider.SqliteStartTrace sFileName
End Sub
