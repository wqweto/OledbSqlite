Attribute VB_Name = "mdProviderGlobals"
'=========================================================================
'
' OledbSqlite
' The GlobalMultiUse methods of Provider for the EXE projects
'
' A Standard EXE compiles Provider as a private class, which has no global
' methods. These forward to one instance of it, so the test EXE and the
' grid call SqliteOpenConnection and StartTrace without an object, as the
' clients of the DLL do.
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "mdProviderGlobals"

'=========================================================================
' Constants and member variables
'=========================================================================

Private m_oProvider                 As Provider

'=========================================================================
' Functions
'=========================================================================

Public Function SqliteOpenConnection(sConnStr As String) As ADODB.Connection
    Set SqliteOpenConnection = pvGetProvider().SqliteOpenConnection(sConnStr)
End Function

Public Sub StartTrace(sFileName As String)
    pvGetProvider().StartTrace sFileName
End Sub

Private Function pvGetProvider() As Provider
    If m_oProvider Is Nothing Then
        Set m_oProvider = New Provider
    End If
    Set pvGetProvider = m_oProvider
End Function
