Attribute VB_Name = "mdGridMain"
'=========================================================================
'
' OledbSqlite
' GridEX test startup: /auto loads both cursor locations, runs a few quick
' filters, writes bin\gridtest.log and quits unless /stay is given
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Declare Sub InitCommonControls Lib "comctl32" ()

'=========================================================================
' Functions
'=========================================================================

Public Sub Main()
    Dim bAuto           As Boolean
    Dim oForm           As frmGridTest

    InitCommonControls
    bAuto = InStr(1, Command$, "/auto", vbTextCompare) > 0
    Set oForm = New frmGridTest
    If bAuto Then
        oForm.frInit App.Path & "\test_meik.db", App.Path & "\gridtest.log"
        oForm.frRunAuto ServerOnly:=(InStr(1, Command$, "/server", vbTextCompare) > 0)
        If InStr(1, Command$, "/stay", vbTextCompare) = 0 Then
            Unload oForm
        End If
    Else
        oForm.frInit App.Path & "\test_meik.db", vbNullString
        oForm.Show
    End If
End Sub
