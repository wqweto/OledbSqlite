Attribute VB_Name = "mdGridMain"
'=========================================================================
'
' OledbSqlite
' GridEX test startup: /auto loads both cursor locations, runs a few quick
' filters, writes bin\gridtest.log and quits unless /stay is given, /meik
' loads the contragents of bin\test_meik.db instead of bin\test_alda.db,
' /cachemb:N sets CacheSizeMB of the connection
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
    Dim sDbFile         As String
    Dim lCacheSizeMB    As Long
    Dim oForm           As frmGridTest

    InitCommonControls
    bAuto = InStr(1, Command$, "/auto", vbTextCompare) > 0
    If InStr(1, Command$, "/meik", vbTextCompare) > 0 Then
        sDbFile = App.Path & "\test_meik.db"
    Else
        sDbFile = App.Path & "\test_alda.db"
    End If
    If InStr(1, Command$, "/cachemb:", vbTextCompare) > 0 Then
        lCacheSizeMB = Val(Mid$(Command$, InStr(1, Command$, "/cachemb:", vbTextCompare) + 9))
    End If
    Set oForm = New frmGridTest
    If bAuto Then
        oForm.frInit sDbFile, App.Path & "\gridtest.log", CacheSizeMB:=lCacheSizeMB
        oForm.frRunAuto ServerOnly:=(InStr(1, Command$, "/server", vbTextCompare) > 0)
        If InStr(1, Command$, "/stay", vbTextCompare) = 0 Then
            Unload oForm
        End If
    Else
        oForm.frInit sDbFile, vbNullString, CacheSizeMB:=lCacheSizeMB
        oForm.Show
    End If
End Sub
