Attribute VB_Name = "mdGridMain"
'=========================================================================
'
' OledbSqlite
' GridEX test startup: /auto loads both cursor locations, runs a few quick
' filters, writes bin\gridtest.log and quits unless /stay is given, /meik
' loads the contragents of bin\test_meik.db instead of bin\test_alda.db,
' /cachemb:N sets CacheSizeMB of the connection, /filter:text (or
' "/filter:text with spaces") is the quick filter of the first load
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Declare Sub InitCommonControls Lib "comctl32" ()
Private Declare Function CommandLineToArgv Lib "shell32" Alias "CommandLineToArgvW" (ByVal lpCmdLine As LongPtr, pNumArgs As Long) As LongPtr
Private Declare Function LocalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr

'=========================================================================
' Functions
'=========================================================================

Public Sub Main()
    Dim aArgs()         As String
    Dim bAuto           As Boolean
    Dim sDbFile         As String
    Dim lCacheSizeMB    As Long
    Dim sFilter         As String
    Dim oForm           As frmGridTest

    InitCommonControls
    aArgs = SplitArgs(Command$)
    bAuto = pvHasArg(aArgs, "auto")
    If pvHasArg(aArgs, "meik") Then
        sDbFile = App.Path & "\test_meik.db"
    Else
        sDbFile = App.Path & "\test_alda.db"
    End If
    lCacheSizeMB = Val(pvGetArgValue(aArgs, "cachemb"))
    sFilter = pvGetArgValue(aArgs, "filter")
    Set oForm = New frmGridTest
    If bAuto Then
        oForm.frInit sDbFile, App.Path & "\gridtest.log", CacheSizeMB:=lCacheSizeMB, Filter:=sFilter
        oForm.frRunAuto ServerOnly:=pvHasArg(aArgs, "server")
        If Not pvHasArg(aArgs, "stay") Then
            Unload oForm
        End If
    Else
        oForm.frInit sDbFile, vbNullString, CacheSizeMB:=lCacheSizeMB, Filter:=sFilter
        oForm.Show
    End If
End Sub

'--- arguments in sText split as CommandLineToArgvW does, "quoted" ones may hold spaces
Private Function SplitArgs(sText As String) As String()
    Dim sCmdLine        As String
    Dim lCount          As Long
    Dim lArgvPtr        As LongPtr
    Dim aArgs()         As String
    Dim lIdx            As Long

    '--- the first item is parsed as the program name with other rules
    sCmdLine = "x " & sText
    lArgvPtr = CommandLineToArgv(StrPtr(sCmdLine), lCount)
    aArgs = Split(vbNullString)
    If lArgvPtr <> 0 Then
        If lCount > 1 Then
            ReDim aArgs(0 To lCount - 2) As String
            For lIdx = 1 To lCount - 1
                aArgs(lIdx - 1) = StrFromPtrW(ApiDerefPtr(lArgvPtr + lIdx * PTR_SIZE))
            Next
        End If
        Call LocalFree(lArgvPtr)
    End If
    SplitArgs = aArgs
End Function

'--- the /name switch is given
Private Function pvHasArg(aArgs() As String, sName As String) As Boolean
    Dim lIdx            As Long

    For lIdx = 0 To UBound(aArgs)
        If StrComp(aArgs(lIdx), "/" & sName, vbTextCompare) = 0 Then
            pvHasArg = True
            Exit Function
        End If
    Next
End Function

'--- value of a /name:value argument, empty when the argument is missing
Private Function pvGetArgValue(aArgs() As String, sName As String) As String
    Dim lIdx            As Long

    For lIdx = 0 To UBound(aArgs)
        If StrComp(Left$(aArgs(lIdx), Len(sName) + 2), "/" & sName & ":", vbTextCompare) = 0 Then
            pvGetArgValue = Mid$(aArgs(lIdx), Len(sName) + 3)
            Exit Function
        End If
    Next
End Function
