Attribute VB_Name = "mdGridMain"
'=========================================================================
'
' OledbSqlite
' GridEX test startup: /auto loads both cursor locations, runs a few quick
' filters, writes bin\gridtest.log and quits unless /stay is given, /db2
' loads bin\test_db2.db instead of bin\test_db1.db, /invdocs opens the sales
' documents instead of the contragents, /cachemb:N sets CacheSizeMB of the
' connection, /filter:text (or "/filter:text with spaces") is the quick
' filter of the first load, /trace writes the provider trace to
' bin\gridtrace.log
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
Private Declare Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long
Private Declare Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Public Const STR_DB_FIRST               As String = "DB1"
Public Const STR_DB_SECOND              As String = "DB2"
Public Const STR_LIST_CG                As String = "cg"
Public Const STR_LIST_INVDOCS           As String = "inv-docs"

'=========================================================================
' Functions
'=========================================================================

Public Sub Main()
    Dim aArgs()         As String
    Dim bAuto           As Boolean
    Dim sDbFile         As String
    Dim sLogFile        As String
    Dim lCacheSizeMB    As Long
    Dim sFilter         As String
    Dim oFactory        As cSqliteFactory
    Dim oInvDocs        As frmInvDocs
    Dim oForm           As frmGridTest

    InitCommonControls
    aArgs = SplitArgs(Command$)
    bAuto = pvHasArg(aArgs, "auto")
    If pvHasArg(aArgs, "db2") Then
        sDbFile = GetDbFile(STR_DB_SECOND)
    Else
        sDbFile = GetDbFile(STR_DB_FIRST)
    End If
    If bAuto Then
        sLogFile = App.Path & "\gridtest.log"
    End If
    lCacheSizeMB = Val(pvGetArgValue(aArgs, "cachemb"))
    sFilter = pvGetArgValue(aArgs, "filter")
    If pvHasArg(aArgs, "trace") Then
        Set oFactory = New cSqliteFactory
        oFactory.StartTrace App.Path & "\gridtrace.log"
    End If
    If pvHasArg(aArgs, "invdocs") Then
        Set oInvDocs = New frmInvDocs
        oInvDocs.frInit sDbFile, sLogFile, CacheSizeMB:=lCacheSizeMB, Filter:=sFilter
        If bAuto Then
            oInvDocs.frRunAuto ServerOnly:=pvHasArg(aArgs, "server")
            If Not pvHasArg(aArgs, "stay") Then
                Unload oInvDocs
            End If
        Else
            oInvDocs.Show
        End If
    Else
        Set oForm = New frmGridTest
        oForm.frInit sDbFile, sLogFile, CacheSizeMB:=lCacheSizeMB, Filter:=sFilter
        If bAuto Then
            oForm.frRunAuto ServerOnly:=pvHasArg(aArgs, "server")
            If Not pvHasArg(aArgs, "stay") Then
                Unload oForm
            End If
        Else
            oForm.Show
        End If
    End If
End Sub

'--- bin\test_xxx.db of database sName
Public Function GetDbFile(sName As String) As String
    GetDbFile = App.Path & "\test_" & LCase$(sName) & ".db"
End Function

'--- as Dreem's name tool: any of vFields, after a leading / only sCodeField, | separates alternatives, with UseMatch
'--- and no word starting with * the words become FTS prefixes in one query as in Name LIKE 'MATCH(*: aaa* bbb*)'
'--- matched in each text column, in a single field as in Code LIKE 'MATCH(aaa*)', alternatives as in
'--- 'MATCH(*: (aaa* bbb*) OR (ccc*))' (AND, OR and NOT stay operators), else see pvBuildLikeFilter
Public Function BuildQuickFilter(ByVal sText As String, vFields As Variant, sCodeField As String, Optional ByVal UseMatch As Boolean) As String
    Dim vSearch         As Variant
    Dim vWord           As Variant
    Dim bContains       As Boolean
    Dim vAlt            As Variant
    Dim sQuery          As String
    Dim lCount          As Long
    Dim sAll            As String

    sText = Trim$(sText)
    vSearch = vFields
    If Left$(sText, 1) = "/" Then
        vSearch = Array(sCodeField)
        sText = Mid$(sText, 2)
    End If
    For Each vWord In Split(Replace(sText, "|", " "), " ")
        If Left$(vWord, 1) = "*" Then
            bContains = True
        End If
    Next
    If bContains Or Not UseMatch Then
        For Each vAlt In Split(sText, "|")
            BuildQuickFilter = pvJoinOr(BuildQuickFilter, pvBuildLikeFilter(Trim$(vAlt), vSearch))
        Next
        Exit Function
    End If
    '--- one row of criteria, ADO corrupts its heap on several rows of criteria for a long (TEXT) column
    For Each vAlt In Split(sText, "|")
        sQuery = pvBuildMatchQuery(Trim$(vAlt))
        If LenB(sQuery) <> 0 Then
            lCount = lCount + 1
            sAll = sAll & IIf(LenB(sAll) <> 0, " OR ", vbNullString) & "(" & sQuery & ")"
        End If
    Next
    If lCount = 0 Then
        Exit Function
    End If
    If lCount = 1 Then
        sAll = Mid$(sAll, 2, Len(sAll) - 2)
    End If
    If UBound(vSearch) > 0 Then
        sAll = "*: " & sAll
    End If
    BuildQuickFilter = vSearch(0) & " LIKE 'MATCH(" & Replace(sAll, "'", "''") & ")'"
End Function
Public Function GetTimer() As Double
    Dim cyCounter       As Currency
    Dim cyFrequency     As Currency

    Call QueryPerformanceCounter(cyCounter)
    Call QueryPerformanceFrequency(cyFrequency)
    GetTimer = cyCounter / cyFrequency
End Function

Public Function FormatSeconds(ByVal dblSeconds As Double) As String
    FormatSeconds = Format$(dblSeconds, "0.000") & " s"
End Function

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

'--- all words in one field as in (Name LIKE '*aaa*' AND Name LIKE '*bbb*') OR (Code LIKE '*aaa*' AND Code LIKE '*bbb*')
Private Function pvBuildLikeFilter(sText As String, vFields As Variant) As String
    Dim vField          As Variant
    Dim sGroup          As String
    Dim vWord           As Variant
    Dim sTerm           As String

    For Each vField In vFields
        sGroup = vbNullString
        For Each vWord In Split(sText, " ")
            sTerm = vWord
            Do While Left$(sTerm, 1) = "*"
                sTerm = Mid$(sTerm, 2)
            Loop
            Do While Right$(sTerm, 1) = "*"
                sTerm = Left$(sTerm, Len(sTerm) - 1)
            Loop
            If LenB(sTerm) <> 0 Then
                sGroup = sGroup & IIf(LenB(sGroup) <> 0, " AND ", vbNullString) & vField & " LIKE '*" & Replace(sTerm, "'", "''") & "*'"
            End If
        Next
        If InStr(sGroup, " AND ") > 0 Then
            sGroup = "(" & sGroup & ")"
        End If
        pvBuildLikeFilter = pvJoinOr(pvBuildLikeFilter, sGroup)
    Next
End Function

'--- the words of sText as FTS prefixes, AND, OR and NOT stay operators
Private Function pvBuildMatchQuery(sText As String) As String
    Dim vWord           As Variant
    Dim sTerm           As String

    For Each vWord In Split(sText, " ")
        sTerm = vWord
        Select Case sTerm
        Case vbNullString, "AND", "OR", "NOT"
        Case Else
            If Right$(sTerm, 1) <> "*" Then
                sTerm = sTerm & "*"
            End If
        End Select
        If LenB(sTerm) <> 0 Then
            pvBuildMatchQuery = pvBuildMatchQuery & IIf(LenB(pvBuildMatchQuery) <> 0, " ", vbNullString) & sTerm
        End If
    Next
End Function
Private Function pvJoinOr(sLeft As String, sRight As String) As String
    If LenB(sLeft) = 0 Then
        pvJoinOr = sRight
    ElseIf LenB(sRight) = 0 Then
        pvJoinOr = sLeft
    Else
        pvJoinOr = sLeft & " OR " & sRight
    End If
End Function
