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
Private Declare Function SystemParametersInfo Lib "user32" Alias "SystemParametersInfoW" (ByVal uiAction As Long, ByVal uiParam As Long, pvParam As Any, ByVal fWinIni As Long) As Long

Private Type LOGFONT
    lfHeight            As Long
    lfWidth             As Long
    lfEscapement        As Long
    lfOrientation       As Long
    lfWeight            As Long
    lfItalic            As Byte
    lfUnderline         As Byte
    lfStrikeOut         As Byte
    lfCharSet           As Byte
    lfOutPrecision      As Byte
    lfClipPrecision     As Byte
    lfQuality           As Byte
    lfPitchAndFamily    As Byte
    lfFaceName(0 To 63) As Byte
End Type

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

'--- as Dreem's name tool: any of vFields, after a leading / only sCodeField, | separates alternatives, with UseMatch the code
'--- (see pvBuildCodeFilter) OR one FTS query as in 'MATCH(*: (aaa* bbb*) OR (ccc*))', with a word *aaa see pvBuildLikeFilter
Public Function BuildQuickFilter(ByVal sText As String, vFields As Variant, sCodeField As String, Optional ByVal UseMatch As Boolean) As String
    Dim bCode           As Boolean
    Dim vAlt            As Variant
    Dim vWord           As Variant
    Dim bUseLike        As Boolean
    Dim vField          As Variant
    Dim sOthers         As String
    Dim sQuery          As String
    Dim lCount          As Long
    Dim sAll            As String

    sText = Trim$(sText)
    If Left$(sText, 1) = "/" Then
        bCode = True
        sText = Mid$(sText, 2)
    End If
    If Not UseMatch Then
        For Each vAlt In Split(sText, "|")
            BuildQuickFilter = pvJoinOr(BuildQuickFilter, pvBuildLikeFilter(Trim$(vAlt), IIf(bCode, Array(sCodeField), vFields)))
        Next
        Exit Function
    End If
    BuildQuickFilter = pvBuildCodeFilter(sText, sCodeField, Words:=bCode)
    If bCode Then
        Exit Function
    End If
    For Each vWord In Split(Replace(sText, "|", " "), " ")
        If Left$(vWord, 1) = "*" Then
            bUseLike = True
        End If
    Next
    If bUseLike Then
        For Each vField In vFields
            If vField <> sCodeField Then
                sOthers = sOthers & IIf(LenB(sOthers) <> 0, "|", vbNullString) & vField
            End If
        Next
        For Each vAlt In Split(sText, "|")
            BuildQuickFilter = pvJoinOr(BuildQuickFilter, pvBuildLikeFilter(Trim$(vAlt), Split(sOthers, "|"), UseGlob:=True))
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
    If UBound(vFields) > 0 Then
        sAll = "*: " & sAll
    End If
    '--- vFields(0) is the name, a TEXT code column in two rows of criteria would break ADO as above
    BuildQuickFilter = pvJoinOr(BuildQuickFilter, vFields(0) & " LIKE 'MATCH(" & Replace(sAll, "'", "''") & ")'")
End Function

'--- a value list on oCol as Dreem's AddValueListArray: sItems are texts for the values from StartIdx on, or value|text with Pairs
Public Sub AddValueList(oCol As JSColumn, sItems As String, Optional ByVal StartIdx As Long, Optional ByVal Pairs As Boolean)
    Dim vItems          As Variant
    Dim lIdx            As Long

    vItems = Split(sItems, "|")
    oCol.HasValueList = True
    With oCol.ValueList
        .Clear
        If Pairs Then
            For lIdx = 0 To UBound(vItems) - 1 Step 2
                .Add CLng(vItems(lIdx)), vItems(lIdx + 1)
            Next
        Else
            For lIdx = 0 To UBound(vItems)
                .Add lIdx + StartIdx, vItems(lIdx)
            Next
        End If
    End With
End Sub

'--- a new StdFont as the font of the icon titles of the system, the default font when it cannot be read
Public Function GetIconFont() As StdFont
    Const SPI_GETICONTITLELOGFONT               As Long = &H1F
    Dim uFont           As LOGFONT
    Dim sName           As String

    Set GetIconFont = New StdFont
    If SystemParametersInfo(SPI_GETICONTITLELOGFONT, LenB(uFont), uFont, 0) = 0 Then
        Exit Function
    End If
    sName = uFont.lfFaceName
    sName = Left$(sName, InStr(sName & vbNullChar, vbNullChar) - 1)
    With GetIconFont
        .Name = sName
        .Size = Abs(uFont.lfHeight) * Screen.TwipsPerPixelY / 20
        .Bold = (uFont.lfWeight >= 700)
        .Italic = (uFont.lfItalic <> 0)
        .Charset = uFont.lfCharSet
    End With
End Function

'--- the form, all of its controls (but timers) and the column headers of its grids get the icon font of the system
Public Sub ApplyIconFont(oForm As Form)
    Dim oCtl            As Control

    Set oForm.Font = GetIconFont()
    For Each oCtl In oForm.Controls
        If Not TypeOf oCtl Is Timer Then
            Set oCtl.Font = GetIconFont()
        End If
        If TypeOf oCtl Is GridEX Then
            Set oCtl.ColumnHeaderFont = GetIconFont()
        End If
    Next
End Sub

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
    If lArgvPtr <> NULL_PTR Then
        If lCount > 1 Then
            ReDim aArgs(0 To lCount - 2) As String
            For lIdx = 1 To lCount - 1
                aArgs(lIdx - 1) = StrFromPtrW(PeekPtr(lArgvPtr + lIdx * PTR_SIZE))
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

'--- the code ends with each one-word alternative of sText (contains it with a trailing *) in one row of criteria as in
'--- Code LIKE 'GLOB(*aaa|*bbb*)', with Words other alternatives go through pvBuildLikeFilter, else they are left out
Private Function pvBuildCodeFilter(sText As String, sCodeField As String, Optional ByVal Words As Boolean) As String
    Dim vAlt            As Variant
    Dim sAlt            As String
    Dim sTerm           As String
    Dim sOther          As String
    Dim sPatterns       As String

    For Each vAlt In Split(sText, "|")
        sAlt = Trim$(vAlt)
        sTerm = pvStripStars(sAlt)
        If InStr(sAlt, " ") > 0 Then
            If Words Then
                sOther = pvJoinOr(sOther, pvBuildLikeFilter(sAlt, Array(sCodeField), UseGlob:=True, Suffix:=True))
            End If
        ElseIf LenB(sTerm) <> 0 Then
            sPatterns = sPatterns & IIf(LenB(sPatterns) <> 0, "|", vbNullString) & "*" & sTerm & IIf(Right$(sAlt, 1) = "*", "*", vbNullString)
        End If
    Next
    If LenB(sPatterns) <> 0 Then
        pvBuildCodeFilter = sCodeField & " LIKE 'GLOB(" & Replace(sPatterns, "'", "''") & ")'"
    End If
    pvBuildCodeFilter = pvJoinOr(pvBuildCodeFilter, sOther)
End Function

'--- all words in one field as in (Name LIKE '*aaa*' AND Name LIKE '*bbb*') OR (Code ...), with UseGlob the patterns are in
'--- 'GLOB(...)' and *aaa (with Suffix also aaa) ends the field as in Code LIKE 'GLOB(*aaa)' (ADO rejects LIKE '*aaa')
Private Function pvBuildLikeFilter(sText As String, vFields As Variant, Optional ByVal UseGlob As Boolean, Optional ByVal Suffix As Boolean) As String
    Dim vField          As Variant
    Dim sGroup          As String
    Dim vWord           As Variant
    Dim sTerm           As String
    Dim bLeading        As Boolean
    Dim bTrailing       As Boolean
    Dim sPattern        As String
    Dim sCond           As String

    For Each vField In vFields
        sGroup = vbNullString
        For Each vWord In Split(sText, " ")
            sTerm = vWord
            bLeading = (Left$(sTerm, 1) = "*")
            bTrailing = (Right$(sTerm, 1) = "*")
            sTerm = pvStripStars(sTerm)
            If LenB(sTerm) <> 0 Then
                If UseGlob And Not bTrailing And (bLeading Or Suffix) Then
                    sPattern = "*" & sTerm
                Else
                    sPattern = "*" & sTerm & "*"
                End If
                If UseGlob Then
                    sCond = vField & " LIKE 'GLOB(" & Replace(sPattern, "'", "''") & ")'"
                Else
                    sCond = vField & " LIKE '" & Replace(sPattern, "'", "''") & "'"
                End If
                sGroup = sGroup & IIf(LenB(sGroup) <> 0, " AND ", vbNullString) & sCond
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

'--- sTerm without its leading and trailing *
Private Function pvStripStars(sTerm As String) As String
    pvStripStars = sTerm
    Do While Left$(pvStripStars, 1) = "*"
        pvStripStars = Mid$(pvStripStars, 2)
    Loop
    Do While Right$(pvStripStars, 1) = "*"
        pvStripStars = Left$(pvStripStars, Len(pvStripStars) - 1)
    Loop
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
