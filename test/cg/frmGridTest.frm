VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmGridTest 
   Caption         =   "OledbSqlite - GridEX Контрагенти"
   ClientHeight    =   7200
   ClientLeft      =   60
   ClientTop       =   408
   ClientWidth     =   12000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7200
   ScaleWidth      =   12000
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtFilter 
      Height          =   312
      Left            =   900
      TabIndex        =   1
      Top             =   84
      Width           =   3000
   End
   Begin VB.OptionButton optClient 
      Caption         =   "Client"
      Height          =   312
      Left            =   4020
      TabIndex        =   3
      Top             =   84
      Width           =   900
   End
   Begin VB.OptionButton optServer 
      Caption         =   "Server"
      Height          =   312
      Left            =   4920
      TabIndex        =   4
      Top             =   84
      Value           =   -1  'True
      Width           =   900
   End
   Begin VB.CheckBox chkAllColumns 
      Caption         =   "Всички колони"
      Height          =   312
      Left            =   5940
      TabIndex        =   5
      Top             =   84
      Width           =   1500
   End
   Begin VB.CheckBox chkGroup 
      Caption         =   "Групиране"
      Height          =   312
      Left            =   7500
      TabIndex        =   6
      Top             =   84
      Width           =   1260
   End
   Begin VB.CommandButton cmdLoad 
      Caption         =   "Зареди"
      Default         =   -1  'True
      Height          =   336
      Left            =   8880
      TabIndex        =   7
      Top             =   72
      Width           =   1200
   End
   Begin GridEX20.GridEX geList 
      Height          =   6000
      Left            =   84
      TabIndex        =   8
      Top             =   504
      Width           =   11832
      _ExtentX        =   20870
      _ExtentY        =   10583
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      HoldSortSettings=   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      ContScroll      =   -1  'True
      Options         =   8
      RecordsetType   =   3
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   1
      ColumnHeaderHeight=   252
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmGridTest.frx":0000
      FormatStyle(2)  =   "frmGridTest.frx":015C
      FormatStyle(3)  =   "frmGridTest.frx":020C
      FormatStyle(4)  =   "frmGridTest.frx":02C0
      FormatStyle(5)  =   "frmGridTest.frx":0398
      FormatStyle(6)  =   "frmGridTest.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmGridTest.frx":0530
   End
   Begin VB.Label labStatus 
      Height          =   252
      Left            =   84
      TabIndex        =   2
      Top             =   6600
      Width           =   11832
   End
   Begin VB.Label labFilter 
      Caption         =   "Филтър:"
      Height          =   252
      Left            =   84
      TabIndex        =   0
      Top             =   120
      Width           =   780
   End
End
Attribute VB_Name = "frmGridTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=========================================================================
'
' OledbSqlite
' Measures loading GridEX with the contragents list (columns as in Dreem's
' ctxContragents) and the quick filter by code and name
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "frmGridTest"

'=========================================================================
' API
'=========================================================================

Private Declare Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long
Private Declare Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long
Private Declare Function IsWindowVisible Lib "user32" (ByVal hWnd As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_TABLE_NAME            As String = "contragents"
Private Const STR_FIELD_NAME            As String = "Name"
Private Const STR_FIELD_CODE            As String = "Code"
Private Const STR_TAG_VISIBLE           As String = "visible"
Private Const STR_FIELD_GROUP           As String = "DimValueName"
Private Const LNG_MARGIN                As Long = 84

Private m_oFactory                  As cSqliteFactory
Private m_sDbFile                   As String
Private m_sLogFile                  As String
Private m_bAuto                     As Boolean
Private m_oConn                     As ADODB.Connection
Private m_oList                     As ADODB.Recordset
Private m_oBound                    As ADODB.Recordset
Private m_sLoadStatus               As String

'=========================================================================
' Methods
'=========================================================================

Friend Sub frInit(sDbFile As String, sLogFile As String)
    m_sDbFile = sDbFile
    m_sLogFile = sLogFile
    If LenB(m_sLogFile) <> 0 Then
        If LenB(Dir$(m_sLogFile)) <> 0 Then
            Kill m_sLogFile
        End If
    End If
    Set m_oFactory = New cSqliteFactory
    labStatus.Caption = m_sDbFile
End Sub

'--- loads both cursor locations (only server with ServerOnly) and runs a few quick filters, timings go to the log
Friend Sub frRunAuto(Optional ByVal ServerOnly As Boolean)
    Const FUNC_NAME     As String = "frRunAuto"
    Dim vServer         As Variant
    Dim vText           As Variant

    On Error GoTo EH
    m_bAuto = True
    Show
    DoEvents
    pvLog "window visible " & (IsWindowVisible(hWnd) <> 0)
    For Each vServer In IIf(ServerOnly, Array(True), Array(False, True))
        optServer.Value = vServer
        optClient.Value = Not vServer
        pvLoad
        For Each vText In Array("а", "ал", "ООД", "1", "/1", "ет|ал", "ет ал", "ет OR ал", "*ет ал")
            txtFilter.Text = vText
            pvApplyFilter
            DoEvents
        Next
        txtFilter.Text = vbNullString
        pvApplyFilter
        pvMeasureSort vbNullString
        pvMeasureSort "Name"
        pvMeasureSort "CgTypeName DESC, Name"
        chkAllColumns.Value = vbChecked
        pvApplyColumnOptions
        chkAllColumns.Value = vbUnchecked
        pvApplyColumnOptions
        geList.Groups.Add geList.Columns(STR_FIELD_GROUP).Index, jgexSortAscending
        pvRebind "grouped"
        txtFilter.Text = "ет"
        pvApplyFilter
        pvLog "groups after filter " & geList.Groups.Count & ", sort keys " & geList.SortKeys.Count & ", box " & geList.GroupByBoxVisible
        txtFilter.Text = vbNullString
        pvApplyFilter
        geList.Groups.Clear
        pvRebind "default"
        DoEvents
    Next
    pvLog "done"
    Exit Sub
EH:
    pvShowError FUNC_NAME
End Sub

Private Sub pvLoad()
    Const FUNC_NAME     As String = "pvLoad"
    Dim dblStart        As Double
    Dim dblOpen         As Double
    Dim dblBind         As Double

    On Error GoTo EH
    Screen.MousePointer = vbHourglass
    Set geList.ADORecordset = Nothing
    Set m_oBound = Nothing
    Set m_oList = Nothing
    If m_oConn Is Nothing Then
        dblStart = pvGetTimer()
        Set m_oConn = m_oFactory.SqliteOpenConnection("Data Source=""" & m_sDbFile & """;Mode=Read")
        pvLog "connect " & pvFormatSeconds(pvGetTimer() - dblStart)
    End If
    '--- open
    dblStart = pvGetTimer()
    Set m_oList = New ADODB.Recordset
    If optServer.Value Then
        m_oList.CursorLocation = adUseServer
        m_oList.Open STR_TABLE_NAME, m_oConn, adOpenKeyset, adLockReadOnly, adCmdTableDirect
    Else
        m_oList.CursorLocation = adUseClient
        m_oList.Open "SELECT * FROM " & STR_TABLE_NAME, m_oConn, adOpenStatic, adLockBatchOptimistic, adCmdText
    End If
    dblOpen = pvGetTimer() - dblStart
    '--- bind
    pvInitColumns
    dblStart = pvGetTimer()
    pvBindGrid m_oList
    dblBind = pvGetTimer() - dblStart
    m_sLoadStatus = pvGetCursorName() & ": " & m_oList.RecordCount & " rows, open " & pvFormatSeconds(dblOpen) & ", bind " & pvFormatSeconds(dblBind) & ", grid rows " & geList.RowCount
    labStatus.Caption = m_sLoadStatus
    pvLog m_sLoadStatus
    If m_bAuto Then
        pvLog "unsorted neighbours in first 1000 rows: " & pvCountUnsorted(1000)
    End If
    If LenB(Trim$(txtFilter.Text)) <> 0 Then
        pvApplyFilter
    End If
QH:
    Screen.MousePointer = vbDefault
    Exit Sub
EH:
    pvShowError FUNC_NAME
    Resume QH
End Sub

'--- filters a clone of the list and rebinds the grid as Dreem's quick filter does
Private Sub pvApplyFilter()
    Const FUNC_NAME     As String = "pvApplyFilter"
    Dim sFilter         As String
    Dim dblStart        As Double
    Dim oRs             As ADODB.Recordset
    Dim dblFilter       As Double
    Dim dblBind         As Double
    Dim sStatus         As String

    On Error GoTo EH
    If m_oList Is Nothing Then
        Exit Sub
    End If
    Screen.MousePointer = vbHourglass
    sFilter = pvBuildFilter(txtFilter.Text, UseMatch:=optServer.Value)
    dblStart = pvGetTimer()
    If LenB(sFilter) = 0 Then
        Set oRs = m_oList
    Else
        Set oRs = m_oList.Clone(adLockReadOnly)
        oRs.Filter = sFilter
    End If
    dblFilter = pvGetTimer() - dblStart
    dblStart = pvGetTimer()
    pvBindGrid oRs
    dblBind = pvGetTimer() - dblStart
    sStatus = pvGetCursorName() & " filter '" & txtFilter.Text & "': " & _
        oRs.RecordCount & " rows, filter " & pvFormatSeconds(dblFilter) & ", bind " & pvFormatSeconds(dblBind) & ", grid rows " & geList.RowCount & ", Filter = " & IIf(LenB(sFilter) <> 0, sFilter, "(none)")
    labStatus.Caption = m_sLoadStatus & " | " & sStatus
    pvLog sStatus
QH:
    Screen.MousePointer = vbDefault
    Exit Sub
EH:
    pvShowError FUNC_NAME
    Resume QH
End Sub

'--- rebinds the current recordset after a column option changed, columns are held so sort and groups of the user stay
Private Sub pvRebind(sReason As String)
    Const FUNC_NAME     As String = "pvRebind"
    Dim oRs             As ADODB.Recordset
    Dim dblStart        As Double
    Dim sStatus         As String

    On Error GoTo EH
    pvApplyColumnOptions
    If m_oBound Is Nothing Then
        Exit Sub
    End If
    Screen.MousePointer = vbHourglass
    Set oRs = m_oBound
    dblStart = pvGetTimer()
    pvBindGrid oRs
    sStatus = pvGetCursorName() & " rebind " & sReason & ": bind " & pvFormatSeconds(pvGetTimer() - dblStart) & ", grid rows " & geList.RowCount
    labStatus.Caption = m_sLoadStatus & " | " & sStatus
    pvLog sStatus
QH:
    Screen.MousePointer = vbDefault
    Exit Sub
EH:
    pvShowError FUNC_NAME
    Resume QH
End Sub

'--- sorts a clone of the list by rs.Sort and reads it through, the checksum of the codes compares the orders
Private Sub pvMeasureSort(sSort As String)
    Const FUNC_NAME     As String = "pvMeasureSort"
    Dim dblStart        As Double
    Dim oRs             As ADODB.Recordset
    Dim dblSort         As Double
    Dim oField          As ADODB.Field
    Dim lCount          As Long
    Dim dblSum          As Double

    On Error GoTo EH
    Screen.MousePointer = vbHourglass
    dblStart = pvGetTimer()
    Set oRs = m_oList.Clone(adLockReadOnly)
    oRs.Sort = sSort
    dblSort = pvGetTimer() - dblStart
    dblStart = pvGetTimer()
    Set oField = oRs.Fields("Code")
    Do While Not oRs.EOF
        lCount = lCount + 1
        dblSum = dblSum + lCount * Val("0" & oField.Value)
        oRs.MoveNext
    Loop
    pvLog pvGetCursorName() & " sort '" & sSort & "': sort " & pvFormatSeconds(dblSort) & ", read " & lCount & " rows " & _
        pvFormatSeconds(pvGetTimer() - dblStart) & ", checksum " & dblSum
QH:
    Screen.MousePointer = vbDefault
    Exit Sub
EH:
    pvShowError FUNC_NAME
    Resume QH
End Sub

'--- HoldSortSettings has to be set before each Set ADORecordset or the grid drops its groups and sort keys
Private Sub pvBindGrid(oRs As ADODB.Recordset)
    With geList
        .HoldSortSettings = True
        .HoldFields
        Set .ADORecordset = oRs
        '--- the grid posts itself a message to sort/group on next paint, timings include it
        If .Groups.Count > 0 Then
            .RefreshGroups
        ElseIf .SortKeys.Count > 0 Then
            .RefreshSort
        Else
            .LoadEntireRecordset
        End If
        .Refresh
    End With
    Set m_oBound = oRs
End Sub

'--- column visibility from chkAllColumns and the group by box from chkGroup, groups and sort keys stay
Private Sub pvApplyColumnOptions()
    Dim oCol            As JSColumn

    With geList
        For Each oCol In .Columns
            oCol.Visible = (oCol.Tag = STR_TAG_VISIBLE Or chkAllColumns.Value = vbChecked)
        Next
        .GroupByBoxVisible = (chkGroup.Value = vbChecked)
    End With
End Sub
'--- columns, widths and captions from Dreem's ctxContragents, the picture columns are skipped
Private Sub pvInitColumns()
    With geList
        .Columns.Clear
        .SortKeys.Clear
        .Groups.Clear
    End With
    pvAddColumn "Code", 1000, "Код", Numeric:=True
    pvAddColumn "Name", 4000, "Име", Visible:=True
    pvAddColumn "CgTypeName", 2000, "Тип"
    pvAddColumn "TaxNo", 1000, "ДДС No.", Visible:=True
    pvAddColumn "Bulstat", 1000, "Ид. No.", Visible:=True
    pvAddColumn "DvskNo", 1000, "Ветеринарен рег. No."
    pvAddColumn "Address", 2000, "Адрес", Visible:=True
    pvAddColumn "CorrespAddress", 2000, "Адрес за кореспонденция"
    pvAddColumn "CountryName", 2000, "Държава"
    pvAddColumn "CityName", 1000, "Град/населено място"
    pvAddColumn "PostalCode", 800, "Пощенски код"
    pvAddColumn "DeliveryAddress", 2000, "Адрес на доставка"
    pvAddColumn "CreditLimitation", 800, "Кредитен лимит", Numeric:=True, RightAlign:=True, Format:="#,##0.00"
    pvAddColumn "InvDaysPostponePmt", 800, "Дни за отложено плащане при продажба", Numeric:=True, RightAlign:=True, Format:="#,##0"
    pvAddColumn "SupDaysPostponePmt", 800, "Дни за отложено плащане при покупка", Numeric:=True, RightAlign:=True, Format:="#,##0"
    pvAddColumn "Phone", 1000, "Телефони"
    pvAddColumn "Fax", 1000, "Факс"
    pvAddColumn "Email", 1000, "Ел. пощи"
    pvAddColumn "WebAddress", 1000, "Адрес в интернет (URL)"
    pvAddColumn "PrsOspName", 2000, "Търговец"
    pvAddColumn "PriceListName", 2000, "Ценова листа"
    pvAddColumn "DiscountName", 2000, "Схема ТО"
    pvAddColumn "BonusDiscountName", 2000, "Схема ТО бонус за период"
    pvAddColumn "BonusName", 2000, "Схема бонус точки"
    pvAddColumn "FltCategories", 2000, "Филтрирани дименсии"
    pvAddColumn "InvCgOwnName", 2000, "Издател при фактуриране"
    pvAddColumn "DefMolName", 2000, "МОЛ по подразбиране"
    pvAddColumn "DefMolEgn", 1000, "ЕГН на МОЛ по подразбиране"
    pvAddColumn "IsEmployee", 600, "Свързан служител", CheckBox:=True
    pvAddColumn "WayOfPayment", 1000, "Начин на плащане"
    pvAddColumn "ContactName", 2000, "Лице за контакт"
    pvAddColumn "ContactEmail", 1000, "Ел. поща на лицето за контакт"
    pvAddColumn "NumAttachments", 800, "Брой прикачени файлове", Numeric:=True, RightAlign:=True
    pvAddColumn "NumDeps", 800, "Брой обекти", Numeric:=True, RightAlign:=True
    pvAddColumn "MaxDaysInArrears", 800, "Просрочени дни задължения за забрана на продажби и заявки", Numeric:=True, RightAlign:=True
    pvAddColumn "License", 1000, "Лиценз No."
    pvAddColumn "LicenseMi", 1000, "Лиценз МИ No."
    pvAddColumn "PosCards", 2000, "Клиентски карти"
    pvAddColumn "LoginNames", 2000, "Достъп от потребители"
    pvAddColumn "Note", 2000, "Забележка"
    pvAddColumn "IsActive", 600, "Активен", Visible:=True, CheckBox:=True
    pvAddColumn "DimValueName", 2000, "Група"
    pvAddColumn "Code2", 1000, "Допълнителен код", Numeric:=True
    pvAddColumn "Name2", 2000, "Допълнително име"
    pvAddColumn "Address2", 2000, "Допълнителен адрес"
    pvAddColumn "CgForInvoiceName", 2000, "Контрагент за фактуриране"
    pvAddColumn "RequiredInvDoc", 800, "Данъчен документ"
    With geList
        .GroupByBoxVisible = (chkGroup.Value = vbChecked)
    End With
End Sub

Private Sub pvAddColumn( _
            sField As String, _
            ByVal lWidth As Long, _
            sCaption As String, _
            Optional ByVal Visible As Boolean, _
            Optional ByVal Numeric As Boolean, _
            Optional ByVal RightAlign As Boolean, _
            Optional ByVal CheckBox As Boolean, _
            Optional Format As String)
    Dim oCol            As JSColumn

    If CheckBox Then
        Set oCol = geList.Columns.Add(sCaption, jgexCheckBox, jgexEditNone, sField)
    Else
        Set oCol = geList.Columns.Add(sCaption, jgexText, jgexEditNone, sField)
    End If
    With oCol
        .DataField = sField
        .Width = lWidth
        .Visible = Visible Or (chkAllColumns.Value = vbChecked)
        If Visible Then
            .Tag = STR_TAG_VISIBLE
        End If
        If Numeric Then
            .SortType = jgexSortTypeNumeric
        End If
        If RightAlign Then
            .TextAlignment = jgexAlignRight
        End If
        If LenB(Format) <> 0 Then
            .Format = Format
        End If
    End With
End Sub

'--- as Dreem's name tool: Name or Code, / searches only codes, | separates alternatives, see pvBuildAltFilter
Private Function pvBuildFilter(ByVal sText As String, Optional ByVal UseMatch As Boolean) As String
    Dim vFields         As Variant
    Dim vAlt            As Variant

    sText = Trim$(sText)
    vFields = Array(STR_FIELD_NAME, STR_FIELD_CODE)
    If Left$(sText, 1) = "/" Then
        vFields = Array(STR_FIELD_CODE)
        sText = Mid$(sText, 2)
    End If
    For Each vAlt In Split(sText, "|")
        pvBuildFilter = pvJoinOr(pvBuildFilter, pvBuildAltFilter(Trim$(vAlt), vFields, UseMatch))
    Next
End Function

'--- a word starting with * gives Field LIKE '*aaa*' OR Field LIKE '*bbb*', else with UseMatch the words become
'--- FTS prefixes as in Field LIKE 'MATCH(aaa* bbb*)' (AND, OR and NOT stay operators), else Field LIKE 'aaa bbb*'
Private Function pvBuildAltFilter(sText As String, vFields As Variant, ByVal UseMatch As Boolean) As String
    Dim vWord           As Variant
    Dim bContains       As Boolean
    Dim sTerm           As String
    Dim vField          As Variant
    Dim sQuery          As String

    If LenB(sText) = 0 Then
        Exit Function
    End If
    For Each vWord In Split(sText, " ")
        If Left$(vWord, 1) = "*" Then
            bContains = True
        End If
    Next
    If bContains Then
        For Each vWord In Split(sText, " ")
            sTerm = vWord
            Do While Left$(sTerm, 1) = "*"
                sTerm = Mid$(sTerm, 2)
            Loop
            Do While Right$(sTerm, 1) = "*"
                sTerm = Left$(sTerm, Len(sTerm) - 1)
            Loop
            If LenB(sTerm) <> 0 Then
                For Each vField In vFields
                    pvBuildAltFilter = pvJoinOr(pvBuildAltFilter, vField & " LIKE '*" & Replace(sTerm, "'", "''") & "*'")
                Next
            End If
        Next
    ElseIf UseMatch Then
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
                sQuery = sQuery & IIf(LenB(sQuery) <> 0, " ", vbNullString) & sTerm
            End If
        Next
        For Each vField In vFields
            pvBuildAltFilter = pvJoinOr(pvBuildAltFilter, vField & " LIKE 'MATCH(" & Replace(sQuery, "'", "''") & ")'")
        Next
    Else
        For Each vField In vFields
            pvBuildAltFilter = pvJoinOr(pvBuildAltFilter, vField & " LIKE '" & Replace(sText, "'", "''") & "*'")
        Next
    End If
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
'--- Name inversions between neighbour rows in the first lRows rows of the grid, 0 when it is sorted
Private Function pvCountUnsorted(ByVal lRows As Long) As Long
    Dim oRs             As ADODB.Recordset
    Dim lRow            As Long
    Dim sName           As String
    Dim sPrev           As String

    Set oRs = m_oBound.Clone(adLockReadOnly)
    If lRows > geList.RowCount Then
        lRows = geList.RowCount
    End If
    For lRow = 1 To lRows
        oRs.Bookmark = geList.RowBookmark(lRow)
        sName = oRs.Fields(STR_FIELD_NAME).Value & vbNullString
        If lRow > 1 Then
            If StrComp(sPrev, sName, vbTextCompare) > 0 Then
                pvCountUnsorted = pvCountUnsorted + 1
            End If
        End If
        sPrev = sName
    Next
End Function

Private Function pvGetCursorName() As String
    If optServer.Value Then
        pvGetCursorName = "server"
    Else
        pvGetCursorName = "client"
    End If
End Function

Private Function pvGetTimer() As Double
    Dim cyCounter       As Currency
    Dim cyFrequency     As Currency

    Call QueryPerformanceCounter(cyCounter)
    Call QueryPerformanceFrequency(cyFrequency)
    pvGetTimer = cyCounter / cyFrequency
End Function

Private Function pvFormatSeconds(ByVal dblSeconds As Double) As String
    pvFormatSeconds = Format$(dblSeconds, "0.000") & " s"
End Function

Private Sub pvLog(sText As String)
    Dim lFile           As Long

    Debug.Print sText
    If LenB(m_sLogFile) = 0 Then
        Exit Sub
    End If
    lFile = FreeFile
    Open m_sLogFile For Append As #lFile
    Print #lFile, sText
    Close #lFile
End Sub

Private Sub pvShowError(sFunction As String)
    Dim sMessage        As String

    sMessage = "Error in " & sFunction & ": &H" & Hex$(Err.Number) & " " & Err.Description
    labStatus.Caption = sMessage
    pvLog sMessage
End Sub

'=========================================================================
' Control events
'=========================================================================

Private Sub cmdLoad_Click()
    pvLoad
End Sub

Private Sub txtFilter_Change()
    If m_bAuto Then
        Exit Sub
    End If
    pvApplyFilter
End Sub

Private Sub txtFilter_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyDown And Not m_oBound Is Nothing Then
        geList.SetFocus
    End If
End Sub


Private Sub chkAllColumns_Click()
    If m_bAuto Then
        Exit Sub
    End If
    pvApplyColumnOptions
End Sub

Private Sub chkGroup_Click()
    If m_bAuto Then
        Exit Sub
    End If
    pvApplyColumnOptions
End Sub

'=========================================================================
' Base class events
'=========================================================================

Private Sub Form_Activate()
    If m_bAuto Or Not m_oList Is Nothing Then
        Exit Sub
    End If
    pvLoad
End Sub

Private Sub Form_Resize()
    Dim sngTop          As Single
    Dim sngWidth        As Single
    Dim sngHeight       As Single

    If WindowState = vbMinimized Then
        Exit Sub
    End If
    sngTop = txtFilter.Top + txtFilter.Height + LNG_MARGIN
    sngWidth = ScaleWidth - 2 * LNG_MARGIN
    sngHeight = ScaleHeight - sngTop - labStatus.Height - 2 * LNG_MARGIN
    If sngWidth < 0 Then
        sngWidth = 0
    End If
    If sngHeight < 0 Then
        sngHeight = 0
    End If
    geList.Move LNG_MARGIN, sngTop, sngWidth, sngHeight
    labStatus.Move LNG_MARGIN, sngTop + sngHeight + LNG_MARGIN, sngWidth
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set geList.ADORecordset = Nothing
    Set m_oBound = Nothing
    Set m_oList = Nothing
    Set m_oConn = Nothing
    Set m_oFactory = Nothing
End Sub
