VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmInvDocs
   Caption         =   "OledbSqlite - GridEX Sales documents"
   ClientHeight    =   7200
   ClientLeft      =   60
   ClientTop       =   408
   ClientWidth     =   12600
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   7200
   ScaleWidth      =   12600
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
      Left            =   4920
      TabIndex        =   4
      Top             =   84
      Width           =   900
   End
   Begin VB.OptionButton optServer
      Caption         =   "Server"
      Height          =   312
      Left            =   4020
      TabIndex        =   3
      Top             =   84
      Value           =   -1  'True
      Width           =   900
   End
   Begin VB.CheckBox chkAllColumns
      Caption         =   "All columns"
      Height          =   312
      Left            =   5940
      TabIndex        =   5
      Top             =   84
      Width           =   1500
   End
   Begin VB.CheckBox chkGroup
      Caption         =   "Grouping"
      Height          =   312
      Left            =   7500
      TabIndex        =   6
      Top             =   84
      Value           =   1  'Checked
      Width           =   1260
   End
   Begin VB.CommandButton cmdLoad
      Caption         =   "Load"
      Default         =   -1  'True
      Height          =   336
      Left            =   8880
      TabIndex        =   7
      Top             =   72
      Width           =   1200
   End
   Begin VB.ComboBox cboDb
      Height          =   312
      Left            =   10200
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   84
      Width           =   1000
   End
   Begin VB.ComboBox cboList
      Height          =   312
      Left            =   11280
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   84
      Width           =   1236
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
      GridLineStyle   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      ContScroll      =   -1  'True
      Options         =   8
      RecordsetType   =   3
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   1
      ColumnHeaderHeight=   252
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmInvDocs.frx":0000
      FormatStyle(2)  =   "frmInvDocs.frx":015C
      FormatStyle(3)  =   "frmInvDocs.frx":020C
      FormatStyle(4)  =   "frmInvDocs.frx":02C0
      FormatStyle(5)  =   "frmInvDocs.frx":0398
      FormatStyle(6)  =   "frmInvDocs.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmInvDocs.frx":0530
   End
   Begin VB.Timer tmrSwitch
      Enabled         =   0   'False
      Interval        =   1
      Left            =   11280
      Top             =   6600
   End
   Begin VB.Label labStatus
      Height          =   252
      Left            =   84
      TabIndex        =   2
      Top             =   6600
      Width           =   11832
   End
   Begin VB.Label labFilter
      Caption         =   "Filter:"
      Height          =   252
      Left            =   84
      TabIndex        =   0
      Top             =   120
      Width           =   780
   End
End
Attribute VB_Name = "frmInvDocs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=========================================================================
'
' OledbSqlite
' Measures loading GridEX with the sales documents list (columns as in
' Dreem's ctxInvDocuments) and the quick filter by contragent and doc. No.
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "frmInvDocs"

'=========================================================================
' API
'=========================================================================

Private Declare Function IsWindowVisible Lib "user32" (ByVal hWnd As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_TABLE_NAME            As String = "documents"
Private Const STR_FIELD_ID              As String = "ID"
Private Const STR_FIELD_NAME            As String = "CgName"
Private Const STR_FIELD_CODE            As String = "DocNo"
Private Const STR_FIELD_CHECKSUM        As String = "CgCode"
Private Const STR_FIELD_GROUP           As String = "OwnPrsRespName"
Private Const STR_FIELD_TYPE            As String = "DocTypeCode"
Private Const STR_FIELD_DATE            As String = "DocDate"
Private Const STR_TAG_VISIBLE           As String = "visible"
Private Const STR_FORMAT_SUM            As String = "#,##0.00"
Private Const STR_FORMAT_QTY            As String = "#,##0.000"
Private Const STR_FORMAT_PRC            As String = "0.0"
Private Const LNG_MARGIN                As Long = 84

Private m_oFactory                  As cSqliteFactory
Private m_sDbFile                   As String
Private m_sLogFile                  As String
Private m_lCacheSizeMB              As Long
Private m_bAuto                     As Boolean
Private m_oConn                     As ADODB.Connection
Private m_oList                     As ADODB.Recordset
Private m_oBound                    As ADODB.Recordset
Private m_sLoadStatus               As String

'=========================================================================
' Methods
'=========================================================================

'--- Filter is the quick filter text the first load applies
Friend Sub frInit(sDbFile As String, sLogFile As String, Optional ByVal CacheSizeMB As Long, Optional Filter As String)
    Dim lIdx            As Long

    m_sDbFile = sDbFile
    m_sLogFile = sLogFile
    m_lCacheSizeMB = CacheSizeMB
    If LenB(m_sLogFile) <> 0 Then
        If LenB(Dir$(m_sLogFile)) <> 0 Then
            Kill m_sLogFile
        End If
    End If
    Set m_oFactory = New cSqliteFactory
    cboDb.AddItem STR_DB_FIRST
    cboDb.AddItem STR_DB_SECOND
    For lIdx = 0 To cboDb.ListCount - 1
        If StrComp(GetDbFile(cboDb.List(lIdx)), m_sDbFile, vbTextCompare) = 0 Then
            cboDb.ListIndex = lIdx
        End If
    Next
    cboList.AddItem STR_LIST_CG
    cboList.AddItem STR_LIST_INVDOCS
    cboList.ListIndex = 1
    labStatus.Caption = m_sDbFile
    txtFilter.Text = Filter
End Sub

'--- loads both cursor locations (only server with ServerOnly) and runs a few quick filters, timings go to the log
Friend Sub frRunAuto(Optional ByVal ServerOnly As Boolean)
    Const FUNC_NAME     As String = "frRunAuto"
    Dim vServer         As Variant
    Dim vText           As Variant

    On Error GoTo EH
    m_bAuto = True
    '--- the timings are taken without the groups and sort keys the form opens with
    geList.Groups.Clear
    geList.SortKeys.Clear
    chkGroup.Value = vbUnchecked
    geList.GroupByBoxVisible = False
    Show
    DoEvents
    pvLog "window visible " & (IsWindowVisible(hWnd) <> 0)
    For Each vServer In IIf(ServerOnly, Array(True), Array(False, True))
        optServer.Value = vServer
        optClient.Value = Not vServer
        pvLoad
        For Each vText In Array("а", "ал", "ООД", "E1", "/E19", "/*19", "/E1*", "E1|19", "/E19|*11*", "ет|ал", "ет ал", "ет OR ал", "*ет ал")
            txtFilter.Text = vText
            pvApplyFilter
            DoEvents
        Next
        txtFilter.Text = vbNullString
        pvApplyFilter
        pvMeasureSort vbNullString
        pvMeasureSort STR_FIELD_DATE & " DESC"
        pvMeasureSort STR_FIELD_TYPE & ", " & STR_FIELD_CODE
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
    '--- the grid paints once when the rows, groups and scroll position are in place
    geList.Redraw = False
    pvUnbindGrid
    Set m_oList = Nothing
    If m_oConn Is Nothing Then
        dblStart = GetTimer()
        Set m_oConn = m_oFactory.SqliteOpenConnection("Data Source=""" & m_sDbFile & """" & IIf(m_lCacheSizeMB > 0, ";CacheSizeMB=" & m_lCacheSizeMB, vbNullString))
        pvLog "connect " & FormatSeconds(GetTimer() - dblStart)
    End If
    '--- open
    dblStart = GetTimer()
    Set m_oList = New ADODB.Recordset
    If optServer.Value Then
        m_oList.CursorLocation = adUseServer
        m_oList.Open STR_TABLE_NAME, m_oConn, adOpenKeyset, adLockOptimistic, adCmdTableDirect
    Else
        m_oList.CursorLocation = adUseClient
        m_oList.Open "SELECT * FROM " & STR_TABLE_NAME, m_oConn, adOpenStatic, adLockBatchOptimistic, adCmdText
    End If
    dblOpen = GetTimer() - dblStart
    '--- the server cursor writes each edited row on Update, the client one would keep edits until an UpdateBatch
    geList.AllowEdit = optServer.Value
    '--- bind
    dblStart = GetTimer()
    pvBindGrid m_oList
    dblBind = GetTimer() - dblStart
    m_sLoadStatus = pvGetCursorName() & ": " & m_oList.RecordCount & " rows, open " & FormatSeconds(dblOpen) & ", bind " & FormatSeconds(dblBind) & ", grid rows " & geList.RowCount
    labStatus.Caption = m_sLoadStatus
    pvLog m_sLoadStatus
    If LenB(Trim$(txtFilter.Text)) <> 0 Then
        pvApplyFilter
    End If
QH:
    geList.Redraw = True
    Screen.MousePointer = vbDefault
    Exit Sub
EH:
    pvShowError FUNC_NAME
    Resume QH
End Sub

'--- filters a clone of the list and rebinds the grid as Dreem's quick filter does
Private Sub pvApplyFilter()
    Const FUNC_NAME     As String = "pvApplyFilter"
    Dim bRedraw         As Boolean
    Dim lAbove          As Long
    Dim sId             As String
    Dim sFilter         As String
    Dim dblStart        As Double
    Dim oRs             As ADODB.Recordset
    Dim dblFilter       As Double
    Dim vBookmark       As Variant
    Dim lLeftCol        As Long
    Dim dblBind         As Double
    Dim lRow            As Long
    Dim sStatus         As String

    On Error GoTo EH
    If m_oList Is Nothing Then
        Exit Sub
    End If
    Screen.MousePointer = vbHourglass
    bRedraw = geList.Redraw
    geList.Redraw = False
    sId = pvGetCurrentId(lAbove)
    sFilter = BuildQuickFilter(txtFilter.Text, Array(STR_FIELD_NAME, STR_FIELD_CODE), STR_FIELD_CODE, UseMatch:=optServer.Value)
    dblStart = GetTimer()
    If LenB(sFilter) = 0 Then
        Set oRs = m_oList
    Else
        Set oRs = m_oList.Clone()
        oRs.Filter = sFilter
    End If
    dblFilter = GetTimer() - dblStart
    '--- the current row stays current with as many rows above it when the filter keeps it
    If LenB(sId) <> 0 And Not (oRs.BOF And oRs.EOF) Then
        oRs.Find STR_FIELD_ID & " = '" & Replace(sId, "'", "''") & "'", Start:=adBookmarkFirst
        If Not oRs.EOF Then
            vBookmark = oRs.Bookmark
        End If
        oRs.MoveFirst
    End If
    dblStart = GetTimer()
    '--- the grid scrolls back to the first column on a rebind
    lLeftCol = geList.LeftCol
    pvBindGrid oRs
    If lLeftCol > 0 And lLeftCol <= geList.Columns.Count Then
        geList.LeftCol = lLeftCol
    End If
    If Not IsEmpty(vBookmark) Then
        geList.MoveToBookmark vBookmark
        lRow = geList.Row - lAbove
        If lRow < 1 Then
            lRow = 1
        End If
        geList.FirstItem = lRow
    End If
    dblBind = GetTimer() - dblStart
    sStatus = pvGetCursorName() & " filter '" & txtFilter.Text & "': " & _
        oRs.RecordCount & " rows, filter " & FormatSeconds(dblFilter) & ", bind " & FormatSeconds(dblBind) & ", grid rows " & geList.RowCount & ", Filter = " & IIf(LenB(sFilter) <> 0, sFilter, "(none)")
    labStatus.Caption = m_sLoadStatus & " | " & sStatus
    pvLog sStatus
QH:
    geList.Redraw = bRedraw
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
    geList.Redraw = False
    Set oRs = m_oBound
    dblStart = GetTimer()
    pvBindGrid oRs
    sStatus = pvGetCursorName() & " rebind " & sReason & ": bind " & FormatSeconds(GetTimer() - dblStart) & ", grid rows " & geList.RowCount
    labStatus.Caption = m_sLoadStatus & " | " & sStatus
    pvLog sStatus
QH:
    geList.Redraw = True
    Screen.MousePointer = vbDefault
    Exit Sub
EH:
    pvShowError FUNC_NAME
    Resume QH
End Sub

'--- sorts a clone of the list by rs.Sort (the client cursor cannot sort TEXT columns as CgName) and reads it through,
'--- the checksum of the contragent codes compares the orders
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
    dblStart = GetTimer()
    Set oRs = m_oList.Clone(adLockReadOnly)
    oRs.Sort = sSort
    dblSort = GetTimer() - dblStart
    dblStart = GetTimer()
    Set oField = oRs.Fields(STR_FIELD_CHECKSUM)
    Do While Not oRs.EOF
        lCount = lCount + 1
        dblSum = dblSum + lCount * Val("0" & oField.Value)
        oRs.MoveNext
    Loop
    pvLog pvGetCursorName() & " sort '" & sSort & "': sort " & FormatSeconds(dblSort) & ", read " & lCount & " rows " & _
        FormatSeconds(GetTimer() - dblStart) & ", checksum " & dblSum
QH:
    Screen.MousePointer = vbDefault
    Exit Sub
EH:
    pvShowError FUNC_NAME
    Resume QH
End Sub

'--- ID of the current record of the grid and the number of rows shown above it, empty on a group row
Private Function pvGetCurrentId(lAbove As Long) As String
    Dim lRow            As Long
    Dim oRs             As ADODB.Recordset

    lAbove = 0
    If m_oBound Is Nothing Then
        Exit Function
    End If
    lRow = geList.Row
    If lRow < 1 Then
        Exit Function
    End If
    If geList.IsGroupItem(lRow) Then
        Exit Function
    End If
    Set oRs = m_oBound.Clone(adLockReadOnly)
    oRs.Bookmark = geList.RowBookmark(geList.RowIndex(lRow))
    pvGetCurrentId = oRs.Fields(STR_FIELD_ID).Value & vbNullString
    lAbove = lRow - geList.FirstItem
    If lAbove < 0 Then
        lAbove = 0
    End If
End Function

'--- releases the bound recordset, the columns, groups and sort keys stay for the next pvBindGrid
Private Sub pvUnbindGrid()
    With geList
        .HoldSortSettings = True
        .HoldFields
        Set .ADORecordset = Nothing
    End With
    Set m_oBound = Nothing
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
        '--- grouping scrolls the current row to the top, the header of its group stays above it
        If .Groups.Count > 0 Then
            .FirstItem = 1
        End If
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

'--- columns, widths and captions from Dreem's ctxInvDocuments, LoginNames is not in the result of usp_inv_Get_Documents
Private Sub pvInitColumns()
    With geList
        .Columns.Clear
        .SortKeys.Clear
        .Groups.Clear
    End With
    pvAddColumn "State", 300, "Състояние", Visible:=True, Numeric:=True
    pvAddColumn "SecurityLevel", 300, "Поверителност"
    pvAddColumn "FetchCount", 300, "Уеб статус", Numeric:=True
    pvAddColumn "DocStatusText", 1000, "Статус"
    pvAddColumn "DocTypeCode", 800, "Док. тип", Visible:=True
    pvAddColumn "VatReasonName", 2000, "Основание за прилагане"
    pvAddColumn "DocNo", 1000, "Док. No.", Visible:=True
    pvAddColumn "UniqueSaleNo", 2100, "УНП"
    pvAddColumn "DocDate", 1000, "Док. дата", Visible:=True, DateSort:=True
    pvAddColumn "DocWeek", 800, "Седмица", DateSort:=True
    pvAddColumn "DocMonth", 800, "Месец", DateSort:=True, Format:="mm.yyyy"
    pvAddColumn "DocYear", 800, "Година", DateSort:=True, Format:="yyyy"
    pvAddColumn "TaxDate", 1000, "Дата на дан. събитие", DateSort:=True
    pvAddColumn "CnDnReason", 2000, "Основание за известие"
    pvAddColumn "CnDnLnkDocs", 2000, "Известие към документи"
    pvAddColumn "CgCode", 1000, "Код контрагент", Numeric:=True
    pvAddColumn "CgName", 2000, "Контрагент", Visible:=True
    pvAddColumn "CgDepName", 2000, "Обект контрагент"
    pvAddColumn "CgTaxNo", 1000, "ДДС No."
    pvAddColumn "CgBulstat", 1000, "Ид. No."
    pvAddColumn "CgAddress", 2000, "Адрес"
    pvAddColumn "CgPrsReceiveName", 2000, "Получил"
    pvAddColumn "CgDimValue", 2000, "Дименсия"
    pvAddColumn "NomCgCity", 2000, "Град/населено място на контрагент"
    pvAddColumn "NomCgPhone", 1000, "Телефони на контрагент"
    pvAddColumn "ContactName", 2000, "Персона за контакт"
    pvAddColumn "ContactPhone", 1000, "Телефони на персона за контакт"
    pvAddColumn "OwnDepName", 2000, "Обект потребител"
    pvAddColumn "OwnPrsCreatorName", 2000, "Съставил"
    pvAddColumn "OwnPrsRespName", 2000, "Търговец"
    pvAddColumn "TotalSum", 800, "Стойност с ТО", Visible:=True, Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_SUM
    pvAddColumn "TotalDiscount", 800, "Отстъпка", Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_SUM
    pvAddColumn "TotalVat", 800, "ДДС", Visible:=True, Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_SUM
    pvAddColumn "TotalWithVat", 800, "Стойност с ДДС", Visible:=True, Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_SUM
    pvAddColumn "CurrencyTotalSum", 800, "Ст-ст във валута", Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_SUM
    pvAddColumn "CurrencyCode", 600, "Валута"
    pvAddColumn "Rate", 600, "Курс", Numeric:=True, RightAlign:=True
    pvAddColumn "TotalWeightBruto", 800, "Общо бруто тегло", Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_QTY
    pvAddColumn "TotalVolumeBruto", 800, "Общо бруто обем", Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_QTY
    pvAddColumn "TotalWeightNeto", 800, "Общо нето тегло", Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_QTY
    pvAddColumn "TotalUnitCases", 800, "Общо СОЕ", Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_QTY
    pvAddColumn "ConsumePrc", 600, "СД%", Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_PRC
    pvAddColumn "ConsumeInPeriod", 800, "СД в периода", Numeric:=True
    pvAddColumn "LnkPrc", 600, "Фактурирано%", Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_PRC
    pvAddColumn "LnkInPeriod", 800, "Фактурирано в периода", Numeric:=True
    pvAddColumn "SrcPrc", 600, "ДП%", Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_PRC
    pvAddColumn "SrcInPeriod", 800, "ДП в периода", Numeric:=True
    pvAddColumn "PaidSum", 800, "Платено", Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_SUM
    pvAddColumn "PaidPeriodSum", 800, "Платено в периода", Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_SUM
    pvAddColumn "PrihvPeriodSum", 800, "Прихванато в периода", Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_SUM
    pvAddColumn "RestSum", 800, "Остатък", Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_SUM
    pvAddColumn "PaidCurrencySum", 800, "Платено във валута", Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_SUM
    pvAddColumn "PaidCurrencyPeriodSum", 800, "Платено в периода във валута", Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_SUM
    pvAddColumn "PrihvCurrencyPeriodSum", 800, "Прихванато в периода във валута", Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_SUM
    pvAddColumn "RestCurrencySum", 800, "Остатък във валута", Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_SUM
    pvAddColumn "PmtLastDate", 1000, "Последно плащане в периода", DateSort:=True
    pvAddColumn "PmtCashDesks", 2000, "Портфейли на плащания в периода"
    pvAddColumn "AccOperNo", 1000, "Счетоводен док."
    pvAddColumn "DeliveryDate", 1000, "Дата на доставка", DateSort:=True
    pvAddColumn "DeliveryHourName", 800, "Час на доставка"
    pvAddColumn "CgCountryCode", 600, "Код на държава"
    pvAddColumn "CgCountryName", 2000, "Държава"
    pvAddColumn "CgCityName", 2000, "Град/населено място"
    pvAddColumn "CgPostalCode", 800, "Пощенски код"
    pvAddColumn "CgDeliveryAddress", 2000, "Адрес на доставка"
    pvAddColumn "CgDeliveryGps", 1000, "GPS координати на адрес на доставка"
    pvAddColumn "CgPhone", 1000, "Телефон"
    pvAddColumn "CgEmail", 1000, "Ел. поща"
    pvAddColumn "ShipmentDate", 1000, "Дата на експедиция", DateSort:=True
    pvAddColumn "TermsOfDeliveryCode", 800, "Условия на доставка: Код"
    pvAddColumn "TermsOfDeliveryName", 2000, "Условия на доставка: Име"
    pvAddColumn "TransportTypeName", 1000, "Вид транспорт"
    pvAddColumn "TransportCgName", 2000, "Транспорт"
    pvAddColumn "TransportPrsName", 2000, "Шофьор"
    pvAddColumn "TransportSecPrsName", 2000, "Втори шофьор"
    pvAddColumn "BillOfLading", 1000, "Товарителница"
    pvAddColumn "TransportCgStoreName", 2000, "Място на товарене"
    pvAddColumn "TransportVehicleName", 1000, "Транспортно средство"
    pvAddColumn "TransportGroupage", 2000, "Групаж"
    pvAddColumn "TransportContainerNumbers", 2000, "Номера на контейнери"
    pvAddColumn "PaymentDate", 1000, "Падеж плащане", DateSort:=True
    pvAddColumn "WayOfPayment", 1000, "Начин на плащане", Numeric:=True
    pvAddColumn "ReceiptNo", 1000, "ФБ: Номер"
    pvAddColumn "ReceiptDate", 1600, "ФБ: Дата/час"
    pvAddColumn "FiscalMemoryNo", 1000, "ФБ: Фискална памет на ФУ"
    pvAddColumn "PosCashDesk", 1000, "POS терминал"
    pvAddColumn "PmtTransactionCode", 1000, "Код на транзакция"
    pvAddColumn "PmtCgName", 2000, "Система за online плащания"
    pvAddColumn "PackingDate", 1000, "Дата на събиране", DateSort:=True
    pvAddColumn "CgStoreName", 1000, "Склад изписване"
    pvAddColumn "Validation", 1000, "Валидиране"
    pvAddColumn "PackagesCount", 800, "Брой валидирани пакети", Numeric:=True, RightAlign:=True
    pvAddColumn "PackagesWeightBruto", 800, "Тегло валидирани пакети", Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_QTY
    pvAddColumn "RequiredInvDoc", 1000, "Данъчен документ"
    pvAddColumn "IsRetail", 600, "Ритейл цени", CheckBox:=True
    pvAddColumn "IsVatIncluded", 600, "ДДС вкл. в цената", CheckBox:=True
    pvAddColumn "IsExistsReserved", 600, "Запазени количества", CheckBox:=True
    pvAddColumn "SupplOrderNo", 1000, "Поръчка No."
    pvAddColumn "SupplOrderDate", 1000, "Поръчка дата", DateSort:=True
    pvAddColumn "RecvAdviceNo", 1000, "Протокол No."
    pvAddColumn "RecvAdviceDate", 1000, "Протокол дата", DateSort:=True
    pvAddColumn "TransportCgConsignorName", 2000, "Изпращач"
    pvAddColumn "TransportCgRecipientName", 2000, "Получател"
    pvAddColumn "TransportPacksNum", 600, "Брой пакети", Numeric:=True, RightAlign:=True
    pvAddColumn "TransportWeightBruto", 800, "Бруто тегло", Numeric:=True, RightAlign:=True, Format:=STR_FORMAT_QTY
    pvAddColumn "DeliveryActualDate", 1000, "Дата на предаване", DateSort:=True
    pvAddColumn "MachineName", 2000, "Машина"
    pvAddColumn "FileName", 2000, "Папка"
    pvAddColumn "OwnExtCode", 800, "Собствен код"
    pvAddColumn "SalesChannelName", 2000, "Канал за продажби"
    pvAddColumn "Explanation", 1000, "Пояснение"
    pvAddColumn "ContractNo", 1000, "Договор No."
    pvAddColumn "ExtDocNo", 1000, "Номера на скл.документи за външни системи"
    pvAddColumn "DeliveryStatus", 800, "Статус на доставката", Numeric:=True
    pvAddColumn "FactoringCount", 600, "Брой експорти за факторинг", Numeric:=True, RightAlign:=True
    pvAddColumn "CgTypeName", 1000, "Тип контрагент"
    pvAddColumn "TransportDocNo", 600, "No по маршрут", Numeric:=True, RightAlign:=True
    '--- value lists of Dreem's ctxInvDocuments (AddDocStateColumn, AddSecurityLevelColumn and AddValueListArray)
    With geList.Columns
        AddValueList .Item("State"), "#UNKNOWN#|Редакция|Приключен|Анулиран"
        AddValueList .Item("SecurityLevel"), "Няма|Цени|Документи|Цени и документи", StartIdx:=1
        .Item("SecurityLevel").ValueList.Add 0, "(Няма)"
        AddValueList .Item("FetchCount"), "Непубликуван|Публикуван|Получен"
        AddValueList .Item("ConsumeInPeriod"), "Липсва отметка за СД%|Неопределен период|Липсва СД|Не|Да"
        AddValueList .Item("LnkInPeriod"), "Липсва отметка за Фактурирано%|Неопределен период|Липсва фактурирано|Не|Да"
        AddValueList .Item("SrcInPeriod"), "Липсва отметка за ДП%|Неопределен период|Липсва ДП|Не|Да"
        AddValueList .Item("WayOfPayment"), "1|В брой|2|По банков път|3|С карта|4|Наложен платеж|6|Online плащане|7|По договор|8|Пощенски паричен превод", Pairs:=True
        AddValueList .Item("RequiredInvDoc"), "Няма|Фактура|Отчет за продажби"
        AddValueList .Item("DeliveryStatus"), "1|Натоварена|2|Доставена|3|Върната", Pairs:=True
    End With
    With geList
        .GroupByBoxVisible = (chkGroup.Value = vbChecked)
        '--- the form opens grouped by doc. type with the latest documents first, loads keep the groups and sort keys of the user
        .Groups.Add .Columns(STR_FIELD_TYPE).Index, jgexSortAscending
        .SortKeys.Add .Columns(STR_FIELD_DATE).Index, jgexSortDescending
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
            Optional ByVal DateSort As Boolean, _
            Optional Format As String)
    Dim oCol            As JSColumn

    '--- cells edit when AllowEdit is on, that is on the server cursor
    If CheckBox Then
        Set oCol = geList.Columns.Add(sCaption, jgexCheckBox, jgexEditCheckBox, sField)
    Else
        Set oCol = geList.Columns.Add(sCaption, jgexText, jgexEditTextBox, sField)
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
        ElseIf DateSort Then
            .SortType = jgexSortTypeDateTime
        End If
        If RightAlign Then
            .TextAlignment = jgexAlignRight
        End If
        If LenB(Format) <> 0 Then
            .Format = Format
        End If
    End With
End Sub

Private Function pvGetCursorName() As String
    If optServer.Value Then
        pvGetCursorName = "server"
    Else
        pvGetCursorName = "client"
    End If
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

Private Sub cboDb_Click()
    Dim sDbFile         As String

    sDbFile = GetDbFile(cboDb.Text)
    If m_bAuto Or StrComp(sDbFile, m_sDbFile, vbTextCompare) = 0 Then
        Exit Sub
    End If
    '--- the list is loaded again from a new connection to the other database
    m_sDbFile = sDbFile
    pvUnbindGrid
    Set m_oList = Nothing
    Set m_oConn = Nothing
    pvLoad
End Sub

Private Sub cboList_Click()
    If m_bAuto Or cboList.Text = STR_LIST_INVDOCS Then
        Exit Sub
    End If
    '--- unloading the form inside the click of its combo kills the process, the switch runs after the click
    tmrSwitch.Enabled = True
End Sub

Private Sub tmrSwitch_Timer()
    Dim oForm           As frmGridTest

    tmrSwitch.Enabled = False
    '--- the other list opens in a new form on the same database in place of this one
    Set oForm = New frmGridTest
    oForm.frInit m_sDbFile, vbNullString, CacheSizeMB:=m_lCacheSizeMB
    If WindowState = vbNormal Then
        oForm.Move Left, Top, Width, Height
    End If
    oForm.WindowState = WindowState
    oForm.Show
    Unload Me
End Sub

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

Private Sub Form_Load()
    ApplyIconFont Me
    pvInitColumns
End Sub

Private Sub Form_Activate()
    If m_bAuto Or Not m_oList Is Nothing Then
        Exit Sub
    End If
    pvLoad
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF11 And Shift = 0 Then
        KeyCode = 0
        txtFilter.Text = vbNullString
        txtFilter.SetFocus
    End If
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
