VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cOsqDataSource"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=========================================================================
'
' OledbSqlite
' OLE DB data source object: owns the sqlite3 connection handle
'
' Initialize opens DBPROP_INIT_DATASOURCE with the options of the provider
' string (Mode, Cache Size, Temp Directory, Cursor Cache Rows, Busy Timeout,
' Text Column Size, Journal Mode, Page Size, Synchronous, Locking Mode,
' Foreign Keys, DateTime Format, Binary GUID, Integer As BigInt) through SqliteOpen,
' which also registers the osq_sortkey, osq_guid and osq_guid_str
' functions. Mode=ReadWrite opens without SQLITE_OPEN_CREATE. The main
' page cache gets Cache Size MB and the on-disk temp store (view
' snapshots, temp FTS indexes) a fifth of it. Journal Mode applies to
' read/write connections only, else the file keeps its mode. Page Size
' applies to a new (empty) file only, 8192 by default with RC6 Compat as in
' RC6, not with Password whose format sets it; the other PRAGMAs only when given. frValueFlags carries the value formats to
' the rowsets, commands and views.
' hDB=<sqlite3*> shares an open connection instead (another cn's
' Database Handle property or a handle of the same SQLite library, any thread):
' file name and read-only come from the handle, the PRAGMA options apply
' only when given, the handle closes with the last data source on it and
' never when another library opened it (SqliteAddRef/SqliteClose).
' RC6 Compat=True adds the collations and SQL functions of RC6 (mdOsqRc6) to
' a handle SqliteOpen made, never to a shared one. A data source sharing the
' handle of an RC6 Compat one is RC6 Compat too (SqliteGetHandleFlags).
'
' DBINIT properties stay writable after Initialize, ADO sets the timeout
' and OLE DB services on a wrapped connection. IDBInfo returns SQLite's
' keywords and the quoting literals. IPersist.GetClassID returns the
' provider's CLSID, which ADO creates through RegisterProviderClass for
' cn.Provider and cn.ConnectionString. The full-text indexes of the connection (cOsqFts) live here.
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "cOsqDataSource"

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_KEYWORDS              As String = "ABORT,ANALYZE,ATTACH,AUTOINCREMENT,CONFLICT,DATABASE,DETACH,EXCLUSIVE,EXPLAIN,FAIL,GLOB," & _
                                            "IF,IGNORE,INDEXED,INSTEAD,ISNULL,LIMIT,NOTNULL,OFFSET,PLAN,PRAGMA,QUERY,RAISE,RECURSIVE,REGEXP," & _
                                            "REINDEX,RELEASE,RENAME,REPLACE,ROW,SAVEPOINT,TEMP,VACUUM,VIRTUAL,WITHOUT"
Private Const DEF_CACHE_SIZE_MB         As Long = 100
Private Const LNG_TEMP_CACHE_PERCENT    As Long = 20
Private Const DEF_CURSOR_CACHE_ROWS     As Long = 1000
Private Const DEF_BUSY_TIMEOUT_MS       As Long = 5000
Private Const STR_JOURNAL_MODES         As String = "|DELETE|TRUNCATE|PERSIST|MEMORY|WAL|OFF|"
Private Const STR_SYNCHRONOUS_MODES     As String = "|OFF|NORMAL|FULL|EXTRA|"
Private Const STR_LOCKING_MODES         As String = "|NORMAL|EXCLUSIVE|"
Private Const DEF_RC6_PAGE_SIZE         As Long = 8192


Private m_lHeaderPtr                As LongPtr
Private m_oProps                    As cOsqProperties
Private m_hDb                       As LongPtr
Private m_lSessions                 As Long
Private m_lCacheSizeMB              As Long
Private m_sTempDirectory            As String
Private m_lCursorCacheRows          As Long
Private m_lBusyTimeoutMs            As Long
Private m_lTextColumnSize           As Long
Private m_sJournalMode              As String
Private m_lPageSize                 As Long
Private m_sSynchronous              As String
Private m_sLockingMode              As String
Private m_sForeignKeys              As String
Private m_bNoCreate                 As Boolean
Private m_bIntegerAsBigInt          As Boolean
Private m_bBinaryGuid               As Boolean
Private m_eDateFormat               As UcsOsqValueFlags
Private m_oFts                      As cOsqFts
Private m_bSharedDb                 As Boolean
Private m_hSharedDb                 As LongPtr
Private m_bRc6Compat                As Boolean
Private m_eRegexpEngine             As UcsOsqRegexpEngine
Private m_sPassword                 As String
Private m_eEncryption               As UcsOsqCipherFormat


'=========================================================================
' Error management
'=========================================================================

Private Function ComError(sFunction As String) As Long
    ComError = PopComError(PushError, STR_MODULE_NAME, sFunction)
End Function

'=========================================================================
' Properties
'=========================================================================

Friend Property Get frDbHandle() As LongPtr
    frDbHandle = m_hDb
End Property

Friend Property Get frIsInitialized() As Boolean
    frIsInitialized = (m_hDb <> 0)
End Property

Friend Property Get frProps() As cOsqProperties
    Set frProps = m_oProps
End Property

Friend Property Get frCursorCacheRows() As Long
    frCursorCacheRows = m_lCursorCacheRows
End Property

Friend Property Get frTextColumnSize() As Long
    frTextColumnSize = m_lTextColumnSize
End Property

Friend Property Get frRc6Compat() As Boolean
    frRc6Compat = m_bRc6Compat
End Property

Friend Property Get frIntegerAsBigInt() As Boolean
    frIntegerAsBigInt = m_bIntegerAsBigInt
End Property

'--- how values are read and written: RC6's number columns, GUID text (Binary GUID=False) and the DateTime Format
Friend Property Get frValueFlags() As UcsOsqValueFlags
    If m_bRc6Compat Then
        frValueFlags = ucsVflRc6Compat
    End If
    If Not m_bBinaryGuid Then
        frValueFlags = frValueFlags Or ucsVflTextGuid
    End If
    frValueFlags = frValueFlags Or m_eDateFormat
End Property

Friend Property Get frIsReadOnly() As Boolean
    frIsReadOnly = (m_oProps.frValue(ucsPsDbInit, DBPROP_INIT_MODE) And DB_MODE_WRITE) = 0
End Property

Friend Property Get frFts() As cOsqFts
    If m_oFts Is Nothing Then
        Set m_oFts = New cOsqFts
        m_oFts.frInit m_hDb
    End If
    Set frFts = m_oFts
End Property

'=========================================================================
' Methods
'=========================================================================

Friend Function frGetUnknown() As LongPtr
    frGetUnknown = ComGetInterface(m_lHeaderPtr, ucsIfcDBInitialize)
End Function

Friend Sub frSessionClosed()
    m_lSessions = m_lSessions - 1
End Sub

'--- called from Class_Terminate of a rowset so no error handler
Friend Sub frDropFtsIndexes(sTableSql As String)
    If Not m_oFts Is Nothing Then
        m_oFts.frDropIndexes sTableSql
    End If
End Sub

'--- the rowset's snapshot and owned table (empty when none) lose an owner, then the drops a reading statement blocked
'--- before are retried too, called from Class_Terminate of a rowset so no error handler
Friend Sub frReleaseTableOwners(sSnapshotSql As String, sOwnedSql As String)
    If LenB(sSnapshotSql) <> 0 Then
        SqliteReleaseTableOwner m_hDb, sSnapshotSql
    End If
    If LenB(sOwnedSql) <> 0 Then
        SqliteReleaseTableOwner m_hDb, sOwnedSql
    End If
    pvDropUnowned
End Sub

'--- IDBInitialize

Friend Function frInitialize() As Long
    Const FUNC_NAME     As String = "frInitialize"
    Dim sFile           As String
    Dim lResult         As Long

    On Error GoTo EH
    If m_hDb <> 0 Then
        frInitialize = DB_E_ALREADYINITIALIZED
        Exit Function
    End If
    pvParseOptions m_oProps.frValue(ucsPsDbInit, DBPROP_INIT_PROVIDERSTRING) & vbNullString
    If LenB(m_sTempDirectory) <> 0 Then
        SqliteSetTempDirectory m_sTempDirectory
    End If
    If m_bSharedDb Then
        SqliteAddRef m_hSharedDb
        m_hDb = m_hSharedDb
        '--- the handle of an RC6 Compat connection has its collations, so the values follow them as well
        If SqliteGetHandleFlags(m_hDb, ucsHflRc6Compat) Then
            m_bRc6Compat = True
        End If
        sFile = SqliteGetFileName(m_hDb)
        m_oProps.frValue(ucsPsDbInit, DBPROP_INIT_DATASOURCE) = sFile
        If SqliteIsReadOnly(m_hDb) Then
            m_oProps.frValue(ucsPsDbInit, DBPROP_INIT_MODE) = CLng(DB_MODE_READ)
        End If
    Else
        sFile = m_oProps.frValue(ucsPsDbInit, DBPROP_INIT_DATASOURCE) & vbNullString
        m_hDb = SqliteOpen(sFile, frIsReadOnly, NoCreate:=m_bNoCreate, Password:=m_sPassword, Encryption:=m_eEncryption)
        m_sPassword = vbNullString
        If m_bRc6Compat Then
            lResult = Rc6RegisterFunctions(m_hDb)
            If lResult <> SQLITE_OK Then
                On Error GoTo 0
                Err.Raise E_FAIL, , "Cannot register the RC6 functions: " & SqliteGetError(m_hDb, lResult)
            End If
            SqliteSetHandleFlags m_hDb, ucsHflRc6Compat, bValue:=True
        End If
        lResult = SqliteRegisterRegexp(m_hDb, m_eRegexpEngine)
        If lResult <> SQLITE_OK Then
            On Error GoTo 0
            Err.Raise E_FAIL, , "Cannot register regexp: " & SqliteGetError(m_hDb, lResult)
        End If
    End If
    '--- a shared handle keeps its settings unless the connection string has them
    If m_lBusyTimeoutMs >= 0 Then
        Call stub_sqlite3_busy_timeout(m_hDb, m_lBusyTimeoutMs)
    End If
    If LenB(m_sSynchronous) <> 0 Then
        SqliteExec m_hDb, "PRAGMA synchronous = " & m_sSynchronous
    End If
    If LenB(m_sForeignKeys) <> 0 Then
        SqliteExec m_hDb, "PRAGMA foreign_keys = " & m_sForeignKeys
    End If
    If LenB(m_sLockingMode) <> 0 Then
        SqliteExec m_hDb, "PRAGMA locking_mode = " & m_sLockingMode
    End If
    If m_lCacheSizeMB > 0 Then
        SqliteExec m_hDb, "PRAGMA cache_size = " & -m_lCacheSizeMB * 1024& & ";PRAGMA temp.cache_size = " & -m_lCacheSizeMB * 1024& * LNG_TEMP_CACHE_PERCENT \ 100 & ";PRAGMA temp_store = FILE"
    End If
    '--- temp tables, sorts and statement journals of an encrypted database stay off the disk
    If m_eEncryption <> ucsCfmNone Then
        SqliteExec m_hDb, "PRAGMA temp_store = MEMORY"
    End If
    '--- SQLite takes it until page 1 is written, which Journal Mode WAL does as well
    If m_lPageSize > 0 And Not frIsReadOnly Then
        If SqliteQueryValue(m_hDb, "PRAGMA page_count") = 0 Then
            SqliteExec m_hDb, "PRAGMA page_size = " & m_lPageSize
        End If
    End If
    '--- persistent in the file for WAL, a read-only connection keeps the mode of the file
    If LenB(m_sJournalMode) <> 0 And Not frIsReadOnly Then
        TraceLog "    journal_mode " & SqliteQueryValue(m_hDb, "PRAGMA journal_mode = " & m_sJournalMode)
    End If
    With m_oProps
        .frValue(ucsPsDataSourceInfo, DBPROP_DBMSVER) = SqliteGetVersion()
        .frValue(ucsPsDataSourceInfo, DBPROP_DATASOURCENAME) = sFile
        .frValue(ucsPsDataSourceInfo, DBPROP_DATASOURCEREADONLY) = frIsReadOnly
        .frValue(ucsPsOsqDataSourceInfo, DBPROP_OSQ_DBHANDLE) = m_hDb
    End With
    TraceLog "    " & IIf(m_bSharedDb, "shared &H" & Hex$(m_hDb) & " of ", "opened ") & sFile & " (SQLite " & SqliteGetVersion() & ")"
    Exit Function
EH:
    If m_hDb <> 0 Then
        SqliteClose m_hDb
        m_hDb = 0
    End If
    frInitialize = ComError(FUNC_NAME)
End Function

Friend Function frUninitialize() As Long
    If m_lSessions > 0 Then
        frUninitialize = DB_E_OBJECTOPEN
        Exit Function
    End If
    pvCloseDb
End Function

'--- IDBProperties

Friend Function frGetProperties(ByVal lIdSetCount As Long, ByVal lIdSetsPtr As LongPtr, ByVal lSetCountPtr As LongPtr, ByVal lSetsPtr As LongPtr) As Long
    frGetProperties = m_oProps.frGetProperties(lIdSetCount, lIdSetsPtr, lSetCountPtr, lSetsPtr, pvGetSetMask())
End Function

Friend Function frGetPropertyInfo(ByVal lIdSetCount As Long, ByVal lIdSetsPtr As LongPtr, ByVal lInfoSetCountPtr As LongPtr, ByVal lInfoSetsPtr As LongPtr, ByVal lDescBufferPtr As LongPtr) As Long
    Dim eMask           As UcsOsqPropSetMask

    eMask = pvGetSetMask()
    '--- an initialized data source describes the session and rowset properties too (ADO fills Command.Properties from ROWSETALL)
    If m_hDb <> 0 Then
        eMask = eMask Or ucsPsmSession Or ucsPsmRowset Or ucsPsmOsqRowset
    End If
    frGetPropertyInfo = m_oProps.frGetPropertyInfo(lIdSetCount, lIdSetsPtr, lInfoSetCountPtr, lInfoSetsPtr, lDescBufferPtr, eMask)
End Function

Friend Function frSetProperties(ByVal lSetCount As Long, ByVal lSetsPtr As LongPtr) As Long
    '--- DBINIT stays writable after Initialize (ADO sets timeout and OLE DB services), values apply on the next one
    frSetProperties = m_oProps.frSetProperties(lSetCount, lSetsPtr, pvGetSetMask())
End Function

'--- IDBInfo

Friend Function frGetKeywords(ByVal lKeywordsPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetKeywords"

    On Error GoTo EH
    If lKeywordsPtr = NULL_PTR Then
        frGetKeywords = E_INVALIDARG
        Exit Function
    End If
    Call PokePtr(lKeywordsPtr, NULL_PTR)
    If m_hDb = 0 Then
        frGetKeywords = E_UNEXPECTED
        Exit Function
    End If
    Call PokePtr(lKeywordsPtr, AllocWStr(STR_KEYWORDS))
    Exit Function
EH:
    frGetKeywords = ComError(FUNC_NAME)
End Function

Friend Function frGetLiteralInfo(ByVal lCount As Long, ByVal lLiteralsPtr As LongPtr, ByVal lInfoCountPtr As LongPtr, ByVal lInfosPtr As LongPtr, ByVal lCharBufferPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetLiteralInfo"
    Const MAX_LEN       As Long = -1
    Const STR_NAME_INVALID As String = """"
    Dim vLiterals       As Variant
    Dim aLiteral()      As Long
    Dim lIdx            As Long
    Dim lJdx            As Long
    Dim aStart()        As Long
    Dim sBuffer         As String
    Dim lBufferPtr      As LongPtr
    Dim lInfosOutPtr    As LongPtr
    Dim uInfo           As DBLITERALINFO
    Dim lInfoSize       As Long
    Dim lGood           As Long
    Dim lBad            As Long

    On Error GoTo EH
    If lInfoCountPtr = NULL_PTR Or lInfosPtr = NULL_PTR Or lCharBufferPtr = NULL_PTR Or (lCount <> 0 And lLiteralsPtr = NULL_PTR) Then
        frGetLiteralInfo = E_INVALIDARG
        Exit Function
    End If
    Call PokeLong(lInfoCountPtr, 0)
    Call PokePtr(lInfosPtr, NULL_PTR)
    Call PokePtr(lCharBufferPtr, NULL_PTR)
    If m_hDb = 0 Then
        frGetLiteralInfo = E_UNEXPECTED
        Exit Function
    End If
    '--- literal, value, invalid chars, invalid starting chars
    vLiterals = Array( _
        DBLITERAL_CATALOG_NAME, "", STR_NAME_INVALID, "", _
        DBLITERAL_CATALOG_SEPARATOR, ".", "", "", _
        DBLITERAL_CHAR_LITERAL, "", "", "", _
        DBLITERAL_COLUMN_ALIAS, "", STR_NAME_INVALID, "", _
        DBLITERAL_COLUMN_NAME, "", STR_NAME_INVALID, "", _
        DBLITERAL_CORRELATION_NAME, "", STR_NAME_INVALID, "", _
        DBLITERAL_INDEX_NAME, "", STR_NAME_INVALID, "", _
        DBLITERAL_LIKE_PERCENT, "%", "", "", _
        DBLITERAL_LIKE_UNDERSCORE, "_", "", "", _
        DBLITERAL_QUOTE, """", "", "", _
        DBLITERAL_QUOTE_SUFFIX, """", "", "", _
        DBLITERAL_TABLE_NAME, "", STR_NAME_INVALID, "", _
        DBLITERAL_TEXT_COMMAND, "", "", "", _
        DBLITERAL_VIEW_NAME, "", STR_NAME_INVALID, "")
    If lCount = 0 Then
        lCount = (UBound(vLiterals) + 1) \ 4
        ReDim aLiteral(0 To lCount - 1) As Long
        For lIdx = 0 To lCount - 1
            aLiteral(lIdx) = vLiterals(lIdx * 4)
        Next
    Else
        ReDim aLiteral(0 To lCount - 1) As Long
        For lIdx = 0 To lCount - 1
            aLiteral(lIdx) = PeekLong(lLiteralsPtr + lIdx * 4)
        Next
    End If
    '--- all strings go in one buffer, offsets in chars
    ReDim aStart(0 To lCount - 1) As Long
    For lIdx = 0 To lCount - 1
        aStart(lIdx) = -1
        For lJdx = 0 To UBound(vLiterals) Step 4
            If vLiterals(lJdx) = aLiteral(lIdx) Then
                aStart(lIdx) = Len(sBuffer)
                sBuffer = sBuffer & vLiterals(lJdx + 1) & vbNullChar & vLiterals(lJdx + 2) & vbNullChar & vLiterals(lJdx + 3) & vbNullChar
                Exit For
            End If
        Next
    Next
    If LenB(sBuffer) <> 0 Then
        lBufferPtr = AllocWStr(sBuffer)
    End If
    lInfoSize = LenB(uInfo)
    lInfosOutPtr = AllocMem(lCount * lInfoSize)
    For lIdx = 0 To lCount - 1
        uInfo.lt = aLiteral(lIdx)
        If aStart(lIdx) >= 0 Then
            uInfo.pwszLiteralValue = lBufferPtr + aStart(lIdx) * 2
            uInfo.pwszInvalidChars = uInfo.pwszLiteralValue + (pvGetStrLen(uInfo.pwszLiteralValue) + 1) * 2
            uInfo.pwszInvalidStartingChars = uInfo.pwszInvalidChars + (pvGetStrLen(uInfo.pwszInvalidChars) + 1) * 2
            uInfo.fSupported = 1
            uInfo.cchMaxLen = MAX_LEN
            lGood = lGood + 1
        Else
            uInfo.pwszLiteralValue = 0
            uInfo.pwszInvalidChars = 0
            uInfo.pwszInvalidStartingChars = 0
            uInfo.fSupported = 0
            uInfo.cchMaxLen = 0
            lBad = lBad + 1
        End If
        Call CopyMemory(ByVal lInfosOutPtr + lIdx * lInfoSize, uInfo, lInfoSize)
    Next
    Call PokeLong(lInfoCountPtr, lCount)
    Call PokePtr(lInfosPtr, lInfosOutPtr)
    Call PokePtr(lCharBufferPtr, lBufferPtr)
    If lBad = 0 Then
        frGetLiteralInfo = S_OK
    ElseIf lGood = 0 Then
        frGetLiteralInfo = DB_E_ERRORSOCCURRED
    Else
        frGetLiteralInfo = DB_S_ERRORSOCCURRED
    End If
    Exit Function
EH:
    frGetLiteralInfo = ComError(FUNC_NAME)
End Function

'--- IDBCreateSession

Friend Function frCreateSession(ByVal lUnkOuterPtr As LongPtr, ByVal lIidPtr As LongPtr, ByVal lSessionPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frCreateSession"
    Dim oSession        As cOsqSession

    On Error GoTo EH
    If lSessionPtr = NULL_PTR Then
        frCreateSession = E_INVALIDARG
        Exit Function
    End If
    Call PokePtr(lSessionPtr, NULL_PTR)
    If m_hDb = 0 Then
        frCreateSession = E_UNEXPECTED
        Exit Function
    End If
    If lUnkOuterPtr <> 0 Then
        frCreateSession = DB_E_NOAGGREGATION
        Exit Function
    End If
    Set oSession = New cOsqSession
    oSession.frInit Me
    m_lSessions = m_lSessions + 1
    frCreateSession = oSession.frQueryInterface(lIidPtr, lSessionPtr)
    Exit Function
EH:
    frCreateSession = ComError(FUNC_NAME)
End Function

'--- IPersist

'--- ADO creates a data source of this CLSID for cn.Provider and cn.ConnectionString through RegisterProviderClass
Friend Function frGetClassID(ByVal lClassIdPtr As LongPtr) As Long
    Dim uClsid          As VBGUID

    If lClassIdPtr = NULL_PTR Then
        frGetClassID = E_INVALIDARG
        Exit Function
    End If
    If Not GetProviderClsid(uClsid) Then
        Call ZeroMemory(ByVal lClassIdPtr, 16)
        frGetClassID = E_NOTIMPL
        Exit Function
    End If
    Call CopyMemory(ByVal lClassIdPtr, uClsid, 16)
End Function

Friend Function frQueryInterface(ByVal lIidPtr As LongPtr, ByVal lObjectPtr As LongPtr) As Long
    frQueryInterface = ComQueryInterface(m_lHeaderPtr, lIidPtr, lObjectPtr)
End Function

Private Function pvGetSetMask() As UcsOsqPropSetMask
    If m_hDb = 0 Then
        pvGetSetMask = ucsPsmDbInit
    Else
        pvGetSetMask = ucsPsmDbInit Or ucsPsmDataSource Or ucsPsmDataSourceInfo Or ucsPsmOsqDataSourceInfo
    End If
End Function

'--- the drops of the owned tables include all temp FTS indexes over them, the ones of this data source are forgotten too, no error handler (Class_Terminate)
Private Sub pvDropUnowned()
    Dim aTables()       As String
    Dim lIdx            As Long

    For lIdx = 0 To SqliteDropUnownedTables(m_hDb, aTables) - 1
        frDropFtsIndexes aTables(lIdx)
    Next
End Sub

'--- the temp objects go first, owned tables of rowsets still open on a shared handle stay, no error handler (Class_Terminate)
Private Sub pvCloseDb()
    pvDropUnowned
    If Not m_oFts Is Nothing Then
        m_oFts.frDropAll
        Set m_oFts = Nothing
    End If
    SqliteClose m_hDb
    m_hDb = 0
    m_oProps.frValue(ucsPsOsqDataSourceInfo, DBPROP_OSQ_DBHANDLE) = NULL_PTR
End Sub

Private Sub pvParseOptions(sText As String)
    Dim sHandle         As String

    sHandle = Trim$(GetConnStrOption(sText, "hdb|databasehandle"))
    If LCase$(Left$(sHandle, 2)) = "0x" Then
        sHandle = "&H" & Mid$(sHandle, 3) & "&"
    End If
    m_bSharedDb = (LenB(sHandle) <> 0)
    m_hSharedDb = Val(sHandle)
    m_lCacheSizeMB = pvGetLongOption(sText, "cachesize|cachesizemb", IIf(m_bSharedDb, 0, DEF_CACHE_SIZE_MB))
    m_sTempDirectory = GetConnStrOption(sText, "tempdirectory")
    m_lCursorCacheRows = pvGetLongOption(sText, "cursorcacherows", DEF_CURSOR_CACHE_ROWS)
    m_lBusyTimeoutMs = pvGetBusyTimeout(sText, IIf(m_bSharedDb, -1, DEF_BUSY_TIMEOUT_MS))
    m_lTextColumnSize = pvGetLongOption(sText, "textcolumnsize", 0)
    m_sJournalMode = UCase$(GetConnStrOption(sText, "journalmode"))
    m_sSynchronous = UCase$(GetConnStrOption(sText, "synchronous"))
    m_sLockingMode = UCase$(GetConnStrOption(sText, "lockingmode"))
    m_sForeignKeys = pvGetForeignKeys(sText)
    m_bNoCreate = (LCase$(GetConnStrOption(sText, "mode")) = "readwrite")
    m_bIntegerAsBigInt = pvGetBoolOption(sText, "integerasbigint")
    m_bBinaryGuid = (LenB(GetConnStrOption(sText, "binaryguid")) = 0 Or pvGetBoolOption(sText, "binaryguid"))
    m_eDateFormat = pvGetDateFormat(sText)
    m_bRc6Compat = pvGetBoolOption(sText, "rc6compat")
    m_eRegexpEngine = pvGetRegexpEngine(sText)
    m_sPassword = GetConnStrOption(sText, STR_PASSWORD_KEYS)
    m_eEncryption = pvGetEncryption(sText)
    m_lPageSize = pvGetLongOption(sText, "pagesize", IIf(m_bRc6Compat And m_eEncryption = ucsCfmNone, DEF_RC6_PAGE_SIZE, 0))
    '--- the key is given when the file is opened, a shared handle is opened already
    If m_eEncryption <> ucsCfmNone And m_bSharedDb Then
        On Error GoTo 0
        Err.Raise E_INVALIDARG, , "Password cannot be used with hDB"
    End If
    '--- the osq-cipher VFS does not encrypt WAL frames
    If m_eEncryption <> ucsCfmNone And m_sJournalMode = "WAL" Then
        On Error GoTo 0
        Err.Raise E_INVALIDARG, , "Journal Mode WAL cannot be used with Password"
    End If
    '--- the overridden NOCASE of a shared handle could not be restored, an RC6 Compat handle is inherited instead
    If m_bRc6Compat And m_bSharedDb Then
        On Error GoTo 0
        Err.Raise E_INVALIDARG, , "RC6 Compat cannot be used with hDB"
    End If
    '--- the cipher format has its own page size
    If m_eEncryption <> ucsCfmNone And m_lPageSize <> 0 Then
        On Error GoTo 0
        Err.Raise E_INVALIDARG, , "Page Size cannot be used with Password"
    End If
    If m_lPageSize <> 0 Then
        If m_lPageSize < 512 Or m_lPageSize > 65536 Or (m_lPageSize And (m_lPageSize - 1)) <> 0 Then
            On Error GoTo 0
            Err.Raise E_INVALIDARG, , "Invalid Page Size " & m_lPageSize & " (expected a power of two from 512 to 65536)"
        End If
    End If
    If LenB(m_sJournalMode) <> 0 Then
        If InStr(STR_JOURNAL_MODES, "|" & m_sJournalMode & "|") = 0 Or InStr(m_sJournalMode, "|") > 0 Then
            On Error GoTo 0
            Err.Raise E_INVALIDARG, , "Invalid Journal Mode " & m_sJournalMode & " (expected WAL, DELETE, TRUNCATE, PERSIST, MEMORY or OFF)"
        End If
    End If
    If LenB(m_sSynchronous) <> 0 Then
        If InStr(STR_SYNCHRONOUS_MODES, "|" & m_sSynchronous & "|") = 0 Or InStr(m_sSynchronous, "|") > 0 Then
            On Error GoTo 0
            Err.Raise E_INVALIDARG, , "Invalid Synchronous " & m_sSynchronous & " (expected OFF, NORMAL, FULL or EXTRA)"
        End If
    End If
    If LenB(m_sLockingMode) <> 0 Then
        If InStr(STR_LOCKING_MODES, "|" & m_sLockingMode & "|") = 0 Or InStr(m_sLockingMode, "|") > 0 Then
            On Error GoTo 0
            Err.Raise E_INVALIDARG, , "Invalid Locking Mode " & m_sLockingMode & " (expected NORMAL or EXCLUSIVE)"
        End If
    End If
End Sub

Private Function pvGetLongOption(sText As String, sKey As String, ByVal lDefault As Long) As Long
    Dim sValue          As String

    sValue = GetConnStrOption(sText, sKey)
    If LenB(sValue) = 0 Then
        pvGetLongOption = lDefault
    Else
        pvGetLongOption = Val(sValue)
    End If
End Function

Private Function pvGetBoolOption(sText As String, sKey As String) As Boolean
    Select Case LCase$(Trim$(GetConnStrOption(sText, sKey)))
    Case "true", "yes", "1", "-1"
        pvGetBoolOption = True
    End Select
End Function

'--- Busy Timeout in seconds (fractions too) or the older BusyTimeoutMs in milliseconds
Private Function pvGetBusyTimeout(sText As String, ByVal lDefault As Long) As Long
    Dim sValue          As String
    Dim dblValue        As Double

    sValue = GetConnStrOption(sText, "busytimeout")
    If LenB(sValue) = 0 Then
        pvGetBusyTimeout = pvGetLongOption(sText, "busytimeoutms", lDefault)
        Exit Function
    End If
    dblValue = Val(sValue)
    If dblValue < 0 Or dblValue > 2147483 Then
        On Error GoTo 0
        Err.Raise E_INVALIDARG, , "Invalid Busy Timeout " & sValue & " (expected seconds from 0 to 2147483)"
    End If
    pvGetBusyTimeout = dblValue * 1000
End Function

'--- DateTime Format as in System.Data.SQLite: ISO8601 (default), UnixEpoch, JulianDay, Ticks, InvariantCulture or CurrentCulture
Private Function pvGetDateFormat(sText As String) As UcsOsqValueFlags
    Dim sValue          As String

    sValue = GetConnStrOption(sText, "datetimeformat")
    Select Case LCase$(sValue)
    Case vbNullString, "iso8601", "iso"
    Case "unixepoch", "unix"
        pvGetDateFormat = ucsVflDateUnixEpoch
    Case "julianday"
        pvGetDateFormat = ucsVflDateJulianDay
    Case "ticks"
        pvGetDateFormat = ucsVflDateTicks
    Case "invariantculture"
        pvGetDateFormat = ucsVflDateInvariant
    Case "currentculture"
        pvGetDateFormat = ucsVflDateCurrent
    Case Else
        On Error GoTo 0
        Err.Raise E_INVALIDARG, , "Invalid DateTime Format " & sValue & " (expected ISO8601, UnixEpoch, JulianDay, Ticks, InvariantCulture or CurrentCulture)"
    End Select
End Function

'--- Encryption: SQLCipher4 (default with a Password), SQLCipher3, SQLCipher2 or SQLCipher1 (sqlite3mc's legacy=4..1)
Private Function pvGetEncryption(sText As String) As UcsOsqCipherFormat
    Dim sValue          As String

    sValue = GetConnStrOption(sText, "encryption")
    If LenB(m_sPassword) = 0 Then
        If LenB(sValue) <> 0 Then
            On Error GoTo 0
            Err.Raise E_INVALIDARG, , "Encryption " & sValue & " needs a Password"
        End If
        Exit Function
    End If
    Select Case LCase$(Replace(sValue, " ", vbNullString))
    Case vbNullString, "sqlcipher", "sqlcipher4"
        pvGetEncryption = ucsCfmSqlCipher4
    Case "sqlcipher3"
        pvGetEncryption = ucsCfmSqlCipher3
    Case "sqlcipher2"
        pvGetEncryption = ucsCfmSqlCipher2
    Case "sqlcipher1"
        pvGetEncryption = ucsCfmSqlCipher1
    Case Else
        On Error GoTo 0
        Err.Raise E_INVALIDARG, , "Invalid Encryption " & sValue & " (expected SQLCipher4, SQLCipher3, SQLCipher2 or SQLCipher1)"
    End Select
End Function

'--- Regexp Engine: Auto (default) the built-in regexp of the static build or else VBScript.RegExp, Builtin or VBScript
Private Function pvGetRegexpEngine(sText As String) As UcsOsqRegexpEngine
    Dim sValue          As String

    sValue = GetConnStrOption(sText, "regexpengine")
    Select Case LCase$(sValue)
    Case vbNullString, "auto"
        pvGetRegexpEngine = ucsRgxAuto
    Case "builtin"
        pvGetRegexpEngine = ucsRgxBuiltin
    Case "vbscript"
        pvGetRegexpEngine = ucsRgxVBScript
    Case Else
        On Error GoTo 0
        Err.Raise E_INVALIDARG, , "Invalid Regexp Engine " & sValue & " (expected Auto, Builtin or VBScript)"
    End Select
End Function

'--- Foreign Keys is a tri-state as in Microsoft.Data.Sqlite, empty leaves PRAGMA foreign_keys as it is
Private Function pvGetForeignKeys(sText As String) As String
    Dim sValue          As String

    sValue = GetConnStrOption(sText, "foreignkeys")
    Select Case LCase$(sValue)
    Case vbNullString
    Case "true", "yes", "on", "1", "-1"
        pvGetForeignKeys = "ON"
    Case "false", "no", "off", "0"
        pvGetForeignKeys = "OFF"
    Case Else
        On Error GoTo 0
        Err.Raise E_INVALIDARG, , "Invalid Foreign Keys " & sValue & " (expected True or False)"
    End Select
End Function

Private Function pvGetStrLen(ByVal lPtr As LongPtr) As Long
    pvGetStrLen = Len(ToString(lPtr))
End Function

'=========================================================================
' Base class events
'=========================================================================

Private Sub Class_Initialize()
    Set m_oProps = New cOsqProperties
    InitDataSourceProps m_oProps
    '--- described by GetPropertyInfo(SESSIONALL/ROWSETALL) only, the set mask keeps them out of Get/SetProperties
    InitSessionProps m_oProps
    InitRowsetProps m_oProps
    m_lHeaderPtr = ComCreateObject(ObjPtr(Me), Array(ucsIfcDBInitialize, ucsIfcDBProperties, ucsIfcDBInfo, ucsIfcDBCreateSession, ucsIfcPersist, ucsIfcSupportErrorInfo))
    AddDataSourceRef
End Sub

Private Sub Class_Terminate()
    pvCloseDb
    ComDestroyObject m_lHeaderPtr
    ReleaseDataSourceRef
End Sub
