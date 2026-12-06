# OledbSqlite — Project Memory

Detailed roadmap and interface breakdown: [PLAN.md](PLAN.md).

## Core Goal & Entry Point

- Factory entry point: GlobalMultiUse `cSqliteFactory`, `Set cn = SqliteOpenConnection("Data Source=x.db;Mode=Read;CacheSizeMB=100")` (connection string only; keys `Data Source`/`Database`/`Filename`, `Mode=Read`, plus the DSO options parsed from the whole string as provider string) returning a standard `ADODB.Connection` (`Open` is a VB6 keyword and cannot be a method name).
- `JournalMode=WAL|DELETE|TRUNCATE|PERSIST|MEMORY|OFF` (2026-12-06, opt-in, invalid value → `E_INVALIDARG`): `PRAGMA journal_mode` on read/write connections only, none by default. WAL was only ever in the first plan diagram, never in code; kept off by default because it is persistent in the user's file, needs `-shm` write access even for read-only opens and fails on network shares. `TestJournalMode` checks that a commit does not wait for a read transaction that keeps its snapshot.
- **No registered OLE DB provider:** `ADODB.Connection` is constructed via `ADOConnectionConstruction15.WrapDSOandSession(pDSO, pSession)` over lightweight in-process DataSource and Session objects. (`ADORecordsetConstruction` is also available for standalone rowsets.)
- **Target use case:** `adUseServer` recordsets supporting `RecordCount`, `MoveFirst`/`MovePrevious`/`MoveLast`, `Bookmark`, `AbsolutePosition`, and complex binding to a grid control (e.g. 100 columns × 100k rows) without caching the whole rowset in memory.
- Users can freely choose `adUseServer` or `adUseClient` on recordsets opened from `cn`.
- **Initial scope (90% goal):** `adCmdTableDirect` on both **tables** and **views** (with Command still executing arbitrary SQL for `cn.Execute` and CCE-generated DML/Resync).

## Cursor & Memory Architecture

- **Memory limit:** `PRAGMA cache_size` (negative value in KiB, e.g. `-102400` ≈ 100 MB) bounds SQLite's page cache per connection (including writes via `cache_spill`). `sqlite3_soft_heap_limit64` is an optional process-wide safety net.
- **Tables (`adUseServer`):** Keyset cursor — load `SELECT rowid FROM t ORDER BY rowid` into an in-memory array (8 B/row ≈ 800 KB for 100k rows). Fetch rows on demand via `SELECT * FROM t WHERE rowid = ?` + small provider LRU cache (e.g. ~1000 rows). Updatable directly by `rowid`.
- **Views (`adUseServer`):** Static snapshot materialized via `INSERT INTO temp.osq_snapshot_N SELECT * FROM v` in the disk-backed `temp` schema (`PRAGMA temp.cache_size`, `temp_store = FILE`). Read-only.
- **Tables & Views (`adUseClient`):** Forward-only rowset + `IColumnsRowset` metadata (`BASETABLENAME`, `BASECOLUMNNAME`, `KEYCOLUMN`, `ISAUTOINCREMENT`) so ADO's Client Cursor Engine (CCE) can cache, edit, and resync.
- **Lock types:** `adLockReadOnly`, `adLockOptimistic` (by `rowid` on `rs.Update`), `adLockPessimistic` downgraded to optimistic, `adLockBatchOptimistic` via `IRowsetUpdate` on server-side and CCE on client-side.

## SQLite Binding & Packaging (Borrowed from `C:\Work\Temp\TC6`)

- Reuse TC6's `sqlite3win32stubs.bas` (275 stdcall `stub_sqlite3_*` declares targeting `winsqlite3`, no cdecl/variadic), `sqlite3win32helper.bas`, `replace_cobj.bat`, and `cobj\*.cobj` (VBSQLite 3.51.x).
- **Two distribution modes from the same source:**
  1. **ActiveX DLL (primary):** built from VB6 IDE with custom linker add-in (`[VBCompiler] LinkBefore=replace_cobj.bat`; the add-in runs it from the **target folder**, so it lives in `bin/` and copies from `../cobj/`) → statically links SQLite 3.51.x (no `winsqlite3.dll` dependency, runs on XP too), deployed reg-free via manifest for `cSqliteFactory`.
  2. **Embedded directly in app EXE:** modules added to the EXE project → calls OS `winsqlite3.dll` (Win10+), no linker add-in, no registration.
- **Verified capabilities:**
  - OS `winsqlite3.dll` on this machine: **3.53.4** (both System32 and SysWOW64), stdcall, exports `sqlite3_column_table_name`, `sqlite3_column_origin_name`, `sqlite3_table_column_metadata`, `sqlite3_soft_heap_limit64`, `sqlite3_hard_heap_limit64`.
  - TC6 `cobj\*.cobj`: **3.51.x**, compiled with `ENABLE_COLUMN_METADATA`, `THREADSAFE`, `OMIT_DEPRECATED`; exports `stub_sqlite3_column_table_name`, `stub_sqlite3_column_origin_name`, `stub_sqlite3_column_decltype16`, `stub_sqlite3_table_column_metadata`, `stub_sqlite3_soft_heap_limit64`, `stub_sqlite3_changes64`, `stub_sqlite3_last_insert_rowid`, `stub_sqlite3_win32_set_directory16`.
- **Rules from dual-mode binding:**
  - Only call already-declared `stub_sqlite3_*` functions (no new declares or data symbols like `sqlite3_temp_directory`).
  - Set temp directory via `stub_sqlite3_win32_set_directory16` (`PRAGMA temp_store_directory` is absent under `OMIT_DEPRECATED`).
  - Lazy init in `SqliteOpenConnection` (no `Sub Main` / DLL-only hooks); compile-time-only OLE DB typelib; prefixed module/public names so embedding in an EXE (possibly alongside TC6) does not collide.
  - Run tests against both source (`winsqlite3.dll`) and release DLL (embedded SQLite).

## Type Mapping Decisions

- `INTEGER`, `INT`, `MEDIUMINT` → `adInteger` (`DBTYPE_I4`).
- `BIGINT`, `BIGINTEGER`, `INT64`, `INT8`, `UNSIGNED BIG INT` → `adBigInt` (`DBTYPE_I8`).
- `SMALLINT`/`INT2` → `adSmallInt`; `TINYINT` → `adUnsignedTinyInt`.
- `BIT`, `BOOL` → `adBoolean` (RC6 rule: value >= 1 is True).
- `REAL`, `FLOAT`, `DOUBLE` → `adDouble`.
- `DATE`, `TIME` (substring match on decltype) → `adDate` (`DBTYPE_DATE`) following **RC6/TC6 conventions**:
  - Read: parse ISO text; numeric values interpreted as **VB date serial** (not Julian); unparsable text → NULL.
  - Write: bind as ISO text `yyyy-mm-dd hh:nn:ss`.
- `CHAR(n)`/`VARCHAR(n)`/`NVARCHAR(n)` → `adVarWChar(n)`; `BLOB` → `adLongVarBinary`.
- `TEXT`/`CLOB` without size → `adLongVarWChar` (memo); `Open` option `TextColumnSize:=N` switches to fixed `adVarWChar(N)`.
- `MONEY`, `CURRENCY` → `adCurrency`; `DECIMAL`, `NUMERIC` → `adDouble`.
- `UNIQUEIDENTIFIER`, `GUID` → `adGUID` (`DBTYPE_GUID`, 16, fixed; 2026-12-06). Stored as 16-byte BLOBs of the GUID struct = SQL Server's `binary(16)` order (Data1-3 little-endian, .NET `Guid.ToByteArray()`); GUID text of older databases (any case, braces optional) still reads. Cache values are `{XXXXXXXX-...}` strings (`StringFromGUID2`); text becomes the blob (`GetGuidBindValue`) on writes (keyset `pvApplyPending`, CCE commands), Seek keys and parameters bound or declared `DBTYPE_GUID`. Filter/Find: `=`/`<>` → `col IN (?blob, ?'{UPPER}')` (old text only matches in that canonical form), ranges compare blobs, `LIKE` → `osq_guid_str(col) GLOB`; sort = blob bytes (CCE sorts the same). SQL functions `osq_guid(x)` (text/blob → blob, else NULL) and `osq_guid_str(x)` (→ `{...}`) are registered in `SqliteOpen`. `test\export-ucsdb.ps1` writes blobs, `test\convert-guids.ps1 -Database x.db` rewrites text in place + VACUUM (sqlite3.exe 3.41+ for `unhex`). Alda 96.8 → 79.0 MB, Meik 229 → 203 MB; Meik client rs 7.5 s/498 MB → 6.7 s/432 MB (6.85 s/449 MB already on text), server open/FTS/full scan unchanged or faster. Blob joins/sorts/indexes measured 10-25% faster than text with half-size indexes.
- Untyped expressions (e.g. in views) → infer from first non-NULL row, fallback `adVarWChar`.

## Target Grid Control

- **Janus GridEx 2000** as built from `C:\Work\Temp\DecompiledGridEX20` (branch `main`). It binds only via `Set GridEX1.ADORecordset = rs` (`DataMode` becomes `jgexADO`), needs `Supports(adBookmark)` + `adMovePrevious`, walks bookmarks in blocks of 100, seeks visible rows by `Bookmark` and expects `rs.Bookmark` to read back equal, never uses `RecordCount`/`AbsolutePosition`/`Sort`/`Filter`; sort/group/find load everything via per-row bookmark seeks. Details in `PLAN.md` → Grid. `MSHFlexGrid` loads all rows when bound and is unsuitable.

## Naming, Platform and Test Data

- Project/DLL `OledbSqlite`, public class `cSqliteFactory` (GlobalMultiUse; the Std EXE test creates it with `New`); internal modules/classes prefixed `mdOsq*`/`cOsq*` (TC6's `sqlite3win32*` modules keep their names).
- VB6 x86 first; twinBASIC x64 after stage 5. Write `LongPtr` for every pointer/handle from the start; the typelib stays x86-only until then.
- Test data: real data from SQL Server database `Dreem20_Meik_2026_11_28` on server UCSDB (Windows login works) copied into SQLite: `usp_nom_Get_Contragents` (27 params, none defaulted, pass NULLs; wide result) and `usp_inv_Get_Documents` for the last 3 months up to 2026-11-28 (large). Test `.db` files contain customer data and stay out of git (`.gitignore`).

## VB6 & OLE DB Implementation Notes

- Compile-time typelib: `typelib/OledbSqliteHelper.odl` → `.tlb` via `typelib/make.cmd` (MKTYPLIB `/align 2`, LIBID `{DC7E7665-1EC7-4AB1-B0E4-D7D5FB0886FF}`). 61 interfaces (all OLE DB provider/consumer ones in the plan plus `IUnknownUnrestricted`, ADO construction, error, connection-point, `IDataConvert`), every method returns `long` with `[in]` by-value/`LONG_PTR` params; SDK structs, enums, HRESULTs and `STR_IID_*`/`STR_DBPROPSET_*`/`STR_CLSID_*` GUID strings. Supersedes `doc/oledbinterfaces.idl` (2018 reference only).
- Verified with a VB6 probe: VB6 honors the typelib's 2-byte packing incl. array stride (`DBPROPINFO` 30 B, `DBPARAMBINDINFO` 18 B, `DBPROP.vValue` @36); `VB6 /make` works with the `.tlb` referenced by path, unregistered; `IDataConvert` (msdadc) and `ADOConnectionConstruction15` QI on `ADODB.Connection` are callable.
- Use **lightweight COM objects** (`.bas` vtables) for OLE DB objects because VB6 `Implements` cannot return success HRESULTs (`S_FALSE`, `DB_S_ENDOFROWSET`, `DB_S_BOOKMARKSKIPPED`, `DB_S_ERRORSOCCURRED`) or populate out-params when returning `DB_E_ERRORSOCCURRED`.
- Reuse Windows built-in `IDataConvert` (`msdadc.dll`) for type conversions and `CLSID_EXTENDEDERRORINFO` (`msdaer.dll`) for `cn.Errors`.
- Key pitfalls to guard against: HROW refcounting vs LRU eviction, `CoTaskMemAlloc` memory ownership, `IRowsetNotify` reentrancy.

## Stage Order (decided 2026-12-05)

0 spike → 1 connection → 2 server-side tables read-only → 3 server-side tables updatable → 4 views (server-side snapshot, read-only) → 5 client-side (CCE) → 6 optional extras. Client-side is "as much as possible without complicating the code": reuse the stage-2 forward-only rowset + `IColumnsRowset`, no separate client rowset, no SQL pattern recognition in Command; CCE updates only if they reduce to parameterized commands; Resync is optional (stage 6). Details in `PLAN.md` → Етапи.

## Project Layout and Testing

- `src/` provider code; `prj/OledbSqlite.vbp` release DLL, built by the user from the VB6 IDE with the linker add-in (`cobj/*.cobj`, binary compatibility against `bin/OledbSqlite.cmp`). `prj\build-dll.ps1` builds it headless when asked: `bin\OledbSqlite-static.dll` (`/make` with the sqlite3win32 objects swapped for the cobj ones before LINK) and `bin\OledbSqlite.dll` (winsqlite3, the registered one). VB's Declare table keeps the `winsqlite3` string in both, a static build is checked by its loaded modules.
- `test/OledbSqliteTest.vbp` (Standard EXE with all of `src/` + tests, Unattended, PDB) built headless by `test/run-tests.ps1 [-Trace] [-NoBuild] [-PageHeap] [-TimeoutSec N]` against `winsqlite3.dll` and always run under `cdb.exe` (AV → stack in `bin/cdb.log`, exit 4); results in `bin/testrun.log`, OLE DB call trace in `bin/trace.log` (QI hits/misses, every method + HRESULT, AddRef/Release counts, object create/free).
- `test/cg/OledbSqliteGrid.vbp` + `test/cg/run-grid.ps1 [-NoBuild] [-Interactive]`: GridEX 2000 UI test (contragents, columns from Dreem's `ctxContragents.ctl`, quick filter Name/Code like Dreem via `rs.Filter` on a clone), manifest embedded from `OledbSqliteGrid.res` (rc from SDK v7.1A); `/auto` writes `bin\gridtest.log`. Runs with `_NO_DEBUG_HEAP=1` and breaks only on second-chance AVs (`sxd -c2`): the registered GridEX20.ocx (user's decompiled build) throws hundreds of handled first-chance AVs, which is plain VB6 error 91: compiled code calls the vtable of a Nothing object and the runtime turns the AV into err 91 (e.g. `.DataField` with no bound recordset calls `m_oADORecordset.Fields`). Note `BoundsCheck=0` in a .vbp means bounds checks are ON. GridEX defers sort/group via posted messages, so bind timings call `RefreshSort`/`RefreshGroups`. `Set .ADORecordset` drops groups and sort keys unless `.HoldSortSettings = True` is set right before each assignment (the design-time property alone is not enough), together with `.HoldFields` for the columns. Server-side `rs.Filter`/`rs.Sort` go through `IRowsetView` (see Server-side Filter/Sort below): filter 0.013-0.037 s + bind 0.02-0.04 s on 83k rows (was 2.2-4.4 s); `rs.Sort` 0.08-0.18 s vs client 0.45-2.3 s with identical order checksums. Reading all 83k rows of a server clone (MoveNext, CacheSize 1) costs ~2.2 s regardless of sort (per-row GetRowsAt + 47-column GetData) vs 0.08 s client.
- Debugging hangs/crashes: `D:\TEMP\windbg\cdb.exe` (already shows the x86 context of the WOW64 process; `.effmach x86;…` chained in `sxe -c` fails to parse) + `gflags /p /enable OledbSqliteTest.exe /full` for page heap; disable it afterwards. Offline disassembly of ADO/CCE: `cdb -z "…\msadce.dll" -c "uf msadce!Func;q"` with `srv*` symbols.

## Stage 0 Spike Results (2026-12-05)

- `WrapDSOandSession` works with lightweight DSO/Session and **takes over the passed references without AddRef** (releasing them afterwards caused a use-after-free in `cn.Close` that surfaced as a random exit hang in `RtlpFreeHeap`).
- After `Initialize`, ADO sets `DBPROP_INIT_TIMEOUT` and `DBPROP_INIT_OLEDBSERVICES`; DBINIT stays writable, so the wrap returns `S_OK`.
- `cn.Provider`/`cn.ConnectionString` fail for any `IPersist::GetClassID` result (ADO instantiates the CLSID); accepted limitation, `GetClassID` returns `E_NOTIMPL`.
- Server-side `adCmdTableDirect` goes through `IOpenRowset::OpenRowset(IID_IUnknown)`; requested properties and the QI order are listed in `PLAN.md` → Резултати от spike-а. `cn.Execute` creates a command via `IDBCreateCommand(IID_ICommand)`.
- Remaining open question for stage 2: `DBTYPE_I8` (`adBigInt`) in VB6 `Field.Value` and GridEx.
## Stage 1 Connection Results (2026-12-05)

- `ICommand::Execute` runs multi-statement text via `prepare16_v2` tails; rows affected = sum of `changes()` only for statements that moved `total_changes()` (DDL keeps the stale count). `IID_NULL` (`adExecuteNoRecords`) discards rows; a final SELECT wanting a rowset returns the stage-2 forward-only rowset (a temp snapshot read as keyset when scrolling is asked, stage 6).
- ADO parameters: `SetParameterInfo` carries the names in `Append` order and the PARAMETERDATA accessor uses those ordinals; `MapParameterNames` is never called. Named binding goes through `sqlite3_bind_parameter_index` (`@x`/`:x`/`$x`, prefix optional), else positional across all statements.
- **ADO leaves `DBBINDING.pObject` uninitialized** for non-`DBTYPE_IUNKNOWN` bindings; the accessor zeroes it (dereferencing it was a random crash found with cdb + full page heap).
- With `adCmdUnknown`, after `DB_E_ERRORSINCOMMAND` ADO retries the text as `exec X` and `select * from X`; not after constraint errors.
- Error mapping: READONLY/PERM → `DB_SEC_E_PERMISSIONDENIED`, CONSTRAINT → `DB_E_INTEGRITYVIOLATION`, otherwise `DB_E_ERRORSINCOMMAND`, with the SQLite message.

## Stage 2 Read-only Tables Results (2026-12-05)

- Keyset rowset (`cOsqRowset`, `ucsRsmKeyset`): rowids in a `Currency` array, rows read by `rowid BETWEEN` into 100-row LRU blocks pinned by live HROWs; bookmark = 1-based I4 position.
- ADO uses **one accessor per column** and calls `GetData` lazily per field, so rows load on the first non-bookmark `GetData` (sequential access reads ahead to block end). `RecordCount` QIs **`IRowsetExactScroll`** (else walks all bookmarks); `AbsolutePosition` = `GetRowsAt(FIRST, n-1, 1)`.
- First `OpenRowset` asks `IRowsetResynch`/`ISequentialStream` REQUIRED; we fail with `DB_E_ERRORSOCCURRED`, ADO retries OPTIONAL. Rows deleted by another connection report `DB_E_DELETEDROW`.
- Forward-only (`ucsRsmForward`) streams `sqlite3_step`; also used for Command SELECTs. VB6 shows `DBTYPE_I8` as Decimal.
- Perf 100 cols × 100k rows under cdb: open 0.10 s, bookmark walk 0.05 s, 5000 random rows 0.78 s, full scan 10.4 s, ~114 MB private bytes.

## Stage 3 Updatable Tables Results (2026-12-05)

- **ADO needs `IRowsetUpdate`**: without it every field assignment is an immediate `SetData` and `AddNew` an immediate empty `InsertRow` (fails on NOT NULL). With it: `SetData`s buffer, `rs.Update` = `Update(1 row)`, `UpdateBatch` = `Update(0)`, `CancelUpdate`/`CancelBatch` = `Undo`; `GetRowStatus` before every move.
- Pending changes per keyset position (NEW/CHANGED/DELETED + changed-column mask), written with `INSERT/UPDATE/DELETE … RETURNING rowid`; changed rowid is stored back into the keyset. New rows append to the keyset; own deletes kept in a sorted array and skipped by navigation/RecordCount/AbsolutePosition (rank), bookmarks unchanged.
- Write errors leave the row pending, return `DB_E_ERRORSOCCURRED` + row status; ADO shows the SQLite message from `IErrorInfo`.
- Updatable rowsets flag columns `DBCOLUMNFLAGS_WRITE` (`adFldUpdatable`).
- `LOCKMODE = LM_SINGLEROW` makes ADO report every lock type as pessimistic → keep `LM_NONE`; then `adLockPessimistic` reports as batch (4) but still writes on `rs.Update`. ADO never asks for `IConnectionPointContainer`/`IRowsetNotify`.

## Stage 4 View Snapshot Results (2026-12-05)

- Scrollable view = snapshot in `temp."osq_snapshot_<ObjPtr>"` (same column names + decltypes, `INSERT … SELECT * FROM v`), then read by the stage-2 keyset code; dropped in `Class_Terminate`. Uses the `temp` schema (disk, cache = 20% of `CacheSizeMB`, writable on read-only connections) instead of `ATTACH ''`; keys array kept for simplicity.
- `rs.Requery` = release + new `OpenRowset` → new snapshot. Views are read-only (optimistic → `adLockReadOnly`); forward-only streams without snapshot. 100 cols × 100k snapshot opens in 0.49 s.

## Stage 5 Client-side (CCE) Results (2026-12-05)

- CCE opens `adCmdTableDirect` via `IOpenRowset` as forward-only (asks `UNIQUEROWS`), reads all with `GetNextRows(0,1)`, then `IColumnsRowset` (`GetAvailableColumns` + `GetColumnsRowset` with 6 optional columns). Sort/Filter/Find/Save XML/disconnect need nothing else.
- Columns rowset = in-memory static forward-only `cOsqRowset` (`frInitStatic`), column DBIDs `DBCIDGUID`/`GUID_PROPID`; origin from `sqlite3_column_origin_name16`/`table_name16`/`database_name16` + `table_column_metadata`. Single `INTEGER PRIMARY KEY` → `ISAUTOINCREMENT`.
- Base columns are flagged `DBCOLUMNFLAGS_WRITEUNKNOWN` (+ `KEYCOLUMN` on keys). CCE writes through parameterized Commands (`UPDATE "main"."u" SET "name"=? WHERE "id"=? AND "name"=?`, `INSERT …` + `SELECT @@IDENTITY`, `DELETE … WHERE "id"=?`); 0 rows affected → "Row cannot be located for updating". `SetCommandText` maps exactly `SELECT @@IDENTITY` to `SELECT last_insert_rowid() AS "@@IDENTITY"`. Join SELECTs and views edit their base table the same way.
- Tables without a key get a trailing hidden `rowid` column in forward mode (`DBPROP_HIDDENCOLUMNS = 1`, `KEYCOLUMN`) so CCE adds `AND "rowid"=?`. **The hidden column must have a `DBCOL_SPECIALCOL` DBID** (`DBKIND_GUID_NAME`): otherwise msadce `rsAdjustColumnsInfo` adds `HIDDENCOLUMNS` to the `GetColumnInfo` count and reads past the array (AV in `DBFIELD::dfFillColumnInfo`); with it ADO also hides it from `Fields` (server-side too).

## Stage 6 Extras Results (2026-12-05)

- CCE binds `ISLONG` columns as `DBTYPE_IUNKNOWN` (`ISequentialStream`); on the initial fetch it falls back to `WSTR|BYREF` when refused, but `rs.Resync` (`SELECT … WHERE "id"=?` through a Command) has no fallback. Accessors now accept `DBTYPE_IUNKNOWN` on WSTR/BYTES columns and `GetData` hands out a read-only `cOsqStream` (copy of the value, text as UTF-16, length = bytes). `DBPROP_ISequentialStream` stays False so server-side ADO is unchanged.
- Keyset rowsets expose `IRowsetResynch`: `ResynchRows` drops pending changes, invalidates and rereads the row (`E_DELETED` if gone); `GetVisibleData` reads the table without touching the cache and backs `Field.UnderlyingValue`. ADO refuses `adResyncUnderlyingValues` on server cursors even though it calls `GetVisibleData`.
- Session `IDBSchemaRowset` (`mdOsqSchema.bas`): TABLES, COLUMNS, PRIMARY_KEYS as static rowsets (`frInitStatic`), catalog NULL, schema = SQLite database name (no `temp`), all restrictions (text, case-insensitive). ADO calls `GetRowset` directly; unknown schema → `E_INVALIDARG`. INDEXES (5 restrictions, TABLE_NAME is the 5th) from `pragma_index_list`/`pragma_index_xinfo`; an `INTEGER PRIMARY KEY` is listed as the clustered pseudo-index "PRIMARY KEY".
- Command SELECTs asked for scrolling (same `pvNeedsScrolling` check on the command's properties) copy the rest of the already stepped statement into `temp."osq_snapshot_<addr>"` with positional columns `c1..cN` + declared types (`bind_value(column_value)`), then read it with the keyset code: ADO reports `adOpenStatic`, read-only. Column names/types/origins come from the original statement. CCE never asks scrolling on commands, so client-side is unchanged.
- `rs.Index`/`rs.Seek`: keyset table rowsets expose `IRowsetCurrentIndex` (one vtable also answers `IRowsetIndex`). ADO needs it for `rs.Index`; `rs.Index = ""` → `SetIndex` with a NULL name; Seek accessor binds ALL key columns (rowset ordinals) but only the first `cKeyValues` hold values; ADO may still hold a row when calling `SetIndex`, so held rows are remapped by rowid. Keyset reloads `ORDER BY <index cols>, rowid`; index-order blocks load row by row; Seek = one `SELECT rowid … LIMIT 1` → `m_lFetchPos`.
- Real data: `test\export-ucsdb.ps1` → `bin\test_meik.db` (contragents 101×83758, documents 141×43126, ~240 MB, gitignored). `TestRealData` runs only with `/perf`; server scans 7–8 s, client opens 7–9 s at 350–500 MB; non-NULL counts match `count(col)`.
- `WITHOUT ROWID` tables: server-side scrolling/changes → read-only temp snapshot like views (`bSnapshot` in `frInitTable`); forward-only streams; CCE updates them by PK. No server-side PK keyset.

## Server-side Filter/Sort via IRowsetView (2026-12-05)

- Without `IRowsetView` ADO evaluates `rs.Filter` itself: `GetRowsAt(bmk, 0, 1)` + `GetData` per row (~2.2 s per pass over 83k rows). Keyset rowsets now expose `IRowsetView` + `IChapteredRowset` (`DBPROP_IRowsetView`/`IChapteredRowset` True).
- ADO sequence: `CreateAccessor` **on the rowset** for the criteria columns (BSTR), `CreateView(IViewChapter)`, QI `IViewFilter`, `SetFilter(acc, cRows, ops, data)` (criteria rows OR'ed, bindings in a row AND'ed, ops row-major, `IGNORE` for unused columns), `OpenViewChapter(0)`, then every navigation call carries the chapter (`GetRowsAt(0, hChapter, ...)`, `GetExactPosition(hChapter, ...)`); `ReleaseChapter` on close. `rs.Sort` on a server cursor = `CreateView` + `IViewSort.SetSortOrder` + `OpenViewChapter`. So `cOsqView` shares the rowset's `cOsqAccessors`.
- `cOsqView` (+ `mdOsqView.bas` thunks) has `IViewChapter`, `IViewFilter`, `IViewSort`, `IAccessor`, `IColumnsInfo`. Criteria → SQL WHERE with bound params; sort → ORDER BY …, rowid. `OpenViewChapter` runs `SELECT rowid FROM t WHERE … ORDER BY …` and maps rowids to keyset positions (binary search on `m_aKeys`, or on a heap-sorted index when the keys are not ascending; also used by `pvFindKeyPos`). Unsorted chapters keep keyset (or source chapter) order.
- Chapter = `Positions(1..Count)` + `Ranks(pos)`; ranks drive GetNextRows/GetRowsAt/Compare/GetApproximatePosition/GetRowsAtRatio; bookmarks stay keyset positions (valid in every chapter). A row leaving a chapter (delete, or a written row no longer matching the WHERE — client cursor parity) keeps `-rank of next row` so `GetRowsAt` from its bookmark still works. `InsertRow(hChapter)` appends to the chapter, then the WHERE is rechecked. `SetIndex` remaps chapters by rowid. `GetView` rebuilds a view from the spec the chapter keeps.
- ADO client cursor string semantics = `CompareStringW(LOCALE_USER_DEFAULT, NORM_IGNORECASE | NORM_IGNOREKANATYPE | NORM_IGNOREWIDTH)` (word sort; ties keep row order; `'ss' = 'ß'`). Matched with SQL function `osq_sortkey(text)` (`LCMapString(LCMAP_SORTKEY | same flags)` BLOB, registered per connection in `SqliteOpen`, stdcall `AddressOf` callback works with winsqlite3 and VBSQLite cobj): used for text `= <> < <= > >=` and ORDER BY. `LIKE 'x*'`/`'*x*'` (`BEGINSWITH`/`CONTAINS`) → `GLOB` with `[Xx]` per letter (native, Unicode case-insensitive; winsqlite3 has no ICU so `LIKE`/`NOCASE`/`upper()` are ASCII-only). NULL criteria → `IS [NOT] NULL`.
- The client cursor cannot sort `ISLONG` (`TEXT`) columns at all (`DB_E_CANTORDER` from the Cursor Engine); the server view can. `TestServerFilter` compares server vs client for 11 filters, 3 sorts, filter+sort, navigation (MoveLast/MovePrevious/AbsolutePosition/Bookmark) and AddNew/Delete/edit inside a filter.
- **FTS filter (2026-12-06):** `Field LIKE 'MATCH(query)'` (or `=`/`<>`) on a server keyset cursor runs `query` verbatim as an FTS query on the column. Syntax chosen by the user. ADO's parser rejects any operator besides `< > <= >= <> = LIKE` (error 3001); `LIKE 'x'` without leading/trailing `*`/`%` reaches IViewFilter as plain EQ, `LIKE 'x*'` as BEGINSWITH (the trailing `*` is eaten, hence the parentheses), middle wildcards stay literal. Match is case-sensitive on `MATCH(` and needs the closing `)`.
- `cOsqFts` (one per data source, `frFts`): first an FTS3/4/5 table of the same schema with `content=` the table and the column (parsed from `sqlite_master`, probed so FTS5 is skipped where not compiled in, `content_rowid` honored). Else a temp `fts4(c, tokenize=unicode61)` index `temp.osq_fts_N` filled from the column, temp triggers (`AFTER INSERT/DELETE/UPDATE ON "main"."t"`) keep it in sync with own writes on writable connections, `PRAGMA data_version` change → refill, missing table (rolled back) → recreate; checked on SetFilter and every OpenViewChapter. Snapshots (views, statements) get an untracked temp index dropped with the rowset. Condition: `rowid IN (SELECT rowid FROM fts WHERE col MATCH ?n)`, `NOT (...)` for `<>`.
- Release cobj SQLite is 3.53.4 with FTS3/4/5 (+ parenthesis syntax, unicode61; the FTS5 `trigram` tokenizer comes with FTS5, also in winsqlite3, unused: Alda 56 columns build 4.5 s/110 MB vs unicode61 1.9 s/22 MB, while a substring GLOB scan of all 56 columns takes 0.53 s and of Name 0.07 s) and `OMIT_AUTOINIT` (`SqliteOpen` calls `sqlite3_initialize`); `cobj\build.bat` builds it from VBSQLite's `Lib` (default `C:\Work\Temp\VBSQLite\Lib`): stubs with VC98, the helper with VS2015 v140 through `cobj\osq_sqlite3.c` (`/MD /Zl /GS- /arch:IA32`, `SQLITE_OMIT_SEH`, no C99 math, own `localtime_r`, shims `_ftol2`/`_alldvrm`/`_aulldvrm` and stdcall wrappers of CRT math functions SQL math calls through pointers) so the VB6 linker links it against the VC98 MSVCRT; 2x faster than a VC98 build (Alda 56-column FTS5 index 1.9 s vs 3.9 s). VBSQLite's own `Bin\sqlite3win32helper.cobj` (2026-12) is x64 by mistake. `src\sqlite3win32stubs.bas` has `Public Function/Sub stub_sqlite3_*` wrappers of `Private Declare ... Lib "winsqlite3"` (as VBSQLite): VB6 calls a Declare through `DllFunctionCall` in the calling module, never through the module object, so with plain `Public Declare` stubs (until 2026-12-06) the replaced `sqlite3win32stubs.obj` was dead and every "static" build (release DLL included) still loaded winsqlite3.dll. The cobj defines `?stub_sqlite3_X@sqlite3win32stubs@@AAGXXZ` naked jumps, so the module may only hold stubs listed in VBSQLite's `sqlite3win32stubs.cpp` (`DECLFUNC`), else LNK2001. Check a static build by its loaded modules (no winsqlite3.dll). Test winsqlite3 3.53.4 has FTS3/4/5. `run-tests.ps1 -Cobj` links `cobj\sqlite3win32helper.cobj` with VC98 CL.EXE into `cobj\winsqlite3.dll` and puts it next to the test EXE for the run. One temp FTS index per table over all text columns (FTS5 when `sqlite_compileoption_used('ENABLE_FTS5')`, else FTS4), the db's own FTS tables preferred; `MATCH(q)`/`MATCH(Col: q)` one column, `MATCH({A B}: q)`/`MATCH(*: q)` words in any of the columns (FTS5 `{c1 c2} : (q)` with quoted words, FTS4 `(c1:w OR c2:w)` per word, phrases joined by dots). GUID columns (`UNIQUEIDENTIFIER`/`GUID` decl type, `DBTYPE_GUID` since 2026-12-06) are left out of FTS (`cOsqRowset.frIsFullTextColumn` takes text DBTYPEs only): their hex tokens nearly doubled the build (Alda 25 of 81 text columns). Alda 56 text columns: first `*:` filter incl. temp index build 2.1 s on the release cobj, 3.1 s on winsqlite3 (`run-tests.ps1 -FtsBuild`), queries 2-30 ms.
