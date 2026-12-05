# OledbSqlite — Project Memory

Detailed roadmap and interface breakdown: [doc/PLAN.md](doc/PLAN.md).

## Core Goal & Entry Point

- Factory entry point: `Set cn = cSqliteDb.Open("x.db", CacheSizeMB:=100)` returning a standard `ADODB.Connection`.
- **No registered OLE DB provider:** `ADODB.Connection` is constructed via `ADOConnectionConstruction15.WrapDSOandSession(pDSO, pSession)` over lightweight in-process DataSource and Session objects. (`ADORecordsetConstruction` is also available for standalone rowsets.)
- **Target use case:** `adUseServer` recordsets supporting `RecordCount`, `MoveFirst`/`MovePrevious`/`MoveLast`, `Bookmark`, `AbsolutePosition`, and complex binding to a grid control (e.g. 100 columns × 100k rows) without caching the whole rowset in memory.
- Users can freely choose `adUseServer` or `adUseClient` on recordsets opened from `cn`.
- **Initial scope (90% goal):** `adCmdTableDirect` on both **tables** and **views** (with Command still executing arbitrary SQL for `cn.Execute` and CCE-generated DML/Resync).

## Cursor & Memory Architecture

- **Memory limit:** `PRAGMA cache_size` (negative value in KiB, e.g. `-102400` ≈ 100 MB) bounds SQLite's page cache per connection (including writes via `cache_spill`). `sqlite3_soft_heap_limit64` is an optional process-wide safety net.
- **Tables (`adUseServer`):** Keyset cursor — load `SELECT rowid FROM t ORDER BY rowid` into an in-memory array (8 B/row ≈ 800 KB for 100k rows). Fetch rows on demand via `SELECT * FROM t WHERE rowid = ?` + small provider LRU cache (e.g. ~1000 rows). Updatable directly by `rowid`.
- **Views (`adUseServer`):** Static snapshot materialized via `INSERT INTO scr.v_N SELECT * FROM v` into a private disk-backed scratch DB (`ATTACH '' AS scr`) with bounded `PRAGMA scr.cache_size` and `PRAGMA temp_store = FILE`. Read-only.
- **Tables & Views (`adUseClient`):** Forward-only rowset + `IColumnsRowset` metadata (`BASETABLENAME`, `BASECOLUMNNAME`, `KEYCOLUMN`, `ISAUTOINCREMENT`) so ADO's Client Cursor Engine (CCE) can cache, edit, and resync.
- **Lock types:** `adLockReadOnly`, `adLockOptimistic` (immediate by `rowid`), `adLockPessimistic` downgraded to optimistic. `adLockBatchOptimistic` handled by CCE on client-side; `IRowsetUpdate` deferred for server-side.

## SQLite Binding & Packaging (Borrowed from `C:\Work\Temp\TC6`)

- Reuse TC6's `sqlite3win32stubs.bas` (275 stdcall `stub_sqlite3_*` declares targeting `winsqlite3`, no cdecl/variadic), `sqlite3win32helper.bas`, `replace_cobj.bat`, and `cobj\*.cobj` (VBSQLite 3.51.x).
- **Two distribution modes from the same source:**
  1. **ActiveX DLL (primary):** built from VB6 IDE with custom linker add-in (`[VBCompiler] LinkBefore=replace_cobj.bat`) → statically links SQLite 3.51.x (no `winsqlite3.dll` dependency, runs on XP too), deployed reg-free via manifest for `cSqliteDb`.
  2. **Embedded directly in app EXE:** modules added to the EXE project → calls OS `winsqlite3.dll` (Win10+), no linker add-in, no registration.
- **Verified capabilities:**
  - OS `winsqlite3.dll` on this machine: **3.53.4** (both System32 and SysWOW64), stdcall, exports `sqlite3_column_table_name`, `sqlite3_column_origin_name`, `sqlite3_table_column_metadata`, `sqlite3_soft_heap_limit64`, `sqlite3_hard_heap_limit64`.
  - TC6 `cobj\*.cobj`: **3.51.x**, compiled with `ENABLE_COLUMN_METADATA`, `THREADSAFE`, `OMIT_DEPRECATED`; exports `stub_sqlite3_column_table_name`, `stub_sqlite3_column_origin_name`, `stub_sqlite3_column_decltype16`, `stub_sqlite3_table_column_metadata`, `stub_sqlite3_soft_heap_limit64`, `stub_sqlite3_changes64`, `stub_sqlite3_last_insert_rowid`, `stub_sqlite3_win32_set_directory16`.
- **Rules from dual-mode binding:**
  - Only call already-declared `stub_sqlite3_*` functions (no new declares or data symbols like `sqlite3_temp_directory`).
  - Set temp directory via `stub_sqlite3_win32_set_directory16` (`PRAGMA temp_store_directory` is absent under `OMIT_DEPRECATED`).
  - Lazy init in `cSqliteDb.Open` (no `Sub Main` / DLL-only hooks); compile-time-only OLE DB typelib; prefixed module/public names so embedding in an EXE (possibly alongside TC6) does not collide.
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
- Untyped expressions (e.g. in views) → infer from first non-NULL row, fallback `adVarWChar`.

## Target Grid Control

- **Janus GridEx 2000** as built from `C:\Work\Temp\DecompiledGridEX20` (branch `main`), used with `DataMode = jgexBound`. Its bound-mode fetching and sort/filter/edit behavior is read from that source code; a trace only confirms it. Note: `MSHFlexGrid` loads all rows when bound and is unsuitable.

## Naming, Platform and Test Data

- Project/DLL `OledbSqlite`, public class `cSqliteDb`; internal modules/classes prefixed `mdOsq*`/`cOsq*` (TC6's `sqlite3win32*` modules keep their names).
- VB6 x86 first; twinBASIC x64 after stage 5. Write `LongPtr` for every pointer/handle from the start; the typelib stays x86-only until then.
- Test data: real data from SQL Server database `Dreem20_Meik_2026_11_28` on server UCSDB (Windows login works) copied into SQLite: `usp_nom_Get_Contragents` (27 params, none defaulted, pass NULLs; wide result) and `usp_inv_Get_Documents` for the last 3 months up to 2026-11-28 (large). Test `.db` files contain customer data and stay out of git (`.gitignore`).

## VB6 & OLE DB Implementation Notes

- Compile-time typelib: `typelib/OledbSqliteHelper.odl` → `.tlb` via `typelib/make.cmd` (MKTYPLIB `/align 2`, LIBID `{DC7E7665-1EC7-4AB1-B0E4-D7D5FB0886FF}`). 61 interfaces (all OLE DB provider/consumer ones in the plan plus `IUnknownUnrestricted`, ADO construction, error, connection-point, `IDataConvert`), every method returns `long` with `[in]` by-value/`LONG_PTR` params; SDK structs, enums, HRESULTs and `STR_IID_*`/`STR_DBPROPSET_*`/`STR_CLSID_*` GUID strings. Supersedes `doc/oledbinterfaces.idl` (2018 reference only).
- Verified with a VB6 probe: VB6 honors the typelib's 2-byte packing incl. array stride (`DBPROPINFO` 30 B, `DBPARAMBINDINFO` 18 B, `DBPROP.vValue` @36); `VB6 /make` works with the `.tlb` referenced by path, unregistered; `IDataConvert` (msdadc) and `ADOConnectionConstruction15` QI on `ADODB.Connection` are callable.
- Use **lightweight COM objects** (`.bas` vtables) for OLE DB objects because VB6 `Implements` cannot return success HRESULTs (`S_FALSE`, `DB_S_ENDOFROWSET`, `DB_S_BOOKMARKSKIPPED`, `DB_S_ERRORSOCCURRED`) or populate out-params when returning `DB_E_ERRORSOCCURRED`.
- Reuse Windows built-in `IDataConvert` (`msdadc.dll`) for type conversions and `CLSID_EXTENDEDERRORINFO` (`msdaer.dll`) for `cn.Errors`.
- Key pitfalls to guard against: HROW refcounting vs LRU eviction, `CoTaskMemAlloc` memory ownership, `IRowsetNotify` reentrancy.

## Stage Order (decided 2026-12-05)

0 spike → 1 connection → 2 server-side tables read-only → 3 server-side tables updatable → 4 views (server-side snapshot, read-only) → 5 client-side (CCE) → 6 optional extras. Client-side is "as much as possible without complicating the code": reuse the stage-2 forward-only rowset + `IColumnsRowset`, no separate client rowset, no SQL pattern recognition in Command; CCE updates only if they reduce to parameterized commands; `@@IDENTITY`/Resync for `AddNew` are optional (stage 6). Details in `doc/PLAN.md` → Етапи.

## Stage 0 Spike — Hypotheses to Verify Before Coding

1. `ADOConnectionConstruction15.WrapDSOandSession` with custom lightweight DSO/Session: exact QI and property calls ADO makes.
2. Reference trace against Jet/ACE for `adCmdTableDirect` under `adUseServer`. The `adUseClient`/CCE trace (does CCE call `IOpenRowset` or rewrite to `SELECT * FROM t`? what does it send after `AddNew`?) is deferred to stage 5.
3. Janus GridEx (DecompiledGridEX20 source) with `adUseServer` recordset: does `jgexBound` fetch only visible rows or cache all 100k rows internally? Does it call `rs.Sort`/`rs.Filter` (and does ADO delegate those to `IRowsetView` on server cursors)?
4. `DBTYPE_I8` (`adBigInt`) behavior in VB6 `Field.Value` and Janus GridEx.