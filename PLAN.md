# SQLite → ADODB without a registered provider (plan v4)

## Goal

```vb
Set cn = SqliteOpenConnection("Data Source=x.db;Cache Size=100")    ' an ordinary ADODB.Connection

rs.CursorLocation = adUseServer                         ' or adUseClient, the user's choice
rs.Open "Customers", cn, adOpenKeyset, adLockOptimistic, adCmdTableDirect
Set GridEX1.ADORecordset = rs                           ' the only way GridEx binds
```

- `SqliteOpenConnection` of the GlobalMultiUse class `Provider` (`cSqliteFactory` until 2026-12-07) (the method cannot be called `Open`, a VB6 keyword) takes only a connection string and returns a **real `ADODB.Connection`**, created with `ADOConnectionConstruction15.WrapDSOandSession` over our own lightweight DataSource and Session objects. No registration: ADO is a system component and `SqliteOpenConnection` creates our objects without `CoCreateInstance`. Only `cn.Provider`, `cn.ConnectionString` and `cn.Open` by ProgID need `OledbSqlite.Provider` registered or in a manifest.
- At first recordsets are opened only with **`adCmdTableDirect`** over **tables** and **views**.
- **`adUseServer`**: a cursor with bounded memory (`RecordCount`, `Move*`, `Bookmark`, `AbsolutePosition`, grid binding).
- **`adUseClient`**: ADO's standard CCE over our forward-only rowset. Memory is the user's choice here, because the CCE caches everything.
- SQLite is embedded the way **TC6** does it: development uses `winsqlite3.dll`, the release build links it statically. See below.

---

## SQLite binding (as in TC6)

Source: `C:\Work\Temp\TC6` (`src\sqlite3win32stubs.bas`, `src\sqlite3win32helper.bas`, `src\replace_cobj.bat`, `cobj\*.cobj`, `TC6SQLite.vbp`).

| Mode | How it works | SQLite |
|---|---|---|
| **IDE / headless `VB6 /make`** | `sqlite3win32stubs.bas` holds `Public Function/Sub stub_sqlite3_Xxx` wrappers around `Private Declare ... Lib "winsqlite3" Alias "sqlite3_Xxx"` (stdcall functions, no cdecl/variadic, as in VBSQLite). `sqlite3win32helper.bas` holds the constants | Windows' `winsqlite3.dll` (10+, the version changes with updates) |
| **Release (VB6 IDE + custom linker add-in, or `prj\build-dll.ps1`)** | In the `.vbp`: `[VBCompiler] LinkBefore=replace_cobj.bat`. Before linking, the `.obj` files of the two modules are replaced with the prebuilt `cobj\*.cobj`. The `stub_sqlite3_*` symbols point into the embedded SQLite | **3.53.4** with FTS5, statically linked, with every feature of `winsqlite3.dll` too (`cobj\osq_sqlite3.c` adds the ones VBSQLite's helper leaves out). Does not need `winsqlite3.dll` |

The wrappers are needed because VB6 calls a `Declare` through `DllFunctionCall` in the calling module, not through the module that declares it. With plain `Public Declare` stubs (until 2026-12-06) the replaced `sqlite3win32stubs.obj` was never used and every "static" build still loaded winsqlite3.dll. The cobj defines naked jumps `?stub_sqlite3_X@sqlite3win32stubs@@AAGXXZ`, so the module may only hold the stubs listed in VBSQLite's `sqlite3win32stubs.cpp` (`DECLFUNC`), otherwise LNK2001. A static build is checked by its loaded modules (no winsqlite3.dll): the string `winsqlite3` stays in VB's Declare table in both builds.

`cobj\build.bat` builds the `.cobj` files from VBSQLite's source (`Lib`): the stubs with VC98, the helper with Visual C++ 2015 (v140) through `cobj\osq_sqlite3.c` (`/MD /Zl /GS- /arch:IA32`, `SQLITE_OMIT_SEH`, shims for CRT functions), so the VB6 linker links it against the VC98 MSVCRT. It runs twice as fast as a VC98 build. The build has `ENABLE_COLUMN_METADATA`, `THREADSAFE`, FTS3/4/5, RTREE, math functions and `OMIT_DEPRECATED`. `OMIT_AUTOINIT` is out since 2026-12-09, so callers of the exported API need no `sqlite3_initialize` (`SqliteOpen` still calls it). It has every function we need: `column_table_name`, `column_origin_name`, `column_decltype16`, `table_column_metadata`, `soft_heap_limit64`, `changes64`, `last_insert_rowid`, `libversion_number`, `win32_set_directory16`.

**The helper stays on VS2015 with `/arch:IA32` (decided 2026-12-10).** Compilers compared on the static SQLite alone (one DLL per compiler linked by VC98, i9-12900K, best of two passes, 83,758 rows × 56 text columns), ms:

| | VC6 `/O2 /Og-` (VBSQLite's own) | VC6 `/O2` | VS2015 | VS2015 SSE2 | VS2026 (19.52) | VS2026 SSE | VS2026 SSE2 |
|---|---|---|---|---|---|---|---|
| FTS5 index build | 4173 | 3302 | **2020** | 2023 | 2024 | 2241 | 2283 |
| FTS5 prefix queries (quick filter) | 31.7 | 26.8 | **13.0** | 12.5 | 12.0 | 11.9 | 12.1 |
| FTS4 index build | 5143 | 4227 | **2723** | 2793 | 2775 | 3010 | 3082 |
| Scan of all columns | 900 | 699 | **500** | 507 | 526 | 528 | 537 |
| All FTS tests vs VS2015 (geometric mean) | 1.91× | 1.50× | **1.00×** | 1.00× | 0.99× | 1.04× | 1.06× |

- VS2026 gains nothing (differences under 5% are noise) and makes the DLL 15% bigger. It works for XP on paper: one more CRT shim (`__ftoul2_legacy`), the same imports, subsystem 4.00, but it was not run on XP and Microsoft does not support XP with it.
- SSE is no gain either. With VS2026 it slows the index build by 11–22%, most likely because of `cmov`, which comes with `/arch:SSE` already. XP itself requires no SSE (Pentium 233 MHz), and `/arch:SSE2`, the default of both compilers, needs more shims for the VC98 CRT.

What follows for us:
- **We copied** `sqlite3win32stubs.bas` (later with the wrappers above), `sqlite3win32helper.bas`, `replace_cobj.bat` and `cobj\`, and added the `[VBCompiler]` section to our `.vbp`. The `.cobj` files are now built by `cobj\build.bat`. The UTF-8 helpers (`ToUtf8Array`/`FromUtf8Array`) come from TC6's `mdGlobals.bas` or are rewritten. The `*16` (UTF-16) variants can be used for names and text to avoid conversions.
- **Only the declared `stub_sqlite3_*` functions are allowed.** A new `Declare` with another name, or access to a data symbol (e.g. `sqlite3_temp_directory`), works with winsqlite3 but has no symbol in the embedded build.
- **Temp directory:** `stub_sqlite3_win32_set_directory16(SQLITE_WIN32_TEMP_DIRECTORY_TYPE, path)`, not `sqlite3_temp_directory` or `PRAGMA temp_store_directory` (the latter is missing under `OMIT_DEPRECATED`).
- **The engine version may differ** between development (winsqlite3, now 3.53.4) and release (cobj, now 3.53.4 too). New SQL features are checked with both.
- **Tests run in two modes**, as in TC6: on winsqlite3, and with `run-tests.ps1 -Cobj` on the embedded SQLite (the helper cobj is linked into `cobj\winsqlite3.dll` and copied next to the test EXE).
- **The release is built from the VB6 IDE with the add-in loaded, or with `prj\build-dll.ps1`.** Headless `/make` skips `LinkBefore`, so the script swaps the objects itself before LINK and produces `bin\OledbSqlite-winsqlite.dll` (winsqlite3) and `bin\OledbSqlite.dll` (cobj, the registered one), both signed with `bin\sign_OledbSqlite.bat` unless `-NoSign`. Each DLL has its PDB next to it, and release zips carry both. UPX was dropped (2026-12-09): it removed the debug directory, so the PDB no longer matched the DLL, it made each process hold the whole image in private memory, it invites antivirus false positives, and it saved only ~190 KB in the zip (951 vs 759 KB). `DllBaseAddress=&H5C000000` (2026-12-09, the user's choice): above every binary the original application ships (its components take 8 MB slots from `&H3F000000` to `&H48800000`, the highest third-party one ends at `&H5BADA000`, one more at `&H7BAB0000`) and below the system DLLs that ASLR places downward from the top (down to `&H68040000` in a running instance), so the DLL (1.8 MB static) loads without relocations. SQLite in the PDB (2026-12-09): the VB6 LINK.EXE cannot read the CodeView C13 of v140 (`cobj\fix-object.ps1` drops it) and writes only external COFF symbols as PDB publics, while SQLite's internal functions are static, so a crash inside SQLite showed only the nearest API function. `fix-object.ps1` now makes the static functions of the helper object external (3698, no clash in the link) and `build.bat` compiles it with `/Oy-`, because the PDB has no frame data for these functions and a debugger walks the stack through them only by EBP. A break in `countStep` now shows `countStep` ← `sqlite3VdbeExec` ← `sqlite3Step` ← `sqlite3_step` ← `mdOsqSqlite::SqliteStep` ← ADO. Function names only, no line numbers. The PDB grew 1.31 → 1.43 MB, the FTS build benchmark stayed at 5.2 s. SQLite API exported (2026-12-09): `fix-object.ps1 -ExportApi` appends `/EXPORT:sqlite3_x=_sqlite3_x@N` (`,DATA` for `sqlite3_version`, `sqlite3_temp_directory`, `sqlite3_data_directory`) to the `.drectve` section of the helper object for every `sqlite3_*` symbol that was external before the statics were promoted (`sqlite3_geopoly_init` and `sqlite3_get_table_cb` are static and stay out), so any image linked with the cobj exports them, 297 in all: winsqlite3's names and stdcall ABI minus its 10 deprecated or debug ones, plus `carray`, `regexp_init`, `normalized_sql`, `unlock_notify` and the win32 heap ones. A response file through `LinkSwitches` did not work: LINK.EXE does not run in a known folder. The static grid EXE exports them too (harmless, `.lib`/`.exp` are ignored). VBSQLite's helper defined `SQLITE_OMIT_AUTOINIT`, so a foreign caller's first `sqlite3_open_v2` crashed without `sqlite3_initialize`; the line was removed from `C:\Work\Temp\VBSQLite\Lib\sqlite3win32helper.c` (the user's choice, the gain is one branch in a few entry points), `SqliteOpen` still calls `sqlite3_initialize`. The `.vbp` has `VersionCompanyName="Unicontsoft"` and the copyright.
- **Embedding happens in the project that contains the two modules.** In a separate ActiveX DLL (the main case) SQLite is linked statically (reg-free manifest, verified). If the modules go straight into the application's EXE, it uses `winsqlite3.dll` with no add-in and no registration.
- **No `#If Win64` needed.** The declares are already compatible with VB6 x86 and twinBASIC x64 (`Currency` for int64 on x86, an enum shim for `LongPtr`).
- **x64 (twinBASIC) comes later, after stage 5.** The code already uses `LongPtr` for every pointer and handle and does not rely on x86 struct sizes. The typelib is x86 only for now; a win64 variant comes with the x64 build.

---

## Decisions

### Packaging: one source, two ways to use it
| Way | SQLite | Registration |
|---|---|---|
| **Separate ActiveX DLL** (the main case) | release from the IDE with the linker add-in or `prj\build-dll.ps1` → embedded 3.53.4 with FTS5 | reg-free manifest for the public class (`Provider`), example in `README.md` |
| **Embedded in the EXE** (the `.bas`/`.cls` files are added to the application's project) | `winsqlite3.dll` (Windows 10+), no add-in | none |

What the code needs to work both ways:
- All OLE DB objects are lightweight (`.bas` vtables) or non-public classes. Only the factory class is public.
- The typelib with the OLE DB interfaces is **compile time only**. It is neither shipped nor registered, since there is no marshalling between apartments.
- The code depends on nothing that only a DLL has (`Sub Main`, initialization on load). Initialization happens lazily in `SqliteOpenConnection`.
- Module names and public symbols carry the project prefix so they do not clash with the application's code. The `sqlite3win32*` modules may already be in the EXE from TC6 and are then shared.
- Tests run in both modes: against the source (winsqlite3) and against the release DLL (embedded SQLite).

### Types (by the column's declared type, dates as in RC6/TC6)
| Declared type (substring, case-insensitive) | ADO / DBTYPE | Note |
|---|---|---|
| `BIGINT`, `BIGINTEGER`, `INT64`, `INT8`, `UNSIGNED BIG INT` | `adBigInt` / `DBTYPE_I8` | The standard OLE DB type (as SQL Server's `bigint`). What VB6 gets in `Field.Value` (Decimal or VT_I8) and how GridEx shows it was checked in the spike |
| `INTEGER`, `INT`, `MEDIUMINT` | `adInteger` / `DBTYPE_I4` | A value out of range gives `DBSTATUS_E_DATAOVERFLOW`. Risk: `INTEGER PRIMARY KEY` with rowid > 2³¹. `Integer As BigInt=True` reports them as `adBigInt` |
| `SMALLINT`, `INT2` / `TINYINT` | `adSmallInt` / `adUnsignedTinyInt` | |
| `BIT`, `BOOL` | `adBoolean` | As in RC6: a value >= 1 is True |
| `REAL`, `FLOAT`, `DOUBLE` | `adDouble` | |
| `MONEY`, `CURRENCY` | `adCurrency` | |
| `DECIMAL`, `NUMERIC` | `adDouble` | SQLite stores them as REAL or INTEGER |
| `SHORTDATE` | `adDBDate` | Stored in the `DateTime Format` (`yyyy-mm-dd` text by default), the time of day dropped on read |
| `TIME` (not `DATETIME`/`TIMESTAMP`) | `adDBTime` | Stored as `hh:nn:ss` text, the date dropped on read |
| contains `DATE` or `TIME` | `adDate` / `DBTYPE_DATE` | **As in RC6** by default (`DateTime Format=ISO8601`). Read: ISO text is parsed, a number is a **VB date serial** (not julian), invalid text becomes NULL. Write: ISO text `yyyy-mm-dd hh:nn:ss` (as `GetDateString`/`BindVariant` in TC6). The other formats (`UnixEpoch`, `JulianDay`, `Ticks`, `InvariantCulture`, `CurrentCulture`, as in System.Data.SQLite) store dates in their own form with whole seconds and no time zone conversion, and still read ISO text |
| `UNIQUEIDENTIFIER`, `GUID` | `adGUID` / `DBTYPE_GUID` (16) | Checked before the others. Stored as a 16-byte BLOB in SQL Server's `binary(16)` order (Data1–3 little-endian, as .NET `Guid.ToByteArray()`), or as `{...}` text with `Binary GUID=False`, the cached value is `{XXXXXXXX-…}`. GUID text of older databases is still read. Writes, `Seek` keys and `adGUID` parameters become BLOBs. Filter: `=`/`<>` → `col IN (?blob, ?'{UPPER}')`, ranges compare BLOBs, `LIKE` → `osq_guid_str(col) GLOB`. SQL functions `osq_guid(x)` and `osq_guid_str(x)` |
| `CHAR(n)`, `VARCHAR(n)`, `NVARCHAR(n)` | `adVarWChar(n)` | |
| `TEXT`, `CLOB` without size | `adLongVarWChar` (memo) | With the `Text Column Size=N` option it becomes a fixed `adVarWChar(N)` |
| `BLOB` | `adLongVarBinary` | |
| no declared type (common in views) | from the first non-NULL row, fallback `adVarWChar` | |

### Grid: Janus GridEx
The test and target grid is **Janus GridEx 2000**, the build from `C:\Work\Temp\DecompiledGridEX20` (branch `main`). Its behavior was established from its code:
- It binds **only** with `Set GridEX1.ADORecordset = rs` (then `DataMode` becomes `jgexADO`). There is no `DataSource`/OLE DB path.
- It requires `rs.Supports(adBookmark)` and `adMovePrevious`.
- It walks the bookmarks in blocks of 100 (`CacheSize = 100`, `MoveFirst`/`MoveNext`), then sets `CacheSize = 1` back. The RecordNavigator timer goes through all rows this way in the background.
- It reads the visible rows by positioning on `Bookmark` and reads every field of the row. After `rs.Bookmark = x` it reads `rs.Bookmark` back and expects **the same value**.
- It does not use `RecordCount`, `AbsolutePosition`, `Sort`, `Filter`, `Resync` or ADO events.
- Sort, grouping, Find, `MoveLast`, printing and saving a new row go through `LoadEntireRecordset` plus a bookmark seek for every row.
- Editing: `Field.Value = …` and `Update` per row, `AddNew`, `Delete adAffectCurrent`. After `Update` it does `rs.Bookmark = rs.Bookmark`, and on `DB_E_DELETEDROW`/`DB_E_BADBOOKMARK` it reloads everything.
- Trap: Rebind reopens through the connection string. `cn.ConnectionString` works since `OledbSqlite.Provider` (see the spike results), and `cn.Open` of it works while a connection of `SqliteOpenConnection` is open.

What follows for us:
- Bookmarks must be stable (rowid or keyset position), and `GetRowsAt`/`GetRowsByBookmark` must be cheap.
- The LRU cache must load consecutive keyset blocks at once (prefetch), because the walk is sequential.
- Sort/Filter on a server cursor run in SQLite through `IRowsetView` (`IViewFilter` becomes WHERE, `IViewSort` becomes ORDER BY), otherwise ADO reads every row. See "UI test with GridEX (`test/grid`)".

---

## How ADO reaches us

```mermaid
sequenceDiagram
  participant App
  participant F as Provider
  participant ADO as ADODB.Connection / Recordset
  participant S as Session (ours)
  participant R as Rowset (ours)
  App->>F: SqliteOpenConnection("Data Source=x.db;Cache Size=100")
  F->>F: sqlite3_open_v2, PRAGMA cache_size, temp_store=FILE
  F->>ADO: New Connection + WrapDSOandSession(DSO, Session)
  F-->>App: cn
  App->>ADO: rs.Open "t", cn, ..., adCmdTableDirect
  ADO->>S: IOpenRowset::OpenRowset("t", requested props)
  alt adUseServer
    S->>R: keyset (table) or snapshot (view)
  else adUseClient
    S->>R: forward-only rowset, CCE reads everything
  end
  R-->>ADO: IRowset
```

Commands (`cn.Execute`, and with `adUseClient` the CCE-generated `UPDATE`/`INSERT`/`DELETE`/`SELECT … WHERE key=?`) go through our **Command** object. It passes the SQL straight to `sqlite3_prepare`, i.e. **arbitrary SQL**. Command results with rows are **forward-only, read-only**. Scrolling cursors are only for `adCmdTableDirect` (in stage 6 SELECTs that ask for scrolling become a static snapshot).

---

## Cursors

| | Table (with rowid) | View |
|---|---|---|
| **`adUseServer`** | **Keyset:** an in-memory array of rowids (8 B/row, i.e. ~800 KB for 100k). Rows are read with `SELECT * FROM t WHERE rowid=?` + a small LRU cache. Updatable | **Static snapshot:** `INSERT INTO temp.osq_snapshot_N SELECT * FROM v` in the on-disk `temp` schema with its own `cache_size`, rowid = 1..N. Read-only |
| **`adUseClient`** | Forward-only rowset + metadata for the CCE (base table, key = rowid/PK). Updatable through the CCE | Forward-only rowset. Read-only (or through the CCE when the columns lead to a single base table, later) |

ADO `CursorType` mapping with `adUseServer`:
- `adOpenForwardOnly` → streaming `sqlite3_step`.
- `adOpenStatic`, `adOpenKeyset` and `adOpenDynamic` → keyset for tables, snapshot for views. ADO reports the type actually obtained.

`LockType`:
- `ReadOnly` and `Optimistic` (writes on `rs.Update`, by rowid).
- `Pessimistic` → downgraded to optimistic. ADO reports it as `adLockBatchOptimistic` but still writes on `rs.Update`.
- `BatchOptimistic` server-side goes through `IRowsetUpdate` (`UpdateBatch`/`CancelBatch`). Client-side the CCE handles it.

### Memory
| Key in the connection string of `SqliteOpenConnection` | Meaning |
|---|---|
| `Cache Size` | MB, `PRAGMA main.cache_size`, page cache of the main database. `PRAGMA temp.cache_size` (snapshots and temp tables) is always 20% of it |
| `Temp Directory` | `sqlite3_win32_set_directory16` (default `%TEMP%`) |
| `Cursor Cache Rows` | the provider's LRU cache (about 1000 rows) |

For server-side tables memory is ≈ `Cache Size` + the key array + the LRU cache, regardless of the table size. All keys are in "Connection string" below.

---

## Connection string

The whole string goes to the DSO as the provider string and is parsed by OLE DB rules (`GetConnStrOption` in `mdOsqGlobals`): keys are case-insensitive and lose spaces and underscores before matching (`Journal Mode`, `JournalMode` and `journal_mode` are one key), the last of repeated keys wins, values may be quoted with `"` or `'` (needed for `;` or trailing spaces), and a doubled quote inside is a literal one. Jet and SQLOLEDB work the same way; only ADO's own pre-parse for `Provider=` does not keep `;` inside single quotes. An invalid value raises `E_INVALIDARG`.

| Key | Default | Implementation |
|---|---|---|
| `Data Source` (`Database`, `Filename`) | required without `hDB` | `sqlite3_open_v2` with `SQLITE_OPEN_URI` |
| `hDB` (`Database Handle`) | | an open `sqlite3*` shared instead of `Data Source` (SQLite 3.44+). The PRAGMA options change it only when given |
| `Mode` | `ReadWriteCreate` | `ReadWrite` opens without `SQLITE_OPEN_CREATE`, `ReadOnly` (or `Read`) read-only |
| `Cache Size`, `Temp Directory`, `Cursor Cache Rows` | 100, `%TEMP%`, 1000 | see "Memory" |
| `Busy Timeout` | 5 | seconds (a Double) → `sqlite3_busy_timeout` in ms |
| `Text Column Size` | 0 | TEXT columns without a length as `adVarWChar(n)` |
| `Journal Mode` | the file's own | `PRAGMA journal_mode` (`WAL`, `DELETE`, `TRUNCATE`, `PERSIST`, `MEMORY`, `OFF`) on read/write connections only. WAL is stored in the file: a commit does not wait for open readers, and they see their snapshot. Not the default, because it changes the user's file and does not work on network shares or read-only media |
| `Page Size` | SQLite's 4096, 8192 with `RC6 Compat` | `PRAGMA page_size` before the first write of a new file (`page_count` 0, read/write), so `VACUUM` never changes an existing file. 512..65536, a power of two. Not with `Password`, the cipher format sets it. The default follows RC6, whose SQLite is built with `DEFAULT_PAGE_SIZE=8192` |
| `Synchronous` | SQLite's `FULL` | `PRAGMA synchronous` (`OFF`, `NORMAL`, `FULL`, `EXTRA`) |
| `Locking Mode` | SQLite's `NORMAL` | `PRAGMA locking_mode` (`NORMAL`, `EXCLUSIVE`) |
| `Foreign Keys` | unchanged | tri-state as in Microsoft.Data.Sqlite: empty leaves `PRAGMA foreign_keys` alone |
| `DateTime Format` | `ISO8601` | see "Types". Reaches rowsets, views and commands as `UcsOsqValueFlags` (`frValueFlags` of the DSO) |
| `Binary GUID` | True | False stores GUIDs as `{...}` text |
| `Integer As BigInt` | False | `INT`/`INTEGER` as `adBigInt` |
| `RC6 Compat` | False | RC6's `NOCASE`, collations, `LIKE` and untyped columns, see `README.md`. Not with `hDB` |

Earlier names are still read but no longer documented: `CacheSizeMB` and `BusyTimeoutMs` (milliseconds); the rest match after normalization. `RowCacheRows` was renamed to `Cursor Cache Rows` without an alias.

**Naming decisions** (research of 2026-12-07, `doc/SQLite OLE DB ODBC providers.md`):
- There is no SQLite OLE DB provider to align with. Cherry City's `OleSQLite.SQLiteSource` (last change 2007) and O&K's `SQLITEDB` (2014) document only `Data Source`. The ODBC drivers (Werner's `sqlite3odbc.dll`, Devart) and the .NET providers spell the same options differently.
- Names and values follow Microsoft.Data.Sqlite/System.Data.SQLite where an option exists there (spaced Title Case, e.g. `DateTime Format` values), with no `Jet OLEDB:`-style prefix. Key normalization also accepts the PascalCase of Werner/FireDAC and the snake_case of sqlite-jdbc.
- `Connect Timeout` and `Default Timeout` are never aliases of `Busy Timeout`: they mean something else in OLE DB and .NET.
- An option's type stays fixed once released, in case it becomes a DBINIT property (MSOLEDBSQL broke connection strings by turning `Use Encryption for Data` from a bool into an enum).

**Open:**
- `Command Timeout`: semantics still to agree.
- `Password` and `Encryption` are stage 7 (below).
- `IMultipleResults` (`DBPROP_MULTIPLERESULTS` is "not supported" now), `DBSCHEMA_FOREIGN_KEYS` and `DBSCHEMA_PROVIDER_TYPES`.
- Rename `DBPROPSET_OSQDATASOURCEINFO`/`DBPROPSET_OSQROWSET` to `DBPROPSET_OSQ_*` (as `DBPROPSET_JETOLEDB_DBINIT`), with the same GUIDs.
- The options become real DBINIT properties (Data Link "All" tab, `IDataInitialize`) only if a registered provider is ever added; their descriptions would then be the spaced names above.

---

## Interfaces

| Object | Required | Later |
|---|---|---|
| **DataSource** | `IDBInitialize`, `IDBProperties` (DATASOURCEINFO: provider name and version, DBMS, properties for `cn.Properties`), `IDBInfo` (identifier quoting, keywords), `IDBCreateSession`, `IPersist` (`GetClassID` returns `E_NOTIMPL`) | `IDBDataSourceAdmin` |
| **Session** | `IGetDataSource`, **`IOpenRowset`** (DBID → `[main.]table`/`view`), `ISessionProperties`, `IDBCreateCommand`, **`ITransactionLocal`** (`BEGIN`/`COMMIT`/`ROLLBACK`, nested → `SAVEPOINT`) | `IDBSchemaRowset` (`OpenSchema`) |
| **Command** | `ICommand`, `ICommandText`, `ICommandProperties`, `ICommandWithParameters`, `IAccessor`, `IColumnsInfo`, `IConvertType`, rows affected from `sqlite3_changes()` | `ICommandPrepare`, `IMultipleResults` |
| **Rowset (common)** | `IRowset`, `IAccessor`, `IColumnsInfo`, `IRowsetInfo`, `IConvertType`, **`IColumnsRowset`** (BASETABLENAME, BASECOLUMNNAME, KEYCOLUMN, ISAUTOINCREMENT, used by the CCE) | |
| **Rowset (scroll)** | **`IRowsetLocate`**, **`IRowsetScroll`**, `IRowsetExactScroll`, `IRowsetIdentity` | `IRowsetFind`, `IRowsetIndex` (`rs.Index`/`rs.Seek`, natural with `adCmdTableDirect`), `IRowsetView` + `IChapteredRowset` (done, for keysets), `IConnectionPointContainer` + `IRowsetNotify` (ADO does not ask for them) |
| **Rowset (changes)** | **`IRowsetChange`** + **`IRowsetUpdate`** (without it ADO writes every field at once) | `IRowsetResynch` |
| Common | `ISupportErrorInfo` + error records (msdaer) for `cn.Errors` | |

Type conversions are done with `IDataConvert` (msdadc). Column types come from the declared type of the table or view (`sqlite3_column_decltype`).

### CCE specifics (`adUseClient` with updates)
- The `IColumnsRowset` metadata tells the CCE which table is the base table and which column is the key (rowid as a hidden key column, or the PK).
- The CCE generates parameterized `UPDATE … WHERE key=? [AND col=?]`. 0 affected rows is a conflict.
- The CCE asks for the new rowid after `AddNew` with `SELECT @@IDENTITY`. The Command replaces exactly that text with `SELECT last_insert_rowid()`, with no other SQL recognition (see stage 5).

---

## Stages

The order is: server-side tables (read, then update), views, client-side last. Each stage builds on the code of the previous one and introduces no new kind of rowset unless unavoidable.

| Stage | Work | Readiness criterion |
|---|---|---|
| 0 | **Spike:** copy the SQLite binding from TC6 (stubs, helper, cobj, `LinkBefore`), a framework for lightweight COM objects over `typelib/OledbSqliteHelper.tlb` (done). Minimal DSO/Session with a **trace** of every call during `WrapDSOandSession` and `rs.Open … adCmdTableDirect` with `adUseServer`. **Reference trace with Jet/ACE** for the same, and for Janus GridEx bound to a server-side recordset | We know what ADO calls for a server-side cursor and how GridEx reads from it. Confirmed that `WrapDSOandSession` works with our objects |
| 1 | **Connection:** `SqliteOpenConnection`, the pragmas, DSO/Session properties, transactions, Command for SQL without results (`cn.Execute "UPDATE …"`) | `cn.Properties`, `BeginTrans`/`CommitTrans`/`RollbackTrans`, `cn.Execute` |
| 2 | **Server-side tables, read-only:** keyset rowset, `IRowsetLocate`/`IRowsetScroll`/`IRowsetIdentity`, LRU, types through `IDataConvert`. `adOpenForwardOnly` as a streaming rowset over `sqlite3_step`, which stage 5 reuses as is | `RecordCount`, `Move*`, `Bookmark`, `AbsolutePosition`, forward-only reads. Janus GridEx over 100 columns × 100k rows with memory ≈ the budget |
| 3 | **Server-side tables with updates:** `IRowsetChange` + `IRowsetUpdate`, `adLockOptimistic` by rowid. New rows go to the end of the keyset, deleted ones are skipped and keep their bookmarks | Edit, AddNew and Delete from Janus GridEx and from code, inside and outside a transaction. `adLockPessimistic` is downgraded to optimistic |
| 4 | **Views (server-side):** static snapshot in the `temp` schema, read-only. The snapshot is a table with rowid 1..N, so it is read with the stage 2 rowset without a key array | `rs.Open "v", cn, , , adCmdTableDirect` with `adUseServer`. GridEx over a large view |
| 5 | **Client-side (CCE), as far as it is cheap:** the stage 2 forward-only rowset + `IColumnsRowset`. No separate client-side rowset and no SQL pattern recognition. Reading, Sort, Filter, Find and Save come from the CCE for free. Updates through the CCE only if they reduce to parameterized commands (`ICommandWithParameters`, rows affected from `sqlite3_changes()`). A CCE trace against Jet is done here too | Must: `adUseClient` over tables and views (Sort, Filter, Find, Save, disconnected recordset). If possible: `Update`, `UpdateBatch` and `Delete` on tables with conflict detection |
| 6 | Optional: CCE Resync (done), `IRowsetResynch` (server-side `rs.Resync`, done), `IRowsetFind` (not needed, ADO `Find` works without it), `IRowsetIndex` (Seek, done), `IDBSchemaRowset` (done), `WITHOUT ROWID` tables (done, server-side read-only), scrolling cursors for arbitrary SELECTs (done), updating views (client-side works through the base table, the server-side snapshot stays read-only) | |
| 7 | **Encryption (done):** SQLCipher's file format through a shim VFS (`mdOsqCipher`) and CryptoAPI, in both builds. `Password` and `Encryption` options, `PRAGMA rekey` | A file we create opens in sqlite3mc with `legacy=4` and the reverse, wrong password and tampered pages fail, rollback works through the encrypted journal |

---

## Risks
- **`WrapDSOandSession` with foreign objects:** documented, but used in a non-standard way. The spike has to show what ADO expects from the DSO (initialized state, which properties).
- **CCE + `adCmdTableDirect`:** whether the CCE opens through `IOpenRowset` or turns it into `SELECT * FROM t` through a Command. Both paths lead to the stage 2 forward-only rowset, so no pattern recognition is needed. Checked with a trace against Jet in stage 5.
- **VB6 lightweight objects:** success HRESULTs, out parameters on errors, reference counting of HROWs, reentrancy with `IRowsetNotify`.
- **Snapshot of a large view:** takes time to open and as much disk space as the result.

## Project layout
- `README.md` (overview, examples, reg-free manifest), `LICENSE` (MIT), this `PLAN.md` and `MEMORY.md` (working notes).
- `src/`: all provider code (`Provider`, `cOsq*`, `mdOsq*`, `sqlite3win32*`).
- `prj/OledbSqlite.vbp`: the release DLL. Built from the VB6 IDE with the custom linker add-in (`LinkBefore=replace_cobj.bat` replaces the `.obj` files with `cobj/*.cobj`; the add-in runs the batch file from the target folder, so it lives in `bin/` and takes the objects from `../cobj/`) or headless with `prj/build-dll.ps1`. The output goes to `bin/`, and `bin/OledbSqlite.cmp` is the binary compatibility target (CLSID of `Provider` `{298F1348-F114-4D9E-A8F0-DFFAE3DECF46}`, LIBID `{EEDB4955-45C7-4F4C-B0D1-A397073D15AE}`).
- `cobj/`: the prebuilt `.cobj` files of the embedded SQLite and `build.bat` + `osq_sqlite3.c` that rebuild them (see above).
- `test/export-ucsdb.ps1`: the test data (see "Test data"). `test/grid/build-grid.ps1` and `run-grid.ps1`: the GridEX demo, built into `test/grid/`, which has its own `replace_cobj.bat` (`..\..\cobj`) for the IDE linker add-in. The test EXE is built into `test/`, where the test databases and logs live too (the grid reads `..\test_db*.db`); `bin/` keeps only the DLLs.
- `test/OledbSqliteTest.vbp` + `test/run-tests.ps1`: a Standard EXE with the same code and the tests. Built headless with `VB6 /make` and a PDB (`CodeViewDebugInfo`), calls `winsqlite3.dll`, with Unattended execution, i.e. no MsgBox. `run-tests.ps1` always runs the EXE under `cdb.exe`: on an access violation it writes the registers and the stack to `test/cdb.log` and returns code 4. It kills the process after `-TimeoutSec`, and `-PageHeap` enables full page heap for that run only. Results go to `test/testrun.log`, and with `-Trace` every OLE DB call goes to `test/trace.log`.
- `typelib/`: the OLE DB typelib, compile time only.
- `contrib/RC6/`: a template of RC6's `cConnection`/`cRecordset`/`cFields`/`cField`/`cCommand` over OledbSqlite (`RC6 Compat=True`, client-side disconnected recordsets), with its own `mdGlobals`. Not compiled or tested here.
- Every vtable thunk has an error handler that turns the VB error into an HRESULT + `IErrorInfo`. So an error in the provider never reaches ADO's C code and never shows a dialog.

## Spike results (stage 0)
- `WrapDSOandSession` works with our lightweight DSO/Session. ADO QIs the session for `ISessionProperties` and `IRow`/`IRowChange` (absent), reads DBINIT/DATASOURCEINFO properties and then **writes `DBPROP_INIT_TIMEOUT` and `DBPROP_INIT_OLEDBSERVICES`** (−5, i.e. pooling).
- **ADO takes over the references** passed to `WrapDSOandSession` without `AddRef`. If we release them afterwards, the Session is freed under ADO and `cn.Close` reads freed memory (`CConnection::_Close`, caught with full page heap + cdb). The visible symptom was a random hang in `RtlpFreeHeap` on process exit. So `SqliteOpenConnection` does not release the pointers after a successful `WrapDSOandSession`.
- DBINIT properties stay writable after `Initialize` (the values apply to the next `Initialize`), so `WrapDSOandSession` returns `S_OK`.
- `cn.Provider` and `cn.ConnectionString` fail with every variant of `IPersist::GetClassID`. With a CLSID ADO tries to create the provider (`CoCreateInstance`), which cannot work without registration. Solved later (2026-12-07): the empty public class `Provider` gives the ProgID `OledbSqlite.Provider`, and `cOsqClassFactory` is registered under its CLSID with `CoRegisterClassObject` while data sources live, so ADO's `CoCreateInstance` gets one of our data sources.
- `cn.Properties` shows all our DSO properties with their descriptions. `BeginTrans`/`RollbackTrans` go through `ITransactionLocal`.
- `rs.Open "t", cn, adOpenKeyset, adLockReadOnly, adCmdTableDirect` (server-side) calls `IOpenRowset::OpenRowset(IID_IUnknown)` requesting `IRowset`, `IColumnsRowset`, `IRowsetIndex`, `IRowsetCurrentIndex`, `OTHERUPDATEDELETE`, `OWNINSERT`, `OWNUPDATEDELETE`, `CANHOLDROWS`, `CANSCROLLBACKWARDS`, `IRowsetLocate`, `IRowsetChange`, `IRowsetUpdate`, `UPDATABILITY`, `IRowsetResynch`, `REMOVEDELETED`, `CANFETCHBACKWARDS` and `ISequentialStream`. Then ADO QIs `IRowset` and `IRowsetInfo` (`GetProperties` for the same), `IRowsetChange`, `IRowsetUpdate`, `IRowsetLocate`, `IColumnsInfo` (`GetColumnInfo`) and `IAccessor`.
- `cn.Execute` calls `IDBCreateCommand::CreateCommand(IID_ICommand)`, QIs `ICommandProperties`, `ICommandText`, `IConvertType`, `ICommandWithParameters` and `ICommandPrepare`, then `SetProperties(COMMANDTIMEOUT)`, `SetCommandText` and `Execute(IID_IUnknown)`.

## Stage 1 results (Connection)
- `ICommand::Execute` runs the text statement by statement (`prepare16_v2` with tail). Empty statements (`;;`, comments) are skipped. Rows affected is the sum of `sqlite3_changes()` only for statements that changed `total_changes()`, otherwise DDL after DML would report the old count.
- `riid = IID_NULL` (`adExecuteNoRecords`) runs SELECTs too and discards the rows. If a rowset is asked for from the last statement, it comes back as the stage 2 forward-only rowset.
- Parameters: ADO calls `SetParameterInfo` with the names in `Append` order and creates a `DBACCESSOR_PARAMETERDATA` accessor with ordinals in the same order. `MapParameterNames` is never called. So on binding, a parameter whose name exists in the text (`@x`, `:x`, `$x`, with or without the prefix) binds through `sqlite3_bind_parameter_index`. Otherwise it is positional, with `?` numbered across all statements of the text. `Parameters.Refresh` goes through `GetParameterInfo`, which takes the count and names from `bind_parameter_count`/`bind_parameter_name` with type `DBTYPE_VARIANT`.
- **ADO leaves `DBBINDING.pObject` uninitialized** when the type is not `DBTYPE_IUNKNOWN`. Copying it caused a random crash (caught with cdb + full page heap). The accessor zeroes it for every other type.
- With `adCmdUnknown` and `DB_E_ERRORSINCOMMAND` ADO also tries `exec <text>` and `select * from <text>` (as for SQL Server). It does not retry on constraint errors (`DB_E_INTEGRITYVIOLATION`). The error the user gets is the first one.
- `adCurrency` with a fraction is stored as REAL, a whole value as INTEGER. `adBigInt` keeps all 64 bits. `adDate` is stored as text `yyyy-mm-dd hh:nn:ss`. An empty string is stored as empty TEXT, not NULL.
- SQLite `READONLY`/`PERM` → `DB_SEC_E_PERMISSIONDENIED`, `CONSTRAINT` → `DB_E_INTEGRITYVIOLATION`, syntax errors → `DB_E_ERRORSINCOMMAND`. The message is SQLite's.
- Nested `BeginTrans` → `XACT_E_XTIONEXISTS`. `CommitTrans`/`RollbackTrans` without a transaction → `XACT_E_NOTRANSACTION`. ADO itself refuses `cn.Close` with an open transaction. When the connection is released the Session does a ROLLBACK.

## Stage 2 results (server-side tables, read-only)
- `adCmdTableDirect` where ADO asks for scrolling or bookmarks (anything but `adOpenForwardOnly`) gives a keyset rowset: `SELECT rowid FROM t ORDER BY rowid` into a `Currency` array (8 B/row), and rows are read with `SELECT rowid, * FROM t WHERE rowid BETWEEN ?1 AND ?2` in blocks of 100 rows with an LRU. Blocks with live HROWs are not evicted. If all are taken, the cache grows.
- The bookmark is the keyset position (I4, from 1). `DBBMK_FIRST`/`DBBMK_LAST` are 1 byte. Column 0 is the bookmark column (`DBCOLUMNFLAGS_ISBOOKMARK`).
- **ADO creates a separate accessor for each column** and calls `GetData` for a column only when `Field.Value` is read. So the row is loaded from SQLite on the first `GetData` for a column > 0, not in `GetRowsAt`. On sequential reads (the next row right after the previous one) it loads to the end of the block, otherwise a single row. Without this `Move*` and the bookmark walk were 100 times slower.
- **`RecordCount` QIs `IRowsetExactScroll`** (`{0C733A7F-…}`). Without it ADO walks all bookmarks with `GetRowsAt(…, 64)` (5 s for 100k rows). `AbsolutePosition` reads through `GetRowsAt(DBBMK_FIRST, n-1, 1)`, and `CacheSize` N becomes `GetRowsAt(bmk, 1, N)`.
- On the first `OpenRowset` ADO asks for `IRowsetResynch`/`ISequentialStream` as REQUIRED. We return `DB_E_ERRORSOCCURRED` and ADO retries with OPTIONAL. Rowset properties are fixed per mode (`cOsqProperties.frFix`).
- A row deleted by another connection after the keyset was built gives `DB_E_DELETEDROW` when a field is read.
- `adOpenForwardOnly` and a SELECT through a Command give a streaming rowset over `sqlite3_step` (the first row is already stepped to get the types of undeclared columns).
- VB6 sees `adBigInt` (`DBTYPE_I8`) as Decimal (`VarType` 14). Columns without a declared type (expressions) are typed from the first non-NULL value in the table or the first row of the SELECT, and integers become I8.
- `SetBindingValue` has a fast path for I4, R8, DATE, CY, BOOL, I2, I8 and WSTR. Other types go through `IDataConvert`.
- Performance under cdb for 100 columns × 100k rows (`test_perf.db`, `run-tests.ps1 -Perf`): open 0.10 s, walking all bookmarks 0.05 s, 5000 random rows × 100 fields 0.78 s, a full read of all fields 10.4 s (≈ 1 µs/field). Private bytes ≈ 114 MB with `Cache Size=100`.
- Janus GridEx is not automated. The performance test replays its access pattern (bookmarks in blocks, reads by bookmark).

## Stage 3 results (server-side tables with updates)
- With `adLockOptimistic`/`adLockPessimistic`/`adLockBatchOptimistic` ADO asks for `IRowsetChange` and `IRowsetUpdate`. **Without `IRowsetUpdate` ADO calls `SetData` on every field assignment** (one accessor per column), and `AddNew` calls `InsertRow` at once with no values. So NOT NULL columns make `AddNew` impossible, and `CancelUpdate` has nothing to undo. That is why `IRowsetUpdate` is in stage 3, not 6.
- With `IRowsetUpdate` the changes stay in memory (`UcsOsqPending` by keyset position: NEW/CHANGED/DELETED, values and a mask of changed columns). `GetData` shows them over the table's values. `rs.Update` calls `IRowsetUpdate::Update(1 row)`, `UpdateBatch` calls `Update(0)` for all, and `CancelUpdate`/`CancelBatch` call `Undo`. ADO calls `GetRowStatus` before every move.
- Writes are `INSERT … RETURNING rowid`, `UPDATE … SET <changed only> WHERE rowid = ? RETURNING rowid` and `DELETE … WHERE rowid = ?`. An UPDATE without a row means another connection deleted it (`DB_E_DELETEDROW`). The new rowid is stored in the keyset, so changing an `INTEGER PRIMARY KEY` column keeps the row's position. Read-ahead within a block stops when the keys are not ascending.
- New rows go to the end of the keyset (rowid 0 while pending). Rows deleted through the rowset are kept in a sorted array: navigation, `RecordCount` and `AbsolutePosition` skip them (rank = position − deleted before it), and the bookmarks of the other rows do not change. `GetRowsAt` from the bookmark of a deleted row starts from the gap between its neighbors.
- A write error (e.g. UNIQUE) leaves the row pending and returns `DB_E_ERRORSOCCURRED` with the row status. SQLite's message stays in `IErrorInfo` and ADO shows it (`&H80040E21 UNIQUE constraint failed: u.name`).
- `DBPROP_LOCKMODE = LM_SINGLEROW` makes ADO report every lock type as pessimistic, so it stays `LM_NONE`. Then ADO reports `adLockPessimistic` as `adLockBatchOptimistic` but still writes on `rs.Update`.
- ADO does not QI `IConnectionPointContainer` and does not ask for `IRowsetNotify`. Recordset events (`WillChangeField` etc.) are raised by ADO itself.
- Immediate mode (`IRowsetChange` without `IRowsetUpdate`) goes through the same pending records and writes them at once. ADO always asks for `IRowsetUpdate`, so this mode is for other consumers.

## Stage 4 results (views, server-side)
- A view asked for with scrolling or bookmarks (anything but `adOpenForwardOnly`) is copied into `temp."osq_snapshot_<address>"` with the same column names and declared types (`CREATE TABLE` + `INSERT … SELECT * FROM v`). It is then read with the stage 2 keyset code: types come from the declarations, untyped columns from the first non-NULL value in the snapshot. The view's row order is kept (rowid 1..N).
- Instead of a separate scratch database (`ATTACH ''`) the `temp` schema is used. It is on disk (`temp_store = FILE`), has its own `cache_size` (20% of `Cache Size`) and stays writable on a read-only connection. The key array stays (8 B/row) so the snapshot needs no separate code.
- The snapshot is dropped in the rowset's `Class_Terminate` (`rs.Close`). `rs.Requery` releases the rowset and calls `OpenRowset` again, i.e. takes a new snapshot. Changes to the tables after opening are not seen.
- Views are read-only. With `adLockOptimistic` ADO gets `adLockReadOnly`. `adOpenForwardOnly` streams the view without a snapshot.
- A snapshot of a view over 100 columns × 100k rows opens in 0.49 s under cdb, and memory stays ≈ 115 MB.
- If the snapshot was created in a transaction later undone with `RollbackTrans`, the temp table disappears and reading new rows fails.
- Columns of an updatable rowset have `DBCOLUMNFLAGS_WRITE` (`Field.Attributes` with `adFldUpdatable`).

## Stage 5 results (client-side, CCE)
- With `adUseClient` and `adCmdTableDirect` the CCE (msadce) opens the table through `IOpenRowset` as a forward-only rowset (asking for `DBPROP_UNIQUEROWS`) and reads it whole with `GetNextRows(0, 1)`. Then it QIs `IColumnsRowset` and calls `GetAvailableColumns` and `GetColumnsRowset` with 6 optional columns. It also reads DATASOURCEINFO properties and `GetLiteralInfo`. Sort, Filter, Find, Save (XML) and disconnected recordsets work with the forward-only rowset alone.
- The columns rowset is a static in-memory forward-only rowset (`cOsqRowset.frInitStatic`) with the 11 required columns + `BASECATALOGNAME`, `BASESCHEMANAME`, `BASETABLENAME`, `BASECOLUMNNAME`, `KEYCOLUMN`, `ISAUTOINCREMENT`. Its columns have DBIDs `DBCIDGUID`/`GUID_PROPID`. The origin of each column comes from `sqlite3_column_origin_name16`/`table_name16`/`database_name16` + `sqlite3_table_column_metadata` (PK). A single `INTEGER PRIMARY KEY` (rowid) is flagged `ISAUTOINCREMENT`.
- Columns with a base column have `DBCOLUMNFLAGS_WRITEUNKNOWN` (as with SQLOLEDB), and key columns have `DBCOLUMNFLAGS_KEYCOLUMN`.
- The CCE writes through a Command with parameters: `UPDATE "main"."u" SET "name"=? WHERE "id"=? AND "name"=?`, `INSERT INTO "main"."u" ("name","amount") VALUES (?,?)` + `SELECT @@IDENTITY` (when there is an `ISAUTOINCREMENT`), `DELETE FROM "main"."u" WHERE "id"=?`. 0 affected rows is a conflict: "Row cannot be located for updating…". `SELECT @@IDENTITY` is replaced in `SetCommandText` with `SELECT last_insert_rowid() AS "@@IDENTITY"`, so the new row gets its id at once.
- A SELECT with a join through a Command is updatable too: the CCE writes only to the table whose columns changed. A view is updated through its base table the same way, because the origin of its columns points there.
- **Table without a PK:** the CCE puts only the old values in the WHERE (`WHERE "qty"=?`) and with duplicate values updates more rows. So a forward-only rowset over a table without a key column appends a hidden `rowid` column (`SELECT *, rowid FROM t`, `KEYCOLUMN`) and `DBPROP_HIDDENCOLUMNS = 1`. The CCE generates `UPDATE "main"."np" SET "qty"=? WHERE "qty"=? AND "rowid"=?`.
- **How msadce counts hidden columns** (`rsAdjustColumnsInfo`): if the last column from `GetColumnInfo` has no DBID with the `DBCOL_SPECIALCOL` GUID, the CCE adds `DBPROP_HIDDENCOLUMNS` to the returned count and reads past the end of the array (crash in `DBFIELD::dfFillColumnInfo`). So the hidden column is returned in `GetColumnInfo` with DBID `DBCOL_SPECIALCOL`/`DBKIND_GUID_NAME`. Then the CCE does not count it twice, and ADO (server-side too) hides it from `Fields`.
- ADO's CCE never calls `IRowsetChange`/`IRowsetUpdate` on our rowset. Everything goes through `ICommandWithParameters`, and rows affected come from `sqlite3_changes()`.

## Stage 6 results (extras)
- **Long columns as storage objects:** the CCE first tries to bind `ISLONG` columns (TEXT, BLOB without size) as `DBTYPE_IUNKNOWN` (`ISequentialStream`, parts VALUE|STATUS) and falls back to `WSTR|BYREF` on refusal. On `rs.Resync`, however, it runs `SELECT <columns> FROM "main"."u" WHERE "id"=?` through a Command and binds long columns only as `DBTYPE_IUNKNOWN` with VALUE|LENGTH|STATUS. Without support this gives "Multiple-step operation generated errors". Now the accessor accepts `DBTYPE_IUNKNOWN` (with `IID_ISequentialStream` or `IID_IUnknown`) for WSTR and BYTES columns, and `GetData` returns a `cOsqStream`: a read-only `ISequentialStream` over a copy of the value (text as UTF-16), with the length in bytes. The CCE reads 512 bytes at a time until it gets less. `Write` returns `STG_E_ACCESSDENIED`. `DBPROP_ISequentialStream` stays False so ADO's server-side behavior does not change.
- **`IRowsetResynch` (server-side `rs.Resync`):** keyset rowsets have it. `ResynchRows` drops the row's pending changes, forgets its cached values and reads it again (`DBROWSTATUS_E_DELETED` if it is gone, `E_NEWLYINSERTED` for a new row not yet written). No rows means all rows with live HROWs. `GetVisibleData` reads the row straight from the table without touching the cache; that is how `Field.UnderlyingValue` works. ADO refuses `rs.Resync … adResyncUnderlyingValues` on a server-side cursor (`adErrFeatureNotAvailable`) after calling `GetVisibleData`. A view snapshot "resyncs" from the snapshot, i.e. without change.
- **`IDBSchemaRowset` (`cn.OpenSchema`):** the session supports `DBSCHEMA_TABLES` (TABLE/VIEW/SYSTEM TABLE), `DBSCHEMA_COLUMNS` (28 columns, the type by the same rules as the rowset's through `InitColumnType`, `IS_NULLABLE` and `COLUMN_DEFAULT` from `pragma_table_info`), `DBSCHEMA_PRIMARY_KEYS` (`ORDINAL` = position in the PK, `PK_NAME` is NULL) and `DBSCHEMA_INDEXES` (see below). The catalog is NULL, the schema is SQLite's database name (`main` and the attached ones, not `temp`). All restrictions are supported and compared as case-insensitive text. The rows live in the static rowset of the columns rowset (`frInitStatic`), the logic in `mdOsqSchema.bas`. ADO calls `GetRowset` directly, without `GetSchemas`. `DBSCHEMA_INDEXES` (25 columns, restrictions TABLE_CATALOG, TABLE_SCHEMA, INDEX_NAME, TYPE, TABLE_NAME) comes from `pragma_index_list` + `pragma_index_xinfo` (key columns only, `COLLATION` ASC/DESC, `COLUMN_NAME` NULL for expressions). `INTEGER PRIMARY KEY` is the rowid itself and has no index of its own, so it shows as an index "PRIMARY KEY" with `CLUSTERED`. The PK index of a `WITHOUT ROWID` table is `CLUSTERED`/`INTEGRATED` too (no aux rowid column). For an unsupported schema (e.g. `adSchemaProviderTypes`) `GetRowset` returns `E_INVALIDARG` and ADO shows "Object or provider is not capable…".
- **`DBSCHEMA_FOREIGN_KEYS` and `DBSCHEMA_VIEWS` (2026-12-09, ideas from the ATL-based SQLiteOLEDB of mobileFX, which parses `CREATE TABLE` with a regular expression):** FOREIGN_KEYS (18 columns of OLE DB 2.x, 6 restrictions) from `pragma_foreign_key_list`, rows in declaration order (`ORDER BY id DESC, seq`: SQLite numbers keys from the last declared one). The parent is always in the child's schema, its name is the one in `sqlite_master` (the key may spell it in another case). A key without parent columns refers to the parent's primary key, so `PK_COLUMN_NAME` comes from `pragma_table_info` (`pk = seq + 1`). SQLite keeps no constraint names (`CONSTRAINT x` is parsed and dropped), so `FK_NAME` = `FK_<table>_<parent>`, then `_2`, `_3`. `PK_NAME` = the parent's unique index whose key columns are the referenced ones in any order, else "PRIMARY KEY" when they are the table's primary key (the name `DBSCHEMA_INDEXES` gives the rowid), else NULL. Rules: `CASCADE`, `SET NULL`, `SET DEFAULT`, anything else (`RESTRICT`, `NO ACTION`) is `NO ACTION`, the four values of the spec. `DEFERRABILITY` is NULL (the pragma does not tell). VIEWS (3 restrictions): `VIEW_DEFINITION` is the stored `CREATE VIEW` statement, as SQL Server gives it, `IS_UPDATABLE` is True when the view has triggers (only `INSTEAD OF` ones are allowed on views). `DBSCHEMA_PROVIDER_TYPES` was left out: ADOX needs it to create tables through `ITableDefinition`, which the provider does not have.
- **Scrolling cursors for arbitrary SELECTs:** if the command properties ask for scrolling or bookmarks (the same check as for `IOpenRowset`), the last SELECT of the text is copied into `temp."osq_snapshot_<address>"`. Its columns are positional (`c1..cN`) with the declared types, so duplicate names and expressions pass. The rows left in the already stepped statement are copied through `sqlite3_bind_value(sqlite3_column_value)`. Then the snapshot is read with the stage 2 keyset code. Column names, types and origins come from the original statement. ADO reports `adOpenStatic`, read-only (even when `adOpenKeyset`/`adLockOptimistic` was asked for). Parameters bind as with forward-only. The CCE does not ask commands for scrolling, so client-side stays the same.
- **`WITHOUT ROWID` tables:** they have no rowid, so when scrolling or changes are asked for server-side they are copied into a snapshot like views and are read-only. Forward-only streams them, and client-side (CCE) updates them by the PK they always have. Server-side updates by PK (a keyset with multi-column keys) are not done.
- **`rs.Index` and `rs.Seek` (`IRowsetCurrentIndex`/`IRowsetIndex`, integrated index):** keyset rowsets over tables with a rowid have them (`DBPROP_IRowsetIndex`, `DBPROP_IRowsetCurrentIndex`). Snapshots do not. ADO refuses `rs.Index` without `IRowsetCurrentIndex`. How ADO calls them:
  - `rs.Index = "x"` calls `SetIndex` with a `DBKIND_NAME` DBID, and `rs.Index = ""` calls `SetIndex` with a NULL name.
  - Sometimes after a failed `Seek` ADO still holds a row when it calls `SetIndex`.
  - `rs.Seek` calls `GetIndexInfo`, then an accessor with **all** key columns (the ordinals are those of the rowset's columns) and `Seek(cKeyValues, …)`, with values only for the first `cKeyValues`. Then `GetNextRows(0, 1)`.

  How `SetIndex` works:
  - The key columns come from `pragma_index_list`/`pragma_index_xinfo` (with collation and DESC). Indexes on expressions are refused with `DB_E_NOINDEX`. "PRIMARY KEY" means the PK columns, i.e. the rowid itself for an `INTEGER PRIMARY KEY` (the same name as in `DBSCHEMA_INDEXES`).
  - Then the keyset is read again with `ORDER BY <keys>, rowid`. Held HROWs move to their new positions by rowid, and a row that is gone reads as deleted.
  - In index order blocks are loaded row by row. A range scan by rowid would read almost the whole table.

  How `Seek` works:
  - It runs `SELECT rowid … WHERE <condition> ORDER BY <keys> [reversed] LIMIT 1`. For FIRSTEQ/LASTEQ the condition is `col IS ?`. For AFTER*/BEFORE* it is a lexicographic comparison of the prefix, and the EQ variants let an equal prefix pass.
  - The found rowid becomes the next fetch position. If there is no such row it returns `DB_E_NOTFOUND` and ADO gives EOF.

  `SetRange` returns `E_NOTIMPL`. `IOpenRowset` with an index ID still returns `DB_E_NOINDEX`.

## Stage 7 design: encryption (agreed 2026-12-08)

The user chose SQLCipher's format implemented with Windows crypto (CNG at first, CryptoAPI since the migration in the results) over linking SQLite3 Multiple Ciphers into the cobj, so both builds can encrypt. RC6's codecs (RC4 by default, and its `sqlcipher` with `legacy=0`, which leaves header bytes 16..23 plain and is not readable by SQLCipher) are not the goal.

- **Options:** `Password` (UTF-8 bytes to the KDF, as `PRAGMA key`) and `Encryption` (the user's choice of name over `Cipher`/`Encryption Algorithm`, a text value): `SQLCipher4` (default with a password), `SQLCipher3`, `SQLCipher2`, `SQLCipher1`. Not with `hDB`. `Journal Mode=WAL` is refused.
- **Format** (sqlite3mc's `legacy=N` tables, read from `cairo_sqlite.dll`): AES-256-CBC with a random 16-byte IV per page write. Key = PBKDF2-HMAC-(SHA512 for 4, SHA1 for 1..3) with 256000/64000/4000/4000 iterations over the 16-byte salt in bytes 0..15 of the file. HMAC key = PBKDF2 of the key with 2 iterations and the salt XOR 0x3A. Page HMAC (2..4: SHA512/SHA1/SHA1) over ciphertext + IV + page number (LE). Page size 4096 for 4, 1024 for 1..3. Reserve = IV + HMAC rounded up to 16 (80, 48, 48, 16), filled with random bytes. Page 1 is encrypted from byte 16, which holds the salt on disk and "SQLite format 3" for SQLite. An all-zero page reads as zeros.
- **VFS `osq-cipher`:** a copy of the default VFS with its own `xOpen` and `szOsFile` (our header + the original file). Unencrypted files (temp files, ATTACH without a key) are opened straight into SQLite's file object, so they cost nothing. The main file gets the key context of the thread's pending open. The rollback journal finds the main file through `sqlite3_database_file_object` and encrypts page records (the page-size write after a 4-byte page number write). WAL files are refused, and io methods version 1 also turns off mmap. All state lives in heap blocks reached from the file objects, never in module variables, because VB globals are per thread. The original io methods are called through `DispCallFunc`.
- **Wrong password:** page 1 fails its HMAC, reads as zeros, and SQLite says "file is not a database". Other pages that fail give `SQLITE_CORRUPT`.
- **New file:** `PRAGMA page_size`, then `SQLITE_FCNTL_RESERVE_BYTES` before the first write.
- **Temp data:** `temp_store = MEMORY` with a password, so snapshots and statement journals stay off the disk.
- **Rekey:** `PRAGMA rekey` reaches the VFS as `SQLITE_FCNTL_PRAGMA`. It runs `VACUUM` while the VFS writes the file with the new key, the journal with the old one, and reads with either (the HMAC tells which), so it is in place and crash-safe. VACUUM can renumber rowids of tables without `INTEGER PRIMARY KEY`.
- **Hot journals and WAL** are compatible only with us: SQLite checksums the plain page, SQLCipher the encrypted one. The database file itself is compatible.

## Stage 7 results (encryption, 2026-12-08)
- `src\mdOsqCipher.bas` as designed above. The typelib got `DispCallFunc` (OleAut32). The VFS is registered once per process; a VFS left in `winsqlite3.dll` by an earlier load of the DLL (its `xOpen` is not ours) is unregistered first.
- Before SQLite knows the page size (an all-zero header with a wrong key) it reads page 1 with its default size, 4096, which spans four pages of `SQLCipher3..1`. After page 1 fails its HMAC the rest of that read is zeros too, else page 2 would give `SQLITE_CORRUPT` instead of "file is not a database".
- `SqliteOpen` with a password: `CipherBeginOpen` leaves the key context for the thread's next main file, `sqlite3_open_v2` with the `osq-cipher` VFS, `CipherEndOpen`, `CipherBindHandle` (the `sqlite3*` for rekey, through `SQLITE_FCNTL_FILE_POINTER`), then `SELECT count(*) FROM sqlite_master` (`SQLITE_NOTADB` -> "wrong Password or Encryption"), and for an empty file `PRAGMA page_size` + `SQLITE_FCNTL_RESERVE_BYTES`.
- Rekey: the VACUUM runs from inside the `PRAGMA` prepare (`sqlite3_exec` nested in `sqlite3_prepare`), which SQLite allows. The key is derived with the same salt. During it, journal pages are written with the old key, and a main write of the page whose journal record was read last (a rollback restoring it) goes with the old key too, so a failed VACUUM leaves only old-key pages. `SQLCipher1` (no HMAC) and an empty password are refused, and `VACUUM INTO` gives an unencrypted copy (the attached target opens without a key context).
- `MaskConnStrOption` (`mdOsqGlobals`, over the parser `GetConnStrOption` now shares) replaces `Password`/`Pwd` values with `***` in the trace of `SqliteOpenConnection` and of `SetProperties`.
- `TestEncryption`: the four `test\fixtures\sqlcipherN.sqlite` (made by `cairo_sqlite.dll` with `legacy=N`, key `secret`) read, updated, rolled back through a spilled transaction, and rejected with a wrong password or format; a new file has no plain text on disk; a flipped byte gives "malformed"; rekey, rekey in a transaction (fails, old key kept), a hot journal from copies of the file and its journal taken in the middle of a spilled transaction, `VACUUM INTO`, option errors. All files written by the tests open in `cairo_sqlite.dll` with the matching `legacy` and pass `integrity_check`. 30/30 on winsqlite3 and on the cobj.
- CNG -> CryptoAPI (2026-12-08): functions declared in the typelib go into the import table of the DLL, so the first version's `Bcrypt` module kept the DLL from loading without `bcrypt.dll` (XP). `mdOsqCipher` now calls CryptoAPI through `Private Declare`s and the `Bcrypt` module is gone from the typelib (its `Advapi32` module with the CryptoAPI functions stays, the user's choice). The context holds a `PROV_RSA_AES` provider (`CRYPT_VERIFYCONTEXT`, XP SP3). AES-256 keys are imported from a `PLAINTEXTKEYBLOB` (CBC is the default mode). Each page sets `KP_IV` and calls `CryptEncrypt`/`CryptDecrypt` with `Final = False`, in place: no padding and no block held back, checked against .NET's AES-CBC before the migration. HMAC keeps the hashes of the key XOR ipad and XOR opad and duplicates them for every MAC (`CryptDuplicateHash`). PBKDF2 is built on it and matched `BCryptDeriveKeyPBKDF2` byte for byte, a password longer than the hash block included. `TestEncryption` takes 9.5 s instead of 4.1 s: the KDF of SQLCipher3's 64,000 SHA1 iterations is about 2.5 times slower than CNG's, SHA512 about 1.2 times. In VB `If A() = 0 Or B() = 0` does not call A first: a `CryptGetHashParam` run before the `CryptHashData` beside it finalized the hash, so calls with side effects get separate `If`s.

## Naming
- The project and the DLL are `OledbSqlite`, and the public class is `Provider` (GlobalMultiUse, ProgID `OledbSqlite.Provider`, i.e. `SqliteOpenConnection` is called directly).
- Connection string keys follow Microsoft.Data.Sqlite/System.Data.SQLite, see "Connection string".
- Internal modules and classes have the prefix `mdOsq*`/`cOsq*` (e.g. `mdOsqRowset.bas`, `mdOsqSession.bas`) so they do not clash with the EXE's code when embedded. The exception are the `sqlite3win32*` modules from TC6.

## Test data
- Real data from a customer SQL Server database on UCSDB (`export-ucsdb.ps1 -Database <name>`, Windows login), copied into SQLite:
  - `usp_nom_Get_Contragents` with NULL for all 27 parameters (a wide table);
  - `usp_inv_Get_Documents` for the last 3 months up to 2026-11-28 (large volume).
- DB1 also has `documents`: the sales of the 6 months up to 2026-11-18 (141 columns × 115,025 rows, the file grows to about 252 MB), added with `export-ucsdb.ps1 -OutFile test\test_db1.db -Tables documents -Months 6 -ToDate 2026-11-18 -Append` (about 9 minutes).
- The test `.db` files stay out of git, because they hold customer data.
- `test\export-ucsdb.ps1` (PowerShell 7, `System.Data.SqlClient` + `sqlite3.exe` from msys64) runs both procedures and writes every result set as a table into `test\test_db2.db` (about 203 MB, about 3 minutes). SQL types become declared types the provider recognizes (`DECIMAL(p,s)`, `MONEY`, `DATETIME`, `NVARCHAR(n)`, `UNIQUEIDENTIFIER` as a 16-byte BLOB, `BIT`). GUIDs as BLOBs instead of text make the databases 11–18% smaller (DB1 96.8 → 79.0 MB, DB2 229 → 203 MB). Result: `contragents` is 101 columns × 83,758 rows, `documents` is 141 columns × 43,126 rows.
- `TestRealData` (only with `/perf`, skipped without the file) opens both tables server-side and client-side and reads every field of every row. The count of non-NULL values must equal the sum of `count(col)` in SQLite. Measured on 2026-12-05:

  | Table | Cursor | Open | Full read | Memory |
  | --- | --- | --- | --- | --- |
  | contragents | server | 0.09 s | 7.9 s | 150 MB |
  | contragents | client | 9.4 s | 3.7 s | 500 MB |
  | documents | server | 0.06 s | 6.8 s | 117 MB |
  | documents | client | 7.2 s | 2.7 s | 344 MB |

### UI test with GridEX (`test/grid`)
- `test/grid/OledbSqliteGrid.vbp` is a Standard EXE with the same code and the form `frmGridTest`, which loads `contragents` into GridEX 2000 (`GridEX20.ocx`). Columns, widths, captions and visibility come from the contragents list of the original application. Left out are the picture columns and `ContactPhones`, which the application computes from three fields. The order is by `Name`, with optional grouping by `DimValueName` and a show-all-columns switch.
- The second form `frmInvDocs` (`/invdocs`, `run-grid.ps1 -InvDocs`) loads `documents` with the columns, widths and Bulgarian captions of the documents list of the original application (`LoginNames` is left out, the procedure does not return it), grouped by `DocTypeCode` and sorted by `DocDate` descending. Its quick filter searches `CgName` and `DocNo`. A combo on both forms switches between the two lists on the same database. Coded columns get the value lists of the original application through `AddValueList` (`mdGridMain`): document state, security level, web status, the in-period flags, way of payment, tax document and delivery status, and on contragents way of payment and tax document. On DB1 (115k rows) the client cursor opens in 13.2 s, the server one in 0.1 s; the first server FTS filter builds the temp index in 4.7 s. The client cursor cannot sort the long `TEXT` columns such as `CgName` ("Sort order cannot be applied").
- The quick filter works like the name filter of the original application: `Name` or `Code` starts with the text, `/` searches by code only, `|` separates alternatives, and the word-parts option requires every word somewhere in the field. It is applied as `rs.Filter` on a clone of the list, after which the grid is bound again (`HoldFields` and `ADORecordset`), as `cQuickFilterExtension` does. The filter starts 300 ms after the last key press, or at once on Enter. On the server cursor the alternatives go into one FTS query, `MATCH(*: (aaa* bbb*) OR (ccc*))`, because several rows of criteria on a long column break ADO (see Memory). After `/` the code is searched with GLOB only: `/123` and `/*123` as an ending (`Code LIKE 'GLOB(*123)'`), `/123*` and `/*123*` as a substring (`GLOB(*123*)`). The client cursor rejects `LIKE '*123'`, so there every code search is `LIKE '*123*'`. Without `/` the server cursor matches the code as well: `123` as `DocNo LIKE 'GLOB(*123)' OR CgName LIKE 'MATCH(*: 123*)'`, `123*` and `*123*` with `GLOB(*123*)` (with a word starting with `*` the other fields use GLOB instead of MATCH). One-word alternatives share one marker, `GLOB(*aaa|*bbb)`, so the long code column stays in one row of criteria; alternatives of several words leave the code out. The GLOB scan of the code adds about 0.1 s per filter on DB1 (115k rows). On the server cursor every word that does not go into the FTS query uses `GLOB(...)`, as in `(CgName LIKE 'GLOB(*aaa)' AND CgName LIKE 'GLOB(*bbb*)') OR (...)`.
- The manifest (Common Controls 6, `dpiAware`, `asInvoker`) is embedded from `OledbSqliteGrid.res`, and `run-grid.ps1` compiles it from the `.rc` with `RC.exe` of SDK v7.1A.
- `test/grid/run-grid.ps1` builds and runs `test\grid\OledbSqliteGrid.exe /auto` under cdb. It loads a client and a server cursor, runs a few filters, binds again with all columns and with grouping, and writes the timings to `test\grid\gridtest.log`. `-Interactive` opens the form without cdb. The script sets `_NO_DEBUG_HEAP=1`, because under a debugger the debug heap is used otherwise and the client open takes 24 s instead of 9 s. It breaks only on second-chance AVs, because GridEX20 causes hundreds of first-chance AVs under `On Error Resume Next`. That is VB6's normal error 91: compiled code calls the vtable of a `Nothing` object without a check, and the runtime turns the AV into error 91. For example `.DataField` with no bound recordset calls `m_oADORecordset.Fields`. Bounds checks are on (`BoundsCheck=0` in the `.vbp` means they are not removed).
- Bind times include sorting. GridEX defers it through a message to itself, so the test calls `RefreshSort` or `RefreshGroups` at once. Rows were checked to be ordered by `Name`. Measured on 2026-12-05:

  | Cursor | Open | Bind (sort) | Filter + bind |
  | --- | --- | --- | --- |
  | client | 9.3 s | 0.26 s | 0.05–0.12 s |
  | server (keyset), before `IRowsetView` | 0.02 s | 0.30 s | 2.2–2.5 s (4.4 s with 0 rows) |
  | server (keyset) with `IRowsetView` | 0.02 s | 0.30 s | 0.013–0.037 s + 0.02–0.04 s |

- Without `IRowsetView` ADO runs `rs.Filter` on a server cursor itself: it reads all 83,758 rows through the provider (`GetRowsAt` and `GetData` for every row). This is paid once on `.Filter` when nothing matches, and once more when GridEX walks the filtered recordset.
- Now the keyset rowset supports `IRowsetView` and `IChapteredRowset`, and `cOsqView` turns `IViewFilter` into WHERE and `IViewSort` into ORDER BY of a query on the table. `OpenViewChapter` runs `SELECT rowid … WHERE … ORDER BY …` and makes a chapter of the keyset positions. The row count matches the client cursor for every filter.
- Text compares and sorts as in ADO's client cursor: `CompareStringW` with the user locale and `NORM_IGNORECASE | NORM_IGNOREKANATYPE | NORM_IGNOREWIDTH`. For this every connection registers the SQL function `osq_sortkey()` (a key from `LCMapString`). `LIKE` becomes `GLOB` with an `[Xx]` class per letter, because SQLite's `LIKE` and `NOCASE` do not know Cyrillic.
- `rs.Sort` on a server cursor goes through `IViewSort`: 0.08 s by `Name` and 0.18 s by `CgTypeName DESC, Name` against 0.45 s and 2.3 s with the client cursor, with the same order (the checksum matches). Reading all 83,758 rows of a server clone with `MoveNext` takes about 2.2 s with or without sorting (`GetRowsAt` and `GetData` of 47 columns per row), and 0.08 s with the client cursor. The client cursor cannot sort by a `TEXT` (long) column at all; the server view can.
- Full-text search: `rs.Filter = "Name LIKE 'MATCH(smi* lon*)'"` on a server cursor runs the query in the parentheses as an FTS `MATCH` on the column. ADO accepts no other operator in `Filter`, and `LIKE` without `*` at the ends reaches the provider as `=`. So the marker is in the value, and the parentheses keep the trailing `*`. `cOsqFts` uses an FTS3/4/5 table of the database with `content=` the table, if there is one. Otherwise on the first search it builds one temporary index per table over all text columns (FTS5 if compiled in, else FTS4, `unicode61`). Temp triggers keep it in sync with own writes, and `data_version` reloads it after writes from other connections. Both winsqlite3 and the SQLite embedded in the DLL have FTS5.
- Syntax: `MATCH(q)` or `MATCH(Col: q)` searches one column, `MATCH({A B}: q)` any of the listed ones, and `MATCH(*: q)` all text columns. GUID columns are left out of the index (their hex tokens nearly doubled the build).
- GLOB patterns: `rs.Filter = "Code LIKE 'GLOB(*123)'"` (or `=`/`<>`) on a server cursor becomes `Code GLOB ?` with `*` and `?` kept as wildcards, `[` literal and a `[Xx]` class per letter unless the compare is case-sensitive. ADO allows `LIKE` only with `x*` and `*x*` (`'*x'`, `'%x'` and `'_x'` give error 3001, `'1*3'` and `'?123'` match literally, client cursor tested 2026-12-06).
- The first search including the index build takes 2–4 s for 56–101 text columns (DB1 2.1 s with cobj and 3.1 s with winsqlite3, DB2 3.6 s), then 2–30 ms per query. FTS5's `trigram` tokenizer was tried and rejected: 4.5 s/110 MB against 1.9 s/22 MB for `unicode61`.

## Memory (DB2, contragents, 83,758 rows × 101 columns, 2026-12-06)

| Recordset | Open | Private bytes |
| --- | ---: | ---: |
| SQL Server procedure, `adUseClient` (SQLOLEDB) | 18.4 s | 598 MB |
| SQLite, `adUseClient` | 6.7 s | 432 MB |
| SQLite, `adUseServer` | 0.08 s | 89 MB |
| SQLite, `adUseServer`, `Cache Size=10` | 0.07 s | 15 MB |

On the server cursor the first FTS filter (with the build) reaches 99 MB, and a full read of all fields 138 MB (63 MB with `Cache Size=10`).
