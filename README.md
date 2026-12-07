# OledbSqlite

**Large lists in VB6 grids without loading them into memory.** OledbSqlite opens a SQLite database as an ordinary `ADODB.Connection`. Its server-side recordsets page rows in from disk on demand, so they no longer have to live in the ADO client cursor.

```vb
Dim cn As ADODB.Connection
Dim rs As ADODB.Recordset

Set cn = SqliteOpenConnection("Data Source=C:\Data\lists.db;CacheSizeMB=10")
Set rs = New ADODB.Recordset
rs.CursorLocation = adUseServer
rs.Open "contragents", cn, adOpenKeyset, adLockOptimistic, adCmdTableDirect
Set GridEX1.ADORecordset = rs
```

## Why

A client-side ADO recordset (`adUseClient`) keeps every row and every field in memory. A list of 80,000 customers with 100 columns easily takes half a gigabyte per open form. It takes seconds to load, and it is paid again for every clone, requery and window.

OledbSqlite keeps the list in a local SQLite file and gives ADO a real **server-side keyset cursor** over it:

- The cursor holds the rowids (8 bytes a row), a small cache of recent rows and the SQLite page cache. Nothing more.
- `RecordCount`, `MoveFirst`/`MoveLast`/`MovePrevious`, `Bookmark`, `AbsolutePosition`, `Filter`, `Sort`, `Find` and `Seek` all work and are answered by SQLite.
- Data-bound grids scroll it like any other recordset.

Contragents list from a production database, 83,758 rows × 101 columns, 32-bit process:

| Recordset | Open | Private bytes |
|---|---:|---:|
| SQL Server stored procedure, `adUseClient` (SQLOLEDB) | 18.4 s | 598 MB |
| Same data in SQLite, `adUseClient` | 6.7 s | 432 MB |
| Same data in SQLite, `adUseServer` | **0.08 s** | **89 MB** |
| `adUseServer` with `CacheSizeMB=10` | **0.07 s** | **15 MB** |

On the server-side recordset:

- A `Filter` or `Sort` on all 83k rows takes 13 to 180 ms. ADO's own client-side filter and sort takes 0.45 to 2.3 s.
- Reading every field of every row costs 6 s and ends at 138 MB with the default page cache, or 63 MB with `CacheSizeMB=10`.
- The full-text quick filter (see below) builds its index on first use in 2 to 4 s. After that, each query takes 2 to 30 ms.

## How it works

There is **no registered OLE DB provider**. `SqliteOpenConnection` creates lightweight OLE DB data source and session objects (plain VB6 modules with hand-built vtables) and hands them to ADO through `ADOConnectionConstruction15.WrapDSOandSession`. ADO then drives them like any provider.

- **Server-side tables** use a keyset of rowids loaded in one `SELECT rowid`. Rows are read in blocks of 100 into an LRU cache.
- **Filter, Sort and Find**: ADO's `rs.Filter`, `rs.Sort` and `rs.Find` reach the provider through `IRowsetView` and `IRowsetFind`, which turn them into SQL `WHERE` and `ORDER BY` clauses. Text comparisons and ordering follow ADO's client cursor rules: case-insensitive word sort of the user locale, via an `osq_sortkey()` SQL function.
- **Updates**: `AddNew`, `Update`, `Delete` and `UpdateBatch` write through `INSERT`/`UPDATE`/`DELETE ... RETURNING rowid`.
- **Views and `WITHOUT ROWID` tables** are scrolled over a temporary snapshot in SQLite's disk-backed temp database.
- **Client-side recordsets** are fully supported too. They use ADO's Cursor Engine over a forward-only rowset with column metadata, so client-side `Update`, `Resync`, `Save`, disconnected recordsets and so on behave as usual.

## Features

- **Cursors:** `adUseServer` keyset (tables) or static (views, SQL statements), `adUseClient` through the Cursor Engine, forward-only for plain `cn.Execute`.
- **Locking:** `adLockReadOnly`, `adLockOptimistic` and `adLockBatchOptimistic`. `adLockPessimistic` is downgraded to optimistic.
- **Commands:** multi-statement SQL, positional or named parameters (`?`, `@x`, `:x`, `$x`), records-affected counts, transactions (`BeginTrans`/`CommitTrans`/`RollbackTrans`).
- **Navigation:** `rs.Index` and `rs.Seek` over the table's SQLite indexes, plus `rs.Find`, `rs.Resync` and `Field.UnderlyingValue`.
- **Schema rowsets:** `cn.OpenSchema` for tables, columns, primary keys and indexes.
- **Full-text quick filter** on server-side recordsets. A criterion of the form `LIKE 'MATCH(query)'` runs an FTS5 (or FTS4) query:

  ```vb
  rs.Filter = "Name LIKE 'MATCH(smith*)'"             ' words in Name
  rs.Filter = "Name LIKE 'MATCH({Name City}: smith)'" ' in any of these columns
  rs.Filter = "Name LIKE 'MATCH(*: smith london)'"    ' in any text column
  ```

  The database's own FTS tables are used when present. Otherwise a temporary index is built on first use, and temp triggers keep it in sync with the connection's own writes.
- **GLOB patterns** on server-side recordsets. A criterion of the form `LIKE 'GLOB(pattern)'` matches the column with `*` and `?` wildcards anywhere, case-insensitive, for what ADO's `LIKE` rejects (`LIKE '*123'` gives error 3001 on both cursors):

  ```vb
  rs.Filter = "Code LIKE 'GLOB(*123)'"                ' ends with 123
  rs.Filter = "Code LIKE 'GLOB(*123|*45*)'"           ' ends with 123 or contains 45
  ```
- **Temp tables that clean up after themselves.** A server-side recordset opened with `adCmdTableDirect` on a `temp` table whose name starts with `#` drops the table, and the FTS tables over it, when the last recordset on it goes away (`rs.Close` or `Set rs = Nothing`). Recordsets of all ADO connections on the same `hDB` count. Any other table, `main` ones included, does the same with the provider's rowset property `Drop Table On Release`:

  ```vb
  cn.Execute "CREATE TEMP TABLE ""#report"" AS SELECT ..."
  rs.Open "#report", cn, adOpenKeyset, adLockOptimistic, adCmdTableDirect

  Set rs = New ADODB.Recordset
  Set rs.ActiveConnection = cn
  rs.Properties("Drop Table On Release") = True
  rs.Open "results", , adOpenKeyset, adLockOptimistic, adCmdTableDirect
  ```

  The Cursor Engine (`adUseClient`) releases the provider's rowset at the end of `Open`, so there the table goes as soon as its rows are read.

## Data types

ADO field types come from the declared column type (substring match, case-insensitive):

| Declared type | ADO type |
|---|---|
| `INTEGER`, `INT`, `MEDIUMINT` | `adInteger` |
| `BIGINT`, `INT64`, `INT8` | `adBigInt` |
| `SMALLINT` / `TINYINT` | `adSmallInt` / `adUnsignedTinyInt` |
| `BIT`, `BOOL` | `adBoolean` |
| `REAL`, `FLOAT`, `DOUBLE`, `DECIMAL`, `NUMERIC` | `adDouble` |
| `MONEY`, `CURRENCY` | `adCurrency` |
| `SHORTDATE` | `adDBDate` (stored as `yyyy-mm-dd` text, the time of day dropped on read) |
| `TIME` (not `DATETIME` or `TIMESTAMP`) | `adDBTime` (stored as `hh:nn:ss` text, the date dropped on read) |
| anything else with `DATE` or `TIME` | `adDate` (stored as ISO text, numbers read as VB date serials) |
| `UNIQUEIDENTIFIER`, `GUID` | `adGUID` (stored as 16-byte blobs in SQL Server's `binary(16)` order) |
| `CHAR(n)`, `VARCHAR(n)`, `NVARCHAR(n)` | `adVarWChar(n)` |
| `TEXT`, `CLOB` | `adLongVarWChar` (or `adVarWChar` with `TextColumnSize`) |
| `BLOB`, `BINARY` | `adLongVarBinary` / `adVarBinary(n)` |

GUID columns stored as text, as older databases do, are still read.

Two SQL functions convert GUIDs inside SQL:

- `osq_guid('{...}')` turns GUID text into the 16-byte blob.
- `osq_guid_str(x)` turns a blob back into `{...}` text.

## Connection string

`SqliteOpenConnection` takes `Key=Value` pairs separated by `;`. Keys are case-insensitive, and values may be quoted with `"` or `'`.

| Key | Default | Meaning |
|---|---|---|
| `Data Source` (or `Database`, `Filename`) | (required without `hDB`) | Database file |
| `hDB` (or `Database Handle`) | | An open `sqlite3*` to share instead of `Data Source` (decimal, `&H...` or `0x...`), see below |
| `Mode` | read/write | `Read` opens the file read-only |
| `CacheSizeMB` | 100 | SQLite page cache. The temp database (snapshots, full-text indexes) gets another 20% |
| `RowCacheRows` | 1000 | Rows cached by each server-side cursor |
| `TempDirectory` | system temp | Folder for SQLite temp files |
| `BusyTimeoutMs` | 5000 | Wait on a database locked by another connection |
| `TextColumnSize` | 0 | Report `TEXT` columns as `adVarWChar(n)` instead of memo fields |
| `JournalMode` | (file's own) | `WAL`, `DELETE`, `TRUNCATE`, `PERSIST`, `MEMORY` or `OFF`, set on read/write connections |
| `RC6Compat` | False | `True` makes SQL behave as in RC6's `cConnection`, see below |

`hDB=<sqlite3*>` opens the ADO connection on an SQLite connection that is already open, so both work on the same database connection: they share one transaction, the temp schema and the page cache. The handle can be another connection of ours, read back with `cn.Properties("Database Handle")` (a provider-specific, read-only property), or one opened by other code in the process, from any thread:

```vb
Set cnSecond = SqliteOpenConnection("hDB=" & cn.Properties("Database Handle").Value)
```

It needs SQLite 3.44 or later. A handle the provider opened closes when the last ADO connection on it goes away; a handle opened by other code is never closed by the provider. The file name and read-only state come from the handle. `CacheSizeMB`, `BusyTimeoutMs` and `JournalMode` change the shared connection only when given in the connection string. `BeginTrans` on one ADO connection starts the transaction of all of them.

`JournalMode=WAL` lets readers and a writer work at the same time: a commit does not wait for open readers, and they keep seeing their snapshot. Use it when, for example, a background job refreshes the cache while a grid reads it. WAL is stored in the database file, so later connections, read-only ones included, open it in WAL until `JournalMode=Delete` turns it back. Keep the default for files on network shares, where WAL does not work, and on read-only media.

`RC6Compat=True` is for databases made with RC6 (vbRichClient), whose `cConnection` replaces SQLite's case handling with Unicode-aware versions. An index on a `COLLATE NOCASE` column of such a file is sorted by RC6's rules, so the provider has to use the same ones to find rows in it. With the option the connection gets:

- `NOCASE` that folds all of Unicode with `CharLowerBuffW`, not just ASCII, plus the `Latin` and `Latin_NoCase` collations (invariant locale, accents and symbols ignored);
- `lower`, `upper` and `LIKE` for all of Unicode. `LIKE` is VB's `Like` without case: `%` and `_` work as `*` and `?`, and `#` and `[a-z]` work too. `LIKE ... ESCAPE` keeps SQLite's own version;
- banker's `round`, `iif`, and RC6's VB functions: `cdate`, `cshortdate`, `ctime`, `cdbl`, `clng`, `ccur`, `datediff`, `datepart`, `format$`, `instr`, `left$`, `right$`, `mid$`, `lcase$`, `ucase$`, `fix`, `sgn`, `sqr`, `exp`, `log` (natural), `log10`, `pow`, the trigonometric functions, and the `first`/`last(value, sortkey)` aggregates.

Recordsets follow RC6's `cRecordset` too:

- a result column without a declared type, such as an expression, a `PRAGMA` column or a column of an untyped table, takes the type of its first value: a number, integer or real, is `adDouble` (SQLite stores both as numbers, and an integer would otherwise be the `Decimal` of `adBigInt`), and text is `adVarWChar(4000)` (or `TextColumnSize`), so `Find`, `Filter` and `Sort` of client-side recordsets work on them. A later value that the column type cannot hold reads as `NULL`. Examples are text that is not a number in a number column, or a blob. Without a first value (`NULL` or no rows, as in `NULL AS Discount`) the column is `adVariant` and each value keeps its own type, so a `Double` set into it stays a `Double`. The cursor engine cannot find, filter or sort on `adVariant` columns;
- every column can be written, expressions included, so a client-side recordset can change calculated columns. The cursor engine writes back only the columns of a base table.

Results match RC6's, quirks included. One example is `cdate` of text in the form `yyyy-mm-dd`. `ratcliff` is not provided. RC6's own SQL rewriting in `OpenRecordset` is not done either, because the provider runs the SQL as it is given. The option cannot be combined with `hDB`, because the replaced `NOCASE` could not be put back on a handle that someone else owns.

## Using it

There are two ways to ship it, both from the same source:

| | SQLite | Registration |
|---|---|---|
| **ActiveX DLL** `OledbSqlite.dll`, static build | Statically linked SQLite 3.53.4 with FTS5. No `winsqlite3.dll` needed | Registered, or registration-free through a manifest for `cSqliteFactory` |
| **ActiveX DLL** `OledbSqlite.dll`, `winsqlite3` build | Windows' own `winsqlite3.dll` (Windows 10 and later) | Same |
| **Modules in your EXE** (add `src\*` to the project) | Windows' own `winsqlite3.dll` (Windows 10 and later) | None |

Only `cSqliteFactory` is public. It is `GlobalMultiUse`, so `SqliteOpenConnection` can be called directly. Module names are prefixed (`mdOsq*`, `cOsq*`) so they can live next to your own code.

## Examples

The examples use a reference to *Microsoft ActiveX Data Objects 2.x Library* and either a reference to `OledbSqlite.dll` or the `src\*` modules in the project.

### A large list in a grid

Open the table with `adCmdTableDirect` for an updatable keyset cursor. The demo in `test\cg\` binds it to Janus GridEX. A grid that reads rows as it scrolls, rather than copying the whole recordset on bind, keeps the memory low.

```vb
Private m_oConn As ADODB.Connection
Private m_oRs As ADODB.Recordset

Private Sub Form_Load()
    Set m_oConn = SqliteOpenConnection("Data Source=" & App.Path & "\lists.db")
    Set m_oRs = New ADODB.Recordset
    m_oRs.CursorLocation = adUseServer
    m_oRs.Open "contragents", m_oConn, adOpenKeyset, adLockOptimistic, adCmdTableDirect
    Set GridEX1.ADORecordset = m_oRs
End Sub
```

A view or a `SELECT` opens the same way, with `adCmdText` or `adCmdTable`, and gives a read-only static snapshot:

```vb
rs.Open "SELECT id, name, city FROM contragents WHERE active = 1", cn, adOpenStatic, adLockReadOnly, adCmdText
```

### Quick filter, sort and find

These all run as SQL on the server-side cursor. The grid shows the result right away.

```vb
rs.Filter = "City = 'Sofia' AND Balance > 1000"
rs.Filter = "Name LIKE 'Smith*'"                  ' ADO wildcards, case-insensitive
rs.Filter = "Name LIKE 'MATCH(*: smith london)'"  ' full-text, any text column
rs.Filter = "Code LIKE 'GLOB(*123)'"              ' ends with, ADO rejects LIKE '*123'
rs.Filter = adFilterNone
rs.Sort = "City, Balance DESC"
rs.Find "Code = 'C-1042'", , adSearchForward, adBookmarkFirst
```

A search box usually maps each keystroke to a full-text filter:

```vb
Private Sub txtSearch_Change()
    If LenB(txtSearch.Text) = 0 Then
        m_oRs.Filter = adFilterNone
    Else
        m_oRs.Filter = "Name LIKE 'MATCH(*: " & Replace(txtSearch.Text, "'", "''") & "*)'"
    End If
End Sub
```

### Index and Seek

`rs.Index` takes the name of any index of the table, or `PRIMARY KEY`. `Seek` takes one value, or an array of values for the leading columns of the index:

```vb
rs.Index = "ix_contragents_name_city"
rs.Seek Array("Smith", "London"), adSeekFirstEQ
If Not rs.EOF Then
    Debug.Print rs!Id
End If
rs.Index = "PRIMARY KEY"
rs.Seek 42, adSeekFirstEQ
```

### Editing

```vb
rs.AddNew
rs!Name = "New customer"
rs!City = "Plovdiv"
rs.Update                  ' INSERT ... RETURNING rowid
rs!Balance = 0
rs.Update                  ' UPDATE ... WHERE rowid = ?
rs.Delete
```

With `adLockBatchOptimistic` the changes wait for `rs.UpdateBatch` or `rs.CancelBatch`.

### Commands, parameters and transactions

`?`, `@name`, `:name` and `$name` placeholders are all supported. An ADO parameter whose name matches a placeholder (with or without the prefix) binds to it, the rest bind by position. A transaction makes bulk inserts fast, for example when a local cache is filled from SQL Server:

```vb
Dim cmd As ADODB.Command
Dim rsSrc As ADODB.Recordset

cn.Execute "CREATE TABLE IF NOT EXISTS items (id UNIQUEIDENTIFIER PRIMARY KEY, name NVARCHAR(100), price MONEY)", , adExecuteNoRecords
Set cmd = New ADODB.Command
Set cmd.ActiveConnection = cn
cmd.CommandText = "INSERT INTO items (id, name, price) VALUES (?, ?, ?)"
cmd.Parameters.Append cmd.CreateParameter("id", adGUID, adParamInput)
cmd.Parameters.Append cmd.CreateParameter("name", adVarWChar, adParamInput, 100)
cmd.Parameters.Append cmd.CreateParameter("price", adCurrency, adParamInput)
cmd.Prepared = True
Set rsSrc = cnSqlServer.Execute("SELECT id, name, price FROM dbo.items")
cn.BeginTrans
Do While Not rsSrc.EOF
    cmd.Execute , Array(rsSrc!id.Value, rsSrc!Name.Value, rsSrc!price.Value), adExecuteNoRecords
    rsSrc.MoveNext
Loop
cn.CommitTrans
```

### Client-side recordsets

Small lookups that are needed in memory anyway, or have to be disconnected, work through ADO's Cursor Engine as usual:

```vb
rs.CursorLocation = adUseClient
rs.Open "SELECT id, name FROM currencies", cn, adOpenStatic, adLockBatchOptimistic
Set rs.ActiveConnection = Nothing
```

## Registration-free use

`OledbSqlite.dll` is an ordinary ActiveX DLL, so it can ship without `regsvr32` through a Windows side-by-side manifest. The application's manifest names the DLL, its type library and the `cSqliteFactory` class:

```xml
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<assembly xmlns="urn:schemas-microsoft-com:asm.v1" manifestVersion="1.0">
  <assemblyIdentity name="MyCompany.MyApp" version="1.0.0.0" type="win32" processorArchitecture="x86"/>
  <file name="OledbSqlite.dll">
    <typelib tlbid="{237B303B-D8DC-48EF-A9E6-C4DC057F0F56}" version="1.0" flags="" helpdir=""/>
    <comClass clsid="{29F2F761-9B59-4B08-B466-F35DA47AA1F2}"
              tlbid="{237B303B-D8DC-48EF-A9E6-C4DC057F0F56}"
              threadingModel="Apartment"
              progid="OledbSqlite.cSqliteFactory"/>
  </file>
</assembly>
```

- Put `OledbSqlite.dll` in the application folder, next to the EXE. The `name` of `<file>` is relative to the manifest.
- Use the manifest either as a file `MyApp.exe.manifest` next to the EXE, or embedded as resource `RT_MANIFEST` (type 24) with ID 1, for example with `mt.exe -manifest MyApp.exe.manifest -outputresource:MyApp.exe;#1`. An embedded manifest wins over an external one. If the EXE already has a manifest (common controls 6, DPI awareness), add the `<file>` element to it.
- `New cSqliteFactory`, the global `SqliteOpenConnection` and `CreateObject("OledbSqlite.cSqliteFactory")` then all load the DLL from the application folder, and nothing is written to the registry.
- ADO itself (`msado15.dll`) is part of Windows and needs no entry.
- The VB6 IDE still needs the DLL registered once on the development machine, so the project can reference it. Only the deployed application runs registration-free.
- The project is built with binary compatibility against `bin\OledbSqlite.cmp`, so the CLSID and the type library ID above stay the same from build to build.

Both builds share these IDs. `prj\build-dll.ps1` names the static one `OledbSqlite-static.dll`: ship it renamed to `OledbSqlite.dll`, or change `<file name>` to match. It is the one to use on Windows versions without `winsqlite3.dll`.

## Building

Everything is VB6, x86. The code uses `LongPtr` throughout, ready for a later twinBASIC x64 build.

- `typelib\make.cmd` builds the compile-time typelib with the OLE DB interfaces. It is not needed at run time.
- **Release DLL:** build `prj\OledbSqlite.vbp` in the VB6 IDE with the linker add-in, which replaces the SQLite stub objects with `cobj\*.cobj` (`LinkBefore=bin\replace_cobj.bat`). Alternatively, `prj\build-dll.ps1` builds both `bin\OledbSqlite-static.dll` (embedded SQLite) and `bin\OledbSqlite.dll` (on `winsqlite3.dll`) headless.
- `cobj\build.bat` rebuilds the SQLite objects from the VBSQLite sources with Visual C++ 2015, compiled to link against VB6's runtime.
- **Tests:** `test\run-tests.ps1` builds the test EXE and runs it under `cdb`. Add `-Cobj` to run on the embedded SQLite, or `-Trace` for a full OLE DB call trace.
- **Grid demo:** `test\cg\build-grid.ps1` builds the Janus GridEX demo, `OledbSqliteGrid.exe` and `-static.exe`. It has two lists, contragents and sales documents, and a combo switches between them. Run it with `/invdocs`, `/db2`, `/cachemb:N`, `/filter:"text"` or `/trace`.
- **Sample data:** `test\export-ucsdb.ps1` copies SQL Server stored procedure results into a SQLite file. `-Tables`, `-Months` and `-Append` add a single table to an existing file.

## Repository layout

| Folder | Contents |
|---|---|
| `src\` | Provider: factory, data source, session, command, rowset, view, accessors, full-text search, SQLite helpers |
| `prj\` | Release ActiveX DLL project |
| `typelib\` | OLE DB interfaces typelib (compile time only) |
| `cobj\` | Prebuilt SQLite objects for the static build (`*.cobj`) and `build.bat` that rebuilds them |
| `test\` | Test EXE, data export scripts, GridEX demo (`test\cg\`) |
| `doc\` | Reference material: OLE DB interfaces, ADO behaviour notes, forum threads |

[PLAN.md](PLAN.md) describes the design, the implementation stages and their status.

## Limitations

- x86 only for now.
- `adCmdTableDirect` server-side cursors over tables are updatable. Views and SQL statements opened with scrolling are read-only snapshots.
- SQLite types are dynamic. A column's ADO type comes from its declared type, so untyped expression columns are typed from their first non-NULL value.
- `cn.Provider` and `cn.ConnectionString` are not available, because there is no registered provider CLSID for ADO to report.

## Credits

- SQLite by D. Richard Hipp and contributors.
- The stdcall SQLite build and its VB6 bindings come from Krool's [VBSQLite](https://www.vbforums.com/showthread.php?882857-VB-SQLite-Library-(COM-Wrapper)).

## License

MIT. See [LICENSE](LICENSE). SQLite is in the public domain.
