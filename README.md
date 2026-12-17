# OledbSqlite

**Large lists in VB6 grids without loading them into memory.** OledbSqlite opens a SQLite database as an ordinary `ADODB.Connection`. Its server-side recordsets page rows in from disk on demand, so they no longer have to live in the ADO client cursor.

```vb
Dim cn As ADODB.Connection
Dim rs As ADODB.Recordset

Set cn = SqliteOpenConnection("Data Source=C:\Data\lists.db;Cache Size=10")
' or just the file with the default options
Set cn = SqliteOpenConnection("C:\Data\lists.db")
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
| `adUseServer` with `Cache Size=10` | **0.07 s** | **15 MB** |

On the server-side recordset:

- A `Filter` or `Sort` on all 83k rows takes 13 to 180 ms. ADO's own client-side filter and sort takes 0.45 to 2.3 s.
- Reading every field of every row costs 6 s and ends at 138 MB with the default page cache, or 63 MB with `Cache Size=10`.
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
- **Schema rowsets:** `cn.OpenSchema` for tables, columns, primary keys, indexes, foreign keys and views. SQLite keeps no names of foreign keys, so `FK_NAME` is made up as `FK_<table>_<parent>` (`_2`, `_3` for more keys to the same parent, in declaration order), and `PK_NAME` is the parent's unique index on the referenced columns (`PRIMARY KEY` for an `INTEGER PRIMARY KEY`, as in `adSchemaIndexes`). `VIEW_DEFINITION` is the `CREATE VIEW` statement as stored.
- **Full-text quick filter** on server-side recordsets. A criterion of the form `= 'MATCH(query)'` runs an FTS5 (or FTS4) query, and `<> 'MATCH(query)'` keeps the rows it does not find:

  ```vb
  rs.Filter = "Name = 'MATCH(smith*)'"                ' words in Name
  rs.Filter = "Name = 'MATCH({Name City}: smith)'"    ' in any of these columns
  rs.Filter = "Name = 'MATCH(*: smith london)'"       ' in any text column
  rs.Filter = "Name <> 'MATCH(smith*)'"               ' without these words in Name
  ```

  The database's own FTS tables are used when present. Otherwise a temporary index is built on first use, and temp triggers keep it in sync with the connection's own writes.
- **GLOB patterns** on server-side recordsets. A criterion of the form `= 'GLOB(pattern)'` (or `<>` for the rows that do not match) matches the column with `*` and `?` wildcards anywhere, case-insensitive, for what ADO's `LIKE` rejects (`LIKE '*123'` gives error 3001 on both cursors):

  ```vb
  rs.Filter = "Code = 'GLOB(*123)'"                   ' ends with 123
  rs.Filter = "Code = 'GLOB(*123|*45*)'"              ' ends with 123 or contains 45
  rs.Filter = "Code <> 'GLOB(*123)'"                  ' does not end with 123
  ```
- **Regular expressions** on server-side recordsets. A criterion of the form `= 'REGEXP(pattern)'` (or `<>`) becomes `Field REGEXP pattern`, and plain SQL can use the `REGEXP` operator too. Both run the `regexp()` that the provider registers on each connection it opens, chosen by the `Regexp Engine` option:
  - `Auto` (default): SQLite's own `ext/misc/regexp.c` in the static DLL, `VBScript.RegExp` with `winsqlite3.dll`, which has no `regexp()`.
  - `Builtin`: only `ext/misc/regexp.c`, so with `winsqlite3.dll` the filter fails with "no such function: REGEXP". It is case-sensitive, its `\w`, `\d` and `\b` know ASCII letters and digits only, and it has no backreferences or lookahead.
  - `VBScript`: `VBScript.RegExp` with both DLLs. It has lookahead, backreferences and lazy quantifiers, and a leading `(?i)` ignores case, Cyrillic letters included. Its `\w`, `\d` and `\b` know ASCII only too. It costs a COM call per row, and the pattern is compiled once per filter.

  ```vb
  rs.Filter = "Code = 'REGEXP(^C-\d{4}$)'"            ' C- and four digits
  rs.Filter = "Name = 'REGEXP([Оо][Оо][Дд]$)'"        ' ends with ООД in any case
  rs.Filter = "Code <> 'REGEXP(^C-)'"                 ' does not start with C-
  rs.Filter = "Name = 'REGEXP((?i)ООД$)'"             ' the same with Regexp Engine=VBScript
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
- **Encryption** in SQLCipher's file format, with both DLLs. `Password` opens or creates an encrypted database, and `Encryption` picks the format: `SQLCipher4` (the default: AES-256-CBC, HMAC-SHA512, PBKDF2-HMAC-SHA512 with 256,000 iterations, 4096-byte pages), `SQLCipher3`, `SQLCipher2` or `SQLCipher1`. Pages are written as SQLite3 Multiple Ciphers writes them with `cipher=sqlcipher` and `legacy=4` to `1` (checked both ways with RC6's `cairo_sqlite.dll`). Windows' CryptoAPI does the cryptography (its AES provider, XP SP3 and later, with HMAC and PBKDF2 built on its hashes), through a VFS of the provider, so nothing else needs to be installed. `PRAGMA rekey` changes the password in place:

  ```vb
  Set cn = SqliteOpenConnection("Data Source=C:\Data\secret.db;Password=s3cret")
  cn.Execute "PRAGMA rekey = 'n3w s3cret'"
  cn.Execute "VACUUM INTO 'C:\Data\plain.db'"        ' an unencrypted copy
  ```

  A wrong password or format fails `SqliteOpenConnection` with "wrong Password or Encryption". Opening costs the key derivation, about 0.4 s for `SQLCipher4`. With a password the temp database, sorts and statement journals stay in memory (`temp_store = MEMORY`). `Journal Mode=WAL` and `hDB` cannot be combined with a password. `PRAGMA rekey` runs a `VACUUM`, so it needs no open transaction and no statements in progress. It keeps the old password if it fails or is cut short, and `SQLCipher1`, whose pages have no HMAC, cannot be rekeyed. A hot journal left by a crash rolls back only with this provider, because SQLCipher checksums journal pages differently, while the database file itself is compatible. RC6's own `CodecType` encryption is not supported.

## Data types

ADO field types come from the declared column type (substring match, case-insensitive):

| Declared type | ADO type |
|---|---|
| `INTEGER`, `INT`, `MEDIUMINT` | `adInteger` (`adBigInt` with `Integer As BigInt=True`) |
| `BIGINT`, `INT64`, `INT8` | `adBigInt` |
| `SMALLINT` / `TINYINT` | `adSmallInt` / `adUnsignedTinyInt` |
| `BIT`, `BOOL` | `adBoolean` |
| `REAL`, `FLOAT`, `DOUBLE`, `DECIMAL`, `NUMERIC` | `adDouble` |
| `MONEY`, `CURRENCY` | `adCurrency` |
| `SHORTDATE` | `adDBDate` (stored in the `DateTime Format`, `yyyy-mm-dd` text by default, the time of day dropped on read) |
| `TIME` (not `DATETIME` or `TIMESTAMP`) | `adDBTime` (stored as `hh:nn:ss` text, the date dropped on read) |
| anything else with `DATE` or `TIME` | `adDate` (stored in the `DateTime Format`, ISO text by default, where numbers read as VB date serials) |
| `UNIQUEIDENTIFIER`, `GUID` | `adGUID` (stored as 16-byte blobs in SQL Server's `binary(16)` order, or as text with `Binary GUID=False`) |
| `CHAR(n)`, `VARCHAR(n)`, `NVARCHAR(n)` | `adVarWChar(n)` |
| `TEXT`, `CLOB` | `adLongVarWChar` (or `adVarWChar` with `Text Column Size`) |
| `BLOB`, `BINARY` | `adLongVarBinary` / `adVarBinary(n)` |

GUID columns stored as text, as older databases do, are read in both `Binary GUID` modes, and dates stored as ISO text are read in every `DateTime Format`.

Two SQL functions convert GUIDs inside SQL:

- `osq_guid('{...}')` turns GUID text into the 16-byte blob.
- `osq_guid_str(x)` turns a blob back into `{...}` text.

## Properties

The `Properties` collections of ADO objects show the provider's OLE DB properties. Next to the standard ones every provider has, these carry values of this provider, or are its own:

| Object | Property | Value |
|---|---|---|
| Connection | `Database Handle` | The provider's own, read-only: the `sqlite3*` of the connection, for `hDB=` of another connection or for SQLite calls of your own (see Connection string) |
| | `DBMS Name`, `DBMS Version` | `SQLite` and the version of the engine in use, e.g. `3.53.4` (the static DLL's own, or `winsqlite3.dll`'s) |
| | `Provider Name`, `Provider Friendly Name`, `Provider Version`, `OLE DB Version` | `OledbSqlite.dll`, `OLE DB Provider for SQLite (OledbSqlite)`, `01.00.0000` and `02.70` |
| | `Data Source`, `Data Source Name` | The database file, as opened (with `hDB` the file of that handle) |
| | `Mode`, `Read-Only Data Source` | `adModeRead` (1) and `True` for `Mode=ReadOnly` or a read-only `hDB`, else `adModeReadWrite` (3) and `False` |
| | `Extended Properties` | The connection string that `SqliteOpenConnection` got. `cn.ConnectionString` carries it too |
| | `Current Catalog` | `main` |
| | `Isolation Levels`, `Autocommit Isolation Levels` | Every level is accepted, and SQLite runs them all as serializable |
| Command | `Command Time Out` | `cn.CommandTimeout`, or the `Command Timeout` of the connection string. `Execute` stops with "Query timeout expired" past it |
| Recordset | `Drop Table On Release` | The provider's own, set before `Open`: the table of an `adCmdTableDirect` recordset is dropped with the last recordset on it, as for `#` temp tables (see Features) |
| | `IRowsetLocate`, `IRowsetScroll`, `IRowsetFind`, `IRowsetView`, `IRowsetIndex`, `IRowsetChange`, `IRowsetUpdate`, `IColumnsRowset` and the other interface properties | Which interfaces the recordset has, by its kind (see OLE DB interfaces). ADO's `rs.Supports` comes from these |
| | `Use Bookmarks`, `Fetch Backwards`, `Scroll Backwards`, `Bookmarks Ordered`, `Skip Deleted Bookmarks`, `Quick Restart` | `True` for a keyset (scrollable) recordset, `False` for a forward-only one |
| | `Updatability`, `Own Inserts Visible`, `Own Changes Visible`, `Change Inserted Rows`, `Remove Deleted Rows` | Set for an updatable table opened with `adCmdTableDirect`, cleared for read-only ones |
| | `Others' Inserts Visible` | `False`: the keys are read when the recordset opens, rows added by others show after `Requery` |
| | `Server Cursor` | `True`, the provider itself is the cursor |
| | `Lock Mode` | `None`: SQLite locks the whole database file, not rows |
| Field | `BASECATALOGNAME`, `BASESCHEMANAME`, `BASETABLENAME`, `BASECOLUMNNAME` | Where a column comes from: empty catalog, `main` or the attached database, table and column. Empty for expressions |
| | `KEYCOLUMN` | Part of the primary key |
| | `ISAUTOINCREMENT` | `AUTOINCREMENT` column or the rowid alias `INTEGER PRIMARY KEY` |
| | `DEFAULTVALUE` | The `DEFAULT` of the column as SQL text (`'x'`, `1.5`, `CURRENT_TIMESTAMP`), `Null` without one |
| | `ISUNIQUE` | No two rows can have the same value: a single-column primary key or `UNIQUE` index |
| | `ColumnType` | RC6's `cField.ColumnType`: 1 integer, 2 double, 3 text, 4 blob, 5 null (`adVariant`), 6 date, 7 boolean, 8 short date, 9 time |
| | `OriginalDataType` | RC6's `cField.OriginalDataType`: the declared type as written (`VARCHAR(50)`, `DECIMAL(10,2)`), empty for expressions |

`Field.Properties` of a server-side recordset come from the provider. A client-side recordset gets the properties of ADO's cursor engine instead. That is a fixed list of `BASECOLUMNNAME`, `BASETABLENAME`, `BASECATALOGNAME`, `BASESCHEMANAME`, `KEYCOLUMN`, `ISAUTOINCREMENT`, `RELATIONCONDITIONS`, `CALCULATIONINFO` and `OPTIMIZE`, and the engine drops any other provider column.

## Connection string

`SqliteOpenConnection` takes `Key=Value` pairs separated by `;`. Keys are case-insensitive, and values may be quoted with `"` or `'`. Where an option exists in Microsoft.Data.Sqlite or System.Data.SQLite, it has the same name and values.

| Key | Default | Meaning |
|---|---|---|
| `Data Source` (or `Database`, `Filename`) | (required without `hDB`) | Database file |
| `hDB` (or `Database Handle`) | | An open `sqlite3*` to share instead of `Data Source` (decimal, `&H...` or `0x...`), see below |
| `Mode` | `ReadWriteCreate` | `ReadWriteCreate` creates a missing file, `ReadWrite` fails on it, `ReadOnly` opens the file read-only |
| `Cache Size` | 100 | SQLite page cache in MB. The temp database (snapshots, full-text indexes) gets another 20% |
| `Cursor Cache Rows` | 1000 | Rows cached by each server-side cursor |
| `Temp Directory` | system temp | Folder for SQLite temp files |
| `Busy Timeout` | 5 | Seconds (fractions too) to wait on a database locked by another connection |
| `Command Timeout` | 30 | `cn.CommandTimeout` in whole seconds, 0 for none. A statement still running past it is interrupted with "Query timeout expired" (`DB_E_ABORTLIMITREACHED`). It limits `Execute` and the snapshot of a scrolling recordset, not the reading of a forward-only one. An `ADODB.Command` has its own `CommandTimeout`, 30 by default |
| `Text Column Size` | 0 | Report `TEXT` columns as `adVarWChar(n)` instead of memo fields |
| `Journal Mode` | (file's own) | `WAL`, `DELETE`, `TRUNCATE`, `PERSIST`, `MEMORY` or `OFF`, set on read/write connections |
| `Page Size` | 4096, 8192 with `RC6 Compat` | Page size in bytes of a new database, a power of two from 512 to 65536. An existing file keeps its own. Not with `Password`, whose format sets it |
| `Synchronous` | (SQLite's `FULL`) | `OFF`, `NORMAL`, `FULL` or `EXTRA` |
| `Locking Mode` | (SQLite's `NORMAL`) | `NORMAL` or `EXCLUSIVE` |
| `Foreign Keys` | (unchanged) | `True` turns foreign key checks on, `False` off. Without it SQLite's default (off) stays |
| `DateTime Format` | `ISO8601` | How dates are stored: `ISO8601` (`yyyy-mm-dd hh:nn:ss` text), `UnixEpoch` (seconds since 1970-01-01), `JulianDay` (real), `Ticks` (.NET ticks), `InvariantCulture` (`mm/dd/yyyy hh:nn:ss` text) or `CurrentCulture` (`CStr` text). Whole seconds, no time zone conversion |
| `Binary GUID` | True | `False` stores GUID columns as `{...}` text instead of 16-byte blobs |
| `Integer As BigInt` | False | `True` reports `INT` and `INTEGER` columns as `adBigInt` |
| `RC6 Compat` | False | `True` makes SQL behave as in RC6's `cConnection`, see RC6 compatibility |
| `Regexp Engine` | Auto | The `regexp()` behind `REGEXP`: `Auto` (SQLite's own in the static DLL, else `VBScript.RegExp`), `Builtin` or `VBScript`, see Features. Not with `hDB` |
| `Password` (or `Pwd`) | | Opens or creates the database encrypted, see Features. Not with `hDB` or `Journal Mode=WAL`. The trace log masks it, the provider string keeps it |
| `Encryption` | `SQLCipher4` | Which SQLCipher version's file format the `Password` encrypts with: `SQLCipher4`, `SQLCipher3`, `SQLCipher2` or `SQLCipher1`. An existing file opens only with the version it was made in |

`hDB=<sqlite3*>` opens the ADO connection on an SQLite connection that is already open, so both work on the same database connection: they share one transaction, the temp schema and the page cache. The handle can be another connection of ours, read back with `cn.Properties("Database Handle")` (a provider-specific, read-only property), or one opened by other code in the process, from any thread:

```vb
Set cnSecond = SqliteOpenConnection("hDB=" & cn.Properties("Database Handle").Value)
```

It needs SQLite 3.44 or later. A handle the provider opened closes when the last ADO connection on it goes away; a handle opened by other code is never closed by the provider. The file name and read-only state come from the handle. `Cache Size`, `Busy Timeout`, `Journal Mode`, `Synchronous`, `Locking Mode` and `Foreign Keys` change the shared connection only when given in the connection string. `BeginTrans` on one ADO connection starts the transaction of all of them.

`Journal Mode=WAL` lets readers and a writer work at the same time: a commit does not wait for open readers, and they keep seeing their snapshot. Use it when, for example, a background job refreshes the cache while a grid reads it. WAL is stored in the database file, so later connections, read-only ones included, open it in WAL until `Journal Mode=Delete` turns it back. Keep the default for files on network shares, where WAL does not work, and on read-only media.

### Provider and connection string

With the DLL registered (or listed in a manifest, see Registration-free use), `cn.Provider` is `OledbSqlite.Provider` and `cn.ConnectionString` gives a full ADO connection string. Its `Extended Properties` hold the string that `SqliteOpenConnection` got:

```
Provider=OledbSqlite.Provider;Persist Security Info=False;User ID="";Data Source=C:\Data\lists.db;Mode=ReadWrite;Extended Properties="Data Source=C:\Data\lists.db;Cache Size=10"
```

While a connection of `SqliteOpenConnection` is open, `cn.Open` with such a string opens another connection of the provider, as components that reconnect from `cn.ConnectionString` expect:

```vb
Set cnCopy = New ADODB.Connection
cnCopy.Open cn.ConnectionString
cnCopy.Close
cnCopy.Open "Provider=OledbSqlite.Provider;Data Source=C:\Data\lists.db;Extended Properties=""Cache Size=10"""
```

ADO passes on only the keys it knows, `Data Source`, `Mode` and `Extended Properties`, so the provider's own options go in `Extended Properties`. ADO reads `Mode` itself with its own values (`Read`, `ReadWrite`, `Share Deny None` and so on), and a missing file is then created. `Mode=ReadWrite` inside `Extended Properties` keeps the provider's meaning and does not create one.

The provider registers its class factory in the process with the first `SqliteOpenConnection` and revokes it when the last connection closes. So without an open connection, or in a process that never called `SqliteOpenConnection`, `cn.Open "Provider=OledbSqlite.Provider;..."` fails with "No such interface supported" (`E_NOINTERFACE`): COM then creates the `Provider` class itself, which is no data source.

## RC6 compatibility

`RC6 Compat=True` in the connection string is for databases made with RC6 (vbRichClient), whose `cConnection` replaces SQLite's case handling with Unicode-aware versions. An index on a `COLLATE NOCASE` column of such a file is sorted by RC6's rules, so the provider has to use the same ones to find rows in it.

### SQL

With the option the connection gets:

- `NOCASE` that folds all of Unicode with `CharLowerBuffW`, not just ASCII, plus the `Latin` and `Latin_NoCase` collations (invariant locale, accents and symbols ignored);
- `lower`, `upper` and `LIKE` for all of Unicode. `LIKE` is VB's `Like` without case: `%` and `_` work as `*` and `?`, and `#` and `[a-z]` work too. `LIKE ... ESCAPE` keeps SQLite's own version;
- banker's `round`, `iif`, and RC6's VB functions: `cdate`, `cshortdate`, `ctime`, `cdbl`, `clng`, `ccur`, `datediff`, `datepart`, `format$`, `instr`, `left$`, `right$`, `mid$`, `lcase$`, `ucase$`, `fix`, `sgn`, `sqr`, `exp`, `log` (natural), `log10`, `pow`, the trigonometric functions, and the `first`/`last(value, sortkey)` aggregates.

### Recordsets

Recordsets follow RC6's `cRecordset` too:

- a result column without a declared type, such as an expression, a `PRAGMA` column or a column of an untyped table, takes the type of its first value: a number, integer or real, is `adDouble` (SQLite stores both as numbers, and an integer would otherwise be the `Decimal` of `adBigInt`), and text is `adVarWChar(4000)` (or `Text Column Size`), so `Find`, `Filter` and `Sort` of client-side recordsets work on them. A later value that the column type cannot hold reads as `NULL`. Examples are text that is not a number in a number column, or a blob. Without a first value (`NULL` or no rows, as in `NULL AS Discount`) the column is `adVariant` and each value keeps its own type, so a `Double` set into it stays a `Double`. The cursor engine cannot find, filter or sort on `adVariant` columns;
- every column can be written, expressions included, so a client-side recordset can change calculated columns. The cursor engine writes back only the columns of a base table.

A new database gets RC6's page size of 8192 bytes instead of SQLite's 4096, unless `Page Size` says otherwise. Like RC6, the provider leaves the journal mode alone, so a new file is in `DELETE` mode.

### Differences and limits

Results match RC6's, quirks included. One example is `cdate` of text in the form `yyyy-mm-dd`. `ratcliff` is not provided. RC6's own SQL rewriting in `OpenRecordset` is not done either, because the provider runs the SQL as it is given. The option cannot be given with `hDB`, because the replaced `NOCASE` could not be put back on a handle that someone else owns. A connection opened with `hDB` on the handle of an `RC6 Compat=True` connection is RC6 Compat by itself, recordsets included, also after the first connection closes.

### Replacement classes

To move RC6 code off RC6 without rewriting it, [contrib/RC6](contrib/RC6/README.md) has a template of RC6's `cConnection`, `cRecordset`, `cFields`, `cField` and `cCommand` over OledbSqlite with this option. It holds only the members one application used, and the rest are added the same way.

## Using it

There are two ways to ship it, both from the same source:

| | SQLite | Registration |
|---|---|---|
| **ActiveX DLL** `OledbSqlite.dll`, static build | Statically linked SQLite 3.53.4 with FTS5, R*Tree, Geopoly, JSON, math functions, `soundex`, `dbstat`/`sqlite_dbpage`/`sqlite_stmt`/`bytecode` and STAT4. No `winsqlite3.dll` needed | Registered, or registration-free through a manifest for `Provider` |
| **ActiveX DLL** `OledbSqlite-winsqlite.dll`, `winsqlite3` build | Windows' own `winsqlite3.dll` (Windows 10 and later) | Same |
| **Modules in your EXE** (add `src\*` to the project) | Windows' own `winsqlite3.dll` (Windows 10 and later) | None |

Only `Provider` is public. It is `GlobalMultiUse`, so `SqliteOpenConnection` can be called directly. Module names are prefixed (`mdOsq*`, `cOsq*`) so they can live next to your own code.

The static `OledbSqlite.dll` also exports SQLite's C API (297 `sqlite3_*` functions and data) under the same names and with the same `stdcall` convention as `winsqlite3.dll`. So code with `Declare ... Lib "winsqlite3"` can switch to `Lib "OledbSqlite"` and use the same engine as the provider, and a handle it opens can be shared with ADO through `hDB`. The deprecated functions are not there.

Without any references, for example from VBA, create `Provider` late-bound. `SqliteOpenConnection` takes a connection string or just the database file and returns a standard `ADODB.Connection`, so everything after it is plain ADO: `Execute` gives an `ADODB.Recordset`, here a client-side one, which knows its `RecordCount`:

```vb
With CreateObject("OledbSqlite.Provider")
    With .SqliteOpenConnection("C:\Data\lists.db")
        .CursorLocation = 3 ' adUseClient
        With .Execute("SELECT * FROM sqlite_master")
            Debug.Print .RecordCount
        End With
    End With
End With
```

## Examples

The examples use a reference to *Microsoft ActiveX Data Objects 2.x Library* and either a reference to `OledbSqlite.dll` or the `src\*` modules in the project.

### A large list in a grid

Open the table with `adCmdTableDirect` for an updatable keyset cursor. The demo in `test\grid\` binds it to Janus GridEX. A grid that reads rows as it scrolls, rather than copying the whole recordset on bind, keeps the memory low.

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
rs.Filter = "Name = 'MATCH(*: smith london)'"     ' full-text, any text column
rs.Filter = "Code = 'GLOB(*123)'"                 ' ends with, ADO rejects LIKE '*123'
rs.Filter = "Code = 'REGEXP(^C-\d{4}$)'"          ' regular expression, see Regexp Engine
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
        m_oRs.Filter = "Name = 'MATCH(*: " & Replace(txtSearch.Text, "'", "''") & "*)'"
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

`OledbSqlite.dll` is an ordinary ActiveX DLL, so it can ship without `regsvr32` through a Windows side-by-side manifest. The application's manifest names the DLL, its type library and the `Provider` class:

```xml
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<assembly xmlns="urn:schemas-microsoft-com:asm.v1" manifestVersion="1.0">
  <assemblyIdentity name="MyCompany.MyApp" version="1.0.0.0" type="win32" processorArchitecture="x86"/>
  <file name="OledbSqlite.dll">
    <typelib tlbid="{EEDB4955-45C7-4F4C-B0D1-A397073D15AE}" version="1.0" flags="" helpdir=""/>
    <comClass clsid="{298F1348-F114-4D9E-A8F0-DFFAE3DECF46}"
              tlbid="{EEDB4955-45C7-4F4C-B0D1-A397073D15AE}"
              threadingModel="Apartment"
              progid="OledbSqlite.Provider"/>
  </file>
</assembly>
```

- Put `OledbSqlite.dll` in the application folder, next to the EXE. The `name` of `<file>` is relative to the manifest.
- Use the manifest either as a file `MyApp.exe.manifest` next to the EXE, or embedded as resource `RT_MANIFEST` (type 24) with ID 1, for example with `mt.exe -manifest MyApp.exe.manifest -outputresource:MyApp.exe;#1`. An embedded manifest wins over an external one. If the EXE already has a manifest (common controls 6, DPI awareness), add the `<file>` element to it.
- `New Provider`, the global `SqliteOpenConnection`, `CreateObject("OledbSqlite.Provider")` and `cn.Provider` then all load the DLL from the application folder, and nothing is written to the registry.
- ADO itself (`msado15.dll`) is part of Windows and needs no entry.
- The VB6 IDE still needs the DLL registered once on the development machine, so the project can reference it. Only the deployed application runs registration-free.
- The project is built with binary compatibility against `bin\OledbSqlite.cmp`, so the CLSID and the type library ID above stay the same from build to build.

Both builds share these IDs. The static `OledbSqlite.dll` is the one to use on Windows versions without `winsqlite3.dll`. To ship `OledbSqlite-winsqlite.dll` instead, change `<file name>` to match, or rename it to `OledbSqlite.dll`.

## Building

Everything is VB6, x86. The code uses `LongPtr` throughout, ready for a later twinBASIC x64 build.

- `typelib\make.cmd` builds the compile-time typelib with the OLE DB interfaces. It is not needed at run time.
- **Release DLL:** build `prj\OledbSqlite.vbp` in the VB6 IDE with the linker add-in, which replaces the SQLite stub objects with `cobj\*.cobj` (`LinkBefore=bin\replace_cobj.bat`). Alternatively, `prj\build-dll.ps1` builds both headless: `bin\OledbSqlite.dll` (embedded SQLite) and `bin\OledbSqlite-winsqlite.dll` (on `winsqlite3.dll`). It then signs both with `bin\sign_OledbSqlite.bat`, unless given `-NoSign`. Both scripts first run `prj\unbind-dll.ps1`, which removes the bound import addresses VB6 writes into the DLL. Without it, the DLL with embedded SQLite crashes on Windows XP when it opens a database, so run it after a build from the IDE too.
- `cobj\build.bat` rebuilds the SQLite objects from the VBSQLite sources with Visual C++ 2015, compiled to link against VB6's runtime.
- **Tests:** `test\run-tests.ps1` builds the test EXE and runs it under `cdb`. Add `-Cobj` to run on the embedded SQLite, or `-Trace` for a full OLE DB call trace.
- **DLL lifetime test:** the test EXE compiles the sources in, so `test\test-dll-reset.ps1` checks the registered `bin\OledbSqlite.dll` itself. It must run in 32-bit PowerShell (`C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe -File test\test-dll-reset.ps1 [-Query] [-KeepProvider]`). It releases the `Provider` while the connection stays open, lets COM unload unused libraries, checks that the connection still works, and checks that the DLL unloads once everything is released.
- **Grid demo:** `test\grid\build-grid.ps1` builds the Janus GridEX demo, `OledbSqliteGrid.exe` and `-static.exe`. It has two lists, contragents and sales documents, and a combo switches between them. Run it with `/invdocs`, `/db2`, `/cachemb:N`, `/filter:"text"` or `/trace`.
- **Sample data:** `test\export-ucsdb.ps1` copies SQL Server stored procedure results into a SQLite file. `-Tables`, `-Months` and `-Append` add a single table to an existing file.

## Repository layout

| Folder | Contents |
|---|---|
| `src\` | Provider: factory, data source, session, command, rowset, view, accessors, full-text search, SQLite helpers |
| `prj\` | Release ActiveX DLL project |
| `typelib\` | OLE DB interfaces typelib (compile time only) |
| `cobj\` | Prebuilt SQLite objects for the static build (`*.cobj`) and `build.bat` that rebuilds them |
| `test\` | Test EXE, data export scripts, GridEX demo (`test\grid\`) |
| `contrib\RC6\` | Template of RC6 replacement classes over OledbSqlite |
| `doc\` | Reference material: OLE DB interfaces, ADO behaviour notes, forum threads |

[PLAN.md](PLAN.md) describes the design, the implementation stages and their status.

## OLE DB interfaces

These are the OLE DB interfaces the provider implements, and the ADO features that depend on each. `ISupportErrorInfo` is on every object, so a provider error comes back to VB as `Err.Description` and in `cn.Errors`. `SqliteOpenConnection` hands the data source and session objects to ADO through `WrapDSOandSession`.

| Object | Interface | What ADO uses it for |
|---|---|---|
| Data source | `IDBInitialize` | `Initialize` opens the database with the connection string options, `Uninitialize` closes it on `cn.Close` |
| | `IDBProperties` | Initialization and data source info properties in `cn.Properties` (`DBMS Name`, `DBMS Version`, `Database Handle`). It also describes the session and rowset properties, which ADO uses to fill `Command.Properties` and `Recordset.Properties` before `Open` |
| | `IDBInfo` | SQL keywords and literal rules, such as the `"` quote of identifiers that the Cursor Engine uses when it builds its `UPDATE` and `INSERT` statements |
| | `IDBCreateSession` | Extra sessions on the same database |
| | `IPersist` | The class id of `OledbSqlite.Provider`. ADO turns it into `cn.Provider`, and creates a data source of it to build `cn.ConnectionString` |
| Session | `IOpenRowset` | `rs.Open` with `adCmdTableDirect`. This opens a table without SQL, and it is the only way to get an updatable server-side cursor and `rs.Index`/`rs.Seek` |
| | `IDBCreateCommand` | `cn.Execute`, `ADODB.Command` and `rs.Open` of SQL text |
| | `ITransactionLocal` | `cn.BeginTrans`, `CommitTrans` and `RollbackTrans` |
| | `IDBSchemaRowset` | `cn.OpenSchema` with `adSchemaTables`, `adSchemaColumns`, `adSchemaPrimaryKeys`, `adSchemaIndexes`, `adSchemaForeignKeys` and `adSchemaViews` |
| | `ISessionProperties` | Session properties |
| | `IGetDataSource` | Getting from the session back to the data source |
| Command | `ICommandText` (and `ICommand`) | `CommandText` and `Execute`: multi-statement SQL and records-affected counts |
| | `ICommandProperties` | Turns `CursorType` and `LockType` into the rowset properties the command asks for: scrolling, bookmarks, updates and so on |
| | `ICommandWithParameters` | `cmd.Parameters.Refresh` and named parameters (`@x`, `:x`, `$x`) |
| | `ICommandPrepare` | `cmd.Prepared = True` |
| | `IAccessor` | Parameter bindings |
| | `IColumnsInfo` | Result columns before the command runs |
| | `IConvertType` | Checks which conversions of parameter types the provider supports |
| Rowset | `IRowset` | Reading rows: the forward-only recordset of `cn.Execute` and the rows that the Cursor Engine loads into a client-side recordset |
| | `IRowsetLocate`, `IRowsetScroll`, `IRowsetExactScroll` | Bookmarks, `rs.Bookmark`, `rs.Clone`, `AbsolutePosition`, `AbsolutePage`, `MovePrevious`/`MoveLast`, and `RecordCount` without walking every row |
| | `IAccessor` | Column bindings for reading and writing `Field.Value` |
| | `IColumnsInfo` | The `Fields` collection: names, types, sizes, precision and `Attributes` (`adFldIsNullable`, `adFldUpdatable`, `adFldLong` and so on) |
| | `IConvertType` | Checks which column type conversions the provider supports |
| | `IRowsetInfo` | Rowset properties: `rs.Supports` and `rs.Properties` |
| | `IColumnsRowset` | `Field.Properties` (see Properties). The Cursor Engine needs it to update and resync client-side recordsets |
| | `IRowsetIdentity` | Tells whether two row handles are the same row |
| | `IRowsetChange` | `AddNew`, `Update` and `Delete` written at once (`adLockOptimistic`) |
| | `IRowsetUpdate` | Pending changes of `adLockBatchOptimistic`: `UpdateBatch`, `CancelBatch`, `rs.Status`, `adFilterPendingRecords` and `Field.OriginalValue` |
| | `IRowsetResynch` | `rs.Resync` and `Field.UnderlyingValue` |
| | `IRowsetIndex`, `IRowsetCurrentIndex` | `rs.Index` and `rs.Seek` over the table's SQLite indexes |
| | `IRowsetFind` | `rs.Find` on server-side recordsets |
| | `IRowsetView`, `IChapteredRowset` | `rs.Filter` and `rs.Sort` on server-side recordsets, as chapters (views) of the same rowset |
| View | `IViewFilter`, `IViewSort` | Gives the filter criteria and sort keys, which become SQL `WHERE` and `ORDER BY` clauses |
| | `IViewChapter` | Opens the filtered and sorted chapter over the rowset |
| | `IAccessor`, `IColumnsInfo` | Bindings and columns for the criteria |
| Class factory | `IClassFactory` | Creates the data sources of `OledbSqlite.Provider` for `cn.ConnectionString` and `cn.Open`. Registered in the process while connections are open |
| Stream | `ISequentialStream` | Long text and blob values that the Cursor Engine reads as storage objects, on `rs.Resync` for example |

Each kind of rowset exposes only the interfaces it can back, and ADO reads `rs.Supports` from them:

| Rowset | Interfaces beyond `IRowset`, `IAccessor`, `IColumnsInfo`, `IConvertType` and `IRowsetInfo` |
|---|---|
| Updatable table (`adCmdTableDirect`) | `IRowsetScroll`, `IRowsetIdentity`, `IRowsetChange` (or `IRowsetUpdate` in batch mode), `IRowsetResynch`, `IRowsetIndex`, `IRowsetFind`, `IRowsetView`, `IChapteredRowset`, `IColumnsRowset` |
| Read-only table (`adCmdTableDirect`) | The same, without `IRowsetChange`/`IRowsetUpdate` |
| Scrollable view or SQL statement (snapshot) | The same, without `IRowsetIndex` |
| Forward-only statement | `IColumnsRowset` |
| Schema rowsets and the columns rowset | None |

## Limitations

- x86 only for now.
- `adCmdTableDirect` server-side cursors over tables are updatable. Views and SQL statements opened with scrolling are read-only snapshots.
- SQLite types are dynamic. A column's ADO type comes from its declared type, so untyped expression columns are typed from their first non-NULL value.
- `cn.Provider` and `cn.ConnectionString` need `OledbSqlite.Provider` registered or in the manifest, and `cn.Open` with `Provider=OledbSqlite.Provider` works only while a connection of `SqliteOpenConnection` is open.

## Credits

- SQLite by D. Richard Hipp and contributors.
- The stdcall SQLite build and its VB6 bindings come from Krool's [VBSQLite](https://www.vbforums.com/showthread.php?882857-VB-SQLite-Library-(COM-Wrapper)).

## License

MIT. See [LICENSE](LICENSE). SQLite is in the public domain.
