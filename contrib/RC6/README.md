# RC6 replacement classes (template)

These classes replace the database classes of RC6 (vbRichClient) with thin wrappers over OledbSqlite and ADO. They have the same names and members as RC6, so code written against RC6 compiles against them unchanged:

```vb
Dim cn As cConnection
Dim rs As cRecordset

Set cn = New cConnection
cn.OpenDB "C:\Data\app.db"
Set rs = cn.OpenRecordset("SELECT * FROM items WHERE code = 'A1'")
Do While Not rs.EOF
    Debug.Print rs!Name, rs.Fields("Price").Value
    rs.MoveNext
Loop
```

**This is a template, not a full replacement.** It holds only the members that one application used when it moved from RC6 to OledbSqlite. Another application uses a different part of RC6. Add the members and classes it needs, following the same pattern, until it compiles and runs without the RC6 reference. The section "Extending the template" below describes how.

## Files

| File | Replaces | What is implemented |
|---|---|---|
| `cConnection.cls` | `cConnection` | `OpenDB`, `CreateNewDB`, `Execute`, `OpenRecordset`, `CreateCommand`, `BeginTrans`/`CommitTrans`/`RollbackTrans`, `CompactDataBase`, `Cancel`, `GetDateString`, `LastDBError`, `BusyTimeOutSeconds`, `TotalAffectedRowsInSession`, `MapDbNullToEmpty`, and RC6's transaction and save point events (only `CommitTransComplete` and `RollbackTransComplete` are raised) |
| `cRecordset.cls` | `cRecordset` | `OpenRecordset`, `Fields` (default), `RecordCount`, `EOF`, `BOF`, `AbsolutePosition`, `Bookmark`, `ActiveConnection`, `MoveFirst`, `MoveNext`, `AddNew`, `FindFirst`, `FindNext`, `GetRows`, and the `FieldType` enum |
| `cFields.cls` | `cFields` | `Item` (default, by name or zero-based index), `Count`, `For Each`, `Exists` |
| `cField.cls` | `cField` | `Value` (default), `OriginalValue`, `Name`, `DefinedSize`, `ActualSize`, `ColumnType`, `OriginalDataType` |
| `cCommand.cls` | `cCommand` | `SetText`, `SetBlob`, `SetInt32`, `SetDouble`, `SetDate`, `SetBoolean`, `SetNull`, `Execute` |
| `mdGlobals.bas` | | The helpers the classes call: `PushError`/`PopRaiseError` and `Printf` |

## How they work

- **Connection.** `cConnection` creates `OledbSqlite.Provider` with `CreateObject` and calls its `SqliteOpenConnection` with `RC6 Compat=True`. That option makes `NOCASE`, `LIKE`, `lower`/`upper`, the VB functions in SQL and untyped result columns behave as in RC6 (see "Connection string" in the [main README](../../README.md)). `OpenDB` opens an existing file (`Mode=ReadWrite`), and `CreateNewDB` creates it if it is missing (`Mode=ReadWriteCreate`). `Command Timeout=0` lets long statements run, as RC6 does. The option also gives a new file RC6's page size of 8192 bytes.
- **Transactions.** `BeginTrans` runs `BEGIN IMMEDIATE` and nests with a counter, so only the outermost `CommitTrans` commits. `RollbackTrans` at any level rolls back the whole transaction.
- **Recordsets.** `OpenRecordset` opens a client-side static `ADODB.Recordset` and disconnects it, so the whole result is in memory, as with RC6. `Bookmark` is the absolute position. `FindFirst`/`FindNext` use ADO's `Find` and keep the position when nothing is found.
- **NULL values.** `MapDbNullToEmpty` is True by default, as in RC6, so `NULL` reads as `Empty` in `cField.Value`, `OriginalValue` and `GetRows`, and an `Empty` written to a field is stored as `NULL`.
- **Column types.** `cField.ColumnType` and `OriginalDataType` are computed from the ADO field type. OledbSqlite also returns them as field properties, but ADO's client cursor engine drops those.
- **Errors.** Every public method that can fail has an error handler that re-raises the error with `Class.Method` added in front of `Err.Source`, so the source shows the call chain. A "database is locked" error is raised with RC6's message "Too busy to execute SQL-Statement", so code that retries on it keeps working.
- **Trace.** If the environment variable `OLEDBSQLITE_TRACE` names a file, every OLE DB call of the connection is logged there (`SqliteStartTrace`).

## Requirements

- A reference to Microsoft ActiveX Data Objects 2.8 (or any 2.x) in the project.
- `OledbSqlite.dll` registered, or a reg-free manifest for it (see the [main README](../../README.md)). If the OledbSqlite sources are compiled into the application instead, replace `CreateObject(STR_PROGID_PROVIDER)` in `cConnection.pvOpen` with direct calls to `SqliteOpenConnection` and `SqliteStartTrace`.
- `mdGlobals.bas` defines `PushError`, `PopRaiseError` and `Printf`. Leave it out if the application already has functions with these names and the same behavior. Compiled together with the OledbSqlite sources, `PushError` and `PopRaiseError` clash with those of `mdOsqGlobals`; rename one of the pairs in that case.

## Extending the template

Remove the RC6 reference and compile. Each "Method or data member not found" or "User-defined type not defined" error marks a member or class the application uses. For each one:

1. **Copy the signature from RC6**, as the Object Browser shows it with RC6 still referenced: the same name, parameter names (callers may use named arguments), `Optional` parameters and their defaults, and the return type. A class the application declares, such as `cSelectCommand`, becomes a new `.cls` file with RC6's name.
2. **Implement it over the ADO object** that the class wraps: `m_oConn` in `cConnection`, `m_oRs` in `cRecordset`, `m_oFld` in `cField` and `m_oCmd` in `cCommand`. Many members map one to one. For example, `MoveLast` in `cRecordset` is:

   ```vb
   Public Sub MoveLast()
       m_oRs.MoveLast
   End Sub
   ```

   Others need a few lines. An `UpdateBatch`, for example, attaches the disconnected recordset to the connection's `ADODB.Connection` again (through a `Friend` property of `cConnection`), calls ADO's `UpdateBatch` and detaches it again. The cursor engine writes the changes to the base table by its primary key or rowid.
3. **Handle errors the same way** as the existing members: `On Error GoTo EH` and a `FUNC_NAME` constant in every public member that can fail, and `RaiseError FUNC_NAME` after the `EH:` label.
4. **Keep RC6's behavior** where code depends on it: `NULL` as `Empty` when `MapDbNullToEmpty` is True, zero-based field indexes, RC6's error messages.

Members that do nothing in SQLite through ADO (for example save point events that are never raised) can stay as empty stubs, so the calling code compiles.
