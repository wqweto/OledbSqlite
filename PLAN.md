# SQLite → ADODB без регистриран провайдър (план v4)

## Цел

```vb
Set cn = SqliteOpenConnection("Data Source=x.db;CacheSizeMB=100")   ' обикновен ADODB.Connection

rs.CursorLocation = adUseServer                         ' или adUseClient, по избор на потребителя
rs.Open "Customers", cn, adOpenKeyset, adLockOptimistic, adCmdTableDirect
Set GridEX1.ADORecordset = rs                           ' GridEx се връзва само така
```

- `SqliteOpenConnection` на GlobalMultiUse класа `cSqliteFactory` (методът не може да се казва `Open`, защото е ключова дума във VB6) приема само connection string и връща **истински `ADODB.Connection`**, създаден с `ADOConnectionConstruction15.WrapDSOandSession` върху наши lightweight DataSource и Session обекти. Без регистрация: ADO е системен компонент, а нашите обекти не се създават с `CoCreateInstance`.
- Първоначално рекордсетите се отварят само с **`adCmdTableDirect`** върху **таблици** и **views**.
- **`adUseServer`**: курсор с ограничена памет (`RecordCount`, `Move*`, `Bookmark`, `AbsolutePosition`, grid binding).
- **`adUseClient`**: стандартният CCE на ADO върху наш forward-only rowset. Паметта тук е по избор на потребителя, защото CCE кешира всичко.
- SQLite се вгражда по схемата от **TC6**: при разработка се ползва `winsqlite3.dll`, а release build-ът е статично свързан. Вижте по-долу.

---

## SQLite binding (като в TC6)

Източник: `C:\Work\Temp\TC6` (`src\sqlite3win32stubs.bas`, `src\sqlite3win32helper.bas`, `src\replace_cobj.bat`, `cobj\*.cobj`, `TC6SQLite.vbp`).

| Режим | Как работи | SQLite |
|---|---|---|
| **IDE / headless `VB6 /make`** | `sqlite3win32stubs.bas` съдържа `Public Function/Sub stub_sqlite3_Xxx` обвивки около `Private Declare ... Lib "winsqlite3" Alias "sqlite3_Xxx"` (stdcall функции, без cdecl/variadic, като във VBSQLite). `sqlite3win32helper.bas` съдържа константите | `winsqlite3.dll` на Windows (10+, версията се меня с update-ите) |
| **Release (VB6 IDE + custom linker add-in, или `prj\build-dll.ps1`)** | Във `.vbp`: `[VBCompiler] LinkBefore=replace_cobj.bat`. Преди линкване `.obj` файловете на двата модула се заменят с готовите `cobj\*.cobj`. Символите `stub_sqlite3_*` сочат към вградения SQLite | **3.53.4** с FTS5, статично свързан. Не зависи от `winsqlite3.dll` |

Обвивките са нужни, защото VB6 вика `Declare` през `DllFunctionCall` в модула, който го вика, а не през модула с декларацията. С обикновени `Public Declare` (до 2026-12-06) замененият `sqlite3win32stubs.obj` не се ползваше и всеки „статичен“ build пак зареждаше winsqlite3.dll. Cobj-ът дефинира naked jump-ове `?stub_sqlite3_X@sqlite3win32stubs@@AAGXXZ`, затова модулът може да съдържа само stub-овете от `sqlite3win32stubs.cpp` на VBSQLite (`DECLFUNC`), иначе LNK2001. Статичен build се проверява по заредените модули (без winsqlite3.dll): низът `winsqlite3` остава в Declare таблицата на VB и в двата build-а.

`cobj\build.bat` строи `.cobj` файловете от изходния код на VBSQLite (`Lib`): stub-овете с VC98, а helper-а с Visual C++ 2015 (v140) през `cobj\osq_sqlite3.c` (`/MD /Zl /GS- /arch:IA32`, `SQLITE_OMIT_SEH`, shim-ове за CRT функциите), така че линкерът на VB6 го свързва с MSVCRT на VC98. Два пъти по-бърз е от VC98 build. Build-ът е с `ENABLE_COLUMN_METADATA`, `THREADSAFE`, FTS3/4/5, RTREE, math functions, `OMIT_DEPRECATED` и `OMIT_AUTOINIT` (`SqliteOpen` вика `sqlite3_initialize`). Има всички функции, които ни трябват: `column_table_name`, `column_origin_name`, `column_decltype16`, `table_column_metadata`, `soft_heap_limit64`, `changes64`, `last_insert_rowid`, `libversion_number`, `win32_set_directory16`.

Какво следва за нас:
- **Копирахме** `sqlite3win32stubs.bas` (после с обвивките по-горе), `sqlite3win32helper.bas`, `replace_cobj.bat` и `cobj\` и добавихме `[VBCompiler]` секцията в нашия `.vbp`. Сега `.cobj` файловете се строят от `cobj\build.bat`. UTF-8 helper-ите (`ToUtf8Array`/`FromUtf8Array`) идват от `mdGlobals.bas` на TC6 или се преписват. Може да се ползват `*16` вариантите (UTF-16) за имена и текст, за да избегнем конверсиите.
- **Разрешени са само декларираните `stub_sqlite3_*` функции.** Нов `Declare` с друго име или достъп до data символ (напр. `sqlite3_temp_directory`) ще работи с winsqlite3, но няма да има символ в вградения build.
- **Temp директория:** `stub_sqlite3_win32_set_directory16(SQLITE_WIN32_TEMP_DIRECTORY_TYPE, path)`, а не `sqlite3_temp_directory` или `PRAGMA temp_store_directory` (последната липсва при `OMIT_DEPRECATED`).
- **Версията на двигателя може да се различава** между разработка (winsqlite3, сега 3.53.4) и release (cobj, сега също 3.53.4). Нови SQL възможности се проверяват и с двата.
- **Тестове в два режима**, както в TC6: срещу winsqlite3 и с `run-tests.ps1 -Cobj` срещу вградения SQLite (helper cobj-ът се линква в `cobj\winsqlite3.dll` и се копира до тестовото EXE).
- **Release се компилира от VB6 IDE с заредения add-in или с `prj\build-dll.ps1`.** Headless `/make` прескача `LinkBefore`, затова скриптът сам заменя обектите преди LINK и прави `bin\OledbSqlite-static.dll` (cobj) и `bin\OledbSqlite.dll` (winsqlite3, регистрираният).
- **Вграждането става в проекта, който съдържа двата модула.** В отделна ActiveX DLL (основен вариант) SQLite е вграден статично (reg-free манифест, проверено). Ако модулите се включат директно в EXE-то на приложението, то ползва `winsqlite3.dll` без add-in и без регистрация.
- **Не са нужни `#If Win64`.** Декларациите вече са съвместими с VB6 x86 и twinBASIC x64 (`Currency` за int64 при x86, enum shim за `LongPtr`).
- **x64 (twinBASIC) е за по-късно, след етап 5.** Кодът още отсега ползва `LongPtr` за всеки указател и handle и не разчита на x86 размери на структурите. Typelib-ът засега е само x86, а win64 вариант се прави заедно с x64 build-а.

---

## Решения

### Пакетиране: един изходен код, два начина да се ползва
| Начин | SQLite | Регистрация |
|---|---|---|
| **Отделна ActiveX DLL** (основният случай) | release от IDE с linker add-in или `prj\build-dll.ps1` → вграден 3.53.4 с FTS5 | reg-free манифест за публичните класове (`cSqliteFactory`), пример в `README.md` |
| **Вграден в EXE** (`.bas`/`.cls` се добавят в проекта на приложението) | `winsqlite3.dll` (Windows 10+), без add-in | няма |

Изисквания към кода, за да работи и по двата начина:
- Всички OLE DB обекти са lightweight (`.bas` vtable) или непублични класове. Публичен е само factory класът.
- Typelib-ът с OLE DB интерфейсите се ползва **само при компилация**. Не се разпространява и не се регистрира, защото няма marshalling между апартаменти.
- Кодът не зависи от нищо, което има само в DLL (`Sub Main`, инициализация при зареждане). Инициализацията става мързеливо в `SqliteOpenConnection`.
- Имената на модулите и публичните символи имат префикс на проекта, за да не се борят с кода на приложението. Модулите `sqlite3win32*` може вече да са в EXE-то от TC6 и тогава са общи.
- Тестовете вървят в двата режима: срещу изходния код (winsqlite3) и срещу release DLL (вграден SQLite).

### Типове (по декларирания тип на колоната, датите като в RC6/TC6)
| Деклариран тип (подниз, без значение главни/малки) | ADO / DBTYPE | Забележка |
|---|---|---|
| `BIGINT`, `BIGINTEGER`, `INT64`, `INT8`, `UNSIGNED BIG INT` | `adBigInt` / `DBTYPE_I8` | Стандартният OLE DB тип (като `bigint` в SQL Server). Какво получава VB6 в `Field.Value` (Decimal или VT_I8) и как го показва GridEx се проверява в spike-а |
| `INTEGER`, `INT`, `MEDIUMINT` | `adInteger` / `DBTYPE_I4` | Стойност извън обхвата дава `DBSTATUS_E_DATAOVERFLOW`. Риск: `INTEGER PRIMARY KEY` с rowid > 2³¹ |
| `SMALLINT`, `INT2` / `TINYINT` | `adSmallInt` / `adUnsignedTinyInt` | |
| `BIT`, `BOOL` | `adBoolean` | Като в RC6: стойност >= 1 е True |
| `REAL`, `FLOAT`, `DOUBLE` | `adDouble` | |
| `MONEY`, `CURRENCY` | `adCurrency` | |
| `DECIMAL`, `NUMERIC` | `adDouble` | SQLite ги пази като REAL или INTEGER |
| съдържа `DATE` или `TIME` | `adDate` / `DBTYPE_DATE` | **Като в RC6.** Четене: ISO текст се парсва, число се тълкува като **VB date serial** (не julian), невалиден текст става NULL. Запис: ISO текст `yyyy-mm-dd hh:nn:ss` (като `GetDateString`/`BindVariant` в TC6) |
| `UNIQUEIDENTIFIER`, `GUID` | `adGUID` / `DBTYPE_GUID` (16) | Проверява се преди останалите. Пази се като 16-байтов BLOB в реда на `binary(16)` в SQL Server (Data1–3 little-endian, като .NET `Guid.ToByteArray()`), стойността в кеша е `{XXXXXXXX-…}`. GUID текст от стари бази се чете. Записът, ключовете на `Seek` и параметрите `adGUID` стават BLOB. Filter: `=`/`<>` → `col IN (?blob, ?'{UPPER}')`, диапазоните сравняват BLOB-ове, `LIKE` → `osq_guid_str(col) GLOB`. SQL функции `osq_guid(x)` и `osq_guid_str(x)` |
| `CHAR(n)`, `VARCHAR(n)`, `NVARCHAR(n)` | `adVarWChar(n)` | |
| `TEXT`, `CLOB` без размер | `adLongVarWChar` (memo) | С опция `TextColumnSize:=N` става фиксиран `adVarWChar(N)` |
| `BLOB` | `adLongVarBinary` | |
| без деклариран тип (често при views) | по първия не-NULL ред, fallback `adVarWChar` | |

### Grid: Janus GridEx
Тестовият и целевият grid е **Janus GridEx 2000**, build-ът от `C:\Work\Temp\DecompiledGridEX20` (клон `main`). Поведението е установено от кода му:
- Връзва се **само** със `Set GridEX1.ADORecordset = rs` (тогава `DataMode` става `jgexADO`). Няма `DataSource`/OLE DB път.
- Изисква `rs.Supports(adBookmark)` и `adMovePrevious`.
- Обхожда bookmark-ите на блокове по 100 (`CacheSize = 100`, `MoveFirst`/`MoveNext`), после връща `CacheSize = 1`. Таймерът на RecordNavigator минава така през всички редове на заден план.
- Видимите редове чете с позициониране по `Bookmark` и чете всички полета на реда. След `rs.Bookmark = x` прочита `rs.Bookmark` обратно и очаква **същата стойност**.
- Не ползва `RecordCount`, `AbsolutePosition`, `Sort`, `Filter`, `Resync` и ADO събития.
- Sort, групиране, Find, `MoveLast`, печат и запис на нов ред минават през `LoadEntireRecordset` плюс позициониране по bookmark за всеки ред.
- Редакция: `Field.Value = …` и `Update` за всеки ред, `AddNew`, `Delete adAffectCurrent`. След `Update` прави `rs.Bookmark = rs.Bookmark`, а при `DB_E_DELETEDROW`/`DB_E_BADBOOKMARK` презарежда всичко.
- Капан: Rebind отваря наново през connection string-а, а нашият `cn.ConnectionString` не работи (вижте резултатите от spike-а).

Изводи за нас:
- Bookmark-ите трябва да са стабилни (rowid или позиция в keyset-а), а `GetRowsAt`/`GetRowsByBookmark` да са евтини.
- LRU кешът трябва да зарежда последователни блокове от keyset-а наведнъж (prefetch), защото обхождането е последователно.
- Sort/Filter по server курсор се изпълняват в SQLite през `IRowsetView` (`IViewFilter` става WHERE, `IViewSort` става ORDER BY), иначе ADO чете всички редове. Виж „UI тест с GridEX (`test/cg`)“.

---

## Как ADO стига до нас

```mermaid
sequenceDiagram
  participant App
  participant F as cSqliteFactory
  participant ADO as ADODB.Connection / Recordset
  participant S as Session (наш)
  participant R as Rowset (наш)
  App->>F: SqliteOpenConnection("Data Source=x.db;CacheSizeMB=100")
  F->>F: sqlite3_open_v2, PRAGMA cache_size, temp_store=FILE
  F->>ADO: New Connection + WrapDSOandSession(DSO, Session)
  F-->>App: cn
  App->>ADO: rs.Open "t", cn, ..., adCmdTableDirect
  ADO->>S: IOpenRowset::OpenRowset("t", requested props)
  alt adUseServer
    S->>R: keyset (таблица) или snapshot (view)
  else adUseClient
    S->>R: forward-only rowset, CCE чете всичко
  end
  R-->>ADO: IRowset
```

Командите (`cn.Execute`, а при `adUseClient` и генерираните от CCE `UPDATE`/`INSERT`/`DELETE`/`SELECT … WHERE key=?`) минават през нашия **Command** обект. Той подава SQL-а директно на `sqlite3_prepare`, т.е. **произволен SQL**. Резултатите от команди с редове са **forward-only, само за четене**. Скролиращите курсори са само за `adCmdTableDirect` (в етап 6 SELECT-ите с искано скролиране стават статичен snapshot).

---

## Курсори

| | Таблица (с rowid) | View |
|---|---|---|
| **`adUseServer`** | **Keyset:** масив с rowid-та в паметта (8 B/ред, т.е. ~800 KB за 100k). Редовете се четат с `SELECT * FROM t WHERE rowid=?` + малък LRU кеш. Може да се редактира | **Static snapshot:** `INSERT INTO temp.osq_snapshot_N SELECT * FROM v` в `temp` схемата на диска със собствен `cache_size`, rowid = 1..N. Само за четене |
| **`adUseClient`** | Forward-only rowset + метаданни за CCE (базова таблица, ключ = rowid/PK). Може да се редактира през CCE | Forward-only rowset. Само за четене (или чрез CCE, ако колоните водят до една базова таблица, което е по-късно) |

Мапване на ADO `CursorType` при `adUseServer`:
- `adOpenForwardOnly` → поточен `sqlite3_step`.
- `adOpenStatic`, `adOpenKeyset` и `adOpenDynamic` → keyset за таблици, snapshot за views. ADO отчита реално получения тип.

`LockType`:
- `ReadOnly` и `Optimistic` (записва при `rs.Update`, по rowid).
- `Pessimistic` → понижава се до optimistic. ADO го отчита като `adLockBatchOptimistic`, но пак записва при `rs.Update`.
- `BatchOptimistic` при server-side става през `IRowsetUpdate` (`UpdateBatch`/`CancelBatch`). При client-side го поема CCE.

### Памет
| Ключ в connection string-а на `SqliteOpenConnection` | Значение |
|---|---|
| `CacheSizeMB` | `PRAGMA main.cache_size`, page cache на основната база. `PRAGMA temp.cache_size` (snapshot-ите и temp таблиците) е винаги 20% от него |
| `TempDirectory` | `sqlite3_win32_set_directory16` (по подразбиране `%TEMP%`) |
| `RowCacheRows` | LRU кеш на провайдъра (около 1000 реда) |
| `Data Source` (`Database`, `Filename`), `Mode=Read` | файлът и отваряне само за четене |
| `BusyTimeoutMs`, `TextColumnSize` | `sqlite3_busy_timeout` и размер на TEXT колоните без дължина |
| `JournalMode` | `PRAGMA journal_mode` (`WAL`, `DELETE`, `TRUNCATE`, `PERSIST`, `MEMORY`, `OFF`) само при връзка за запис. Без ключа файлът остава в режима си. WAL се пази във файла: commit-ът не чака отворените четения, а те виждат своя snapshot. Не е по подразбиране, защото променя чуждия файл и не работи по мрежов дял и на read-only носител |

Connection string-ът се чете по правилата на OLE DB (`GetConnStrOption` в `mdOsqGlobals`): ключовете не различават главни и малки букви, при повторение печели последният, стойностите могат да са в `"` или `'` (нужно е при `;` или интервали в края), а удвоена кавичка вътре е буквална. Така работят и Jet, и SQLOLEDB; само предварителният разбор на ADO за `Provider=` не пази `;` в единични кавички.

При server-side таблици паметта е ≈ `CacheSizeMB` + масивът с ключове + LRU кешът, независимо от размера на таблицата.

---

## Интерфейси

| Обект | Задължителни | По-късно |
|---|---|---|
| **DataSource** | `IDBInitialize`, `IDBProperties` (DATASOURCEINFO: име и версия на провайдъра, DBMS, свойства за `cn.Properties`), `IDBInfo` (кавички за идентификатори, ключови думи), `IDBCreateSession`, `IPersist` (`GetClassID` връща `E_NOTIMPL`) | `IDBDataSourceAdmin` |
| **Session** | `IGetDataSource`, **`IOpenRowset`** (DBID → `[main.]table`/`view`), `ISessionProperties`, `IDBCreateCommand`, **`ITransactionLocal`** (`BEGIN`/`COMMIT`/`ROLLBACK`, вложените → `SAVEPOINT`) | `IDBSchemaRowset` (`OpenSchema`) |
| **Command** | `ICommand`, `ICommandText`, `ICommandProperties`, `ICommandWithParameters`, `IAccessor`, `IColumnsInfo`, `IConvertType`, rows affected от `sqlite3_changes()` | `ICommandPrepare`, `IMultipleResults` |
| **Rowset (общо)** | `IRowset`, `IAccessor`, `IColumnsInfo`, `IRowsetInfo`, `IConvertType`, **`IColumnsRowset`** (BASETABLENAME, BASECOLUMNNAME, KEYCOLUMN, ISAUTOINCREMENT, които CCE ползва) | |
| **Rowset (scroll)** | **`IRowsetLocate`**, **`IRowsetScroll`**, `IRowsetExactScroll`, `IRowsetIdentity` | `IRowsetFind`, `IRowsetIndex` (`rs.Index`/`rs.Seek`, естествено при `adCmdTableDirect`), `IRowsetView` + `IChapteredRowset` (готови, за keyset), `IConnectionPointContainer` + `IRowsetNotify` (ADO не ги иска) |
| **Rowset (промени)** | **`IRowsetChange`** + **`IRowsetUpdate`** (без него ADO пише всяко поле веднага) | `IRowsetResynch` |
| Общо | `ISupportErrorInfo` + error records (msdaer) за `cn.Errors` | |

Конверсиите между типове се правят с `IDataConvert` (msdadc). Типовете на колоните идват от декларирания тип на таблицата или view-то (`sqlite3_column_decltype`).

### Специфично за CCE (`adUseClient` с редакция)
- Метаданните от `IColumnsRowset` казват на CCE коя е базовата таблица и кой е ключът (rowid като скрита ключова колона или PK).
- CCE генерира параметризирани `UPDATE … WHERE key=? [AND col=?]`. При 0 засегнати реда това е конфликт.
- Новото rowid след `AddNew` CCE иска със `SELECT @@IDENTITY`. Command-ът заменя точно този текст с `SELECT last_insert_rowid()`, без друго разпознаване на SQL (виж етап 5).

---

## Етапи

Редът е: server-side таблици (четене, после редакция), views, накрая client-side. Всеки етап стъпва на кода от предишния и не въвежда нов вид rowset, освен ако не е неизбежно.

| 0 | **Spike:** копиране на SQLite binding-а от TC6 (stubs, helper, cobj, `LinkBefore`), рамка за lightweight COM обекти върху `typelib/OledbSqliteHelper.tlb` (готов). Минимални DSO/Session с **trace** на всяко извикване при `WrapDSOandSession` и `rs.Open … adCmdTableDirect` с `adUseServer`. **Референтен trace с Jet/ACE** за същото и за Janus GridEx, вързан към server-side recordset | Знаем какво вика ADO при server-side курсор и как GridEx чете от него. Потвърдено е, че `WrapDSOandSession` работи с наши обекти |
| 1 | **Connection:** `SqliteOpenConnection`, pragma-ите, DSO/Session свойствата, транзакциите, Command за SQL без резултат (`cn.Execute "UPDATE …"`) | `cn.Properties`, `BeginTrans`/`CommitTrans`/`RollbackTrans`, `cn.Execute` |
| 2 | **Server-side таблици, само за четене:** keyset rowset, `IRowsetLocate`/`IRowsetScroll`/`IRowsetIdentity`, LRU, типовете през `IDataConvert`. `adOpenForwardOnly` като поточен rowset върху `sqlite3_step`, който етап 5 ползва наготово | `RecordCount`, `Move*`, `Bookmark`, `AbsolutePosition`, forward-only четене. Janus GridEx върху 100 колони × 100k реда с памет ≈ бюджета |
| 3 | **Server-side таблици с редакция:** `IRowsetChange` + `IRowsetUpdate`, `adLockOptimistic` по rowid. Новите редове отиват в края на keyset-а, изтритите се прескачат, а bookmark-ите им остават | Edit, AddNew и Delete от Janus GridEx и от код, в и извън транзакция. `adLockPessimistic` се понижава до optimistic |
| 4 | **Views (server-side):** static snapshot в `temp` схемата, само за четене. Snapshot-ът е таблица с rowid 1..N, затова се чете с rowset-а от етап 2 без масив с ключове | `rs.Open "v", cn, , , adCmdTableDirect` с `adUseServer`. GridEx върху голямо view |
| 5 | **Client-side (CCE), колкото е евтино:** forward-only rowset от етап 2 + `IColumnsRowset`. Без отделен client-side rowset и без разпознаване на SQL шаблони. Четенето, Sort, Filter, Find и Save идват от CCE наготово. Редакция през CCE се прави, само ако се свежда до параметризирани команди (`ICommandWithParameters`, rows affected от `sqlite3_changes()`). Тук се прави и trace на CCE срещу Jet | Задължително: `adUseClient` върху таблици и views (Sort, Filter, Find, Save, disconnected recordset). По възможност: `Update`, `UpdateBatch` и `Delete` върху таблици с откриване на конфликти |
| 6 | По желание: CCE Resync (готово), `IRowsetResynch` (server-side `rs.Resync`, готово), `IRowsetFind` (не е нужен, ADO `Find` работи и без него), `IRowsetIndex` (Seek, готово), `IDBSchemaRowset` (готово), `WITHOUT ROWID` таблици (готово, server-side само за четене), скролиращи курсори за произволни SELECT-и (готово), редакция на views (client-side работи през базовата таблица, server-side snapshot-ът остава само за четене) | |

---

## Рискове
- **`WrapDSOandSession` с чужди обекти:** документиран е, но ще се ползва нестандартно. Spike-ът трябва да покаже какво очаква ADO от DSO (инициализирано състояние, кои свойства).
- **CCE + `adCmdTableDirect`:** дали CCE отваря през `IOpenRowset` или преобразува в `SELECT * FROM t` през Command. И двата пътя водят до forward-only rowset-а от етап 2, така че не е нужно разпознаване на шаблони. Проверява се с trace срещу Jet в етап 5.
- **VB6 lightweight обекти:** success HRESULT-и, out параметри при грешка, reference counting на HROW-овете, reentrancy при `IRowsetNotify`.
- **Snapshot на голямо view:** отнема време при отваряне и място на диска колкото резултата.

## Структура на проекта
- `README.md` (описание на английски, примери, reg-free манифест), `LICENSE` (MIT), този `PLAN.md` и `MEMORY.md` (бележки за работата).
- `src/`: целият код на провайдъра (`cSqliteFactory`, `cOsq*`, `mdOsq*`, `sqlite3win32*`).
- `prj/OledbSqlite.vbp`: release DLL-ът. Компилира се от VB6 IDE с custom linker add-in-а (`LinkBefore=replace_cobj.bat` заменя `.obj` файловете с `cobj/*.cobj`; add-in-ът пуска bat файла от целевата папка, затова той е в `bin/` и взема обектите от `../cobj/`) или headless с `prj/build-dll.ps1`. Изходът е в `bin/`, а `bin/OledbSqlite.cmp` е target-ът за binary compatibility (CLSID `{29F2F761-9B59-4B08-B466-F35DA47AA1F2}`, LIBID `{237B303B-D8DC-48EF-A9E6-C4DC057F0F56}`).
- `cobj/`: готовите `.cobj` файлове на вградения SQLite и `build.bat` + `osq_sqlite3.c`, които ги строят наново (вж. по-горе).
- `test/export-ucsdb.ps1` и `test/convert-guids.ps1`: тестовите данни (вж. „Тестови данни“). `test/cg/build-grid.ps1` и `run-grid.ps1`: GridEX демото.
- `test/OledbSqliteTest.vbp` + `test/run-tests.ps1`: Standard EXE със същия код и тестовете. Компилира се headless с `VB6 /make` и PDB (`CodeViewDebugInfo`), вика `winsqlite3.dll` и е с Unattended execution, т.е. без MsgBox. `run-tests.ps1` винаги пуска EXE-то под `cdb.exe`: при access violation записва регистрите и стека в `bin/cdb.log` и връща код 4. Спира процеса след `-TimeoutSec`, а `-PageHeap` включва full page heap само за това пускане. Резултатите са в `bin/testrun.log`, а с `-Trace` всяко OLE DB извикване отива в `bin/trace.log`.
- `typelib/`: OLE DB typelib-ът, само за компилация.
- Всеки vtable thunk има error handler, който превръща VB грешката в HRESULT + `IErrorInfo`. Така грешка в провайдъра никога не стига до C кода на ADO и не показва диалог.

## Резултати от spike-а (етап 0)
- `WrapDSOandSession` работи с нашите lightweight DSO/Session. ADO QI-ва session-а за `ISessionProperties` и `IRow`/`IRowChange` (няма ги), чете DBINIT/DATASOURCEINFO свойства и после **записва `DBPROP_INIT_TIMEOUT` и `DBPROP_INIT_OLEDBSERVICES`** (−5, т.е. pooling).
- **ADO поема референциите**, подадени на `WrapDSOandSession`, без `AddRef`. Ако ги освободим след това, Session-ът се освобождава под ADO и `cn.Close` чете освободена памет (`CConnection::_Close`, хванато с full page heap + cdb). Видимият симптом беше случайно увисване в `RtlpFreeHeap` при изход от процеса. Затова `SqliteOpenConnection` не освобождава указателите след успешен `WrapDSOandSession`.
- DBINIT свойствата остават записваеми и след `Initialize` (стойностите важат за следващия `Initialize`), така че `WrapDSOandSession` връща `S_OK`.
- `cn.Provider` и `cn.ConnectionString` дават грешка при всеки вариант на `IPersist::GetClassID`. С CLSID ADO се опитва да създаде провайдъра (`CoCreateInstance`), което без регистрация не става. Приемаме го като ограничение, а евентуална HKCU регистрация е за етап 6.
- `cn.Properties` показва всички наши DSO свойства с описанията им. `BeginTrans`/`RollbackTrans` минават през `ITransactionLocal`.
- `rs.Open "t", cn, adOpenKeyset, adLockReadOnly, adCmdTableDirect` (server-side) вика `IOpenRowset::OpenRowset(IID_IUnknown)` с искани `IRowset`, `IColumnsRowset`, `IRowsetIndex`, `IRowsetCurrentIndex`, `OTHERUPDATEDELETE`, `OWNINSERT`, `OWNUPDATEDELETE`, `CANHOLDROWS`, `CANSCROLLBACKWARDS`, `IRowsetLocate`, `IRowsetChange`, `IRowsetUpdate`, `UPDATABILITY`, `IRowsetResynch`, `REMOVEDELETED`, `CANFETCHBACKWARDS` и `ISequentialStream`. После ADO QI-ва `IRowset` и `IRowsetInfo` (`GetProperties` за същите), `IRowsetChange`, `IRowsetUpdate`, `IRowsetLocate`, `IColumnsInfo` (`GetColumnInfo`) и `IAccessor`.
- `cn.Execute` вика `IDBCreateCommand::CreateCommand(IID_ICommand)`, QI-ва `ICommandProperties`, `ICommandText`, `IConvertType`, `ICommandWithParameters` и `ICommandPrepare`, после `SetProperties(COMMANDTIMEOUT)`, `SetCommandText` и `Execute(IID_IUnknown)`.

## Резултати от етап 1 (Connection)
- `ICommand::Execute` изпълнява текста statement по statement (`prepare16_v2` с tail). Празните statement-и (`;;`, коментари) се прескачат. Rows affected е сумата от `sqlite3_changes()` само за statement-и, които са променили `total_changes()`, иначе DDL след DML ще отчете стария брой.
- `riid = IID_NULL` (`adExecuteNoRecords`) изпълнява и SELECT-и, като изхвърля редовете. Ако от последния statement се иска rowset, той се връща като forward-only rowset от етап 2.
- Параметри: ADO вика `SetParameterInfo` с имената по реда на `Append` и създава `DBACCESSOR_PARAMETERDATA` accessor с ordinal-и в същия ред. `MapParameterNames` не се вика. Затова при binding ако параметърът има име и то съществува в текста (`@x`, `:x`, `$x`, със или без префикс), се bind-ва по `sqlite3_bind_parameter_index`. Иначе е позиционно, като `?` се номерират през всички statement-и на текста. `Parameters.Refresh` минава през `GetParameterInfo`, което взема броя и имената от `bind_parameter_count`/`bind_parameter_name` с тип `DBTYPE_VARIANT`.
- **ADO оставя `DBBINDING.pObject` неинициализиран**, когато типът не е `DBTYPE_IUNKNOWN`. Копирането му водеше до случаен crash (хванат с cdb + full page heap). Accessor-ът го нулира за всички други типове.
- При `adCmdUnknown` и `DB_E_ERRORSINCOMMAND` ADO опитва още `exec <текст>` и `select * from <текст>` (като при SQL Server). При constraint грешки (`DB_E_INTEGRITYVIOLATION`) не опитва. Грешката, която стига до потребителя, е първата.
- `adCurrency` с дробна част се записва като REAL, а цялата стойност като INTEGER. `adBigInt` пази пълните 64 бита. `adDate` се записва като текст `yyyy-mm-dd hh:nn:ss`. Празен string се записва като празен TEXT, а не NULL.
- SQLite `READONLY`/`PERM` → `DB_SEC_E_PERMISSIONDENIED`, `CONSTRAINT` → `DB_E_INTEGRITYVIOLATION`, синтактични грешки → `DB_E_ERRORSINCOMMAND`. Съобщението е това на SQLite.
- Вложен `BeginTrans` → `XACT_E_XTIONEXISTS`. `CommitTrans`/`RollbackTrans` без транзакция → `XACT_E_NOTRANSACTION`. `cn.Close` с отворена транзакция ADO сам отказва. При освобождаване на connection-а Session-ът прави ROLLBACK.

## Резултати от етап 2 (server-side таблици, само за четене)
- `adCmdTableDirect`, при който ADO иска скролиране или bookmark-и (всичко освен `adOpenForwardOnly`), дава keyset rowset: `SELECT rowid FROM t ORDER BY rowid` в масив от `Currency` (8 B/ред), а редовете се четат с `SELECT rowid, * FROM t WHERE rowid BETWEEN ?1 AND ?2` в блокове по 100 реда с LRU. Блоковете, към които има живи HROW-ове, не се изхвърлят. Ако всички са заети, кешът расте.
- Bookmark-ът е позицията в keyset-а (I4, от 1). `DBBMK_FIRST`/`DBBMK_LAST` са 1 байт. Колона 0 е bookmark колоната (`DBCOLUMNFLAGS_ISBOOKMARK`).
- **ADO създава отделен accessor за всяка колона** и вика `GetData` за колоната чак когато се чете `Field.Value`. Затова редът се зарежда от SQLite при първия `GetData` за колона > 0, а не в `GetRowsAt`. При последователно четене (следващият ред е непосредствено след предишния) се зарежда до края на блока, иначе само един ред. Без това `Move*` и обхождането на bookmark-ите бяха 100 пъти по-бавни.
- **`RecordCount` QI-ва `IRowsetExactScroll`** (`{0C733A7F-…}`). Без него ADO обхожда всички bookmark-и с `GetRowsAt(…, 64)` (5 s за 100k реда). `AbsolutePosition` чете чрез `GetRowsAt(DBBMK_FIRST, n-1, 1)`, а `CacheSize` N става `GetRowsAt(bmk, 1, N)`.
- При първия `OpenRowset` ADO иска `IRowsetResynch`/`ISequentialStream` като REQUIRED. Връщаме `DB_E_ERRORSOCCURRED` и ADO опитва отново с OPTIONAL. Свойствата на rowset-а са фиксирани според режима (`cOsqProperties.frFix`).
- Ред, изтрит от друга връзка след построяването на keyset-а, дава `DB_E_DELETEDROW` при четене на поле.
- `adOpenForwardOnly` и SELECT през Command дават поточен rowset върху `sqlite3_step` (първият ред е вече стъпнат, за да се вземат типовете на колоните без декларация).
- VB6 вижда `adBigInt` (`DBTYPE_I8`) като Decimal (`VarType` 14). Колони без декларация на тип (изрази) се определят по първата не-NULL стойност в таблицата или по първия ред на SELECT-а, а целите числа стават I8.
- `SetBindingValue` има бърз път за I4, R8, DATE, CY, BOOL, I2, I8 и WSTR. Останалите типове минават през `IDataConvert`.
- Производителност под cdb за 100 колони × 100k реда (`test_perf.db`, `run-tests.ps1 -Perf`): отваряне 0.10 s, обхождане на всички bookmark-и 0.05 s, 5000 случайни реда × 100 полета 0.78 s, пълно четене на всички полета 10.4 s (≈ 1 µs/поле). Private bytes ≈ 114 MB при `CacheSizeMB:=100`.
- Janus GridEx не е автоматизиран. Тестът за производителност повтаря неговия модел на достъп (bookmark-и на блокове, четене по bookmark).

## Резултати от етап 3 (server-side таблици с редакция)
- При `adLockOptimistic`/`adLockPessimistic`/`adLockBatchOptimistic` ADO иска `IRowsetChange` и `IRowsetUpdate`. **Без `IRowsetUpdate` ADO вика `SetData` при всяко присвояване на поле** (по един accessor за колоната), а `AddNew` веднага вика `InsertRow` без стойности. Така NOT NULL колоните правят `AddNew` невъзможен, а `CancelUpdate` няма какво да отмени. Затова `IRowsetUpdate` е в етап 3, а не в 6.
- С `IRowsetUpdate` промените стоят в паметта (`UcsOsqPending` по позиция в keyset-а: NEW/CHANGED/DELETED, стойности и маска на променените колони). `GetData` ги показва върху стойностите от таблицата. `rs.Update` вика `IRowsetUpdate::Update(1 ред)`, `UpdateBatch` вика `Update(0)` за всички, а `CancelUpdate`/`CancelBatch` викат `Undo`. Преди всяко местене ADO вика `GetRowStatus`.
- Записът е `INSERT … RETURNING rowid`, `UPDATE … SET <само променените> WHERE rowid = ? RETURNING rowid` и `DELETE … WHERE rowid = ?`. UPDATE без ред значи, че редът е изтрит от друга връзка (`DB_E_DELETEDROW`). Новото rowid се записва в keyset-а, така че промяна на `INTEGER PRIMARY KEY` колоната запазва позицията на реда. Четенето напред в блок спира, когато ключовете не са възходящи.
- Новите редове отиват в края на keyset-а (rowid 0, докато са pending). Изтритите през rowset-а се пазят в сортиран масив: навигацията, `RecordCount` и `AbsolutePosition` ги прескачат (rank = позиция − изтритите преди нея), а bookmark-ите на останалите редове не се променят. `GetRowsAt` от bookmark на изтрит ред тръгва от мястото между съседите му.
- Грешка при запис (напр. UNIQUE) оставя реда pending и връща `DB_E_ERRORSOCCURRED` със статус на реда. Съобщението на SQLite остава в `IErrorInfo` и ADO го показва (`&H80040E21 UNIQUE constraint failed: u.name`).
- `DBPROP_LOCKMODE = LM_SINGLEROW` кара ADO да отчита всеки lock type като pessimistic, затова остава `LM_NONE`. Тогава ADO отчита `adLockPessimistic` като `adLockBatchOptimistic`, но пак записва при `rs.Update`.
- ADO не QI-ва `IConnectionPointContainer` и не иска `IRowsetNotify`. Събитията на Recordset-а (`WillChangeField` и т.н.) ги генерира самият ADO.
- Immediate режимът (`IRowsetChange` без `IRowsetUpdate`) минава през същите pending записи и ги записва веднага. ADO винаги иска `IRowsetUpdate`, така че режимът е за други консуматори.

## Резултати от етап 4 (views, server-side)
- View с искано скролиране или bookmark-и (всичко освен `adOpenForwardOnly`) се копира в `temp."osq_snapshot_<адрес>"` със същите имена на колони и декларирани типове (`CREATE TABLE` + `INSERT … SELECT * FROM v`). После се чете с keyset кода от етап 2: типовете идват от декларациите, а колоните без тип се определят по първата не-NULL стойност в snapshot-а. Редът на view-то се запазва (rowid 1..N).
- Вместо отделна scratch база (`ATTACH ''`) се ползва `temp` схемата. Тя е на диск (`temp_store = FILE`), има свой `cache_size` (20% от `CacheSizeMB`) и остава записваема и при read-only връзка. Масивът с ключове остава (8 B/ред), за да няма отделен код за snapshot-а.
- Snapshot-ът се трие в `Class_Terminate` на rowset-а (`rs.Close`). `rs.Requery` освобождава rowset-а и вика пак `OpenRowset`, т.е. взема нов snapshot. Промени в таблиците след отварянето не се виждат.
- View-тата са само за четене. При `adLockOptimistic` ADO получава `adLockReadOnly`. `adOpenForwardOnly` чете view-то поточно без snapshot.
- Snapshot на view върху 100 колони × 100k реда се отваря за 0.49 s под cdb, а паметта остава ≈ 115 MB.
- Ако snapshot-ът е създаден в транзакция, която после се отмени с `RollbackTrans`, temp таблицата изчезва и четенето на нови редове дава грешка.
- Колоните на rowset с редакция имат `DBCOLUMNFLAGS_WRITE` (`Field.Attributes` с `adFldUpdatable`).

## Резултати от етап 5 (client-side, CCE)
- При `adUseClient` и `adCmdTableDirect` CCE (msadce) отваря таблицата през `IOpenRowset` като forward-only rowset (искa `DBPROP_UNIQUEROWS`) и го прочита целия с `GetNextRows(0, 1)`. После QI-ва `IColumnsRowset`, вика `GetAvailableColumns` и `GetColumnsRowset` с 6 незадължителни колони. Чете и DATASOURCEINFO свойства и `GetLiteralInfo`. Sort, Filter, Find, Save (XML) и disconnected recordset работят само с forward-only rowset-а.
- Columns rowset-ът е статичен forward-only rowset в паметта (`cOsqRowset.frInitStatic`) с 11-те задължителни колони + `BASECATALOGNAME`, `BASESCHEMANAME`, `BASETABLENAME`, `BASECOLUMNNAME`, `KEYCOLUMN`, `ISAUTOINCREMENT`. Колоните му имат DBID `DBCIDGUID`/`GUID_PROPID`. Произходът на всяка колона идва от `sqlite3_column_origin_name16`/`table_name16`/`database_name16` + `sqlite3_table_column_metadata` (PK). Единичен `INTEGER PRIMARY KEY` (rowid) се отбелязва като `ISAUTOINCREMENT`.
- Колоните с базова колона имат `DBCOLUMNFLAGS_WRITEUNKNOWN` (като при SQLOLEDB), а ключовите имат `DBCOLUMNFLAGS_KEYCOLUMN`.
- CCE пише през Command с параметри: `UPDATE "main"."u" SET "name"=? WHERE "id"=? AND "name"=?`, `INSERT INTO "main"."u" ("name","amount") VALUES (?,?)` + `SELECT @@IDENTITY` (когато има `ISAUTOINCREMENT`), `DELETE FROM "main"."u" WHERE "id"=?`. 0 засегнати реда е конфликт: „Row cannot be located for updating…“. `SELECT @@IDENTITY` се заменя в `SetCommandText` със `SELECT last_insert_rowid() AS "@@IDENTITY"`, така че новият ред веднага има id.
- SELECT с join през Command също се редактира: CCE пише само в таблицата, чиито колони са променени. View се редактира през базовата таблица по същия начин, защото произходът на колоните му сочи нея.
- **Таблица без PK:** CCE слага в WHERE само старите стойности (`WHERE "qty"=?`) и при дублирани стойности обновява повече редове. Затова forward-only rowset върху таблица без ключова колона добавя накрая скрита колона `rowid` (`SELECT *, rowid FROM t`, `KEYCOLUMN`) и `DBPROP_HIDDENCOLUMNS = 1`. CCE генерира `UPDATE "main"."np" SET "qty"=? WHERE "qty"=? AND "rowid"=?`.
- **Как msadce брои скритите колони** (`rsAdjustColumnsInfo`): ако последната колона от `GetColumnInfo` няма DBID с GUID `DBCOL_SPECIALCOL`, CCE добавя `DBPROP_HIDDENCOLUMNS` към върнатия брой и чете след края на масива (crash в `DBFIELD::dfFillColumnInfo`). Затова скритата колона се връща в `GetColumnInfo` с DBID `DBCOL_SPECIALCOL`/`DBKIND_GUID_NAME`. Така CCE не я брои втори път, а ADO (и server-side) не я показва във `Fields`.
- CCE на ADO не вика `IRowsetChange`/`IRowsetUpdate` на нашия rowset. Всичко минава през `ICommandWithParameters`, а rows affected идва от `sqlite3_changes()`.

## Резултати от етап 6 (допълнения)
- **Дълги колони като storage object:** CCE първо опитва да свърже `ISLONG` колоните (TEXT, BLOB без размер) като `DBTYPE_IUNKNOWN` (`ISequentialStream`, части VALUE|STATUS), а при отказ минава на `WSTR|BYREF`. При `rs.Resync` обаче изпълнява `SELECT <колоните> FROM "main"."u" WHERE "id"=?` през Command и свързва дългите колони само като `DBTYPE_IUNKNOWN` с VALUE|LENGTH|STATUS. Без поддръжка това дава „Multiple-step operation generated errors“. Сега accessor-ът приема `DBTYPE_IUNKNOWN` (с `IID_ISequentialStream` или `IID_IUnknown`) за WSTR и BYTES колони, а `GetData` връща `cOsqStream`: read-only `ISequentialStream` върху копие на стойността (текстът като UTF-16), с дължина в байтове. CCE чете по 512 байта, докато не получи по-малко. `Write` връща `STG_E_ACCESSDENIED`. `DBPROP_ISequentialStream` остава False, за да не променя server-side поведението на ADO.
- **`IRowsetResynch` (server-side `rs.Resync`):** keyset rowset-ите го имат. `ResynchRows` маха pending промените на реда, забравя кешираните му стойности и го чете отново (`DBROWSTATUS_E_DELETED`, ако го няма, `E_NEWLYINSERTED` за още незаписан нов ред). Без редове означава всички редове с живи HROW-ове. `GetVisibleData` чете реда директно от таблицата, без да пипа кеша. Така работи `Field.UnderlyingValue`. `rs.Resync … adResyncUnderlyingValues` ADO отказва за server-side курсор (`adErrFeatureNotAvailable`), след като е извикал `GetVisibleData`. Snapshot на view се „resync“-ва от snapshot-а, т.е. без промяна.
- **`IDBSchemaRowset` (`cn.OpenSchema`):** session-ът поддържа `DBSCHEMA_TABLES` (TABLE/VIEW/SYSTEM TABLE), `DBSCHEMA_COLUMNS` (28 колони, типът по същите правила като на rowset-а през `InitColumnType`, `IS_NULLABLE` и `COLUMN_DEFAULT` от `pragma_table_info`), `DBSCHEMA_PRIMARY_KEYS` (`ORDINAL` = позицията в PK, `PK_NAME` е NULL) и `DBSCHEMA_INDEXES` (вж. по-долу). Каталогът е NULL, схемата е името на базата в SQLite (`main` и attach-натите, без `temp`). Всички restrictions се поддържат и се сравняват като текст без значение на малки/главни. Редовете са в статичния rowset на columns rowset-а (`frInitStatic`), а логиката е в `mdOsqSchema.bas`. ADO вика направо `GetRowset`, без `GetSchemas`. `DBSCHEMA_INDEXES` (25 колони, restrictions TABLE_CATALOG, TABLE_SCHEMA, INDEX_NAME, TYPE, TABLE_NAME) идва от `pragma_index_list` + `pragma_index_xinfo` (само ключовите колони, `COLLATION` ASC/DESC, `COLUMN_NAME` NULL за изрази). `INTEGER PRIMARY KEY` е самият rowid и няма собствен индекс, затова се показва като индекс „PRIMARY KEY“ с `CLUSTERED`. PK индексът на `WITHOUT ROWID` таблица също е `CLUSTERED`/`INTEGRATED` (няма aux колона rowid). За неподдържана схема (напр. `adSchemaForeignKeys`) `GetRowset` връща `E_INVALIDARG`, а ADO показва „Object or provider is not capable…“.
- **Скролиращи курсори за произволни SELECT-и:** ако по свойствата на командата се иска скролиране или bookmark-и (същата проверка като при `IOpenRowset`), последният SELECT от текста се копира в `temp."osq_snapshot_<адрес>"`. Колоните там са позиционни (`c1..cN`) с декларираните типове, за да минават дублирани имена и изрази. Копират се редовете, които са останали в вече стъпнатия statement, през `sqlite3_bind_value(sqlite3_column_value)`. После snapshot-ът се чете с keyset кода от етап 2. Имената, типовете и произходът на колоните идват от оригиналния statement. ADO отчита `adOpenStatic`, само за четене (и при поискан `adOpenKeyset`/`adLockOptimistic`). Параметрите се свързват както при forward-only. CCE не иска скролиране от командите, затова client-side остава същото.
- **`WITHOUT ROWID` таблици:** нямат rowid, затова при искано скролиране или промени server-side се копират в snapshot като views и са само за четене. Forward-only ги стрийм-ва, а client-side (CCE) ги обновява по PK, който при тях винаги го има. Server-side редакция по PK (keyset с ключове от няколко колони) не е направена.
- **`rs.Index` и `rs.Seek` (`IRowsetCurrentIndex`/`IRowsetIndex`, integrated index):** keyset rowset-ите върху таблици с rowid ги имат (`DBPROP_IRowsetIndex`, `DBPROP_IRowsetCurrentIndex`). Snapshot-ите нямат. ADO отказва `rs.Index` без `IRowsetCurrentIndex`. Как ги вика ADO:
  - `rs.Index = "x"` вика `SetIndex` с DBID `DBKIND_NAME`, а `rs.Index = ""` вика `SetIndex` с NULL име.
  - Понякога след неуспешен `Seek` ADO още държи ред, когато вика `SetIndex`.
  - `rs.Seek` вика `GetIndexInfo`, после accessor с **всички** ключови колони (ordinal-ите са на колоните в rowset-а) и `Seek(cKeyValues, …)`, като стойности има само първите `cKeyValues`. После `GetNextRows(0, 1)`.

  Как работи `SetIndex`:
  - Ключовите колони идват от `pragma_index_list`/`pragma_index_xinfo` (с collation и DESC). Индекси върху изрази се отказват с `DB_E_NOINDEX`. „PRIMARY KEY“ са PK колоните, т.е. самият rowid при `INTEGER PRIMARY KEY` (същото име като в `DBSCHEMA_INDEXES`).
  - После keyset-ът се чете наново с `ORDER BY <ключовете>, rowid`. Държаните HROW-ове минават на новите си позиции по rowid, а ред, който вече го няма, се чете като изтрит.
  - В реда на индекса блоковете се зареждат ред по ред. Range scan-ът по rowid би чел почти цялата таблица.

  Как работи `Seek`:
  - Пуска `SELECT rowid … WHERE <условие> ORDER BY <ключовете> [обратно] LIMIT 1`. За FIRSTEQ/LASTEQ условието е `col IS ?`. За AFTER*/BEFORE* е лексикографско сравнение на префикса, а за EQ вариантите равният префикс минава.
  - Намереният rowid става следващата позиция за fetch. Ако няма такъв ред, връща `DB_E_NOTFOUND` и ADO дава EOF.

  `SetRange` връща `E_NOTIMPL`. `IOpenRowset` с index ID още връща `DB_E_NOINDEX`.

## Именуване
- Проектът и DLL-ът са `OledbSqlite`, а публичният клас е `cSqliteFactory` (GlobalMultiUse, т.е. `SqliteOpenConnection` се вика направо).
- Вътрешните модули и класове имат префикс `mdOsq*`/`cOsq*` (напр. `mdOsqRowset.bas`, `mdOsqSession.bas`), за да не се борят с кода на EXE-то, когато се вграждат. Изключение са `sqlite3win32*` модулите от TC6.

## Тестови данни
- Реални данни от SQL Server базата Meik на UCSDB (`Dreem20_Meik_2026_11_28`, Windows login), прехвърлени в SQLite:
  - `usp_nom_Get_Contragents` с NULL за всичките 27 параметъра (широка таблица);
  - `usp_inv_Get_Documents` за последните 3 месеца до 28.11.2026 (голям обем).
- Тестовите `.db` файлове не влизат в git, защото съдържат клиентски данни.
- `test\export-ucsdb.ps1` (PowerShell 7, `System.Data.SqlClient` + `sqlite3.exe` от msys64) пуска двете процедури и записва всеки result set като таблица в `bin\test_meik.db` (около 203 MB, около 3 минути). SQL типовете стават декларирани типове, които доставчикът разпознава (`DECIMAL(p,s)`, `MONEY`, `DATETIME`, `NVARCHAR(n)`, `UNIQUEIDENTIFIER` като 16-байтов BLOB, `BIT`). `test\convert-guids.ps1 -Database x.db` превръща GUID текста на по-стара база в BLOB-ове на място + VACUUM (Alda 96,8 → 79,0 MB, Meik 229 → 203 MB). Резултат: `contragents` е 101 колони × 83 758 реда, `documents` е 141 колони × 43 126 реда.
- `TestRealData` (само с `/perf`, пропуска се без файла) отваря двете таблици server-side и client-side и чете всяко поле на всеки ред. Броят не-NULL стойности трябва да е равен на сбора от `count(col)` в SQLite. Измерено на 2026-12-05:

  | Таблица | Курсор | Отваряне | Пълно четене | Памет |
  | --- | --- | --- | --- | --- |
  | contragents | server | 0,09 s | 7,9 s | 150 MB |
  | contragents | client | 9,4 s | 3,7 s | 500 MB |
  | documents | server | 0,06 s | 6,8 s | 117 MB |
  | documents | client | 7,2 s | 2,7 s | 344 MB |

### UI тест с GridEX (`test/cg`)
- `test/cg/OledbSqliteGrid.vbp` е Standard EXE със същия код и форма `frmGridTest`, която зарежда `contragents` в GridEX 2000 (`GridEX20.ocx`). Колоните, ширините, надписите и видимостта са от `ctxContragents.ctl` на Dreem. Пропуснати са колоните с картинки и `ContactPhones`, която Dreem смята от три полета. Подредбата е по `Name`, а по желание има групиране по `DimValueName` и показване на всички колони.
- Бързият филтър е като инструмента за име в Dreem: `Name` или `Code` започват с текста, `/` търси само по код, `|` разделя алтернативи, а „Части от думи“ изисква всяка дума да е някъде в полето. Прилага се като `rs.Filter` на клонинг на списъка, след което grid-ът се връзва наново (`HoldFields` и `ADORecordset`), както прави `cQuickFilterExtension`. Филтърът тръгва 300 ms след последния натиснат клавиш или веднага при Enter.
- Манифестът (Common Controls 6, `dpiAware`, `asInvoker`) е вграден от `OledbSqliteGrid.res`, а `run-grid.ps1` го компилира от `.rc` с `RC.exe` от SDK v7.1A.
- `test/cg/run-grid.ps1` компилира и пуска `bin\OledbSqliteGrid.exe /auto` под cdb. Зарежда client и server курсор, пуска няколко филтъра, връзва наново с всички колони и с групиране, и записва времената в `bin\gridtest.log`. `-Interactive` отваря формата без cdb. Скриптът задава `_NO_DEBUG_HEAP=1`, защото под дебъгер иначе се ползва debug heap-ът и client отварянето става 24 s вместо 9 s. Спира само при second-chance AV, защото GridEX20 предизвиква стотици first-chance AV под `On Error Resume Next`. Това е нормалната грешка 91 на VB6: компилираният код вика vtable-а на обект `Nothing` без проверка, а runtime-ът превръща AV-то в грешка 91. Например `.DataField`, когато няма вързан recordset, вика `m_oADORecordset.Fields`. Bounds check-овете са включени (`BoundsCheck=0` във `.vbp` значи, че не са премахнати).
- Времената за bind включват сортирането. GridEX го отлага чрез съобщение до себе си, затова тестът вика `RefreshSort` или `RefreshGroups` веднага. Проверено е, че редовете са подредени по `Name`. Измерено на 2026-12-05:

  | Курсор | Отваряне | Bind (сортиране) | Филтър + bind |
  | --- | --- | --- | --- |
  | client | 9,3 s | 0,26 s | 0,05–0,12 s |
  | server (keyset), преди `IRowsetView` | 0,02 s | 0,30 s | 2,2–2,5 s (4,4 s при 0 реда) |
  | server (keyset) с `IRowsetView` | 0,02 s | 0,30 s | 0,013–0,037 s + 0,02–0,04 s |

- Без `IRowsetView` ADO сам изпълнява `rs.Filter` по server курсор: чете всичките 83 758 реда през провайдъра (`GetRowsAt` и `GetData` за всеки ред). Плаща се веднъж при `.Filter`, ако няма съвпадение, и още веднъж, когато GridEX обхожда филтрирания recordset.
- Сега keyset rowset-ът поддържа `IRowsetView` и `IChapteredRowset`, а `cOsqView` превръща `IViewFilter` в WHERE и `IViewSort` в ORDER BY на заявка върху таблицата. `OpenViewChapter` пуска `SELECT rowid … WHERE … ORDER BY …` и прави chapter от позициите в keyset-а. Броят редове е същият като при client курсора за всички филтри.
- Текстът се сравнява и подрежда като в client курсора на ADO: `CompareStringW` с потребителския locale и `NORM_IGNORECASE | NORM_IGNOREKANATYPE | NORM_IGNOREWIDTH`. За целта всяка връзка регистрира SQL функцията `osq_sortkey()` (ключ от `LCMapString`). `LIKE` става `GLOB` с клас `[Xx]` за всяка буква, защото `LIKE` и `NOCASE` в SQLite не познават кирилица.
- `rs.Sort` по server курсор минава през `IViewSort`: 0,08 s по `Name` и 0,18 s по `CgTypeName DESC, Name` срещу 0,45 s и 2,3 s при client курсора, с еднаква подредба (контролната сума съвпада). Четенето на всички 83 758 реда на server клонинг с `MoveNext` е около 2,2 s със и без сортиране (`GetRowsAt` и `GetData` на 47 колони за всеки ред), а при client курсора е 0,08 s. Client курсорът изобщо не може да сортира по `TEXT` (дълга) колона, а server изгледът може.
- Пълнотекстово търсене: `rs.Filter = "Name LIKE 'MATCH(ет* ал*)'"` по server курсор изпълнява заявката в скобите като FTS `MATCH` по колоната. ADO не приема друг оператор във `Filter`, а `LIKE` без `*` в краищата стига до провайдъра като `=`. Затова маркерът е в стойността, а скобите пазят `*` в края. `cOsqFts` ползва FTS3/4/5 таблица на базата с `content=` таблицата, ако има такава. Иначе при първото търсене прави един временен индекс за таблицата върху всички текстови колони (FTS5, ако е компилиран, иначе FTS4, `unicode61`). Временни тригери го поддържат при собствените записи, а `data_version` го презарежда след записи от други връзки. И winsqlite3, и вграденият SQLite в DLL-а имат FTS5.
- Синтаксис: `MATCH(q)` или `MATCH(Col: q)` търси в една колона, `MATCH({A B}: q)` в която и да е от изброените, а `MATCH(*: q)` във всички текстови колони. GUID колоните не влизат в индекса (шестнайсетичните им токени почти удвояваха построяването).
- Първото търсене с построяване на индекса е 2–4 s за 56–101 текстови колони (Alda 2,1 s с cobj и 3,1 s с winsqlite3, Meik 3,6 s), после 2–30 ms на заявка. Tokenizer-ът `trigram` на FTS5 е пробван и отхвърлен: 4,5 s/110 MB срещу 1,9 s/22 MB за `unicode61`.

## Памет (Meik, contragents, 83 758 реда × 101 колони, 2026-12-06)

| Recordset | Отваряне | Private bytes |
| --- | ---: | ---: |
| SQL Server процедура, `adUseClient` (SQLOLEDB) | 18,4 s | 598 MB |
| SQLite, `adUseClient` | 6,7 s | 432 MB |
| SQLite, `adUseServer` | 0,08 s | 89 MB |
| SQLite, `adUseServer`, `CacheSizeMB=10` | 0,07 s | 15 MB |

При server курсора първият FTS филтър (с построяването) стига 99 MB, а пълното четене на всички полета 138 MB (63 MB с `CacheSizeMB=10`).
