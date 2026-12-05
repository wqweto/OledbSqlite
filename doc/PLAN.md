# SQLite → ADODB без регистриран провайдър (план v4)

## Цел

```vb
Set cn = cSqliteDb.Open("x.db", CacheSizeMB:=100)      ' обикновен ADODB.Connection

rs.CursorLocation = adUseServer                         ' или adUseClient, по избор на потребителя
rs.Open "Customers", cn, adOpenKeyset, adLockOptimistic, adCmdTableDirect
Set GridEX1.ADORecordset = rs                           ' или Set GridEX1.DataSource = rs
```

- `cSqliteDb.Open` връща **истински `ADODB.Connection`**, създаден с `ADOConnectionConstruction15.WrapDSOandSession` върху наши lightweight DataSource и Session обекти. Без регистрация: ADO е системен компонент, а нашите обекти не се създават с `CoCreateInstance`.
- Първоначално рекордсетите се отварят само с **`adCmdTableDirect`** върху **таблици** и **views**.
- **`adUseServer`**: курсор с ограничена памет (`RecordCount`, `Move*`, `Bookmark`, `AbsolutePosition`, grid binding).
- **`adUseClient`**: стандартният CCE на ADO върху наш forward-only rowset. Паметта тук е по избор на потребителя, защото CCE кешира всичко.
- SQLite се вгражда по схемата от **TC6**: при разработка се ползва `winsqlite3.dll`, а release build-ът е статично свързан. Вижте по-долу.

---

## SQLite binding (като в TC6)

Източник: `C:\Work\Temp\TC6` (`src\sqlite3win32stubs.bas`, `src\sqlite3win32helper.bas`, `src\replace_cobj.bat`, `cobj\*.cobj`, `TC6SQLite.vbp`).

| Режим | Как работи | SQLite |
|---|---|---|
| **IDE / headless `VB6 /make`** | `sqlite3win32stubs.bas` съдържа само `Public Declare Function stub_sqlite3_Xxx Lib "winsqlite3" Alias "sqlite3_Xxx"` (275 stdcall функции, без cdecl/variadic). `sqlite3win32helper.bas` съдържа константите | `winsqlite3.dll` на Windows (10+, версията се меня с update-ите) |
| **Release (VB6 IDE + custom linker add-in)** | Във `.vbp`: `[VBCompiler] LinkBefore=replace_cobj.bat`. Преди линкване `.obj` файловете на двата модула се заменят с готовите `cobj\*.cobj` (от VBSQLite на Kr00l). Символите `stub_sqlite3_*` сочат към вградения SQLite | **3.51.x**, статично свързан. Не зависи от `winsqlite3.dll`, работи и на XP |

Проверено в `.cobj` файловете: build-ът е с `ENABLE_COLUMN_METADATA`, `THREADSAFE`, FTS3/4, RTREE, math functions и `OMIT_DEPRECATED`. Има всички функции, които ни трябват: `column_table_name`, `column_origin_name`, `column_decltype16`, `table_column_metadata`, `soft_heap_limit64`, `changes64`, `last_insert_rowid`, `libversion_number`, `win32_set_directory16`.

Какво следва за нас:
- **Копираме без промени** `sqlite3win32stubs.bas`, `sqlite3win32helper.bas`, `replace_cobj.bat` и `cobj\` и добавяме `[VBCompiler]` секцията в нашия `.vbp`. UTF-8 helper-ите (`ToUtf8Array`/`FromUtf8Array`) идват от `mdGlobals.bas` на TC6 или се преписват. Може да се ползват `*16` вариантите (UTF-16) за имена и текст, за да избегнем конверсиите.
- **Разрешени са само декларираните `stub_sqlite3_*` функции.** Нов `Declare` с друго име или достъп до data символ (напр. `sqlite3_temp_directory`) ще работи с winsqlite3, но няма да има символ в вградения build.
- **Temp директория:** `stub_sqlite3_win32_set_directory16(SQLITE_WIN32_TEMP_DIRECTORY_TYPE, path)`, а не `sqlite3_temp_directory` или `PRAGMA temp_store_directory` (последната липсва при `OMIT_DEPRECATED`).
- **Версията на двигателя се различава** между разработка (winsqlite3, напр. 3.53.4) и release (3.51.x). Нови SQL възможности се проверяват и с двата.
- **Тестове в два режима**, както в TC6: срещу изходния код (winsqlite3) и срещу компилираната release DLL (вграден SQLite).
- **Release се компилира само от VB6 IDE с заредения add-in.** Headless `/make` прескача замяната и полученият бинарен файл вика winsqlite3.
- **Вграждането става в проекта, който съдържа двата модула.** В отделна ActiveX DLL (основен вариант) SQLite е вграден статично с add-in-а (работи и на XP, reg-free манифест). Ако модулите се включат директно в EXE-то на приложението, то ползва `winsqlite3.dll` без add-in и без регистрация.
- **Не са нужни `#If Win64`.** Декларациите вече са съвместими с VB6 x86 и twinBASIC x64 (`Currency` за int64 при x86, enum shim за `LongPtr`).
- **x64 (twinBASIC) е за по-късно, след етап 5.** Кодът още отсега ползва `LongPtr` за всеки указател и handle и не разчита на x86 размери на структурите. Typelib-ът засега е само x86, а win64 вариант се прави заедно с x64 build-а.

---

## Решения

### Пакетиране: един изходен код, два начина да се ползва
| Начин | SQLite | Регистрация |
|---|---|---|
| **Отделна ActiveX DLL** (основният случай) | release от IDE с linker add-in → вграден 3.51.x (работи и на XP) | reg-free манифест за публичните класове (`cSqliteDb`) |
| **Вграден в EXE** (`.bas`/`.cls` се добавят в проекта на приложението) | `winsqlite3.dll` (Windows 10+), без add-in | няма |

Изисквания към кода, за да работи и по двата начина:
- Всички OLE DB обекти са lightweight (`.bas` vtable) или непублични класове. Публичен е само factory класът.
- Typelib-ът с OLE DB интерфейсите се ползва **само при компилация**. Не се разпространява и не се регистрира, защото няма marshalling между апартаменти.
- Кодът не зависи от нищо, което има само в DLL (`Sub Main`, инициализация при зареждане). Инициализацията става мързеливо в `cSqliteDb.Open`.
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
| `CHAR(n)`, `VARCHAR(n)`, `NVARCHAR(n)` | `adVarWChar(n)` | |
| `TEXT`, `CLOB` без размер | `adLongVarWChar` (memo) | С опция `TextColumnSize:=N` става фиксиран `adVarWChar(N)` |
| `BLOB` | `adLongVarBinary` | |
| без деклариран тип (често при views) | по първия не-NULL ред, fallback `adVarWChar` | |

### Grid: Janus GridEx
Тестовият и целевият grid е **Janus GridEx 2000**, build-ът от `C:\Work\Temp\DecompiledGridEX20` (клон `main`), в режим **`DataMode = jgexBound`**. Понеже имаме кода му, поведението се установява от кода, а trace-ът срещу Jet/SQLOLEDB само го потвърждава:
- дали в bound режим чете само видимите редове през bookmarks/`AbsolutePosition`/`RecordCount`, или зарежда всичко в паметта си (ако зарежда всичко при `jgexBound`, трябва да проверим дали има virtual/unbound режим или property, което спира пълното кеширане);
- дали при сортиране/групиране вика `rs.Sort`/`rs.Filter` или ги прави вътрешно;
- как редактира (`Update` след всеки ред или batch) и дали слуша `IRowsetNotify` / ADO събития.

Резултатите могат да преместят Sort/Filter чрез нов масив с ключове (`IRowsetView`/`IViewSort`/`IViewFilter`) от по желание в задължителните.

---

## Как ADO стига до нас

```mermaid
sequenceDiagram
  participant App
  participant F as cSqliteDb
  participant ADO as ADODB.Connection / Recordset
  participant S as Session (наш)
  participant R as Rowset (наш)
  App->>F: Open("x.db", CacheSizeMB)
  F->>F: sqlite3_open_v2, PRAGMA cache_size, journal_mode=WAL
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

Командите (`cn.Execute`, а при `adUseClient` и генерираните от CCE `UPDATE`/`INSERT`/`DELETE`/`SELECT … WHERE key=?`) минават през нашия **Command** обект. Той подава SQL-а директно на `sqlite3_prepare`, т.е. **произволен SQL**. Резултатите от команди с редове са **forward-only, само за четене**. Скролиращите курсори са само за `adCmdTableDirect`.

---

## Курсори

| | Таблица (с rowid) | View |
|---|---|---|
| **`adUseServer`** | **Keyset:** масив с rowid-та в паметта (8 B/ред, т.е. ~800 KB за 100k). Редовете се четат с `SELECT * FROM t WHERE rowid=?` + малък LRU кеш. Може да се редактира | **Static snapshot:** `INSERT INTO scr.v_N SELECT * FROM v` в scratch база на диска (`ATTACH ''`) със собствен `cache_size`, `ord` = 1..N. Само за четене |
| **`adUseClient`** | Forward-only rowset + метаданни за CCE (базова таблица, ключ = rowid/PK). Може да се редактира през CCE | Forward-only rowset. Само за четене (или чрез CCE, ако колоните водят до една базова таблица, което е по-късно) |

Мапване на ADO `CursorType` при `adUseServer`:
- `adOpenForwardOnly` → поточен `sqlite3_step`.
- `adOpenStatic`, `adOpenKeyset` и `adOpenDynamic` → keyset за таблици, snapshot за views. ADO отчита реално получения тип.

`LockType`:
- `ReadOnly` и `Optimistic` (веднага, по rowid).
- `Pessimistic` → понижава се до optimistic.
- `BatchOptimistic` при server-side е за по-късен етап (`IRowsetUpdate`). При client-side го поема CCE.

### Памет
| Параметър на `Open` | Значение |
|---|---|
| `CacheSizeMB` | `PRAGMA main.cache_size`, page cache на основната база |
| `TempCacheSizeMB` | `PRAGMA scr.cache_size` (snapshot-ите на views) и temp |
| `TempDirectory` | `sqlite3_win32_set_directory16` (по подразбиране `%TEMP%`) |
| `RowCacheRows` | LRU кеш на провайдъра (около 1000 реда) |
| `ReadOnly`, `BusyTimeoutMs` | флагове при отваряне и `sqlite3_busy_timeout` |

При server-side таблици паметта е ≈ `CacheSizeMB` + масивът с ключове + LRU кешът, независимо от размера на таблицата.

---

## Интерфейси

| Обект | Задължителни | По-късно |
|---|---|---|
| **DataSource** | `IDBInitialize`, `IDBProperties` (DATASOURCEINFO: име и версия на провайдъра, DBMS, свойства за `cn.Properties`), `IDBInfo` (кавички за идентификатори, ключови думи), `IDBCreateSession`, `IPersist` | `IDBDataSourceAdmin` |
| **Session** | `IGetDataSource`, **`IOpenRowset`** (DBID → `[main.]table`/`view`), `ISessionProperties`, `IDBCreateCommand`, **`ITransactionLocal`** (`BEGIN`/`COMMIT`/`ROLLBACK`, вложените → `SAVEPOINT`) | `IDBSchemaRowset` (`OpenSchema`) |
| **Command** | `ICommand`, `ICommandText`, `ICommandProperties`, `ICommandWithParameters`, `IAccessor`, `IColumnsInfo`, `IConvertType`, rows affected от `sqlite3_changes()` | `ICommandPrepare`, `IMultipleResults` |
| **Rowset (общо)** | `IRowset`, `IAccessor`, `IColumnsInfo`, `IRowsetInfo`, `IConvertType`, **`IColumnsRowset`** (BASETABLENAME, BASECOLUMNNAME, KEYCOLUMN, ISAUTOINCREMENT, които CCE ползва) | |
| **Rowset (scroll)** | **`IRowsetLocate`**, **`IRowsetScroll`**, `IRowsetIdentity`, `IConnectionPointContainer` + **`IRowsetNotify`** | `IRowsetFind`, `IRowsetIndex` (`rs.Index`/`rs.Seek`, естествено при `adCmdTableDirect`), `IRowsetView` |
| **Rowset (промени)** | **`IRowsetChange`** | `IRowsetUpdate` |
| Общо | `ISupportErrorInfo` + error records (msdaer) за `cn.Errors` | |

Конверсиите между типове се правят с `IDataConvert` (msdadc). Типовете на колоните идват от декларирания тип на таблицата или view-то (`sqlite3_column_decltype`).

### Специфично за CCE (`adUseClient` с редакция)
- Метаданните от `IColumnsRowset` казват на CCE коя е базовата таблица и кой е ключът (rowid като скрита ключова колона или PK).
- CCE генерира параметризирани `UPDATE … WHERE key=? [AND col=?]`. При 0 засегнати реда това е конфликт.
- Новото rowid след `AddNew` (напр. ако CCE праща `SELECT @@IDENTITY`) изисква Command-ът да разпознава SQL шаблони. Това е по желание (етап 6) и се прави само ако trace-ът покаже, че е нужно и е просто.

---

## Етапи

| # | Етап | Критерий за готовност |
|---|---|---|
Редът е: server-side таблици (четене, после редакция), views, накрая client-side. Всеки етап стъпва на кода от предишния и не въвежда нов вид rowset, освен ако не е неизбежно.

| # | Етап | Критерий за готовност |
|---|---|---|
| 0 | **Spike:** копиране на SQLite binding-а от TC6 (stubs, helper, cobj, `LinkBefore`), рамка за lightweight COM обекти върху `typelib/OledbSqliteHelper.tlb` (готов). Минимални DSO/Session с **trace** на всяко извикване при `WrapDSOandSession` и `rs.Open … adCmdTableDirect` с `adUseServer`. **Референтен trace с Jet/ACE** за същото и за Janus GridEx, вързан към server-side recordset | Знаем какво вика ADO при server-side курсор и как GridEx чете от него. Потвърдено е, че `WrapDSOandSession` работи с наши обекти |
| 1 | **Connection:** `cSqliteDb.Open`, pragma-ите, DSO/Session свойствата, транзакциите, Command за SQL без резултат (`cn.Execute "UPDATE …"`) | `cn.Properties`, `BeginTrans`/`CommitTrans`/`RollbackTrans`, `cn.Execute` |
| 2 | **Server-side таблици, само за четене:** keyset rowset, `IRowsetLocate`/`IRowsetScroll`/`IRowsetIdentity`, LRU, типовете през `IDataConvert`. `adOpenForwardOnly` като поточен rowset върху `sqlite3_step`, който етап 5 ползва наготово | `RecordCount`, `Move*`, `Bookmark`, `AbsolutePosition`, forward-only четене. Janus GridEx върху 100 колони × 100k реда с памет ≈ бюджета |
| 3 | **Server-side таблици с редакция:** `IRowsetChange` + `IRowsetNotify`, `adLockOptimistic` по rowid. Новите редове отиват в края на keyset-а, изтритите остават маркирани до затваряне | Edit, AddNew и Delete от Janus GridEx и от код, в и извън транзакция. `adLockPessimistic` се понижава до optimistic |
| 4 | **Views (server-side):** static snapshot в scratch базата, само за четене. Snapshot-ът е таблица с rowid 1..N, затова се чете с rowset-а от етап 2 без масив с ключове | `rs.Open "v", cn, , , adCmdTableDirect` с `adUseServer`. GridEx върху голямо view |
| 5 | **Client-side (CCE), колкото е евтино:** forward-only rowset от етап 2 + `IColumnsRowset`. Без отделен client-side rowset и без разпознаване на SQL шаблони. Четенето, Sort, Filter, Find и Save идват от CCE наготово. Редакция през CCE се прави, само ако се свежда до параметризирани команди (`ICommandWithParameters`, rows affected от `sqlite3_changes()`). Тук се прави и trace на CCE срещу Jet | Задължително: `adUseClient` върху таблици и views (Sort, Filter, Find, Save, disconnected recordset). По възможност: `Update`, `UpdateBatch` и `Delete` върху таблици с откриване на конфликти |
| 6 | По желание: CCE `AddNew` с rowid (`@@IDENTITY`) и Resync, `IRowsetUpdate` (server-side `adLockBatchOptimistic`), `IRowsetFind`, `IRowsetIndex` (Seek), `IDBSchemaRowset`, `WITHOUT ROWID` таблици, скролиращи курсори за произволни SELECT-и, редакция на views | |

---

## Рискове
- **`WrapDSOandSession` с чужди обекти:** документиран е, но ще се ползва нестандартно. Spike-ът трябва да покаже какво очаква ADO от DSO (инициализирано състояние, кои свойства).
- **CCE + `adCmdTableDirect`:** дали CCE отваря през `IOpenRowset` или преобразува в `SELECT * FROM t` през Command. И двата пътя водят до forward-only rowset-а от етап 2, така че не е нужно разпознаване на шаблони. Проверява се с trace срещу Jet в етап 5.
- **VB6 lightweight обекти:** success HRESULT-и, out параметри при грешка, reference counting на HROW-овете, reentrancy при `IRowsetNotify`.
- **Snapshot на голямо view:** отнема време при отваряне и място на диска колкото резултата.

## Именуване
- Проектът и DLL-ът са `OledbSqlite`, а публичният клас е `cSqliteDb`.
- Вътрешните модули и класове имат префикс `mdOsq*`/`cOsq*` (напр. `mdOsqRowset.bas`, `mdOsqSession.bas`), за да не се борят с кода на EXE-то, когато се вграждат. Изключение са `sqlite3win32*` модулите от TC6.

## Тестови данни
- Реални данни от SQL Server базата Meik на UCSDB (`Dreem20_Meik_2026_11_28`, Windows login), прехвърлени в SQLite:
  - `usp_nom_Get_Contragents` с NULL за всичките 27 параметъра (широка таблица);
  - `usp_inv_Get_Documents` за последните 3 месеца до 28.11.2026 (голям обем).
- Тестовите `.db` файлове не влизат в git, защото съдържат клиентски данни.
