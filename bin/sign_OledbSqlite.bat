powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0..\prj\unbind-dll.ps1" "%~dp0OledbSqlite-winsqlite.dll" "%~dp0OledbSqlite.dll" || exit /b 1
call C:\Work\BuildTools\Certificates\codesign.bat /d "OLE DB provider for SQLite (winsqlite)" %~dp0OledbSqlite-winsqlite.dll
call C:\Work\BuildTools\Certificates\codesign.bat /d "OLE DB provider for SQLite" %~dp0OledbSqlite.dll
