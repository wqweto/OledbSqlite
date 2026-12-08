@echo off
rem LinkBefore step of the VB6 IDE linker add-in, which runs it from the target folder (test\grid\), so it
rem has to live there. Replaces the compiled objects of the two sqlite3win32 modules (VB6 writes them
rem next to the output) with the prebuilt ones from ..\..\cobj\ that embed SQLite. VB6 /make skips this step
copy /y "%~dp0..\..\cobj\sqlite3win32helper.cobj" "%~dp0sqlite3win32helper.obj" >nul
copy /y "%~dp0..\..\cobj\sqlite3win32stubs.cobj" "%~dp0sqlite3win32stubs.obj" >nul