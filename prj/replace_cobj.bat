@echo off
rem LinkBefore step of the VB6 IDE linker add-in: replaces the compiled objects of the two
rem sqlite3win32 modules (VB6 writes them next to the output in ..\bin) with the prebuilt ones
rem from ..\bin\cobj that embed SQLite. Only the IDE with the add-in runs this; VB6 /make skips it
copy /y "%~dp0..\bin\cobj\sqlite3win32helper.cobj" "%~dp0..\bin\sqlite3win32helper.obj" >nul
copy /y "%~dp0..\bin\cobj\sqlite3win32stubs.cobj" "%~dp0..\bin\sqlite3win32stubs.obj" >nul
