@echo off
:: builds bin\cobj\sqlite3win32helper.cobj with VS2015 (v140) through osq_sqlite3.c and bin\cobj\sqlite3win32stubs.cobj
:: with VC98 from VBSQLite's Lib folder (first argument), the VB6 linker links both against the VC98 MSVCRT
setlocal
set "lib_dir=%~1"
if "%lib_dir%"=="" set "lib_dir=C:\Work\Temp\VBSQLite\Lib"
set "out_dir=%~dp0..\bin\cobj"
set "work_dir=%TEMP%\osq_cobj_build"
if not exist "%work_dir%" mkdir "%work_dir%"
pushd "%work_dir%"

setlocal
call "C:\Program Files (x86)\Microsoft Visual Studio\VC98\Bin\vcvars32.bat" > nul
cl.exe /nologo /c /MD /O2 /Og- /Gz "%lib_dir%\sqlite3win32stubs.cpp" /Fosqlite3win32stubs.obj || goto :failed
endlocal

setlocal
call "C:\Program Files (x86)\Microsoft Visual Studio 14.0\VC\bin\vcvars32.bat" > nul
set "include=C:\Program Files (x86)\Microsoft SDKs\Windows\v7.1A\include;%include%"
:: /Zl /GS- /arch:IA32 keep out the v140 CRT, osq_sqlite3.c adds the few helpers VC98 lacks
cl.exe /nologo /c /MD /Zl /O2 /Gz /GS- /arch:IA32 /I"%lib_dir%" "%~dp0osq_sqlite3.c" /Fosqlite3win32helper.obj || goto :failed
endlocal
:: the VB6 LINK.EXE fails on the CodeView C13 records of v140 under /DEBUG (CodeViewDebugInfo=-1)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0strip-debug.ps1" -Path "%work_dir%\sqlite3win32helper.obj" || goto :failed

copy /y sqlite3win32stubs.obj "%out_dir%\sqlite3win32stubs.cobj" > nul
copy /y sqlite3win32helper.obj "%out_dir%\sqlite3win32helper.cobj" > nul
popd
rmdir /s /q "%work_dir%"
exit /b 0

:failed
popd
exit /b 1