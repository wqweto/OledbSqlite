@echo off
rem builds OledbSqliteHelper.tlb from OledbSqliteHelper.odl with MKTYPLIB from Visual C++ 6.0
rem /align 2 matches the x86 structure packing of oledb.h (pshpack2.h)
setlocal
cd /d "%~dp0"
if not defined VC98 set VC98=C:\Program Files (x86)\Microsoft Visual Studio\VC98
call "%VC98%\Bin\VCVARS32.BAT" >nul
mktyplib /nologo /win32 /nocpp /align 2 /tlb OledbSqliteHelper.tlb OledbSqliteHelper.odl
