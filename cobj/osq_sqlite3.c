/* VBSQLite's sqlite3win32helper.c built with VS2015 (v140) into cobj\sqlite3win32helper.cobj, an object the VB6
** linker links against the VC98 MSVCRT, see build.bat */
#include <windows.h>
#include <time.h>

#define SQLITE_OMIT_SEH 1
#define SQLITE_HAVE_C99_MATH_FUNCS 0
#define HAVE_LOCALTIME_R 1
/* the features of winsqlite3.dll that VBSQLite's helper leaves out */
#define SQLITE_ENABLE_API_ARMOR 1
#define SQLITE_ENABLE_BYTECODE_VTAB 1
#define SQLITE_ENABLE_DBPAGE_VTAB 1
#define SQLITE_ENABLE_DBSTAT_VTAB 1
#define SQLITE_ENABLE_GEOPOLY 1
#define SQLITE_ENABLE_RBU 1
#define SQLITE_ENABLE_STAT4 1
#define SQLITE_ENABLE_STMTVTAB 1

#pragma comment(lib, "MSVCRT")
#pragma comment(lib, "OLDNAMES")

/* localtime_s/_localtime64 are not in the VC98 MSVCRT, the local time of a UTC time_t through Win32 */
static struct tm *localtime_r(const time_t *t, struct tm *pTm) {
  static const int aDays[] = { 0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334 };
  ULARGE_INTEGER uTime;
  FILETIME ftUtc;
  SYSTEMTIME stUtc, stLocal;
  int bLeap;
  uTime.QuadPart = (ULONGLONG)(*t) * 10000000 + 116444736000000000;
  ftUtc.dwLowDateTime = uTime.LowPart;
  ftUtc.dwHighDateTime = uTime.HighPart;
  if( !FileTimeToSystemTime(&ftUtc, &stUtc) ) return 0;
  if( !SystemTimeToTzSpecificLocalTime(0, &stUtc, &stLocal) ) return 0;
  bLeap = (stLocal.wYear % 4 == 0 && stLocal.wYear % 100 != 0) || stLocal.wYear % 400 == 0;
  memset(pTm, 0, sizeof(*pTm));
  pTm->tm_year = stLocal.wYear - 1900;
  pTm->tm_mon = stLocal.wMonth - 1;
  pTm->tm_mday = stLocal.wDay;
  pTm->tm_hour = stLocal.wHour;
  pTm->tm_min = stLocal.wMinute;
  pTm->tm_sec = stLocal.wSecond;
  pTm->tm_wday = stLocal.wDayOfWeek;
  pTm->tm_yday = aDays[stLocal.wMonth - 1] + stLocal.wDay - 1 + (bLeap && stLocal.wMonth > 2 ? 1 : 0);
  pTm->tm_isdst = -1;
  return pTm;
}

/* CRT helpers of current MSVC missing from the VC98 MSVCRT, built on the ones it has */
void __cdecl _ftol(void);
void __cdecl _alldiv(void);
void __cdecl _allrem(void);
void __cdecl _aulldiv(void);
void __cdecl _aullrem(void);

/* st(0) truncated to edx:eax and popped, as _ftol */
__declspec(naked) void __cdecl _ftol2(void) {
  __asm jmp _ftol
}

__declspec(naked) void __cdecl _ftol2_sse(void) {
  __asm jmp _ftol
}

/* a / b in edx:eax and a % b in ebx:ecx of the 64-bit a and b on the stack, callee pops them */
__declspec(naked) void __cdecl _alldvrm(void) {
  __asm {
    push dword ptr [esp+16]
    push dword ptr [esp+16]
    push dword ptr [esp+16]
    push dword ptr [esp+16]
    call _allrem
    push edx
    push eax
    push dword ptr [esp+24]
    push dword ptr [esp+24]
    push dword ptr [esp+24]
    push dword ptr [esp+24]
    call _alldiv
    pop ecx
    pop ebx
    ret 16
  }
}

__declspec(naked) void __cdecl _aulldvrm(void) {
  __asm {
    push dword ptr [esp+16]
    push dword ptr [esp+16]
    push dword ptr [esp+16]
    push dword ptr [esp+16]
    call _aullrem
    push edx
    push eax
    push dword ptr [esp+24]
    push dword ptr [esp+24]
    push dword ptr [esp+24]
    push dword ptr [esp+24]
    call _aulldiv
    pop ecx
    pop ebx
    ret 16
  }
}

/* SQL math functions call the CRT through double (*)(double) pointers, stdcall under /Gz, these wrappers match them */
#include <math.h>
#define OSQ_MATH1(f) static double osq_##f(double x) { return f(x); }
#define OSQ_MATH2(f) static double osq_##f(double x, double y) { return f(x, y); }
OSQ_MATH1(exp) OSQ_MATH1(acos) OSQ_MATH1(asin) OSQ_MATH1(atan) OSQ_MATH1(cos) OSQ_MATH1(sin) OSQ_MATH1(tan)
OSQ_MATH1(cosh) OSQ_MATH1(sinh) OSQ_MATH1(tanh) OSQ_MATH1(sqrt)
OSQ_MATH2(pow) OSQ_MATH2(fmod) OSQ_MATH2(atan2)
#define exp osq_exp
#define acos osq_acos
#define asin osq_asin
#define atan osq_atan
#define cos osq_cos
#define sin osq_sin
#define tan osq_tan
#define cosh osq_cosh
#define sinh osq_sinh
#define tanh osq_tanh
#define sqrt osq_sqrt
#define pow osq_pow
#define fmod osq_fmod
#define atan2 osq_atan2

#include "sqlite3win32helper.c"
