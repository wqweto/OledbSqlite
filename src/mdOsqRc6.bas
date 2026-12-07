Attribute VB_Name = "mdOsqRc6"
'=========================================================================
'
' OledbSqlite
' RC6Compat: the SQL functions and collations of RC6's cConnection
'
' Rc6RegisterFunctions overrides NOCASE (both strings through
' CharLowerBuffW, then UTF-16 code units compared signed), adds Latin and
' Latin_NoCase (CompareStringW of the invariant locale ignoring nonspace
' marks and symbols) and overrides lower, upper, like (VB Like with % and
' _ as * and ?, both sides lowered, empty text never matches), round
' (banker's) and iif. The VB functions follow RC6's argument handling:
' numbers through sqlite3_value_double/int, text of 10 or 19 characters
' shaped yyyy-mm-dd[?hh:nn:ss] through CDate and hh:nn:ss from its digits,
' a NULL first argument gives NULL, VB errors come back as SQL errors.
' first/last(value, sortkey) are the aggregates of RC6. RC6's ratcliff
' and isnull (an SQL keyword) are not provided.
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_NOCASE_COLLATION          As String = "NOCASE"
Private Const STR_LATIN_COLLATION           As String = "Latin"
Private Const STR_LATIN_NOCASE_COLLATION    As String = "Latin_NoCase"
Private Const STR_DATETIME_FORMAT           As String = "yyyy-mm-dd hh:nn:ss"
Private Const STR_DATE_FORMAT               As String = "yyyy-mm-dd"
Private Const STR_TIME_FORMAT               As String = "hh:nn:ss"
Private Const STR_TEXT_FORMAT_CHARS         As String = "*[@&<>!]*"
Private Const STR_ERR_RANGE                 As String = "-Function: Argument out of Range"
Private Const STR_ERR_AGG_ARGS              As String = " needs exactly two parameters (NumericValue, NumericSortKey)"
Private Const DBL_LOG_MAX                   As Double = 709.782712893384
Private Const DBL_ASIN_MINUS_ONE            As Double = 4.71238898038469
Private Const DBL_DECIMAL_MAX               As Double = 1E+28
Private Const LNG_AGG_SIZE                  As Long = 24
Private Const OFS_AGG_KEY                   As Long = 8
Private Const OFS_AGG_VALUE                 As Long = 16
Private Const LNG_DATE_KIND_NONE            As Long = 0
Private Const LNG_DATE_KIND_DATE            As Long = 1
Private Const LNG_DATE_KIND_TIME            As Long = 2

Private Enum UcsRc6Function
    ucsRfnLower = 1
    ucsRfnUpper
    ucsRfnLike
    ucsRfnRound
    ucsRfnIif
    ucsRfnCDate
    ucsRfnCShortDate
    ucsRfnCTime
    ucsRfnCDbl
    ucsRfnCLng
    ucsRfnCCur
    ucsRfnFix
    ucsRfnSgn
    ucsRfnSqr
    ucsRfnExp
    ucsRfnLog
    ucsRfnLog10
    ucsRfnPow
    ucsRfnAtn
    ucsRfnSin
    ucsRfnCos
    ucsRfnTan
    ucsRfnSinh
    ucsRfnCosh
    ucsRfnTanh
    ucsRfnAsin
    ucsRfnAcos
    ucsRfnDateDiff
    ucsRfnDatePart
    ucsRfnFormat
    ucsRfnInStr
    ucsRfnLeft
    ucsRfnRight
    ucsRfnMid
    ucsRfnFirst
    ucsRfnLast
End Enum

Private m_aFirstText()              As Integer
Private m_lFirstCapacity             As Long
Private m_aSecondText()             As Integer
Private m_lSecondCapacity            As Long

'=========================================================================
' Functions
'=========================================================================

'--- on a handle of SqliteOpen, the collations and functions go away when it closes
Public Function Rc6RegisterFunctions(ByVal hDb As LongPtr) As Long
    '--- CompareString flags
    Const NORM_IGNORECASE                       As Long = &H1
    Const NORM_IGNORENONSPACE                   As Long = &H2
    Const NORM_IGNORESYMBOLS                    As Long = &H4
    Dim vFunctions      As Variant
    Dim lIdx            As Long

    '--- the UTF-8 slot replaces the builtin NOCASE of UTF-8 databases, the UTF-16 one serves UTF-16 databases
    Rc6RegisterFunctions = pvCreateCollation(hDb, STR_NOCASE_COLLATION, SQLITE_UTF8, 1, pvAddr(AddressOf pvNoCaseCompare))
    If Rc6RegisterFunctions <> SQLITE_OK Then
        Exit Function
    End If
    Rc6RegisterFunctions = pvCreateCollation(hDb, STR_NOCASE_COLLATION, SQLITE_UTF16LE, 0, pvAddr(AddressOf pvNoCaseCompare))
    If Rc6RegisterFunctions <> SQLITE_OK Then
        Exit Function
    End If
    Rc6RegisterFunctions = pvCreateCollation(hDb, STR_LATIN_COLLATION, SQLITE_UTF16LE, NORM_IGNORENONSPACE Or NORM_IGNORESYMBOLS, pvAddr(AddressOf pvLatinCompare))
    If Rc6RegisterFunctions <> SQLITE_OK Then
        Exit Function
    End If
    Rc6RegisterFunctions = pvCreateCollation(hDb, STR_LATIN_NOCASE_COLLATION, SQLITE_UTF16LE, NORM_IGNORECASE Or NORM_IGNORENONSPACE Or NORM_IGNORESYMBOLS, pvAddr(AddressOf pvLatinCompare))
    If Rc6RegisterFunctions <> SQLITE_OK Then
        Exit Function
    End If
    vFunctions = Array("lower", 1, ucsRfnLower, "upper", 1, ucsRfnUpper, "lcase$", 1, ucsRfnLower, "ucase$", 1, ucsRfnUpper, _
        "like", 2, ucsRfnLike, "round", -1, ucsRfnRound, "iif", 3, ucsRfnIif, "cdate", 1, ucsRfnCDate, _
        "cshortdate", 1, ucsRfnCShortDate, "ctime", 1, ucsRfnCTime, "cdbl", 1, ucsRfnCDbl, "clng", 1, ucsRfnCLng, _
        "ccur", 1, ucsRfnCCur, "fix", 1, ucsRfnFix, "sgn", 1, ucsRfnSgn, "sqr", 1, ucsRfnSqr, "sqrt", 1, ucsRfnSqr, _
        "exp", 1, ucsRfnExp, "log", 1, ucsRfnLog, "log10", 1, ucsRfnLog10, "pow", 2, ucsRfnPow, "atn", 1, ucsRfnAtn, _
        "atan", 1, ucsRfnAtn, "sin", 1, ucsRfnSin, "cos", 1, ucsRfnCos, "tan", 1, ucsRfnTan, "sinh", 1, ucsRfnSinh, _
        "cosh", 1, ucsRfnCosh, "tanh", 1, ucsRfnTanh, "asin", 1, ucsRfnAsin, "acos", 1, ucsRfnAcos, _
        "datediff", -1, ucsRfnDateDiff, "datepart", -1, ucsRfnDatePart, "format$", -1, ucsRfnFormat, _
        "instr", -1, ucsRfnInStr, "left$", 2, ucsRfnLeft, "right$", 2, ucsRfnRight, "mid$", -1, ucsRfnMid)
    For lIdx = 0 To UBound(vFunctions) Step 3
        Rc6RegisterFunctions = pvCreateFunction(hDb, CStr(vFunctions(lIdx)), vFunctions(lIdx + 1), vFunctions(lIdx + 2), pvAddr(AddressOf pvScalarFunc), 0, 0)
        If Rc6RegisterFunctions <> SQLITE_OK Then
            Exit Function
        End If
    Next
    Rc6RegisterFunctions = pvCreateFunction(hDb, "first", -1, ucsRfnFirst, 0, pvAddr(AddressOf pvAggregateStep), pvAddr(AddressOf pvAggregateFinal))
    If Rc6RegisterFunctions <> SQLITE_OK Then
        Exit Function
    End If
    Rc6RegisterFunctions = pvCreateFunction(hDb, "last", -1, ucsRfnLast, 0, pvAddr(AddressOf pvAggregateStep), pvAddr(AddressOf pvAggregateFinal))
End Function

Private Function pvCreateCollation(ByVal hDb As LongPtr, sName As String, ByVal lTextRep As Long, ByVal lArg As LongPtr, ByVal lComparePtr As LongPtr) As Long
    Dim baName()        As Byte

    baName = ToUtf8Array(sName)
    pvCreateCollation = stub_sqlite3_create_collation_v2(hDb, VarPtr(baName(0)), lTextRep, lArg, lComparePtr, 0)
End Function

Private Function pvCreateFunction(ByVal hDb As LongPtr, sName As String, ByVal lArgCount As Long, ByVal eFunc As UcsRc6Function, ByVal lFuncPtr As LongPtr, ByVal lStepPtr As LongPtr, ByVal lFinalPtr As LongPtr) As Long
    Dim baName()        As Byte

    baName = ToUtf8Array(sName)
    pvCreateFunction = stub_sqlite3_create_function_v2(hDb, VarPtr(baName(0)), lArgCount, SQLITE_UTF16LE Or SQLITE_DETERMINISTIC, eFunc, lFuncPtr, lStepPtr, lFinalPtr, 0)
End Function

Private Function pvAddr(ByVal lFuncPtr As LongPtr) As LongPtr
    pvAddr = lFuncPtr
End Function

'--- the scalar functions, user data tells them apart
Private Sub pvScalarFunc(ByVal hContext As LongPtr, ByVal lArgCount As Long, ByVal lArgsPtr As LongPtr)
    Dim eFunc           As UcsRc6Function
    Dim hValue          As LongPtr

    On Error GoTo EH
    eFunc = stub_sqlite3_user_data(hContext)
    If lArgCount = 0 Then
        stub_sqlite3_result_null hContext
        Exit Sub
    End If
    hValue = PeekPtr(lArgsPtr)
    '--- a NULL first argument is a NULL result, except where RC6 looks at another one first
    Select Case eFunc
    Case ucsRfnLike, ucsRfnInStr, ucsRfnDateDiff, ucsRfnDatePart
    Case Else
        If stub_sqlite3_value_type(hValue) = SQLITE_NULL Then
            stub_sqlite3_result_null hContext
            Exit Sub
        End If
    End Select
    Select Case eFunc
    Case ucsRfnLower, ucsRfnUpper
        pvCaseFunc hContext, hValue, Upper:=(eFunc = ucsRfnUpper)
    Case ucsRfnLike
        pvLikeFunc hContext, hValue, PeekPtr(lArgsPtr + PTR_SIZE)
    Case ucsRfnRound
        pvRoundFunc hContext, lArgCount, lArgsPtr
    Case ucsRfnIif
        If stub_sqlite3_value_int(hValue) <> 0 Then
            stub_sqlite3_result_value hContext, PeekPtr(lArgsPtr + PTR_SIZE)
        Else
            stub_sqlite3_result_value hContext, PeekPtr(lArgsPtr + 2 * PTR_SIZE)
        End If
    Case ucsRfnCDate
        pvDateFunc hContext, hValue, STR_DATETIME_FORMAT
    Case ucsRfnCShortDate
        pvDateFunc hContext, hValue, STR_DATE_FORMAT
    Case ucsRfnCTime
        pvDateFunc hContext, hValue, STR_TIME_FORMAT
    Case ucsRfnCDbl
        stub_sqlite3_result_double hContext, pvGetDouble(hValue, DateText:=True)
    Case ucsRfnCLng
        stub_sqlite3_result_int hContext, CLng(pvGetDouble(hValue, DateText:=True))
    Case ucsRfnDateDiff, ucsRfnDatePart
        pvDateDiffFunc hContext, lArgCount, lArgsPtr, Part:=(eFunc = ucsRfnDatePart)
    Case ucsRfnFormat
        pvFormatFunc hContext, lArgCount, lArgsPtr
    Case ucsRfnInStr
        pvInStrFunc hContext, lArgCount, lArgsPtr
    Case ucsRfnLeft, ucsRfnRight, ucsRfnMid
        pvSubstrFunc hContext, eFunc, lArgCount, lArgsPtr
    Case Else
        stub_sqlite3_result_double hContext, pvCalcMath(eFunc, hValue, lArgsPtr)
    End Select
    Exit Sub
EH:
    pvResultError hContext, Err.Description
End Sub

'--- lower/upper/lcase$/ucase$: numbers stay numbers, text and blobs through CharLowerBuffW/CharUpperBuffW
Private Sub pvCaseFunc(ByVal hContext As LongPtr, ByVal hValue As LongPtr, ByVal Upper As Boolean)
    Dim sText           As String

    Select Case stub_sqlite3_value_type(hValue)
    Case SQLITE_INTEGER, SQLITE_FLOAT
        stub_sqlite3_result_value hContext, hValue
    Case Else
        sText = pvGetText(hValue)
        If Upper Then
            Call CharUpperBuff(StrPtr(sText), Len(sText))
        Else
            Call CharLowerBuff(StrPtr(sText), Len(sText))
        End If
        pvResultText hContext, sText
    End Select
End Sub

'--- x LIKE pattern is like(pattern, x): NULL x is NULL, NULL pattern and empty x never match
Private Sub pvLikeFunc(ByVal hContext As LongPtr, ByVal hPattern As LongPtr, ByVal hValue As LongPtr)
    Dim sText           As String
    Dim sPattern        As String

    If stub_sqlite3_value_type(hValue) = SQLITE_NULL Then
        stub_sqlite3_result_null hContext
        Exit Sub
    End If
    If stub_sqlite3_value_type(hPattern) <> SQLITE_NULL Then
        sText = pvGetText(hValue)
    End If
    If LenB(sText) = 0 Then
        stub_sqlite3_result_int hContext, 0
        Exit Sub
    End If
    sPattern = Replace(Replace(pvGetText(hPattern), "%", "*"), "_", "?")
    Call CharLowerBuff(StrPtr(sText), Len(sText))
    Call CharLowerBuff(StrPtr(sPattern), Len(sPattern))
    stub_sqlite3_result_int hContext, -(sText Like sPattern)
End Sub

'--- round(x[, digits]) of VB, NULL for any other count
Private Sub pvRoundFunc(ByVal hContext As LongPtr, ByVal lArgCount As Long, ByVal lArgsPtr As LongPtr)
    Dim lDigits         As Long

    If lArgCount > 2 Then
        stub_sqlite3_result_null hContext
        Exit Sub
    End If
    If lArgCount = 2 Then
        lDigits = stub_sqlite3_value_int(PeekPtr(lArgsPtr + PTR_SIZE))
    End If
    stub_sqlite3_result_double hContext, Round(stub_sqlite3_value_double(PeekPtr(lArgsPtr)), lDigits)
End Sub

'--- cdate/cshortdate/ctime: text in sFormat, date text CDate refuses comes back as it is
Private Sub pvDateFunc(ByVal hContext As LongPtr, ByVal hValue As LongPtr, sFormat As String)
    Dim sText           As String
    Dim lKind           As Long
    Dim dblValue        As Double

    If stub_sqlite3_value_type(hValue) = SQLITE_TEXT Then
        sText = pvGetText(hValue)
        lKind = pvGetDateKind(sText)
    End If
    If lKind = LNG_DATE_KIND_NONE Then
        dblValue = stub_sqlite3_value_double(hValue)
    ElseIf pvIsDateText(sText, lKind) Then
        dblValue = pvGetDateTextValue(sText, lKind)
    Else
        pvResultText hContext, sText
        Exit Sub
    End If
    pvResultText hContext, Format$(CDate(dblValue), sFormat)
End Sub

'--- datediff(interval, date1, date2[, firstdayofweek[, firstweekofyear]]) as REAL, datepart(interval, date[, ...]) as INTEGER,
'--- the dates as VB converts them (a NULL date2 is 0), NULL for a NULL date1 or any other count
Private Sub pvDateDiffFunc(ByVal hContext As LongPtr, ByVal lArgCount As Long, ByVal lArgsPtr As LongPtr, ByVal Part As Boolean)
    Dim lFirst          As Long
    Dim hDate           As LongPtr
    Dim eDay            As VbDayOfWeek
    Dim eWeek           As VbFirstWeekOfYear
    Dim sInterval       As String

    lFirst = IIf(Part, 2, 3)
    If lArgCount < lFirst Or lArgCount > lFirst + 2 Then
        stub_sqlite3_result_null hContext
        Exit Sub
    End If
    hDate = PeekPtr(lArgsPtr + PTR_SIZE)
    If stub_sqlite3_value_type(hDate) = SQLITE_NULL Then
        stub_sqlite3_result_null hContext
        Exit Sub
    End If
    eDay = vbSunday
    eWeek = vbFirstJan1
    If lArgCount > lFirst Then
        eDay = stub_sqlite3_value_int(PeekPtr(lArgsPtr + lFirst * PTR_SIZE))
    End If
    If lArgCount > lFirst + 1 Then
        eWeek = stub_sqlite3_value_int(PeekPtr(lArgsPtr + (lFirst + 1) * PTR_SIZE))
    End If
    sInterval = pvGetText(PeekPtr(lArgsPtr))
    If Part Then
        stub_sqlite3_result_int hContext, DatePart(sInterval, pvGetVariant(hDate), eDay, eWeek)
    Else
        stub_sqlite3_result_double hContext, DateDiff(sInterval, pvGetVariant(hDate), pvGetVariant(PeekPtr(lArgsPtr + 2 * PTR_SIZE)), eDay, eWeek)
    End If
End Sub

'--- format$(x[, format[, firstdayofweek[, firstweekofyear]]]): date text as Date, other text as number unless the format is for text
Private Sub pvFormatFunc(ByVal hContext As LongPtr, ByVal lArgCount As Long, ByVal lArgsPtr As LongPtr)
    Dim hValue          As LongPtr
    Dim sFormat         As String
    Dim eDay            As VbDayOfWeek
    Dim eWeek           As VbFirstWeekOfYear
    Dim sText           As String
    Dim lKind           As Long

    hValue = PeekPtr(lArgsPtr)
    If lArgCount > 4 Then
        stub_sqlite3_result_null hContext
        Exit Sub
    End If
    If lArgCount > 1 Then
        sFormat = pvGetText(PeekPtr(lArgsPtr + PTR_SIZE))
    End If
    eDay = vbSunday
    eWeek = vbFirstJan1
    If lArgCount > 2 Then
        eDay = stub_sqlite3_value_int(PeekPtr(lArgsPtr + 2 * PTR_SIZE))
    End If
    If lArgCount > 3 Then
        eWeek = stub_sqlite3_value_int(PeekPtr(lArgsPtr + 3 * PTR_SIZE))
    End If
    Select Case stub_sqlite3_value_type(hValue)
    Case SQLITE_INTEGER
        If LenB(sFormat) = 0 Then
            sText = pvGetText(hValue)
        Else
            sText = Format$(stub_sqlite3_value_double(hValue), sFormat, eDay, eWeek)
        End If
    Case SQLITE_FLOAT
        If LenB(sFormat) <> 0 Then
            sText = Format$(stub_sqlite3_value_double(hValue), sFormat, eDay, eWeek)
        ElseIf Abs(stub_sqlite3_value_double(hValue)) < DBL_DECIMAL_MAX Then
            sText = Format$(CDec(stub_sqlite3_value_double(hValue)))
        Else
            sText = Format$(stub_sqlite3_value_double(hValue))
        End If
    Case Else
        sText = pvGetText(hValue)
        lKind = pvGetDateKind(sText)
        If LenB(sText) = 0 Then
            '--- empty stays empty
        ElseIf lKind <> LNG_DATE_KIND_NONE Then
            If pvIsDateText(sText, lKind) Then
                sText = Format$(CDate(pvGetDateTextValue(sText, lKind)), sFormat, eDay, eWeek)
            End If
        ElseIf LenB(sFormat) = 0 Then
            '--- text as it is
        ElseIf sFormat Like STR_TEXT_FORMAT_CHARS Then
            sText = Format$(sText, sFormat, eDay, eWeek)
        Else
            sText = Format$(stub_sqlite3_value_double(hValue), sFormat, eDay, eWeek)
        End If
    End Select
    pvResultText hContext, sText
End Sub

'--- instr([start, ]text, find[, compare]) of VB, NULL for NULL text or find and for any other count
Private Sub pvInStrFunc(ByVal hContext As LongPtr, ByVal lArgCount As Long, ByVal lArgsPtr As LongPtr)
    Dim lStart          As Long
    Dim hText           As LongPtr
    Dim hFind           As LongPtr
    Dim eCompare        As VbCompareMethod

    Select Case lArgCount
    Case 2
        lStart = 1
        hText = PeekPtr(lArgsPtr)
        hFind = PeekPtr(lArgsPtr + PTR_SIZE)
    Case 3, 4
        lStart = stub_sqlite3_value_int(PeekPtr(lArgsPtr))
        hText = PeekPtr(lArgsPtr + PTR_SIZE)
        hFind = PeekPtr(lArgsPtr + 2 * PTR_SIZE)
    Case Else
        stub_sqlite3_result_null hContext
        Exit Sub
    End Select
    If stub_sqlite3_value_type(hText) = SQLITE_NULL Or stub_sqlite3_value_type(hFind) = SQLITE_NULL Then
        stub_sqlite3_result_null hContext
        Exit Sub
    End If
    eCompare = vbBinaryCompare
    If lArgCount = 4 Then
        eCompare = stub_sqlite3_value_int(PeekPtr(lArgsPtr + 3 * PTR_SIZE))
    End If
    stub_sqlite3_result_int hContext, InStr(lStart, pvGetText(hText), pvGetText(hFind), eCompare)
End Sub

'--- left$/right$(text, count) of VB, mid$(text[, start[, length]]) with start below 1 as 1 and a negative length as empty
Private Sub pvSubstrFunc(ByVal hContext As LongPtr, ByVal eFunc As UcsRc6Function, ByVal lArgCount As Long, ByVal lArgsPtr As LongPtr)
    Dim sText           As String
    Dim lCount          As Long
    Dim lStart          As Long

    sText = pvGetText(PeekPtr(lArgsPtr))
    If lArgCount > 1 Then
        lCount = stub_sqlite3_value_int(PeekPtr(lArgsPtr + PTR_SIZE))
    End If
    Select Case eFunc
    Case ucsRfnLeft
        sText = Left$(sText, lCount)
    Case ucsRfnRight
        sText = Right$(sText, lCount)
    Case Else
        lStart = lCount
        If lStart < 1 Then
            lStart = 1
        End If
        If lArgCount = 2 Then
            sText = Mid$(sText, lStart)
        ElseIf lArgCount = 3 Then
            lCount = stub_sqlite3_value_int(PeekPtr(lArgsPtr + 2 * PTR_SIZE))
            If lCount < 0 Then
                sText = vbNullString
            Else
                sText = Mid$(sText, lStart, lCount)
            End If
        End If
    End Select
    pvResultText hContext, sText
End Sub

Private Function pvCalcMath(ByVal eFunc As UcsRc6Function, ByVal hValue As LongPtr, ByVal lArgsPtr As LongPtr) As Double
    Dim dblValue        As Double

    dblValue = stub_sqlite3_value_double(hValue)
    Select Case eFunc
    Case ucsRfnCCur
        pvCalcMath = CCur(dblValue)
    Case ucsRfnFix
        pvCalcMath = Fix(dblValue)
    Case ucsRfnSgn
        pvCalcMath = Sgn(dblValue)
    Case ucsRfnSqr
        If dblValue < 0 Then
            Err.Raise 5, , "Sqr() or Sqrt()" & STR_ERR_RANGE
        End If
        pvCalcMath = Sqr(dblValue)
    Case ucsRfnExp
        pvCalcMath = pvExp(dblValue)
    Case ucsRfnLog
        If dblValue <= 0 Then
            Err.Raise 5, , "Log()" & STR_ERR_RANGE
        End If
        pvCalcMath = Log(dblValue)
    Case ucsRfnLog10
        If dblValue <= 0 Then
            Err.Raise 5, , "Log10()" & STR_ERR_RANGE
        End If
        pvCalcMath = pvLog10(dblValue)
    Case ucsRfnPow
        pvCalcMath = dblValue ^ stub_sqlite3_value_double(PeekPtr(lArgsPtr + PTR_SIZE))
    Case ucsRfnAtn
        pvCalcMath = Atn(dblValue)
    Case ucsRfnSin
        pvCalcMath = Sin(dblValue)
    Case ucsRfnCos
        pvCalcMath = Cos(dblValue)
    Case ucsRfnTan
        pvCalcMath = Tan(dblValue)
    Case ucsRfnSinh
        pvCalcMath = (pvExp(dblValue) - pvExp(-dblValue)) / 2
    Case ucsRfnCosh
        pvCalcMath = (pvExp(dblValue) + pvExp(-dblValue)) / 2
    Case ucsRfnTanh
        If Abs(dblValue) > 20 Then
            pvCalcMath = Sgn(dblValue)
        Else
            pvCalcMath = (Exp(dblValue) - Exp(-dblValue)) / (Exp(dblValue) + Exp(-dblValue))
        End If
    Case ucsRfnAsin
        If Abs(dblValue) > 1 Then
            Err.Raise 5, , "ASin()" & STR_ERR_RANGE
        End If
        '--- RC6 answers 3*Pi/2 for -1
        If dblValue = 1 Then
            pvCalcMath = 2 * Atn(1)
        ElseIf dblValue = -1 Then
            pvCalcMath = DBL_ASIN_MINUS_ONE
        Else
            pvCalcMath = Atn(dblValue / Sqr(1 - dblValue * dblValue))
        End If
    Case ucsRfnAcos
        If Abs(dblValue) > 1 Then
            Err.Raise 5, , "ACos()" & STR_ERR_RANGE
        End If
        If dblValue = 1 Then
            pvCalcMath = 0
        ElseIf dblValue = -1 Then
            pvCalcMath = 4 * Atn(1)
        Else
            pvCalcMath = Atn(-dblValue / Sqr(1 - dblValue * dblValue)) + 2 * Atn(1)
        End If
    End Select
End Function

'--- Exp of VB with +Inf past the Double range (RC6 has no floating point checks)
Private Function pvExp(ByVal dblValue As Double) As Double
    Dim aBits(0 To 1)   As Long

    If dblValue > DBL_LOG_MAX Then
        aBits(1) = &H7FF00000
        Call CopyMemory(pvExp, aBits(0), 8)
    Else
        pvExp = Exp(dblValue)
    End If
End Function

'--- exact for the powers of 10
Private Function pvLog10(ByVal dblValue As Double) As Double
    Dim dblRounded      As Double

    pvLog10 = Log(dblValue) / Log(10#)
    dblRounded = Round(pvLog10)
    If Abs(pvLog10 - dblRounded) < 0.000000000001 Then
        If 10 ^ dblRounded = dblValue Then
            pvLog10 = dblRounded
        End If
    End If
End Function

'--- 10 characters yyyy-mm-dd or 19 with a time from position 12 go through CDate, 8 characters hh:nn:ss are computed from the digits
Private Function pvGetDateKind(sText As String) As Long
    Select Case Len(sText)
    Case 10, 19
        If Mid$(sText, 5, 1) = "-" And Mid$(sText, 8, 1) = "-" Then
            If Len(sText) = 10 Or Mid$(sText, 14, 1) = ":" Then
                pvGetDateKind = LNG_DATE_KIND_DATE
            End If
        End If
    Case 8
        If Mid$(sText, 3, 1) = ":" Then
            pvGetDateKind = LNG_DATE_KIND_TIME
        End If
    End Select
End Function

Private Function pvIsDateText(sText As String, ByVal lKind As Long) As Boolean
    If lKind = LNG_DATE_KIND_DATE Then
        pvIsDateText = IsDate(sText)
    Else
        pvIsDateText = True
    End If
End Function

'--- CDate raises for date text it refuses
Private Function pvGetDateTextValue(sText As String, ByVal lKind As Long) As Double
    If lKind = LNG_DATE_KIND_DATE Then
        pvGetDateTextValue = CDate(sText)
    Else
        pvGetDateTextValue = (pvGetTwoDigits(sText, 1) * 3600# + pvGetTwoDigits(sText, 4) * 60# + pvGetTwoDigits(sText, 7)) / 86400#
    End If
End Function

Private Function pvGetTwoDigits(sText As String, ByVal lPos As Long) As Long
    pvGetTwoDigits = (AscW(Mid$(sText, lPos, 1)) - 48) * 10 + AscW(Mid$(sText, lPos + 1, 1)) - 48
End Function

'--- sqlite3_value_double, date text as its Date value for the functions of RC6 that read it so
Private Function pvGetDouble(ByVal hValue As LongPtr, Optional ByVal DateText As Boolean) As Double
    Dim sText           As String
    Dim lKind           As Long

    If DateText And stub_sqlite3_value_type(hValue) = SQLITE_TEXT Then
        sText = pvGetText(hValue)
        lKind = pvGetDateKind(sText)
    End If
    If lKind <> LNG_DATE_KIND_NONE Then
        pvGetDouble = pvGetDateTextValue(sText, lKind)
    Else
        pvGetDouble = stub_sqlite3_value_double(hValue)
    End If
End Function

'--- the value as VB's date functions get it from RC6, NULL as Empty
Private Function pvGetVariant(ByVal hValue As LongPtr) As Variant
    Select Case stub_sqlite3_value_type(hValue)
    Case SQLITE_INTEGER, SQLITE_FLOAT
        pvGetVariant = stub_sqlite3_value_double(hValue)
    Case SQLITE_NULL
        pvGetVariant = Empty
    Case Else
        pvGetVariant = pvGetText(hValue)
    End Select
End Function

'--- up to the first NUL as RC6 reads it, numbers and blobs as their text
Private Function pvGetText(ByVal hValue As LongPtr) As String
    pvGetText = ToString(stub_sqlite3_value_text16(hValue))
End Function

Private Sub pvResultText(ByVal hContext As LongPtr, sText As String)
    Dim sEmpty          As String

    If LenB(sText) = 0 Then
        '--- a NULL text pointer would be an SQL NULL
        sEmpty = vbNullChar
        stub_sqlite3_result_text16 hContext, StrPtr(sEmpty), 0, SQLITE_TRANSIENT
    Else
        stub_sqlite3_result_text16 hContext, StrPtr(sText), LenB(sText), SQLITE_TRANSIENT
    End If
End Sub

Private Sub pvResultError(ByVal hContext As LongPtr, sText As String)
    stub_sqlite3_result_error16 hContext, StrPtr(sText), LenB(sText)
End Sub

'--- first/last(value, sortkey): value as REAL at the lowest/highest key, the earliest row of equal keys, NULL keys as 0
Private Sub pvAggregateStep(ByVal hContext As LongPtr, ByVal lArgCount As Long, ByVal lArgsPtr As LongPtr)
    Dim bLast           As Boolean
    Dim lStatePtr       As LongPtr
    Dim dblKey          As Double
    Dim dblStored       As Double
    Dim dblValue        As Double

    On Error GoTo EH
    bLast = (stub_sqlite3_user_data(hContext) = ucsRfnLast)
    If lArgCount <> 2 Then
        pvResultError hContext, IIf(bLast, "Last()", "First()") & STR_ERR_AGG_ARGS
        Exit Sub
    End If
    lStatePtr = stub_sqlite3_aggregate_context(hContext, LNG_AGG_SIZE)
    If lStatePtr = NULL_PTR Then
        Exit Sub
    End If
    dblKey = stub_sqlite3_value_double(PeekPtr(lArgsPtr + PTR_SIZE))
    If PeekLong(lStatePtr) <> 0 Then
        Call CopyMemory(dblStored, ByVal lStatePtr + OFS_AGG_KEY, 8)
        If bLast Then
            If dblKey <= dblStored Then
                Exit Sub
            End If
        ElseIf dblKey >= dblStored Then
            Exit Sub
        End If
    End If
    dblValue = stub_sqlite3_value_double(PeekPtr(lArgsPtr))
    Call PokeLong(lStatePtr, 1)
    Call CopyMemory(ByVal lStatePtr + OFS_AGG_KEY, dblKey, 8)
    Call CopyMemory(ByVal lStatePtr + OFS_AGG_VALUE, dblValue, 8)
    Exit Sub
EH:
    pvResultError hContext, Err.Description
End Sub

Private Sub pvAggregateFinal(ByVal hContext As LongPtr)
    Dim lStatePtr       As LongPtr
    Dim dblValue        As Double

    On Error GoTo EH
    lStatePtr = stub_sqlite3_aggregate_context(hContext, 0)
    If lStatePtr = NULL_PTR Then
        stub_sqlite3_result_null hContext
    ElseIf PeekLong(lStatePtr) = 0 Then
        stub_sqlite3_result_null hContext
    Else
        Call CopyMemory(dblValue, ByVal lStatePtr + OFS_AGG_VALUE, 8)
        stub_sqlite3_result_double hContext, dblValue
    End If
    Exit Sub
EH:
    pvResultError hContext, Err.Description
End Sub

'--- NOCASE of RC6: both strings through CharLowerBuffW, UTF-16 code units compared as signed 16-bit, the shorter prefix first
Private Function pvNoCaseCompare(ByVal lUtf8 As LongPtr, ByVal lSize1 As Long, ByVal lPtr1 As LongPtr, ByVal lSize2 As Long, ByVal lPtr2 As LongPtr) As Long
    Dim lCount1         As Long
    Dim lCount2         As Long
    Dim lIdx            As Long

    On Error GoTo EH
    lCount1 = pvLoadLowered(m_aFirstText, m_lFirstCapacity, lPtr1, lSize1, lUtf8 <> 0)
    lCount2 = pvLoadLowered(m_aSecondText, m_lSecondCapacity, lPtr2, lSize2, lUtf8 <> 0)
    For lIdx = 0 To IIf(lCount1 < lCount2, lCount1, lCount2) - 1
        If m_aFirstText(lIdx) <> m_aSecondText(lIdx) Then
            pvNoCaseCompare = IIf(m_aFirstText(lIdx) < m_aSecondText(lIdx), -1, 1)
            Exit Function
        End If
    Next
    pvNoCaseCompare = Sgn(lCount1 - lCount2)
EH:
End Function

Private Function pvLoadLowered(aText() As Integer, lCapacity As Long, ByVal lPtr As LongPtr, ByVal lSize As Long, ByVal bUtf8 As Boolean) As Long
    '--- code pages
    Const CP_UTF8                               As Long = 65001

    If lSize <= 0 Then
        Exit Function
    End If
    If bUtf8 Then
        pvLoadLowered = MultiByteToWideChar(CP_UTF8, 0, ByVal lPtr, lSize, ByVal 0&, 0)
    Else
        pvLoadLowered = lSize \ 2
    End If
    If pvLoadLowered = 0 Then
        Exit Function
    End If
    If lCapacity < pvLoadLowered Then
        lCapacity = 2 * pvLoadLowered + 64
        ReDim aText(0 To lCapacity - 1) As Integer
    End If
    If bUtf8 Then
        Call MultiByteToWideChar(CP_UTF8, 0, ByVal lPtr, lSize, aText(0), pvLoadLowered)
    Else
        Call CopyMemory(aText(0), ByVal lPtr, 2 * pvLoadLowered)
    End If
    Call CharLowerBuff(VarPtr(aText(0)), pvLoadLowered)
End Function

'--- Latin/Latin_NoCase of RC6: CompareStringW of the invariant locale with the flags in lFlags
Private Function pvLatinCompare(ByVal lFlags As LongPtr, ByVal lSize1 As Long, ByVal lPtr1 As LongPtr, ByVal lSize2 As Long, ByVal lPtr2 As LongPtr) As Long
    '--- locales
    Const LOCALE_INVARIANT                      As Long = &H7F
    Dim lResult         As Long

    On Error GoTo EH
    lResult = CompareString(LOCALE_INVARIANT, CLng(lFlags), lPtr1, lSize1 \ 2, lPtr2, lSize2 \ 2)
    If lResult <> 0 Then
        pvLatinCompare = lResult - 2
    End If
EH:
End Function
