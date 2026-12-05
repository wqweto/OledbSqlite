Attribute VB_Name = "mdTestRunner"
'=========================================================================
'
' OledbSqlite tests
' Minimal test engine: assertions and log file (run-tests.ps1 parses the summary)
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "mdTestRunner"

'=========================================================================
' Constants and member variables
'=========================================================================

Private m_sLogFile                  As String
Private m_sCurrent                  As String
Private m_lTests                    As Long
Private m_lFailed                   As Long
Private m_bCurrentFailed            As Boolean
Private m_dblStart                  As Double

'=========================================================================
' Functions
'=========================================================================

Public Sub TestInit(sLogFile As String)
    m_sLogFile = sLogFile
    If LenB(Dir$(sLogFile)) <> 0 Then
        Kill sLogFile
    End If
    TestLog "OledbSqlite tests " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
End Sub

Public Sub TestBegin(sName As String)
    pvEndCurrent
    m_sCurrent = sName
    m_bCurrentFailed = False
    m_lTests = m_lTests + 1
    m_dblStart = Timer
    TestLog "[ RUN  ] " & sName
End Sub

Public Sub TestLog(sText As String)
    Dim nFile           As Integer

    Debug.Print sText
    nFile = FreeFile
    Open m_sLogFile For Append As #nFile
    Print #nFile, sText
    Close #nFile
End Sub

Public Sub TestFail(sMessage As String)
    If Not m_bCurrentFailed Then
        m_bCurrentFailed = True
        m_lFailed = m_lFailed + 1
    End If
    TestLog "  FAIL: " & sMessage
End Sub

Public Sub TestError(sWhere As String)
    TestFail sWhere & ": error &H" & Hex$(Err.Number) & " " & Err.Description & " [" & Replace(Err.Source, vbCrLf, " <- ") & "]"
End Sub

Public Function AssertTrue(ByVal bCondition As Boolean, sMessage As String) As Boolean
    If Not bCondition Then
        TestFail sMessage
    End If
    AssertTrue = bCondition
End Function

Public Function AssertEqual(vExpected As Variant, vActual As Variant, sMessage As String) As Boolean
    If IsNull(vExpected) Or IsNull(vActual) Then
        AssertEqual = (IsNull(vExpected) And IsNull(vActual))
    ElseIf VarType(vExpected) = vbString Or VarType(vActual) = vbString Then
        AssertEqual = (CStr(vExpected) = CStr(vActual))
    Else
        AssertEqual = (vExpected = vActual)
    End If
    If Not AssertEqual Then
        TestFail sMessage & ": expected <" & pvToText(vExpected) & "> but was <" & pvToText(vActual) & ">"
    End If
End Function

Public Sub TestFinish()
    pvEndCurrent
    TestLog "Tests: " & m_lTests & ", failed: " & m_lFailed
End Sub

Private Sub pvEndCurrent()
    If LenB(m_sCurrent) = 0 Then
        Exit Sub
    End If
    TestLog IIf(m_bCurrentFailed, "[ FAIL ] ", "[  OK  ] ") & m_sCurrent & " (" & Format$(Timer - m_dblStart, "0.000") & "s)"
    m_sCurrent = vbNullString
End Sub

Private Function pvToText(vValue As Variant) As String
    If IsNull(vValue) Then
        pvToText = "Null"
    ElseIf IsEmpty(vValue) Then
        pvToText = "Empty"
    ElseIf IsObject(vValue) Then
        pvToText = "Object"
    ElseIf IsArray(vValue) Then
        pvToText = "Array"
    Else
        pvToText = CStr(vValue) & " (" & TypeName(vValue) & ")"
    End If
End Function
