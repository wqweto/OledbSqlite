VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cOsqAccessors"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=========================================================================
'
' OledbSqlite
' IAccessor implementation shared by commands and rowsets
'
' An accessor handle is the 1-based index of an entry with a copy of the
' consumer's DBBINDING array, the accessor flags, cbRowSize and a reference
' count (AddRefAccessor/ReleaseAccessor). CreateAccessor checks every
' binding against the column types of the owner (ordinal, parts, a
' conversion IDataConvert can do) and reports a DBBINDSTATUS per binding.
' Pass-by-ref accessors are refused, parameter accessors only exist on
' commands.
'
' pObject is copied for DBTYPE_IUNKNOWN bindings only: ADO leaves it
' uninitialized for the other types. Such bindings on text and binary
' columns read the value as a storage object (cOsqStream).
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "cOsqAccessors"

'=========================================================================
' API
'=========================================================================


'=========================================================================
' Constants and member variables
'=========================================================================

Private Const DBPART_ALL                As Long = DBPART_VALUE Or DBPART_LENGTH Or DBPART_STATUS
Private Const DBTYPE_MODIFIERS          As Long = DBTYPE_BYREF Or DBTYPE_ARRAY Or DBTYPE_VECTOR

Private Type UcsOsqAccessor
    RefCount                    As Long
    Flags                       As Long
    Count                       As Long
    Bindings()                  As DBBINDING
    Objects()                   As DBOBJECT
    RowSize                     As LongPtr
End Type

Private m_aAccessors()              As UcsOsqAccessor
Private m_lCount                    As Long
Private m_lBindingSize              As Long

'=========================================================================
' Error management
'=========================================================================

Private Function ComError(sFunction As String) As Long
    ComError = PopComError(PushError, STR_MODULE_NAME, sFunction)
End Function

'=========================================================================
' Properties
'=========================================================================

Friend Property Get frBindingCount(ByVal hAccessor As LongPtr) As Long
    frBindingCount = m_aAccessors(hAccessor - 1).Count
End Property

Friend Property Get frRowSize(ByVal hAccessor As LongPtr) As LongPtr
    frRowSize = m_aAccessors(hAccessor - 1).RowSize
End Property

Friend Property Get frFlags(ByVal hAccessor As LongPtr) As Long
    frFlags = m_aAccessors(hAccessor - 1).Flags
End Property

'=========================================================================
' Methods
'=========================================================================

Friend Function frIsValid(ByVal hAccessor As LongPtr) As Boolean
    If hAccessor > 0 And hAccessor <= m_lCount Then
        frIsValid = (m_aAccessors(hAccessor - 1).RefCount > 0)
    End If
End Function

Friend Sub frGetBinding(ByVal hAccessor As LongPtr, ByVal lIdx As Long, uBinding As DBBINDING)
    uBinding = m_aAccessors(hAccessor - 1).Bindings(lIdx)
End Sub

Friend Function frGetObjectIid(ByVal hAccessor As LongPtr, ByVal lIdx As Long) As VBGUID
    frGetObjectIid = m_aAccessors(hAccessor - 1).Objects(lIdx).iid
End Function

Friend Function frCreateAccessor( _
            ByVal lFlags As Long, _
            ByVal lBindCount As Long, _
            ByVal lBindingsPtr As LongPtr, _
            ByVal lRowSize As LongPtr, _
            ByVal lAccessorPtr As LongPtr, _
            ByVal lStatusPtr As LongPtr, _
            aColumnTypes() As Long, _
            ByVal bHasBookmark As Boolean, _
            ByVal bIsCommand As Boolean) As Long
    Const FUNC_NAME     As String = "frCreateAccessor"
    Dim uAccessor       As UcsOsqAccessor
    Dim lIdx            As Long
    Dim lStatus         As Long
    Dim lBad            As Long

    On Error GoTo EH
    If lAccessorPtr = NULL_PTR Or (lBindCount <> 0 And lBindingsPtr = NULL_PTR) Then
        frCreateAccessor = E_INVALIDARG
        Exit Function
    End If
    Call PokePtr(lAccessorPtr, NULL_PTR)
    If (lFlags And DBACCESSOR_PASSBYREF) <> 0 Then
        frCreateAccessor = DB_E_BYREFACCESSORNOTSUPPORTED
        Exit Function
    End If
    If (lFlags And (DBACCESSOR_ROWDATA Or DBACCESSOR_PARAMETERDATA)) = 0 Or (lFlags And Not (DBACCESSOR_ROWDATA Or DBACCESSOR_PARAMETERDATA Or DBACCESSOR_OPTIMIZED)) <> 0 Then
        frCreateAccessor = DB_E_BADACCESSORFLAGS
        Exit Function
    End If
    If (lFlags And DBACCESSOR_PARAMETERDATA) <> 0 And Not bIsCommand Then
        frCreateAccessor = DB_E_BADACCESSORFLAGS
        Exit Function
    End If
    If lBindCount = 0 And (lFlags And DBACCESSOR_PARAMETERDATA) <> 0 Then
        frCreateAccessor = DB_E_NULLACCESSORNOTSUPPORTED
        Exit Function
    End If
    uAccessor.RefCount = 1
    uAccessor.Flags = lFlags
    uAccessor.Count = lBindCount
    uAccessor.RowSize = lRowSize
    If lBindCount > 0 Then
        ReDim uAccessor.Bindings(0 To lBindCount - 1) As DBBINDING
        ReDim uAccessor.Objects(0 To lBindCount - 1) As DBOBJECT
        For lIdx = 0 To lBindCount - 1
            Call ApiCopyMemory(VarPtr(uAccessor.Bindings(lIdx)), lBindingsPtr + lIdx * m_lBindingSize, m_lBindingSize)
            With uAccessor.Bindings(lIdx)
                '--- pObject is garbage for anything but DBTYPE_IUNKNOWN (ADO leaves it uninitialized)
                If (.wType And Not DBTYPE_BYREF) <> DBTYPE_IUNKNOWN Then
                    .pObject = 0
                ElseIf .pObject <> 0 Then
                    Call ApiCopyMemory(VarPtr(uAccessor.Objects(lIdx)), .pObject, LenB(uAccessor.Objects(lIdx)))
                End If
                .pTypeInfo = 0
            End With
            lStatus = pvValidateBinding(uAccessor.Bindings(lIdx), uAccessor.Objects(lIdx), lFlags, aColumnTypes, bHasBookmark, bIsCommand)
            If lStatus <> DBBINDSTATUS_OK Then
                lBad = lBad + 1
            End If
            If lStatusPtr <> NULL_PTR Then
                Call PokeLong(lStatusPtr + lIdx * 4, lStatus)
            End If
        Next
    End If
    If lBad > 0 Then
        frCreateAccessor = DB_E_ERRORSOCCURRED
        Exit Function
    End If
    If m_lCount > UBound(m_aAccessors) Then
        ReDim Preserve m_aAccessors(0 To 2 * m_lCount) As UcsOsqAccessor
    End If
    m_aAccessors(m_lCount) = uAccessor
    m_lCount = m_lCount + 1
    Call PokePtr(lAccessorPtr, m_lCount)
    Exit Function
EH:
    frCreateAccessor = ComError(FUNC_NAME)
End Function

Friend Function frAddRefAccessor(ByVal hAccessor As LongPtr, ByVal lRefCountPtr As LongPtr) As Long
    If Not frIsValid(hAccessor) Then
        frAddRefAccessor = DB_E_BADACCESSORHANDLE
        Exit Function
    End If
    With m_aAccessors(hAccessor - 1)
        .RefCount = .RefCount + 1
        If lRefCountPtr <> NULL_PTR Then
            Call PokeLong(lRefCountPtr, .RefCount)
        End If
    End With
End Function

Friend Function frReleaseAccessor(ByVal hAccessor As LongPtr, ByVal lRefCountPtr As LongPtr) As Long
    If Not frIsValid(hAccessor) Then
        frReleaseAccessor = DB_E_BADACCESSORHANDLE
        Exit Function
    End If
    With m_aAccessors(hAccessor - 1)
        .RefCount = .RefCount - 1
        If lRefCountPtr <> NULL_PTR Then
            Call PokeLong(lRefCountPtr, .RefCount)
        End If
        If .RefCount = 0 Then
            Erase .Bindings
            Erase .Objects
        End If
    End With
End Function

Friend Function frGetBindings(ByVal hAccessor As LongPtr, ByVal lFlagsPtr As LongPtr, ByVal lCountPtr As LongPtr, ByVal lBindingsPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetBindings"
    Dim lOutPtr         As LongPtr
    Dim lIdx            As Long
    Dim uBinding        As DBBINDING
    Dim lObjectSize     As Long

    On Error GoTo EH
    If lFlagsPtr = NULL_PTR Or lCountPtr = NULL_PTR Or lBindingsPtr = NULL_PTR Then
        frGetBindings = E_INVALIDARG
        Exit Function
    End If
    Call PokeLong(lFlagsPtr, DBACCESSOR_INVALID)
    Call PokePtr(lCountPtr, NULL_PTR)
    Call PokePtr(lBindingsPtr, NULL_PTR)
    If Not frIsValid(hAccessor) Then
        frGetBindings = DB_E_BADACCESSORHANDLE
        Exit Function
    End If
    With m_aAccessors(hAccessor - 1)
        If .Count > 0 Then
            lObjectSize = LenB(.Objects(0))
            lOutPtr = AllocMem(.Count * m_lBindingSize)
            For lIdx = 0 To .Count - 1
                uBinding = .Bindings(lIdx)
                If uBinding.pObject <> 0 Then
                    uBinding.pObject = AllocMem(lObjectSize)
                    Call ApiCopyMemory(uBinding.pObject, VarPtr(.Objects(lIdx)), lObjectSize)
                End If
                Call ApiCopyMemory(lOutPtr + lIdx * m_lBindingSize, VarPtr(uBinding), m_lBindingSize)
            Next
        End If
        Call PokeLong(lFlagsPtr, .Flags)
        Call PokePtr(lCountPtr, .Count)
        Call PokePtr(lBindingsPtr, lOutPtr)
    End With
    Exit Function
EH:
    frGetBindings = ComError(FUNC_NAME)
End Function

Private Function pvValidateBinding(uBinding As DBBINDING, uObject As DBOBJECT, ByVal lFlags As Long, aColumnTypes() As Long, ByVal bHasBookmark As Boolean, ByVal bIsCommand As Boolean) As Long
    Dim lType           As Long
    Dim lColumnType     As Long

    With uBinding
        If (.dwPart And DBPART_ALL) = 0 Or (.dwPart And Not DBPART_ALL) <> 0 Then
            pvValidateBinding = DBBINDSTATUS_BADBINDINFO
            Exit Function
        End If
        If .pBindExt <> 0 Then
            pvValidateBinding = DBBINDSTATUS_BADBINDINFO
            Exit Function
        End If
        lType = .wType And &HFFFF&
        If (lType And (DBTYPE_ARRAY Or DBTYPE_VECTOR)) <> 0 Or (lType And Not DBTYPE_MODIFIERS) = DBTYPE_EMPTY Or (lType And Not DBTYPE_MODIFIERS) = DBTYPE_NULL Then
            pvValidateBinding = DBBINDSTATUS_BADBINDINFO
            Exit Function
        End If
        If (lFlags And DBACCESSOR_PARAMETERDATA) <> 0 Or bIsCommand Then
            Exit Function
        End If
        '--- row data on a rowset: the ordinal must exist and the conversion be possible
        If .iOrdinal = 0 And Not bHasBookmark Then
            pvValidateBinding = DBBINDSTATUS_BADORDINAL
            Exit Function
        End If
        If .iOrdinal > UBound(aColumnTypes) Or .iOrdinal < 0 Then
            pvValidateBinding = DBBINDSTATUS_BADORDINAL
            Exit Function
        End If
        '--- text and binary columns can be read as a storage object through ISequentialStream
        lColumnType = aColumnTypes(.iOrdinal)
        If lType = DBTYPE_IUNKNOWN And (lColumnType = DBTYPE_WSTR Or lColumnType = DBTYPE_BYTES) Then
            If .pObject <> 0 Then
                If Not IsEqualGuid(uObject.iid, GuidFromString(STR_IID_ISequentialStream)) And Not IsEqualGuid(uObject.iid, GuidFromString(STR_IID_IUnknown)) Then
                    pvValidateBinding = DBBINDSTATUS_NOINTERFACE
                End If
            End If
            Exit Function
        End If
        If CanConvertType(lColumnType, lType, DBCONVERTFLAGS_COLUMN) <> S_OK Then
            pvValidateBinding = DBBINDSTATUS_UNSUPPORTEDCONVERSION
            Exit Function
        End If
    End With
End Function

'=========================================================================
' Base class events
'=========================================================================

Private Sub Class_Initialize()
    Dim uBinding        As DBBINDING

    ReDim m_aAccessors(0 To 7) As UcsOsqAccessor
    m_lBindingSize = LenB(uBinding)
End Sub
