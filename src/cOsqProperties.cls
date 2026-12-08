VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cOsqProperties"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=========================================================================
'
' OledbSqlite
' Property catalog of one provider object and the OLE DB marshaling of
' GetProperties, SetProperties and GetPropertyInfo
'
' mdOsqProps fills the catalog with the supported sets, their properties,
' types, defaults and flags. The values live in one array, sets are found
' by GUID and properties by ID. Requests for the special ALL sets return
' every set the object exposes at the moment (by a mask, e.g. DATASOURCE
' sets only after Initialize), a provider-specific set after the standard
' one of its group. frFix pins a property to the value the
' object really has and makes it read-only, so a request for another
' value fails.
' Results go into CoTaskMem arrays the consumer frees, the descriptions of
' GetPropertyInfo into one buffer.
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "cOsqProperties"

'=========================================================================
' Constants and member variables
'=========================================================================

Private Type UcsOsqProp
    PropSet                     As UcsOsqPropSet
    ID                          As Long
    Vt                          As Integer
    Flags                       As Long
    Value                       As Variant
    Default                     As Variant
    Description                 As String
End Type

Private m_aProps()                  As UcsOsqProp
Private m_lCount                    As Long
Private m_lPropSize                 As Long
Private m_lPropStatusOffset         As Long
Private m_lPropValueOffset          As Long
Private m_lPropSetSize              As Long
Private m_lInfoSize                 As Long
Private m_lInfoSetSize              As Long
Private m_lIdSetSize                As Long

'=========================================================================
' Error management
'=========================================================================

Private Function ComError(sFunction As String) As Long
    ComError = PopComError(PushError, STR_MODULE_NAME, sFunction)
End Function

'=========================================================================
' Properties
'=========================================================================

Friend Property Get frValue(ByVal eSet As UcsOsqPropSet, ByVal lID As Long) As Variant
    Dim lIdx            As Long

    lIdx = pvFind(eSet, lID)
    If lIdx >= 0 Then
        frValue = m_aProps(lIdx).Value
    End If
End Property

Friend Property Let frValue(ByVal eSet As UcsOsqPropSet, ByVal lID As Long, vValue As Variant)
    Dim lIdx            As Long

    lIdx = pvFind(eSet, lID)
    If lIdx >= 0 Then
        m_aProps(lIdx).Value = vValue
    End If
End Property

Friend Property Get frCount() As Long
    frCount = m_lCount
End Property

'=========================================================================
' Methods
'=========================================================================

Friend Sub frAdd(ByVal eSet As UcsOsqPropSet, ByVal lID As Long, ByVal nVt As Integer, ByVal lFlags As Long, vDefault As Variant, sDescription As String)
    If m_lCount > UBound(m_aProps) Then
        ReDim Preserve m_aProps(0 To 2 * m_lCount) As UcsOsqProp
    End If
    With m_aProps(m_lCount)
        .PropSet = eSet
        .ID = lID
        .Vt = nVt
        .Flags = lFlags Or GetPropSetFlags(eSet)
        .Value = vDefault
        .Default = vDefault
        .Description = sDescription
    End With
    m_lCount = m_lCount + 1
End Sub

Friend Function frIsSupported(ByVal eSet As UcsOsqPropSet, ByVal lID As Long) As Boolean
    frIsSupported = (pvFind(eSet, lID) >= 0)
End Function

'--- pins a property to the value the object really has, consumer requests for another value fail
Friend Sub frFix(ByVal eSet As UcsOsqPropSet, ByVal lID As Long, vValue As Variant)
    Dim lIdx            As Long

    lIdx = pvFind(eSet, lID)
    If lIdx >= 0 Then
        With m_aProps(lIdx)
            .Value = vValue
            .Flags = .Flags And Not DBPROPFLAGS_WRITE
        End With
    End If
End Sub

Friend Function frGetProperties( _
            ByVal lIdSetCount As Long, _
            ByVal lIdSetsPtr As LongPtr, _
            ByVal lSetCountPtr As LongPtr, _
            ByVal lSetsPtr As LongPtr, _
            ByVal SetMask As Long) As Long
    Const FUNC_NAME     As String = "frGetProperties"
    Dim lIdx            As Long
    Dim uIdSet          As DBPROPIDSET
    Dim lOutCount       As Long
    Dim lOutPtr         As LongPtr
    Dim lGood           As Long
    Dim lBad            As Long
    Dim eSet            As UcsOsqPropSet

    On Error GoTo EH
    If lSetCountPtr = NULL_PTR Or lSetsPtr = NULL_PTR Then
        frGetProperties = E_INVALIDARG
        Exit Function
    End If
    Call PokeLong(lSetCountPtr, 0)
    Call PokePtr(lSetsPtr, NULL_PTR)
    If pvValidateIdSets(lIdSetCount, lIdSetsPtr) <> S_OK Then
        frGetProperties = E_INVALIDARG
        Exit Function
    End If
    '--- every property of every supported set or only the requested ones
    If lIdSetCount = 0 Then
        For eSet = 0 To [_ucsPsMax]
            If pvIsInMask(SetMask, eSet) And pvCountSet(eSet) > 0 Then
                lOutCount = lOutCount + 1
            End If
        Next
        If lOutCount > 0 Then
            lOutPtr = AllocMem(lOutCount * m_lPropSetSize)
            For eSet = 0 To [_ucsPsMax]
                If pvIsInMask(SetMask, eSet) And pvCountSet(eSet) > 0 Then
                    pvFillPropSet lOutPtr + lIdx * m_lPropSetSize, eSet, GetPropSetGuid(eSet), 0, 0, lGood, lBad
                    lIdx = lIdx + 1
                End If
            Next
        End If
    Else
        lOutCount = lIdSetCount
        lOutPtr = AllocMem(lOutCount * m_lPropSetSize)
        For lIdx = 0 To lIdSetCount - 1
            Call CopyMemory(uIdSet, ByVal lIdSetsPtr + lIdx * m_lIdSetSize, m_lIdSetSize)
            eSet = FindPropSet(uIdSet.guidPropertySet)
            If eSet >= 0 Then
                If Not pvIsInMask(SetMask, eSet) Then
                    eSet = -1
                End If
            End If
            pvFillPropSet lOutPtr + lIdx * m_lPropSetSize, eSet, uIdSet.guidPropertySet, uIdSet.cPropertyIDs, uIdSet.rgPropertyIDs, lGood, lBad
        Next
    End If
    Call PokeLong(lSetCountPtr, lOutCount)
    Call PokePtr(lSetsPtr, lOutPtr)
    frGetProperties = pvGetResult(lGood, lBad)
    Exit Function
EH:
    frGetProperties = ComError(FUNC_NAME)
End Function

Friend Function frSetProperties( _
            ByVal lSetCount As Long, _
            ByVal lSetsPtr As LongPtr, _
            ByVal SetMask As Long, _
            Optional ByVal ReadOnlyMask As Long, _
            Optional RequiredFailed As Long) As Long
    Const FUNC_NAME     As String = "frSetProperties"
    Dim lIdx            As Long
    Dim uSet            As DBPROPSET
    Dim lJdx            As Long
    Dim eSet            As UcsOsqPropSet
    Dim lPropPtr        As LongPtr
    Dim uProp           As DBPROP
    Dim lStatus         As Long
    Dim vTrace          As Variant
    Dim lGood           As Long
    Dim lBad            As Long

    On Error GoTo EH
    If lSetCount = 0 Then
        frSetProperties = S_OK
        Exit Function
    End If
    If lSetsPtr = NULL_PTR Then
        frSetProperties = E_INVALIDARG
        Exit Function
    End If
    For lIdx = 0 To lSetCount - 1
        Call CopyMemory(uSet, ByVal lSetsPtr + lIdx * m_lPropSetSize, m_lPropSetSize)
        If uSet.cProperties <> 0 And uSet.rgProperties = 0 Then
            frSetProperties = E_INVALIDARG
            Exit Function
        End If
    Next
    For lIdx = 0 To lSetCount - 1
        Call CopyMemory(uSet, ByVal lSetsPtr + lIdx * m_lPropSetSize, m_lPropSetSize)
        eSet = FindPropSet(uSet.guidPropertySet)
        If eSet >= 0 Then
            If Not pvIsInMask(SetMask, eSet) Then
                eSet = -1
            End If
        End If
        For lJdx = 0 To uSet.cProperties - 1
            lPropPtr = uSet.rgProperties + lJdx * m_lPropSize
            Call CopyMemory(uProp, ByVal lPropPtr, m_lPropSize)
            lStatus = pvSetProp(eSet, uProp, lPropPtr + m_lPropValueOffset, ReadOnlyMask)
            Call PokeLong(lPropPtr + m_lPropStatusOffset, lStatus)
            If TraceEnabled() Then
                Call VariantCopy(vTrace, ByVal lPropPtr + m_lPropValueOffset)
                If VarType(vTrace) = vbString Then
                    vTrace = MaskConnStrOption(CStr(vTrace), STR_PASSWORD_KEYS)
                End If
                TraceLog "    SetProperty " & GetPropSetName(uSet.guidPropertySet) & "." & uProp.dwPropertyID & "=" & vTrace & IIf(uProp.dwOptions = DBPROPOPTIONS_OPTIONAL, " (opt)", vbNullString) & " -> status " & lStatus
            End If
            If lStatus = DBPROPSTATUS_OK Then
                lGood = lGood + 1
            Else
                lBad = lBad + 1
                If uProp.dwOptions <> DBPROPOPTIONS_OPTIONAL Then
                    RequiredFailed = RequiredFailed + 1
                End If
            End If
        Next
    Next
    frSetProperties = pvGetResult(lGood, lBad)
    Exit Function
EH:
    frSetProperties = ComError(FUNC_NAME)
End Function

Friend Function frGetPropertyInfo( _
            ByVal lIdSetCount As Long, _
            ByVal lIdSetsPtr As LongPtr, _
            ByVal lInfoSetCountPtr As LongPtr, _
            ByVal lInfoSetsPtr As LongPtr, _
            ByVal lDescBufferPtr As LongPtr, _
            ByVal SetMask As Long) As Long
    Const FUNC_NAME     As String = "frGetPropertyInfo"
    Dim lIdx            As Long
    Dim aOffset()       As Long
    Dim lSize           As Long
    Dim lDescPtr        As LongPtr
    Dim lOutCount       As Long
    Dim lOutPtr         As LongPtr
    Dim uIdSet          As DBPROPIDSET
    Dim eSet            As UcsOsqPropSet
    Dim lGood           As Long
    Dim lBad            As Long
    Dim eGroupSet       As UcsOsqPropSet

    On Error GoTo EH
    If lInfoSetCountPtr = NULL_PTR Or lInfoSetsPtr = NULL_PTR Then
        frGetPropertyInfo = E_INVALIDARG
        Exit Function
    End If
    Call PokeLong(lInfoSetCountPtr, 0)
    Call PokePtr(lInfoSetsPtr, NULL_PTR)
    If lDescBufferPtr <> NULL_PTR Then
        Call PokePtr(lDescBufferPtr, NULL_PTR)
    End If
    If pvValidateIdSets(lIdSetCount, lIdSetsPtr) <> S_OK Then
        frGetPropertyInfo = E_INVALIDARG
        Exit Function
    End If
    '--- one buffer with the descriptions of the whole catalog
    If lDescBufferPtr <> NULL_PTR And m_lCount > 0 Then
        ReDim aOffset(0 To m_lCount - 1) As Long
        For lIdx = 0 To m_lCount - 1
            aOffset(lIdx) = lSize
            lSize = lSize + (Len(m_aProps(lIdx).Description) + 1) * 2
        Next
        lDescPtr = AllocMem(lSize)
        For lIdx = 0 To m_lCount - 1
            Call CopyMemory(ByVal lDescPtr + aOffset(lIdx), ByVal StrPtr(m_aProps(lIdx).Description), Len(m_aProps(lIdx).Description) * 2)
        Next
    End If
    '--- every supported set or the requested ones (incl. the special ALL sets)
    If lIdSetCount = 0 Then
        For eSet = 0 To [_ucsPsMax]
            If pvIsInMask(SetMask, eSet) And pvCountSet(eSet) > 0 Then
                lOutCount = lOutCount + 1
            End If
        Next
        If lOutCount > 0 Then
            lOutPtr = AllocMem(lOutCount * m_lInfoSetSize)
            lIdx = 0
            For eSet = 0 To [_ucsPsMax]
                If pvIsInMask(SetMask, eSet) And pvCountSet(eSet) > 0 Then
                    pvFillInfoSet lOutPtr + lIdx * m_lInfoSetSize, eSet, GetPropSetGuid(eSet), 0, 0, lDescPtr, aOffset, lGood, lBad
                    lIdx = lIdx + 1
                End If
            Next
        End If
    Else
        For lIdx = 0 To lIdSetCount - 1
            Call CopyMemory(uIdSet, ByVal lIdSetsPtr + lIdx * m_lIdSetSize, m_lIdSetSize)
            lOutCount = lOutCount + 1 + pvCountGroupExtra(uIdSet.guidPropertySet, SetMask)
        Next
        lOutPtr = AllocMem(lOutCount * m_lInfoSetSize)
        lOutCount = 0
        For lIdx = 0 To lIdSetCount - 1
            Call CopyMemory(uIdSet, ByVal lIdSetsPtr + lIdx * m_lIdSetSize, m_lIdSetSize)
            eSet = FindPropSet(uIdSet.guidPropertySet, AllSets:=True)
            If eSet >= 0 Then
                pvFillInfoSet lOutPtr + lOutCount * m_lInfoSetSize, eSet, GetPropSetGuid(eSet), 0, 0, lDescPtr, aOffset, lGood, lBad
                '--- provider-specific sets of the group follow the standard one
                For eGroupSet = eSet + 1 To [_ucsPsMax]
                    If pvIsGroupExtra(uIdSet.guidPropertySet, eGroupSet, SetMask) Then
                        lOutCount = lOutCount + 1
                        pvFillInfoSet lOutPtr + lOutCount * m_lInfoSetSize, eGroupSet, GetPropSetGuid(eGroupSet), 0, 0, lDescPtr, aOffset, lGood, lBad
                    End If
                Next
            Else
                eSet = FindPropSet(uIdSet.guidPropertySet)
                If eSet >= 0 Then
                    If Not pvIsInMask(SetMask, eSet) Then
                        eSet = -1
                    End If
                End If
                pvFillInfoSet lOutPtr + lOutCount * m_lInfoSetSize, eSet, uIdSet.guidPropertySet, uIdSet.cPropertyIDs, uIdSet.rgPropertyIDs, lDescPtr, aOffset, lGood, lBad
            End If
            lOutCount = lOutCount + 1
        Next
    End If
    Call PokeLong(lInfoSetCountPtr, lOutCount)
    Call PokePtr(lInfoSetsPtr, lOutPtr)
    If lDescBufferPtr <> NULL_PTR Then
        Call PokePtr(lDescBufferPtr, lDescPtr)
    End If
    frGetPropertyInfo = pvGetResult(lGood, lBad)
    Exit Function
EH:
    frGetPropertyInfo = ComError(FUNC_NAME)
End Function

Private Function pvFind(ByVal eSet As UcsOsqPropSet, ByVal lID As Long) As Long
    Dim lIdx            As Long

    For lIdx = 0 To m_lCount - 1
        If m_aProps(lIdx).ID = lID Then
            If m_aProps(lIdx).PropSet = eSet Then
                pvFind = lIdx
                Exit Function
            End If
        End If
    Next
    pvFind = -1
End Function

Private Function pvCountSet(ByVal eSet As UcsOsqPropSet) As Long
    Dim lIdx            As Long

    For lIdx = 0 To m_lCount - 1
        If m_aProps(lIdx).PropSet = eSet Then
            pvCountSet = pvCountSet + 1
        End If
    Next
End Function

'--- number of provider-specific sets uGuid (an ALL set) adds after its standard set
Private Function pvCountGroupExtra(uGuid As VBGUID, ByVal SetMask As Long) As Long
    Dim eSet            As UcsOsqPropSet

    For eSet = 0 To [_ucsPsMax]
        If pvIsGroupExtra(uGuid, eSet, SetMask) Then
            pvCountGroupExtra = pvCountGroupExtra + 1
        End If
    Next
End Function

Private Function pvIsGroupExtra(uGuid As VBGUID, ByVal eSet As UcsOsqPropSet, ByVal SetMask As Long) As Boolean
    If eSet = FindPropSet(uGuid, AllSets:=True) Then
        Exit Function
    End If
    If Not IsPropSetInGroup(uGuid, eSet) Then
        Exit Function
    End If
    pvIsGroupExtra = pvIsInMask(SetMask, eSet) And pvCountSet(eSet) > 0
End Function

Private Function pvIsInMask(ByVal SetMask As Long, ByVal eSet As UcsOsqPropSet) As Boolean
    pvIsInMask = (SetMask And CLng(2 ^ eSet)) <> 0
End Function

Private Function pvGetResult(ByVal lGood As Long, ByVal lBad As Long) As Long
    If lBad = 0 Then
        pvGetResult = S_OK
    ElseIf lGood = 0 Then
        pvGetResult = DB_E_ERRORSOCCURRED
    Else
        pvGetResult = DB_S_ERRORSOCCURRED
    End If
End Function

Private Function pvValidateIdSets(ByVal lIdSetCount As Long, ByVal lIdSetsPtr As LongPtr) As Long
    Dim lIdx            As Long
    Dim uIdSet          As DBPROPIDSET

    If lIdSetCount <> 0 And lIdSetsPtr = NULL_PTR Then
        pvValidateIdSets = E_INVALIDARG
        Exit Function
    End If
    For lIdx = 0 To lIdSetCount - 1
        Call CopyMemory(uIdSet, ByVal lIdSetsPtr + lIdx * m_lIdSetSize, m_lIdSetSize)
        If uIdSet.cPropertyIDs <> 0 And uIdSet.rgPropertyIDs = 0 Then
            pvValidateIdSets = E_INVALIDARG
            Exit Function
        End If
    Next
End Function

Private Sub pvFillPropSet( _
            ByVal lPtr As LongPtr, _
            ByVal eSet As UcsOsqPropSet, _
            uGuid As VBGUID, _
            ByVal lIdCount As Long, _
            ByVal lIdsPtr As LongPtr, _
            lGood As Long, _
            lBad As Long)
    Dim uSet            As DBPROPSET
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim lEntry          As Long
    Dim lID             As Long

    uSet.guidPropertySet = uGuid
    If lIdCount <> 0 Then
        lCount = lIdCount
    ElseIf eSet >= 0 Then
        lCount = pvCountSet(eSet)
    Else
        lBad = lBad + 1
    End If
    If lCount > 0 Then
        uSet.rgProperties = AllocMem(lCount * m_lPropSize)
        uSet.cProperties = lCount
    End If
    For lIdx = 0 To lCount - 1
        If lIdCount <> 0 Then
            lID = PeekLong(lIdsPtr + lIdx * 4)
            lEntry = -1
            If eSet >= 0 Then
                lEntry = pvFind(eSet, lID)
            End If
        Else
            lEntry = pvGetNthOfSet(eSet, lIdx)
            lID = m_aProps(lEntry).ID
        End If
        pvWriteProp uSet.rgProperties + lIdx * m_lPropSize, lID, lEntry
        If lEntry >= 0 Then
            lGood = lGood + 1
        Else
            lBad = lBad + 1
        End If
    Next
    Call CopyMemory(ByVal lPtr, uSet, m_lPropSetSize)
End Sub

Private Sub pvWriteProp(ByVal lPtr As LongPtr, ByVal lID As Long, ByVal lEntry As Long)
    Dim uProp           As DBPROP

    uProp.dwPropertyID = lID
    uProp.colid.eKind = DBKIND_GUID_PROPID
    If lEntry < 0 Then
        uProp.dwStatus = DBPROPSTATUS_NOTSUPPORTED
    End If
    Call CopyMemory(ByVal lPtr, uProp, m_lPropSize)
    If lEntry >= 0 Then
        Call VariantCopy(ByVal lPtr + m_lPropValueOffset, m_aProps(lEntry).Value)
    End If
End Sub

Private Function pvSetProp(ByVal eSet As UcsOsqPropSet, uProp As DBPROP, ByVal lValuePtr As LongPtr, ByVal lReadOnlyMask As Long) As Long
    Dim lEntry          As Long
    Dim vValue          As Variant

    If eSet < 0 Then
        pvSetProp = DBPROPSTATUS_NOTSUPPORTED
        Exit Function
    End If
    lEntry = pvFind(eSet, uProp.dwPropertyID)
    If lEntry < 0 Then
        pvSetProp = DBPROPSTATUS_NOTSUPPORTED
        Exit Function
    End If
    If uProp.dwOptions <> DBPROPOPTIONS_REQUIRED And uProp.dwOptions <> DBPROPOPTIONS_OPTIONAL Then
        pvSetProp = DBPROPSTATUS_BADOPTION
        Exit Function
    End If
    Call VariantCopy(vValue, ByVal lValuePtr)
    With m_aProps(lEntry)
        If IsEmpty(vValue) Then
            vValue = .Default
        ElseIf VarType(vValue) <> .Vt Then
            If VariantChangeType(vValue, vValue, 0, .Vt) < 0 Then
                pvSetProp = DBPROPSTATUS_BADVALUE
                Exit Function
            End If
        End If
        If (.Flags And DBPROPFLAGS_WRITE) = 0 Or pvIsInMask(lReadOnlyMask, eSet) Then
            If VarType(vValue) <> VarType(.Value) Then
                pvSetProp = DBPROPSTATUS_NOTSETTABLE
            ElseIf vValue <> .Value Then
                pvSetProp = DBPROPSTATUS_NOTSETTABLE
            End If
            If pvSetProp <> DBPROPSTATUS_OK And uProp.dwOptions = DBPROPOPTIONS_OPTIONAL Then
                pvSetProp = DBPROPSTATUS_NOTSET
            End If
            Exit Function
        End If
        .Value = vValue
    End With
End Function

Private Sub pvFillInfoSet( _
            ByVal lPtr As LongPtr, _
            ByVal eSet As UcsOsqPropSet, _
            uGuid As VBGUID, _
            ByVal lIdCount As Long, _
            ByVal lIdsPtr As LongPtr, _
            ByVal lDescPtr As LongPtr, _
            aOffset() As Long, _
            lGood As Long, _
            lBad As Long)
    Dim uSet            As DBPROPINFOSET
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim lEntry          As Long
    Dim lID             As Long
    Dim uInfo           As DBPROPINFO

    uSet.guidPropertySet = uGuid
    If lIdCount <> 0 Then
        lCount = lIdCount
    ElseIf eSet >= 0 Then
        lCount = pvCountSet(eSet)
    Else
        lBad = lBad + 1
    End If
    If lCount > 0 Then
        uSet.rgPropertyInfos = AllocMem(lCount * m_lInfoSize)
        uSet.cPropertyInfos = lCount
    End If
    For lIdx = 0 To lCount - 1
        If lIdCount <> 0 Then
            lID = PeekLong(lIdsPtr + lIdx * 4)
            lEntry = -1
            If eSet >= 0 Then
                lEntry = pvFind(eSet, lID)
            End If
        Else
            lEntry = pvGetNthOfSet(eSet, lIdx)
            lID = m_aProps(lEntry).ID
        End If
        uInfo.dwPropertyID = lID
        uInfo.pwszDescription = 0
        If lEntry >= 0 Then
            uInfo.dwFlags = m_aProps(lEntry).Flags
            uInfo.vtType = m_aProps(lEntry).Vt
            If lDescPtr <> NULL_PTR Then
                uInfo.pwszDescription = lDescPtr + aOffset(lEntry)
            End If
            lGood = lGood + 1
        Else
            uInfo.dwFlags = DBPROPFLAGS_NOTSUPPORTED
            uInfo.vtType = vbEmpty
            lBad = lBad + 1
        End If
        Call CopyMemory(ByVal uSet.rgPropertyInfos + lIdx * m_lInfoSize, uInfo, m_lInfoSize)
    Next
    Call CopyMemory(ByVal lPtr, uSet, m_lInfoSetSize)
End Sub

Private Function pvGetNthOfSet(ByVal eSet As UcsOsqPropSet, ByVal lNth As Long) As Long
    Dim lIdx            As Long

    For lIdx = 0 To m_lCount - 1
        If m_aProps(lIdx).PropSet = eSet Then
            If lNth = 0 Then
                pvGetNthOfSet = lIdx
                Exit Function
            End If
            lNth = lNth - 1
        End If
    Next
    pvGetNthOfSet = -1
End Function

'=========================================================================
' Base class events
'=========================================================================

Private Sub Class_Initialize()
    Dim uProp           As DBPROP
    Dim uSet            As DBPROPSET
    Dim uInfo           As DBPROPINFO
    Dim uInfoSet        As DBPROPINFOSET
    Dim uIdSet          As DBPROPIDSET

    ReDim m_aProps(0 To 31) As UcsOsqProp
    m_lPropSize = LenB(uProp)
    m_lPropStatusOffset = VarPtr(uProp.dwStatus) - VarPtr(uProp)
    m_lPropValueOffset = VarPtr(uProp.vValue.vt) - VarPtr(uProp)
    m_lPropSetSize = LenB(uSet)
    m_lInfoSize = LenB(uInfo)
    m_lInfoSetSize = LenB(uInfoSet)
    m_lIdSetSize = LenB(uIdSet)
End Sub
