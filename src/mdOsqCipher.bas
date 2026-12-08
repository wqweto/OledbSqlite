Attribute VB_Name = "mdOsqCipher"
'=========================================================================
'
' OledbSqlite
' SQLCipher's file format through a shim VFS over CryptoAPI
'
' CipherBeginOpen registers the osq-cipher VFS once (a copy of the default
' VFS with its own xOpen) and leaves a key context for the next main
' database the thread opens through it. That file and its rollback journal
' are encrypted as SQLCipher 1..4 (sqlite3mc's legacy=1..4): AES-256-CBC
' with a random IV per page write, an HMAC over ciphertext, IV and page
' number, keys from PBKDF2 over the salt in bytes 0..15 of the file. Other
' files are opened straight into SQLite's file object and cost nothing.
' PRAGMA rekey reaches xFileControl as SQLITE_FCNTL_PRAGMA and runs a
' VACUUM that writes the file with the new key and the journal with the
' old one, reading each page with the key its HMAC matches.
' The crypto is CryptoAPI's AES provider (XP SP3 and later): AES-256-CBC
' keys from plain key blobs, SHA1/SHA512 hashes, and HMAC and PBKDF2 here
' on top of them, every HMAC duplicating the hashed key pads of its key.
' State lives in heap blocks reached from the file objects, because the
' callbacks can run on any thread and VB globals are per thread.
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "mdOsqCipher"

'=========================================================================
' Public enums
'=========================================================================

Public Enum UcsOsqCipherFormat
    ucsCfmNone
    ucsCfmSqlCipher4
    ucsCfmSqlCipher3
    ucsCfmSqlCipher2
    ucsCfmSqlCipher1
End Enum

'=========================================================================
' API
'=========================================================================

'--- SQLite result codes
Private Const SQLITE_IOERR                  As Long = 10
Private Const SQLITE_CORRUPT                As Long = 11
Private Const SQLITE_NOTADB                 As Long = 26
Private Const SQLITE_IOERR_READ             As Long = 266
Private Const SQLITE_IOERR_SHORT_READ       As Long = 522
Private Const SQLITE_IOERR_WRITE            As Long = 778
'--- CryptoAPI key and hash parameters
Private Const KP_IV                         As Long = 1
Private Const HP_HASHVAL                    As Long = 2

Private Declare Function CryptAcquireContext Lib "advapi32" Alias "CryptAcquireContextW" (phProv As LongPtr, ByVal pszContainer As LongPtr, ByVal pszProvider As LongPtr, ByVal dwProvType As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptReleaseContext Lib "advapi32" (ByVal hProv As LongPtr, ByVal dwFlags As Long) As Long
Private Declare Function CryptGenRandom Lib "advapi32" (ByVal hProv As LongPtr, ByVal dwLen As Long, ByVal pbBuffer As LongPtr) As Long
Private Declare Function CryptImportKey Lib "advapi32" (ByVal hProv As LongPtr, ByVal pbData As LongPtr, ByVal dwDataLen As Long, ByVal hPubKey As LongPtr, ByVal dwFlags As Long, phKey As LongPtr) As Long
Private Declare Function CryptSetKeyParam Lib "advapi32" (ByVal hKey As LongPtr, ByVal dwParam As Long, ByVal pbData As LongPtr, ByVal dwFlags As Long) As Long
Private Declare Function CryptDestroyKey Lib "advapi32" (ByVal hKey As LongPtr) As Long
Private Declare Function CryptEncrypt Lib "advapi32" (ByVal hKey As LongPtr, ByVal hHash As LongPtr, ByVal Final As Long, ByVal dwFlags As Long, ByVal pbData As LongPtr, pdwDataLen As Long, ByVal dwBufLen As Long) As Long
Private Declare Function CryptDecrypt Lib "advapi32" (ByVal hKey As LongPtr, ByVal hHash As LongPtr, ByVal Final As Long, ByVal dwFlags As Long, ByVal pbData As LongPtr, pdwDataLen As Long) As Long
Private Declare Function CryptCreateHash Lib "advapi32" (ByVal hProv As LongPtr, ByVal Algid As Long, ByVal hKey As LongPtr, ByVal dwFlags As Long, phHash As LongPtr) As Long
Private Declare Function CryptHashData Lib "advapi32" (ByVal hHash As LongPtr, ByVal pbData As LongPtr, ByVal dwDataLen As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptGetHashParam Lib "advapi32" (ByVal hHash As LongPtr, ByVal dwParam As Long, ByVal pbData As LongPtr, pdwDataLen As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptDuplicateHash Lib "advapi32" (ByVal hHash As LongPtr, ByVal pdwReserved As LongPtr, ByVal dwFlags As Long, phHash As LongPtr) As Long
Private Declare Function CryptDestroyHash Lib "advapi32" (ByVal hHash As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_VFS_NAME              As String = "osq-cipher"
Private Const STR_SQLITE_MAGIC          As String = "SQLite format 3"
Private Const LNG_SALT_SIZE             As Long = 16
Private Const LNG_KEY_SIZE              As Long = 32
Private Const LNG_IV_SIZE               As Long = 16
Private Const LNG_MAX_HMAC_SIZE         As Long = 64
Private Const LNG_HMAC_SALT_MASK        As Long = &H3A
Private Const LNG_FAST_KDF_ITER         As Long = 2
Private Const OFS_VFS_SZOSFILE          As Long = 4
Private Const OFS_VFS_NEXT              As Long = 8 + PTR_SIZE
Private Const OFS_VFS_NAME              As Long = OFS_VFS_NEXT + PTR_SIZE
Private Const OFS_VFS_OPEN              As Long = OFS_VFS_NEXT + 3 * PTR_SIZE
Private Const LNG_VFS_SIZE              As Long = OFS_VFS_NEXT + 19 * PTR_SIZE
Private Const OFS_VFS_ORIGINAL          As Long = LNG_VFS_SIZE
Private Const OFS_VFS_METHODS           As Long = LNG_VFS_SIZE + PTR_SIZE
Private Const OFS_VFS_NAME_DATA         As Long = LNG_VFS_SIZE + 2 * PTR_SIZE
Private Const OFS_FILE_CTX              As Long = PTR_SIZE
Private Const OFS_FILE_KIND             As Long = 2 * PTR_SIZE
Private Const OFS_FILE_TRACK_STATE      As Long = 2 * PTR_SIZE + 4
Private Const OFS_FILE_TRACK_PGNO       As Long = 2 * PTR_SIZE + 8
Private Const OFS_FILE_TRACK_OFFSET     As Long = 2 * PTR_SIZE + 16
Private Const LNG_FILE_HEADER           As Long = 2 * PTR_SIZE + 24
Private Const IDX_IO_CLOSE              As Long = 1
Private Const IDX_IO_READ               As Long = 2
Private Const IDX_IO_WRITE              As Long = 3
Private Const IDX_IO_TRUNCATE           As Long = 4
Private Const IDX_IO_SYNC               As Long = 5
Private Const IDX_IO_FILESIZE           As Long = 6
Private Const IDX_IO_LOCK               As Long = 7
Private Const IDX_IO_UNLOCK             As Long = 8
Private Const IDX_IO_CHECKRESERVEDLOCK  As Long = 9
Private Const IDX_IO_FILECONTROL        As Long = 10
Private Const IDX_IO_SECTORSIZE         As Long = 11
Private Const IDX_IO_DEVICECHARS        As Long = 12

Private Enum UcsOsqCipherFileKind
    ucsCfkMain = 1
    ucsCfkJournal
End Enum

Private Enum UcsOsqJournalTrack
    ucsJtrNone
    ucsJtrPageNumber
    ucsJtrPage
End Enum

Private Type UcsOsqCipherCtx
    Format                      As UcsOsqCipherFormat
    PageSize                    As Long
    Reserve                     As Long
    HmacSize                    As Long
    HashAlgId                   As Long
    HashSize                    As Long
    KdfIter                     As Long
    Keyed                       As Boolean
    Prov                        As LongPtr
    AesKey                      As LongPtr
    HmacInner                   As LongPtr
    HmacOuter                   As LongPtr
    PasswordPtr                 As LongPtr
    PasswordSize                As Long
    BufferPtr                   As LongPtr
    MainFilePtr                 As LongPtr
    Db                          As LongPtr
    OldAesKey                   As LongPtr
    OldHmacInner                As LongPtr
    OldHmacOuter                As LongPtr
    PlaybackPgno                As Long
    Salt(0 To 15)               As Byte
End Type

Private m_lPendingCtxPtr            As LongPtr

'=========================================================================
' Error management
'=========================================================================

Private Sub RaiseError(sFunction As String)
    PopRaiseError PushError, STR_MODULE_NAME, sFunction
End Sub

'=========================================================================
' Functions
'=========================================================================

'--- the VFS name for sqlite3_open_v2 and a key context for the main database this thread opens next
Public Function CipherBeginOpen(sPassword As String, ByVal eFormat As UcsOsqCipherFormat) As String
    Const FUNC_NAME     As String = "CipherBeginOpen"
    Const PROV_RSA_AES  As Long = 24
    Const CRYPT_VERIFYCONTEXT As Long = &HF0000000
    Dim uCtx            As UcsOsqCipherCtx
    Dim baPassword()    As Byte
    Dim lCtxPtr         As LongPtr
    Dim vErr            As Variant

    On Error GoTo EH
    CipherEndOpen
    pvRegisterVfs
    pvInitParams uCtx, eFormat
    If CryptAcquireContext(uCtx.Prov, NULL_PTR, NULL_PTR, PROV_RSA_AES, CRYPT_VERIFYCONTEXT) = 0 Then
        On Error GoTo 0
        Err.Raise E_FAIL, , "Cannot open CryptoAPI's AES provider: " & Err.LastDllError
    End If
    baPassword = ToUtf8Array(sPassword)
    uCtx.PasswordSize = UBound(baPassword)
    uCtx.PasswordPtr = AllocMem(uCtx.PasswordSize)
    Call CopyMemory(ByVal uCtx.PasswordPtr, baPassword(0), uCtx.PasswordSize)
    Call ZeroMemory(baPassword(0), uCtx.PasswordSize)
    uCtx.BufferPtr = AllocMem(uCtx.PageSize)
    lCtxPtr = AllocMem(LenB(uCtx))
    Call CopyMemory(ByVal lCtxPtr, uCtx, LenB(uCtx))
    m_lPendingCtxPtr = lCtxPtr
    CipherBeginOpen = STR_VFS_NAME
    Exit Function
EH:
    vErr = PushError
    pvReleaseCtx uCtx
    PopRaiseError vErr, STR_MODULE_NAME, FUNC_NAME
End Function

'--- frees the key context when sqlite3_open_v2 failed before opening the main file
Public Sub CipherEndOpen()
    If m_lPendingCtxPtr <> NULL_PTR Then
        pvFreeCtx m_lPendingCtxPtr
        m_lPendingCtxPtr = NULL_PTR
    End If
End Sub

'--- the connection that opened an encrypted main database, PRAGMA rekey runs its VACUUM there
Public Sub CipherBindHandle(ByVal hDb As LongPtr)
    Const SQLITE_FCNTL_FILE_POINTER         As Long = 7
    Dim baMain()        As Byte
    Dim lFilePtr        As LongPtr
    Dim lCtxPtr         As LongPtr
    Dim uCtx            As UcsOsqCipherCtx

    baMain = ToUtf8Array("main")
    If stub_sqlite3_file_control(hDb, VarPtr(baMain(0)), SQLITE_FCNTL_FILE_POINTER, VarPtr(lFilePtr)) <> SQLITE_OK Then
        Exit Sub
    End If
    If Not pvIsCipherFile(lFilePtr) Then
        Exit Sub
    End If
    lCtxPtr = PeekPtr(lFilePtr + OFS_FILE_CTX)
    Call CopyMemory(uCtx, ByVal lCtxPtr, LenB(uCtx))
    uCtx.Db = hDb
    Call CopyMemory(ByVal lCtxPtr, uCtx, LenB(uCtx))
End Sub

Public Function CipherGetPageSize(ByVal eFormat As UcsOsqCipherFormat) As Long
    Dim uCtx            As UcsOsqCipherCtx

    pvInitParams uCtx, eFormat
    CipherGetPageSize = uCtx.PageSize
End Function

Public Function CipherGetReserve(ByVal eFormat As UcsOsqCipherFormat) As Long
    Dim uCtx            As UcsOsqCipherCtx

    pvInitParams uCtx, eFormat
    CipherGetReserve = uCtx.Reserve
End Function

'--- sqlite3mc's legacy=N tables: page size, KDF iterations, hash and HMAC size, the reserve holds IV and HMAC rounded up to 16
Private Sub pvInitParams(uCtx As UcsOsqCipherCtx, ByVal eFormat As UcsOsqCipherFormat)
    Const CALG_SHA1     As Long = &H8004&
    Const CALG_SHA_512  As Long = &H800E&

    uCtx.HashAlgId = CALG_SHA1
    uCtx.HashSize = 20
    Select Case eFormat
    Case ucsCfmSqlCipher3
        uCtx.PageSize = 1024
        uCtx.KdfIter = 64000
        uCtx.HmacSize = 20
    Case ucsCfmSqlCipher2
        uCtx.PageSize = 1024
        uCtx.KdfIter = 4000
        uCtx.HmacSize = 20
    Case ucsCfmSqlCipher1
        uCtx.PageSize = 1024
        uCtx.KdfIter = 4000
        uCtx.HmacSize = 0
    Case Else
        eFormat = ucsCfmSqlCipher4
        uCtx.PageSize = 4096
        uCtx.KdfIter = 256000
        uCtx.HmacSize = 64
        uCtx.HashAlgId = CALG_SHA_512
        uCtx.HashSize = 64
    End Select
    uCtx.Format = eFormat
    uCtx.Reserve = ((LNG_IV_SIZE + uCtx.HmacSize + 15) \ 16) * 16
End Sub

'--- a copy of the default VFS that keeps its methods and pAppData, the slots after it hold the default and our io methods
Private Sub pvRegisterVfs()
    Dim baName()        As Byte
    Dim lVfsPtr         As LongPtr
    Dim lOrigPtr        As LongPtr
    Dim vMethods        As Variant
    Dim lMethodsPtr     As LongPtr
    Dim lIdx            As Long
    Dim lResult         As Long

    baName = ToUtf8Array(STR_VFS_NAME)
    lVfsPtr = stub_sqlite3_vfs_find(VarPtr(baName(0)))
    If lVfsPtr <> NULL_PTR Then
        If PeekPtr(lVfsPtr + OFS_VFS_OPEN) = pvAddr(AddressOf pvVfsOpen) Then
            Exit Sub
        End If
        '--- left in winsqlite3.dll by an earlier load of this DLL, its callbacks are gone
        Call stub_sqlite3_vfs_unregister(lVfsPtr)
    End If
    lOrigPtr = stub_sqlite3_vfs_find(NULL_PTR)
    If lOrigPtr = NULL_PTR Then
        On Error GoTo 0
        Err.Raise E_FAIL, , "SQLite has no default VFS"
    End If
    lVfsPtr = AllocMem(OFS_VFS_NAME_DATA + UBound(baName) + 1)
    Call CopyMemory(ByVal lVfsPtr, ByVal lOrigPtr, LNG_VFS_SIZE)
    Call PokeLong(lVfsPtr + OFS_VFS_SZOSFILE, LNG_FILE_HEADER + PeekLong(lOrigPtr + OFS_VFS_SZOSFILE))
    Call PokePtr(lVfsPtr + OFS_VFS_NEXT, NULL_PTR)
    Call CopyMemory(ByVal lVfsPtr + OFS_VFS_NAME_DATA, baName(0), UBound(baName) + 1)
    Call PokePtr(lVfsPtr + OFS_VFS_NAME, lVfsPtr + OFS_VFS_NAME_DATA)
    Call PokePtr(lVfsPtr + OFS_VFS_OPEN, pvAddr(AddressOf pvVfsOpen))
    '--- io methods version 1: no WAL shared memory and no mmap, every page goes through xRead/xWrite
    vMethods = Array(pvAddr(AddressOf pvIoClose), pvAddr(AddressOf pvIoRead), pvAddr(AddressOf pvIoWrite), pvAddr(AddressOf pvIoTruncate), _
        pvAddr(AddressOf pvIoSync), pvAddr(AddressOf pvIoFileSize), pvAddr(AddressOf pvIoLock), pvAddr(AddressOf pvIoUnlock), _
        pvAddr(AddressOf pvIoCheckReservedLock), pvAddr(AddressOf pvIoFileControl), pvAddr(AddressOf pvIoSectorSize), _
        pvAddr(AddressOf pvIoDeviceCharacteristics))
    lMethodsPtr = AllocMem((UBound(vMethods) + 2) * PTR_SIZE)
    Call PokeLong(lMethodsPtr, 1)
    For lIdx = 0 To UBound(vMethods)
        Call PokePtr(lMethodsPtr + (lIdx + 1) * PTR_SIZE, vMethods(lIdx))
    Next
    Call PokePtr(lVfsPtr + OFS_VFS_ORIGINAL, lOrigPtr)
    Call PokePtr(lVfsPtr + OFS_VFS_METHODS, lMethodsPtr)
    lResult = stub_sqlite3_vfs_register(lVfsPtr, 0)
    If lResult <> SQLITE_OK Then
        On Error GoTo 0
        Err.Raise E_FAIL, , "Cannot register the " & STR_VFS_NAME & " VFS: " & lResult
    End If
End Sub

Private Sub pvFreeCtx(ByVal lCtxPtr As LongPtr)
    Dim uCtx            As UcsOsqCipherCtx

    If lCtxPtr = NULL_PTR Then
        Exit Sub
    End If
    Call CopyMemory(uCtx, ByVal lCtxPtr, LenB(uCtx))
    pvReleaseCtx uCtx
    Call ZeroMemory(ByVal lCtxPtr, LenB(uCtx))
    FreeMem lCtxPtr
End Sub

'--- called from xClose too so no error handler
Private Sub pvReleaseCtx(uCtx As UcsOsqCipherCtx)
    pvDestroyKeys uCtx.AesKey, uCtx.HmacInner, uCtx.HmacOuter
    pvDestroyKeys uCtx.OldAesKey, uCtx.OldHmacInner, uCtx.OldHmacOuter
    If uCtx.Prov <> NULL_PTR Then
        Call CryptReleaseContext(uCtx.Prov, 0)
        uCtx.Prov = NULL_PTR
    End If
    If uCtx.PasswordPtr <> NULL_PTR Then
        Call ZeroMemory(ByVal uCtx.PasswordPtr, uCtx.PasswordSize)
        FreeMem uCtx.PasswordPtr
        uCtx.PasswordPtr = NULL_PTR
    End If
    FreeMem uCtx.BufferPtr
    uCtx.BufferPtr = NULL_PTR
End Sub

'--- an AES key and the pad hashes of an HMAC key, each destroyed and cleared when set
Private Sub pvDestroyKeys(hKey As LongPtr, hHmacInner As LongPtr, hHmacOuter As LongPtr)
    If hKey <> NULL_PTR Then
        Call CryptDestroyKey(hKey)
        hKey = NULL_PTR
    End If
    If hHmacInner <> NULL_PTR Then
        Call CryptDestroyHash(hHmacInner)
        hHmacInner = NULL_PTR
    End If
    If hHmacOuter <> NULL_PTR Then
        Call CryptDestroyHash(hHmacOuter)
        hHmacOuter = NULL_PTR
    End If
End Sub

'--- the context of a file, keyed on first use: the salt is read from the main file or made for an empty one
Private Function pvLoadKeyedCtx(ByVal lCtxPtr As LongPtr, uCtx As UcsOsqCipherCtx) As Long
    Dim lResult         As Long

    Call CopyMemory(uCtx, ByVal lCtxPtr, LenB(uCtx))
    If uCtx.Keyed Then
        Exit Function
    End If
    lResult = pvInvoke(pvGetSubMethod(uCtx.MainFilePtr, IDX_IO_READ), Array(pvGetSubFile(uCtx.MainFilePtr), VarPtr(uCtx.Salt(0)), LNG_SALT_SIZE, 0@))
    If lResult = SQLITE_IOERR_SHORT_READ Then
        If CryptGenRandom(uCtx.Prov, LNG_SALT_SIZE, VarPtr(uCtx.Salt(0))) = 0 Then
            pvLoadKeyedCtx = SQLITE_IOERR
            Exit Function
        End If
    ElseIf lResult <> SQLITE_OK Then
        pvLoadKeyedCtx = lResult
        Exit Function
    End If
    If Not pvDeriveKeys(uCtx, uCtx.PasswordPtr, uCtx.PasswordSize, uCtx.AesKey, uCtx.HmacInner, uCtx.HmacOuter) Then
        pvLoadKeyedCtx = SQLITE_IOERR
        Exit Function
    End If
    Call ZeroMemory(ByVal uCtx.PasswordPtr, uCtx.PasswordSize)
    FreeMem uCtx.PasswordPtr
    uCtx.PasswordPtr = NULL_PTR
    uCtx.Keyed = True
    Call CopyMemory(ByVal lCtxPtr, uCtx, LenB(uCtx))
End Function

'--- the AES key and the pad hashes of the page HMAC key for a password with the salt of uCtx
Private Function pvDeriveKeys(uCtx As UcsOsqCipherCtx, ByVal lPasswordPtr As LongPtr, ByVal lPasswordSize As Long, hKey As LongPtr, hHmacInner As LongPtr, hHmacOuter As LongPtr) As Boolean
    Dim baKey(0 To LNG_KEY_SIZE - 1) As Byte
    Dim lIdx            As Long
    Dim baHmacSalt(0 To LNG_SALT_SIZE - 1) As Byte
    Dim baHmacKey(0 To LNG_KEY_SIZE - 1) As Byte

    If pvPbkdf2(uCtx, lPasswordPtr, lPasswordSize, VarPtr(uCtx.Salt(0)), uCtx.KdfIter, VarPtr(baKey(0))) Then
        For lIdx = 0 To LNG_SALT_SIZE - 1
            baHmacSalt(lIdx) = uCtx.Salt(lIdx) Xor LNG_HMAC_SALT_MASK
        Next
        If pvPbkdf2(uCtx, VarPtr(baKey(0)), LNG_KEY_SIZE, VarPtr(baHmacSalt(0)), LNG_FAST_KDF_ITER, VarPtr(baHmacKey(0))) Then
            If pvImportAesKey(uCtx.Prov, VarPtr(baKey(0)), hKey) Then
                pvDeriveKeys = pvCreateHmac(uCtx, VarPtr(baHmacKey(0)), LNG_KEY_SIZE, hHmacInner, hHmacOuter)
            End If
        End If
    End If
    Call ZeroMemory(baKey(0), LNG_KEY_SIZE)
    Call ZeroMemory(baHmacKey(0), LNG_KEY_SIZE)
    If Not pvDeriveKeys Then
        pvDestroyKeys hKey, hHmacInner, hHmacOuter
    End If
End Function

'--- PBKDF2-HMAC of LNG_KEY_SIZE bytes into lOutPtr with the hash of uCtx and a salt of LNG_SALT_SIZE bytes
Private Function pvPbkdf2(uCtx As UcsOsqCipherCtx, ByVal lPasswordPtr As LongPtr, ByVal lPasswordSize As Long, ByVal lSaltPtr As LongPtr, ByVal lIterations As Long, ByVal lOutPtr As LongPtr) As Boolean
    Dim hInner          As LongPtr
    Dim hOuter          As LongPtr
    Dim baMsg(0 To LNG_SALT_SIZE + 3) As Byte
    Dim aU()            As Long
    Dim aT()            As Long
    Dim lBlock          As Long
    Dim lIter           As Long
    Dim lIdx            As Long
    Dim lSize           As Long

    If Not pvCreateHmac(uCtx, lPasswordPtr, lPasswordSize, hInner, hOuter) Then
        Exit Function
    End If
    Call CopyMemory(baMsg(0), ByVal lSaltPtr, LNG_SALT_SIZE)
    ReDim aU(0 To uCtx.HashSize \ 4 - 1) As Long
    ReDim aT(0 To uCtx.HashSize \ 4 - 1) As Long
    For lBlock = 1 To (LNG_KEY_SIZE + uCtx.HashSize - 1) \ uCtx.HashSize
        '--- the block number big-endian after the salt, never past 255 here
        baMsg(LNG_SALT_SIZE + 3) = lBlock
        If Not pvCalcHmac(hInner, hOuter, uCtx.HashSize, VarPtr(baMsg(0)), LNG_SALT_SIZE + 4, NULL_PTR, 0, VarPtr(aU(0))) Then
            GoTo QH
        End If
        Call CopyMemory(aT(0), aU(0), uCtx.HashSize)
        For lIter = 2 To lIterations
            If Not pvCalcHmac(hInner, hOuter, uCtx.HashSize, VarPtr(aU(0)), uCtx.HashSize, NULL_PTR, 0, VarPtr(aU(0))) Then
                GoTo QH
            End If
            For lIdx = 0 To UBound(aT)
                aT(lIdx) = aT(lIdx) Xor aU(lIdx)
            Next
        Next
        lSize = LNG_KEY_SIZE - (lBlock - 1) * uCtx.HashSize
        If lSize > uCtx.HashSize Then
            lSize = uCtx.HashSize
        End If
        Call CopyMemory(ByVal lOutPtr + (lBlock - 1) * uCtx.HashSize, aT(0), lSize)
    Next
    pvPbkdf2 = True
QH:
    Call ZeroMemory(aU(0), uCtx.HashSize)
    Call ZeroMemory(aT(0), uCtx.HashSize)
    pvDestroyKeys NULL_PTR, hInner, hOuter
End Function

'--- the hashes of the key XOR ipad and XOR opad that every HMAC with this key duplicates, a key longer than the block is hashed first
Private Function pvCreateHmac(uCtx As UcsOsqCipherCtx, ByVal lKeyPtr As LongPtr, ByVal lKeySize As Long, hInner As LongPtr, hOuter As LongPtr) As Boolean
    Dim lBlockSize      As Long
    Dim baKey()         As Byte
    Dim hHash           As LongPtr

    lBlockSize = IIf(uCtx.HashSize > 32, 128, 64)
    ReDim baKey(0 To lBlockSize - 1) As Byte
    If lKeySize > lBlockSize Then
        If CryptCreateHash(uCtx.Prov, uCtx.HashAlgId, NULL_PTR, 0, hHash) = 0 Then
            Exit Function
        End If
        If Not pvFinishHash(hHash, lKeyPtr, lKeySize, NULL_PTR, 0, VarPtr(baKey(0)), uCtx.HashSize) Then
            Exit Function
        End If
    ElseIf lKeySize > 0 Then
        Call CopyMemory(baKey(0), ByVal lKeyPtr, lKeySize)
    End If
    hInner = pvCreatePadHash(uCtx, baKey, &H36)
    hOuter = pvCreatePadHash(uCtx, baKey, &H5C)
    Call ZeroMemory(baKey(0), lBlockSize)
    If hInner = NULL_PTR Or hOuter = NULL_PTR Then
        pvDestroyKeys NULL_PTR, hInner, hOuter
        Exit Function
    End If
    pvCreateHmac = True
End Function

Private Function pvCreatePadHash(uCtx As UcsOsqCipherCtx, baKey() As Byte, ByVal lPad As Long) As LongPtr
    Dim baPad()         As Byte
    Dim lIdx            As Long
    Dim hHash           As LongPtr

    ReDim baPad(0 To UBound(baKey)) As Byte
    For lIdx = 0 To UBound(baKey)
        baPad(lIdx) = baKey(lIdx) Xor lPad
    Next
    If CryptCreateHash(uCtx.Prov, uCtx.HashAlgId, NULL_PTR, 0, hHash) <> 0 Then
        If CryptHashData(hHash, VarPtr(baPad(0)), UBound(baPad) + 1, 0) <> 0 Then
            pvCreatePadHash = hHash
        Else
            Call CryptDestroyHash(hHash)
        End If
    End If
    Call ZeroMemory(baPad(0), UBound(baPad) + 1)
End Function

'--- HMAC of one or two pieces through copies of the pad hashes of its key, lOutPtr may be the data itself
Private Function pvCalcHmac(ByVal hInner As LongPtr, ByVal hOuter As LongPtr, ByVal lHashSize As Long, ByVal lDataPtr As LongPtr, ByVal lDataSize As Long, ByVal lMorePtr As LongPtr, ByVal lMoreSize As Long, ByVal lOutPtr As LongPtr) As Boolean
    Dim hHash           As LongPtr
    Dim aInner(0 To 15) As Long

    If CryptDuplicateHash(hInner, NULL_PTR, 0, hHash) = 0 Then
        Exit Function
    End If
    If Not pvFinishHash(hHash, lDataPtr, lDataSize, lMorePtr, lMoreSize, VarPtr(aInner(0)), lHashSize) Then
        Exit Function
    End If
    If CryptDuplicateHash(hOuter, NULL_PTR, 0, hHash) = 0 Then
        Exit Function
    End If
    pvCalcHmac = pvFinishHash(hHash, VarPtr(aInner(0)), lHashSize, NULL_PTR, 0, lOutPtr, lHashSize)
End Function

'--- hashes one or two pieces, puts the value at lOutPtr and destroys hHash
Private Function pvFinishHash(ByVal hHash As LongPtr, ByVal lDataPtr As LongPtr, ByVal lDataSize As Long, ByVal lMorePtr As LongPtr, ByVal lMoreSize As Long, ByVal lOutPtr As LongPtr, ByVal lOutSize As Long) As Boolean
    If CryptHashData(hHash, lDataPtr, lDataSize, 0) <> 0 Then
        If lMoreSize = 0 Then
            pvFinishHash = (CryptGetHashParam(hHash, HP_HASHVAL, lOutPtr, lOutSize, 0) <> 0)
        ElseIf CryptHashData(hHash, lMorePtr, lMoreSize, 0) <> 0 Then
            pvFinishHash = (CryptGetHashParam(hHash, HP_HASHVAL, lOutPtr, lOutSize, 0) <> 0)
        End If
    End If
    Call CryptDestroyHash(hHash)
End Function

'--- an AES-256 key in CryptoAPI's default CBC mode from its bytes, through a PLAINTEXTKEYBLOB
Private Function pvImportAesKey(ByVal hProv As LongPtr, ByVal lKeyPtr As LongPtr, hKey As LongPtr) As Boolean
    Const PLAINTEXTKEYBLOB As Long = 8
    Const CUR_BLOB_VERSION As Long = 2
    Const CALG_AES_256  As Long = &H6610&
    Dim baBlob(0 To 11 + LNG_KEY_SIZE) As Byte

    baBlob(0) = PLAINTEXTKEYBLOB
    baBlob(1) = CUR_BLOB_VERSION
    Call PokeLong(VarPtr(baBlob(4)), CALG_AES_256)
    Call PokeLong(VarPtr(baBlob(8)), LNG_KEY_SIZE)
    Call CopyMemory(baBlob(12), ByVal lKeyPtr, LNG_KEY_SIZE)
    pvImportAesKey = (CryptImportKey(hProv, VarPtr(baBlob(0)), UBound(baBlob) + 1, NULL_PTR, 0, hKey) <> 0)
    Call ZeroMemory(baBlob(0), UBound(baBlob) + 1)
End Function

'--- PRAGMA rekey: a VACUUM rewrites every page with the new key (same salt) while the journal keeps the old one,
'--- so a VACUUM that fails or is cut short leaves the file with the old key
Private Function pvRekey(ByVal lCtxPtr As LongPtr, sPassword As String) As String
    Dim uCtx            As UcsOsqCipherCtx
    Dim lResult         As Long
    Dim baPassword()    As Byte
    Dim hNewKey         As LongPtr
    Dim hNewInner       As LongPtr
    Dim hNewOuter       As LongPtr
    Dim bDerived        As Boolean
    Dim baSql()         As Byte

    lResult = pvLoadKeyedCtx(lCtxPtr, uCtx)
    If lResult <> SQLITE_OK Then
        pvRekey = "PRAGMA rekey cannot read the database: " & lResult
        Exit Function
    End If
    If uCtx.HmacSize = 0 Then
        pvRekey = "PRAGMA rekey needs SQLCipher2 or later, SQLCipher1 has no HMAC to tell the keys apart"
        Exit Function
    End If
    If LenB(sPassword) = 0 Then
        pvRekey = "PRAGMA rekey needs a password, VACUUM INTO makes an unencrypted copy"
        Exit Function
    End If
    If uCtx.Db = NULL_PTR Then
        pvRekey = "PRAGMA rekey needs the connection that opened the database with a Password"
        Exit Function
    End If
    baPassword = ToUtf8Array(sPassword)
    bDerived = pvDeriveKeys(uCtx, VarPtr(baPassword(0)), UBound(baPassword), hNewKey, hNewInner, hNewOuter)
    Call ZeroMemory(baPassword(0), UBound(baPassword) + 1)
    If Not bDerived Then
        pvRekey = "PRAGMA rekey cannot derive the key"
        Exit Function
    End If
    '--- the new key writes the file and is tried first on reads, the old one writes the journal
    uCtx.OldAesKey = uCtx.AesKey
    uCtx.OldHmacInner = uCtx.HmacInner
    uCtx.OldHmacOuter = uCtx.HmacOuter
    uCtx.AesKey = hNewKey
    uCtx.HmacInner = hNewInner
    uCtx.HmacOuter = hNewOuter
    uCtx.PlaybackPgno = 0
    Call CopyMemory(ByVal lCtxPtr, uCtx, LenB(uCtx))
    baSql = ToUtf8Array("VACUUM")
    lResult = stub_sqlite3_exec(uCtx.Db, VarPtr(baSql(0)), 0, 0, 0)
    Call CopyMemory(uCtx, ByVal lCtxPtr, LenB(uCtx))
    If lResult = SQLITE_OK Then
        pvDestroyKeys uCtx.OldAesKey, uCtx.OldHmacInner, uCtx.OldHmacOuter
    Else
        pvRekey = "PRAGMA rekey failed: " & Utf8ToString(stub_sqlite3_errmsg(uCtx.Db))
        pvDestroyKeys uCtx.AesKey, uCtx.HmacInner, uCtx.HmacOuter
        pvUseOldKey uCtx
    End If
    uCtx.PlaybackPgno = 0
    Call CopyMemory(ByVal lCtxPtr, uCtx, LenB(uCtx))
End Function

'--- uCtx turned to the old key of a PRAGMA rekey in progress
Private Sub pvUseOldKey(uCtx As UcsOsqCipherCtx)
    uCtx.AesKey = uCtx.OldAesKey
    uCtx.HmacInner = uCtx.OldHmacInner
    uCtx.HmacOuter = uCtx.OldHmacOuter
    uCtx.OldAesKey = NULL_PTR
    uCtx.OldHmacInner = NULL_PTR
    uCtx.OldHmacOuter = NULL_PTR
End Sub

Private Function pvIsCipherFile(ByVal lFilePtr As LongPtr) As Boolean
    Dim baName()        As Byte
    Dim lVfsPtr         As LongPtr

    If lFilePtr = NULL_PTR Then
        Exit Function
    End If
    baName = ToUtf8Array(STR_VFS_NAME)
    lVfsPtr = stub_sqlite3_vfs_find(VarPtr(baName(0)))
    If lVfsPtr = NULL_PTR Then
        Exit Function
    End If
    pvIsCipherFile = (PeekPtr(lFilePtr) = PeekPtr(lVfsPtr + OFS_VFS_METHODS))
End Function

'--- an error message SQLite frees with sqlite3_free
Private Function pvAllocSqliteString(sText As String) As LongPtr
    Dim baText()        As Byte

    baText = ToUtf8Array(sText)
    pvAllocSqliteString = stub_sqlite3_malloc(UBound(baText) + 1)
    If pvAllocSqliteString <> NULL_PTR Then
        Call CopyMemory(ByVal pvAllocSqliteString, baText(0), UBound(baText) + 1)
    End If
End Function

'--- the raw page at lPagePtr decrypted in place, False when its HMAC fails unless it is all zeros (read past the end)
Private Function pvDecryptPage(uCtx As UcsOsqCipherCtx, ByVal lPagePtr As LongPtr, ByVal lPgno As Long) As Boolean
    Dim lOffset         As Long
    Dim lDataSize       As Long
    Dim uOld            As UcsOsqCipherCtx
    Dim lSize           As Long
    Dim baMagic()       As Byte

    lOffset = IIf(lPgno = 1, LNG_SALT_SIZE, 0)
    lDataSize = uCtx.PageSize - uCtx.Reserve - lOffset
    If uCtx.HmacSize > 0 Then
        If Not pvCheckHmac(uCtx, lPagePtr + lOffset, lDataSize + LNG_IV_SIZE, lPgno, lPagePtr + lOffset + lDataSize + LNG_IV_SIZE) Then
            '--- during PRAGMA rekey a page not written yet has the old key
            If uCtx.OldAesKey <> NULL_PTR Then
                uOld = uCtx
                pvUseOldKey uOld
                pvDecryptPage = pvDecryptPage(uOld, lPagePtr, lPgno)
                Exit Function
            End If
            pvDecryptPage = pvIsZero(lPagePtr, uCtx.PageSize)
            Exit Function
        End If
    End If
    '--- the IV after the data starts a new CBC chain, never Final so no padding
    If CryptSetKeyParam(uCtx.AesKey, KP_IV, lPagePtr + lOffset + lDataSize, 0) = 0 Then
        Exit Function
    End If
    lSize = lDataSize
    If CryptDecrypt(uCtx.AesKey, NULL_PTR, 0, 0, lPagePtr + lOffset, lSize) = 0 Then
        Exit Function
    End If
    If lPgno = 1 Then
        baMagic = StrConv(STR_SQLITE_MAGIC & vbNullChar, vbFromUnicode)
        Call CopyMemory(ByVal lPagePtr, baMagic(0), LNG_SALT_SIZE)
    End If
    pvDecryptPage = True
End Function

'--- the page at lSrcPtr encrypted into lDstPtr with a new IV, page 1 starts with the salt
Private Function pvEncryptPage(uCtx As UcsOsqCipherCtx, ByVal lSrcPtr As LongPtr, ByVal lDstPtr As LongPtr, ByVal lPgno As Long) As Boolean
    Dim lOffset         As Long
    Dim lDataSize       As Long
    Dim lSize           As Long

    lOffset = IIf(lPgno = 1, LNG_SALT_SIZE, 0)
    lDataSize = uCtx.PageSize - uCtx.Reserve - lOffset
    '--- the whole reserve is random as in SQLCipher, the IV is its start
    If CryptGenRandom(uCtx.Prov, uCtx.Reserve, lDstPtr + lOffset + lDataSize) = 0 Then
        Exit Function
    End If
    If CryptSetKeyParam(uCtx.AesKey, KP_IV, lDstPtr + lOffset + lDataSize, 0) = 0 Then
        Exit Function
    End If
    Call CopyMemory(ByVal lDstPtr + lOffset, ByVal lSrcPtr + lOffset, lDataSize)
    lSize = lDataSize
    If CryptEncrypt(uCtx.AesKey, NULL_PTR, 0, 0, lDstPtr + lOffset, lSize, lDataSize) = 0 Then
        Exit Function
    End If
    If lPgno = 1 Then
        Call CopyMemory(ByVal lDstPtr, uCtx.Salt(0), LNG_SALT_SIZE)
    End If
    If uCtx.HmacSize > 0 Then
        If Not pvCalcPageHmac(uCtx, lDstPtr + lOffset, lDataSize + LNG_IV_SIZE, lPgno, lDstPtr + lOffset + lDataSize + LNG_IV_SIZE) Then
            Exit Function
        End If
    End If
    pvEncryptPage = True
End Function

'--- HMAC over ciphertext and IV, then the page number little-endian
Private Function pvCalcPageHmac(uCtx As UcsOsqCipherCtx, ByVal lDataPtr As LongPtr, ByVal lSize As Long, ByVal lPgno As Long, ByVal lOutPtr As LongPtr) As Boolean
    pvCalcPageHmac = pvCalcHmac(uCtx.HmacInner, uCtx.HmacOuter, uCtx.HashSize, lDataPtr, lSize, VarPtr(lPgno), 4, lOutPtr)
End Function

Private Function pvCheckHmac(uCtx As UcsOsqCipherCtx, ByVal lDataPtr As LongPtr, ByVal lSize As Long, ByVal lPgno As Long, ByVal lStoredPtr As LongPtr) As Boolean
    Dim baHmac(0 To LNG_MAX_HMAC_SIZE - 1) As Byte
    Dim baStored(0 To LNG_MAX_HMAC_SIZE - 1) As Byte
    Dim lIdx            As Long
    Dim lDiff           As Long

    If Not pvCalcPageHmac(uCtx, lDataPtr, lSize, lPgno, VarPtr(baHmac(0))) Then
        Exit Function
    End If
    Call CopyMemory(baStored(0), ByVal lStoredPtr, uCtx.HmacSize)
    For lIdx = 0 To uCtx.HmacSize - 1
        lDiff = lDiff Or (baHmac(lIdx) Xor baStored(lIdx))
    Next
    pvCheckHmac = (lDiff = 0)
End Function

Private Function pvIsZero(ByVal lPtr As LongPtr, ByVal lSize As Long) As Boolean
    Dim baData()        As Byte
    Dim lIdx            As Long

    ReDim baData(0 To lSize - 1) As Byte
    Call CopyMemory(baData(0), ByVal lPtr, lSize)
    For lIdx = 0 To lSize - 1
        If baData(lIdx) <> 0 Then
            Exit Function
        End If
    Next
    pvIsZero = True
End Function

'--- reads pages of the main file, a read inside a page (the header) decrypts the page into the context's buffer
Private Function pvReadMain(ByVal lFilePtr As LongPtr, uCtx As UcsOsqCipherCtx, ByVal lBufPtr As LongPtr, ByVal lAmt As Long, ByVal cyOffset As Currency) As Long
    Dim dblOffset       As Double
    Dim lPgno           As Long
    Dim lStart          As Long
    Dim lSize           As Long
    Dim lResult         As Long

    dblOffset = CDbl(cyOffset * 10000@)
    Do While lAmt > 0
        lPgno = Int(dblOffset / uCtx.PageSize) + 1
        lStart = dblOffset - (lPgno - 1) * CDbl(uCtx.PageSize)
        lSize = uCtx.PageSize - lStart
        If lSize > lAmt Then
            lSize = lAmt
        End If
        If lSize = uCtx.PageSize Then
            lResult = pvReadPage(lFilePtr, uCtx, lPgno, lBufPtr)
        Else
            lResult = pvReadPage(lFilePtr, uCtx, lPgno, uCtx.BufferPtr)
            Call CopyMemory(ByVal lBufPtr, ByVal uCtx.BufferPtr + lStart, lSize)
        End If
        If lResult = SQLITE_NOTADB Then
            '--- before the page size is known SQLite reads more than page 1, the rest is zeros as well
            Call ZeroMemory(ByVal lBufPtr, lAmt)
            Exit Function
        ElseIf lResult <> SQLITE_OK Then
            If lResult = SQLITE_IOERR_SHORT_READ Then
                Call ZeroMemory(ByVal lBufPtr, lAmt)
            End If
            pvReadMain = lResult
            Exit Function
        End If
        lBufPtr = lBufPtr + lSize
        lAmt = lAmt - lSize
        dblOffset = dblOffset + lSize
    Loop
End Function

'--- page 1 that fails its HMAC (a wrong password) reads as zeros with SQLITE_NOTADB, so SQLite says "file is not a database"
Private Function pvReadPage(ByVal lFilePtr As LongPtr, uCtx As UcsOsqCipherCtx, ByVal lPgno As Long, ByVal lDstPtr As LongPtr) As Long
    Dim lResult         As Long

    lResult = pvInvoke(pvGetSubMethod(lFilePtr, IDX_IO_READ), Array(pvGetSubFile(lFilePtr), lDstPtr, uCtx.PageSize, pvGetPageOffset(lPgno, uCtx.PageSize)))
    If lResult <> SQLITE_OK Then
        pvReadPage = lResult
        Exit Function
    End If
    If Not pvDecryptPage(uCtx, lDstPtr, lPgno) Then
        If lPgno <> 1 Then
            pvReadPage = SQLITE_CORRUPT
            Exit Function
        End If
        Call ZeroMemory(ByVal lDstPtr, uCtx.PageSize)
        pvReadPage = SQLITE_NOTADB
    End If
End Function

'--- SQLite writes whole pages to the main file
Private Function pvWriteMain(ByVal lFilePtr As LongPtr, uCtx As UcsOsqCipherCtx, ByVal lBufPtr As LongPtr, ByVal lAmt As Long, ByVal cyOffset As Currency) As Long
    Dim lPlaybackPgno   As Long
    Dim dblOffset       As Double
    Dim lPgno           As Long
    Dim lIdx            As Long
    Dim uWrite          As UcsOsqCipherCtx
    Dim lResult         As Long

    lPlaybackPgno = uCtx.PlaybackPgno
    If lPlaybackPgno <> 0 Then
        pvSetPlaybackPgno lFilePtr, uCtx, 0
    End If
    dblOffset = CDbl(cyOffset * 10000@)
    lPgno = Int(dblOffset / uCtx.PageSize) + 1
    If dblOffset <> (lPgno - 1) * CDbl(uCtx.PageSize) Or lAmt Mod uCtx.PageSize <> 0 Then
        pvWriteMain = SQLITE_IOERR_WRITE
        Exit Function
    End If
    For lIdx = 0 To lAmt \ uCtx.PageSize - 1
        uWrite = uCtx
        '--- during PRAGMA rekey a page the rollback restores from the journal goes back with the old key
        If uCtx.OldAesKey <> NULL_PTR And lPgno + lIdx = lPlaybackPgno Then
            pvUseOldKey uWrite
        End If
        If Not pvEncryptPage(uWrite, lBufPtr + lIdx * uCtx.PageSize, uCtx.BufferPtr, lPgno + lIdx) Then
            pvWriteMain = SQLITE_IOERR_WRITE
            Exit Function
        End If
        lResult = pvInvoke(pvGetSubMethod(lFilePtr, IDX_IO_WRITE), Array(pvGetSubFile(lFilePtr), uCtx.BufferPtr, uCtx.PageSize, pvGetPageOffset(lPgno + lIdx, uCtx.PageSize)))
        If lResult <> SQLITE_OK Then
            pvWriteMain = lResult
            Exit Function
        End If
    Next
End Function

'--- a journal record is a 4-byte page number, the page and a 4-byte checksum, only the page is encrypted
Private Function pvReadJournal(ByVal lFilePtr As LongPtr, uCtx As UcsOsqCipherCtx, ByVal lBufPtr As LongPtr, ByVal lAmt As Long, ByVal cyOffset As Currency) As Long
    Dim lResult         As Long
    Dim lPgno           As Long

    lResult = pvInvoke(pvGetSubMethod(lFilePtr, IDX_IO_READ), Array(pvGetSubFile(lFilePtr), lBufPtr, lAmt, cyOffset))
    If lResult <> SQLITE_OK Then
        Call PokeLong(lFilePtr + OFS_FILE_TRACK_STATE, ucsJtrNone)
        pvReadJournal = lResult
        Exit Function
    End If
    If lAmt = uCtx.PageSize And pvGetTrackedPgno(lFilePtr, cyOffset, lPgno) Then
        Call PokeLong(lFilePtr + OFS_FILE_TRACK_STATE, ucsJtrPage)
        '--- a torn record fails its HMAC and stays as read, so its checksum ends the playback as without encryption
        If pvDecryptPage(uCtx, lBufPtr, lPgno) And uCtx.OldAesKey <> NULL_PTR Then
            pvSetPlaybackPgno lFilePtr, uCtx, lPgno
        End If
    Else
        pvTrackJournal lFilePtr, lBufPtr, lAmt, cyOffset
    End If
End Function

Private Function pvWriteJournal(ByVal lFilePtr As LongPtr, uCtx As UcsOsqCipherCtx, ByVal lBufPtr As LongPtr, ByVal lAmt As Long, ByVal cyOffset As Currency) As Long
    Dim lPgno           As Long
    Dim uWrite          As UcsOsqCipherCtx

    If lAmt = uCtx.PageSize And pvGetTrackedPgno(lFilePtr, cyOffset, lPgno) Then
        Call PokeLong(lFilePtr + OFS_FILE_TRACK_STATE, ucsJtrPage)
        uWrite = uCtx
        '--- during PRAGMA rekey the journal keeps the old key, so a hot journal rolls back with the old password
        If uCtx.OldAesKey <> NULL_PTR Then
            pvUseOldKey uWrite
        End If
        If Not pvEncryptPage(uWrite, lBufPtr, uCtx.BufferPtr, lPgno) Then
            pvWriteJournal = SQLITE_IOERR_WRITE
            Exit Function
        End If
        lBufPtr = uCtx.BufferPtr
    Else
        pvTrackJournal lFilePtr, lBufPtr, lAmt, cyOffset
    End If
    pvWriteJournal = pvInvoke(pvGetSubMethod(lFilePtr, IDX_IO_WRITE), Array(pvGetSubFile(lFilePtr), lBufPtr, lAmt, cyOffset))
End Function

'--- the page of the last journal record read in a PRAGMA rekey, cleared by the next write to the main file
Private Sub pvSetPlaybackPgno(ByVal lFilePtr As LongPtr, uCtx As UcsOsqCipherCtx, ByVal lPgno As Long)
    uCtx.PlaybackPgno = lPgno
    Call PokeLong(PeekPtr(lFilePtr + OFS_FILE_CTX) + (VarPtr(uCtx.PlaybackPgno) - VarPtr(uCtx)), lPgno)
End Sub

'--- a 4-byte read or write that does not follow a page is the page number of the next record, after a page it is the checksum
Private Sub pvTrackJournal(ByVal lFilePtr As LongPtr, ByVal lBufPtr As LongPtr, ByVal lAmt As Long, ByVal cyOffset As Currency)
    If lAmt = 4 And PeekLong(lFilePtr + OFS_FILE_TRACK_STATE) <> ucsJtrPage Then
        Call PokeLong(lFilePtr + OFS_FILE_TRACK_STATE, ucsJtrPageNumber)
        Call PokeLong(lFilePtr + OFS_FILE_TRACK_PGNO, (PeekByte(lBufPtr) And &H7F) * &H1000000 Or PeekByte(lBufPtr + 1) * &H10000 Or PeekByte(lBufPtr + 2) * &H100& Or PeekByte(lBufPtr + 3))
        Call CopyMemory(ByVal lFilePtr + OFS_FILE_TRACK_OFFSET, cyOffset, 8)
    Else
        Call PokeLong(lFilePtr + OFS_FILE_TRACK_STATE, ucsJtrNone)
    End If
End Sub

Private Function pvGetTrackedPgno(ByVal lFilePtr As LongPtr, ByVal cyOffset As Currency, lPgno As Long) As Boolean
    Dim cyNumber        As Currency

    If PeekLong(lFilePtr + OFS_FILE_TRACK_STATE) <> ucsJtrPageNumber Then
        Exit Function
    End If
    Call CopyMemory(cyNumber, ByVal lFilePtr + OFS_FILE_TRACK_OFFSET, 8)
    If cyNumber + 0.0004@ = cyOffset Then
        lPgno = PeekLong(lFilePtr + OFS_FILE_TRACK_PGNO)
        pvGetTrackedPgno = True
    End If
End Function

'--- the sqlite3_int64 file offset of a page as the Currency that holds it
Private Function pvGetPageOffset(ByVal lPgno As Long, ByVal lPageSize As Long) As Currency
    pvGetPageOffset = CCur(CDec(lPgno - 1) * lPageSize / 10000)
End Function

Private Function pvGetSubFile(ByVal lFilePtr As LongPtr) As LongPtr
    pvGetSubFile = lFilePtr + LNG_FILE_HEADER
End Function

Private Function pvGetSubMethod(ByVal lFilePtr As LongPtr, ByVal lIndex As Long) As LongPtr
    pvGetSubMethod = PeekPtr(PeekPtr(lFilePtr + LNG_FILE_HEADER) + lIndex * PTR_SIZE)
End Function

'--- calls a stdcall function of SQLite, a Currency argument goes as the sqlite3_int64 it holds
Private Function pvInvoke(ByVal lFuncPtr As LongPtr, vArgs As Variant) As Long
    Const CC_STDCALL                        As Long = 4
    Const VT_I8                             As Long = 20
    Dim aArgs()         As Variant
    Dim lCount          As Long
    Dim aTypes()        As Integer
    Dim aPtrs()         As LongPtr
    Dim lIdx            As Long
    Dim vResult         As Variant

    aArgs = vArgs
    lCount = UBound(aArgs) + 1
    ReDim aTypes(0 To lCount) As Integer
    ReDim aPtrs(0 To lCount) As LongPtr
    For lIdx = 0 To lCount - 1
        If VarType(aArgs(lIdx)) = vbCurrency Then
            Call PokeInt(VarPtr(aArgs(lIdx)), VT_I8)
        End If
        aTypes(lIdx) = VarType(aArgs(lIdx))
        aPtrs(lIdx) = VarPtr(aArgs(lIdx))
    Next
    If DispCallFunc(NULL_PTR, lFuncPtr, CC_STDCALL, vbLong, lCount, aTypes(0), aPtrs(0), vResult) < 0 Then
        pvInvoke = SQLITE_IOERR
    Else
        pvInvoke = vResult
    End If
End Function

Private Function pvAddr(ByVal lFuncPtr As LongPtr) As LongPtr
    pvAddr = lFuncPtr
End Function

'=========================================================================
' Interface sqlite3_vfs
'=========================================================================

'--- the main database of a pending open and the journal of such a database are ours, everything else is the default VFS
Private Function pvVfsOpen(ByVal lVfsPtr As LongPtr, ByVal lNamePtr As LongPtr, ByVal lFilePtr As LongPtr, ByVal lFlags As Long, ByVal lOutFlagsPtr As LongPtr) As Long
    Const SQLITE_OPEN_MAIN_DB               As Long = &H100
    Const SQLITE_OPEN_MAIN_JOURNAL          As Long = &H800
    Const SQLITE_CANTOPEN                   As Long = 14
    Dim lOrigPtr        As LongPtr
    Dim lCtxPtr         As LongPtr
    Dim eKind           As UcsOsqCipherFileKind
    Dim lMainPtr        As LongPtr
    Dim lResult         As Long
    Dim uCtx            As UcsOsqCipherCtx

    On Error GoTo EH
    lOrigPtr = PeekPtr(lVfsPtr + OFS_VFS_ORIGINAL)
    If (lFlags And SQLITE_OPEN_MAIN_DB) <> 0 Then
        lCtxPtr = m_lPendingCtxPtr
        m_lPendingCtxPtr = NULL_PTR
        eKind = ucsCfkMain
    ElseIf (lFlags And (SQLITE_OPEN_MAIN_JOURNAL Or SQLITE_OPEN_WAL)) <> 0 And lNamePtr <> NULL_PTR Then
        lMainPtr = stub_sqlite3_database_file_object(lNamePtr)
        If lMainPtr <> NULL_PTR Then
            If PeekPtr(lMainPtr) = PeekPtr(lVfsPtr + OFS_VFS_METHODS) Then
                lCtxPtr = PeekPtr(lMainPtr + OFS_FILE_CTX)
            End If
        End If
        '--- SQLCipher encrypts WAL frames, which this VFS does not do
        If lCtxPtr <> NULL_PTR And (lFlags And SQLITE_OPEN_WAL) <> 0 Then
            pvVfsOpen = SQLITE_CANTOPEN
            Exit Function
        End If
        eKind = ucsCfkJournal
    End If
    If lCtxPtr = NULL_PTR Then
        pvVfsOpen = pvInvoke(PeekPtr(lOrigPtr + OFS_VFS_OPEN), Array(lOrigPtr, lNamePtr, lFilePtr, lFlags, lOutFlagsPtr))
        Exit Function
    End If
    Call ZeroMemory(ByVal lFilePtr, LNG_FILE_HEADER)
    lResult = pvInvoke(PeekPtr(lOrigPtr + OFS_VFS_OPEN), Array(lOrigPtr, lNamePtr, lFilePtr + LNG_FILE_HEADER, lFlags, lOutFlagsPtr))
    If lResult <> SQLITE_OK Then
        If eKind = ucsCfkMain Then
            pvFreeCtx lCtxPtr
        End If
        pvVfsOpen = lResult
        Exit Function
    End If
    If eKind = ucsCfkMain Then
        '--- the journal reads the salt through the main file when a hot journal rolls back first
        Call CopyMemory(uCtx, ByVal lCtxPtr, LenB(uCtx))
        uCtx.MainFilePtr = lFilePtr
        Call CopyMemory(ByVal lCtxPtr, uCtx, LenB(uCtx))
    End If
    Call PokePtr(lFilePtr + OFS_FILE_CTX, lCtxPtr)
    Call PokeLong(lFilePtr + OFS_FILE_KIND, eKind)
    Call PokePtr(lFilePtr, PeekPtr(lVfsPtr + OFS_VFS_METHODS))
    Exit Function
EH:
    pvVfsOpen = SQLITE_IOERR
End Function

Private Function pvIoClose(ByVal lFilePtr As LongPtr) As Long
    On Error GoTo EH
    pvIoClose = pvInvoke(pvGetSubMethod(lFilePtr, IDX_IO_CLOSE), Array(pvGetSubFile(lFilePtr)))
    If PeekLong(lFilePtr + OFS_FILE_KIND) = ucsCfkMain Then
        pvFreeCtx PeekPtr(lFilePtr + OFS_FILE_CTX)
    End If
    Exit Function
EH:
    pvIoClose = SQLITE_IOERR
End Function

Private Function pvIoRead(ByVal lFilePtr As LongPtr, ByVal lBufPtr As LongPtr, ByVal lAmt As Long, ByVal cyOffset As Currency) As Long
    Dim uCtx            As UcsOsqCipherCtx
    Dim lResult         As Long

    On Error GoTo EH
    lResult = pvLoadKeyedCtx(PeekPtr(lFilePtr + OFS_FILE_CTX), uCtx)
    If lResult <> SQLITE_OK Then
        pvIoRead = lResult
    ElseIf PeekLong(lFilePtr + OFS_FILE_KIND) = ucsCfkMain Then
        pvIoRead = pvReadMain(lFilePtr, uCtx, lBufPtr, lAmt, cyOffset)
    Else
        pvIoRead = pvReadJournal(lFilePtr, uCtx, lBufPtr, lAmt, cyOffset)
    End If
    Exit Function
EH:
    pvIoRead = SQLITE_IOERR_READ
End Function

Private Function pvIoWrite(ByVal lFilePtr As LongPtr, ByVal lBufPtr As LongPtr, ByVal lAmt As Long, ByVal cyOffset As Currency) As Long
    Dim uCtx            As UcsOsqCipherCtx
    Dim lResult         As Long

    On Error GoTo EH
    lResult = pvLoadKeyedCtx(PeekPtr(lFilePtr + OFS_FILE_CTX), uCtx)
    If lResult <> SQLITE_OK Then
        pvIoWrite = lResult
    ElseIf PeekLong(lFilePtr + OFS_FILE_KIND) = ucsCfkMain Then
        pvIoWrite = pvWriteMain(lFilePtr, uCtx, lBufPtr, lAmt, cyOffset)
    Else
        pvIoWrite = pvWriteJournal(lFilePtr, uCtx, lBufPtr, lAmt, cyOffset)
    End If
    Exit Function
EH:
    pvIoWrite = SQLITE_IOERR_WRITE
End Function

Private Function pvIoTruncate(ByVal lFilePtr As LongPtr, ByVal cySize As Currency) As Long
    On Error GoTo EH
    pvIoTruncate = pvInvoke(pvGetSubMethod(lFilePtr, IDX_IO_TRUNCATE), Array(pvGetSubFile(lFilePtr), cySize))
    Exit Function
EH:
    pvIoTruncate = SQLITE_IOERR
End Function

Private Function pvIoSync(ByVal lFilePtr As LongPtr, ByVal lFlags As Long) As Long
    On Error GoTo EH
    pvIoSync = pvInvoke(pvGetSubMethod(lFilePtr, IDX_IO_SYNC), Array(pvGetSubFile(lFilePtr), lFlags))
    Exit Function
EH:
    pvIoSync = SQLITE_IOERR
End Function

Private Function pvIoFileSize(ByVal lFilePtr As LongPtr, ByVal lSizePtr As LongPtr) As Long
    On Error GoTo EH
    pvIoFileSize = pvInvoke(pvGetSubMethod(lFilePtr, IDX_IO_FILESIZE), Array(pvGetSubFile(lFilePtr), lSizePtr))
    Exit Function
EH:
    pvIoFileSize = SQLITE_IOERR
End Function

Private Function pvIoLock(ByVal lFilePtr As LongPtr, ByVal lLevel As Long) As Long
    On Error GoTo EH
    pvIoLock = pvInvoke(pvGetSubMethod(lFilePtr, IDX_IO_LOCK), Array(pvGetSubFile(lFilePtr), lLevel))
    Exit Function
EH:
    pvIoLock = SQLITE_IOERR
End Function

Private Function pvIoUnlock(ByVal lFilePtr As LongPtr, ByVal lLevel As Long) As Long
    On Error GoTo EH
    pvIoUnlock = pvInvoke(pvGetSubMethod(lFilePtr, IDX_IO_UNLOCK), Array(pvGetSubFile(lFilePtr), lLevel))
    Exit Function
EH:
    pvIoUnlock = SQLITE_IOERR
End Function

Private Function pvIoCheckReservedLock(ByVal lFilePtr As LongPtr, ByVal lResOutPtr As LongPtr) As Long
    On Error GoTo EH
    pvIoCheckReservedLock = pvInvoke(pvGetSubMethod(lFilePtr, IDX_IO_CHECKRESERVEDLOCK), Array(pvGetSubFile(lFilePtr), lResOutPtr))
    Exit Function
EH:
    pvIoCheckReservedLock = SQLITE_IOERR
End Function

'--- PRAGMA rekey = 'password' of the main database, other pragmas go to SQLite
Private Function pvIoFileControl(ByVal lFilePtr As LongPtr, ByVal lOp As Long, ByVal lArgPtr As LongPtr) As Long
    Const SQLITE_FCNTL_PRAGMA               As Long = 14
    Dim sError          As String

    On Error GoTo EH
    If lOp = SQLITE_FCNTL_PRAGMA And PeekLong(lFilePtr + OFS_FILE_KIND) = ucsCfkMain Then
        If LCase$(Utf8ToString(PeekPtr(lArgPtr + PTR_SIZE))) = "rekey" Then
            sError = pvRekey(PeekPtr(lFilePtr + OFS_FILE_CTX), Utf8ToString(PeekPtr(lArgPtr + 2 * PTR_SIZE)))
            If LenB(sError) <> 0 Then
                Call PokePtr(lArgPtr, pvAllocSqliteString(sError))
                pvIoFileControl = SQLITE_ERROR
            End If
            Exit Function
        End If
    End If
    pvIoFileControl = pvInvoke(pvGetSubMethod(lFilePtr, IDX_IO_FILECONTROL), Array(pvGetSubFile(lFilePtr), lOp, lArgPtr))
    Exit Function
EH:
    pvIoFileControl = SQLITE_IOERR
End Function

Private Function pvIoSectorSize(ByVal lFilePtr As LongPtr) As Long
    On Error GoTo EH
    pvIoSectorSize = pvInvoke(pvGetSubMethod(lFilePtr, IDX_IO_SECTORSIZE), Array(pvGetSubFile(lFilePtr)))
    Exit Function
EH:
    pvIoSectorSize = 4096
End Function

Private Function pvIoDeviceCharacteristics(ByVal lFilePtr As LongPtr) As Long
    On Error GoTo EH
    pvIoDeviceCharacteristics = pvInvoke(pvGetSubMethod(lFilePtr, IDX_IO_DEVICECHARS), Array(pvGetSubFile(lFilePtr)))
    Exit Function
EH:
    pvIoDeviceCharacteristics = 0
End Function
