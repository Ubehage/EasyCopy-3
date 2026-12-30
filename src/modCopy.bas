Attribute VB_Name = "modCopy"
Option Explicit

'The copy engine, one file at a time (T2.1). Self-contained: needs only ICopyClient.cls.
'
'  - Small files (under 1 MB) go through Windows' CopyFileExW, which T0.4 measured 7-8 times faster than own
'    reads and writes for them. If it fails for any reason, the file goes to the own engine, which reads it
'    again and reports the failure as its own (cheap for a small file).
'  - Big files: the own engine, 4 MB blocks, unbuffered (FILE_FLAG_NO_BUFFERING, an aligned buffer from
'    VirtualAlloc) where the drive's sector size allows it, else buffered. The last block of an unbuffered
'    target is written padded to whole sectors and the file then cut to its exact size.
'  - The source is only ever opened for reading and shared for everything (read, write, delete), with
'    OPEN_EXISTING: nothing on it is created, changed or locked.
'  - Unicode names and paths over 260 characters (\\?\ paths, LongPath), 64-bit sizes and offsets.
'  - Every failure goes to the client (ICopyClient.CopyError) with its kind, path, offset and Windows error,
'    and the engine does what it answers. It never retries on its own, so it can't loop on a failing spot.
'  - An ignored read error (D8) cuts the file off at the failing point: the failed 4 MB block is read again
'    in 4 KB pieces up to the first piece that fails, so everything before the bad spot is saved at the
'    cost of one more failing read. The rest of the file is not read. A cut file keeps the time it was
'    written (not the source's), so it never looks complete.
'  - When the data is done: the source's timestamps (created, accessed, written) and attributes (read-only,
'    hidden, system, archive, not indexed), or plain attributes with ResetAttributes (as v2).
'  - An existing target is never emptied before the copy has succeeded (T5.1): the copy goes to a temporary
'    file beside it, which takes its place only when the copy is done (CopyOneFile, ReplaceTarget).
'  - Retry works after a drive was unplugged and plugged in again (T5.2): the file is opened again (CopyOwn).
'  - Verify after copy (T6.3, optional): a CRC-32 of each piece of the source is taken while it is copied, so
'    the source is still read once; the copy is then read back from the disk and compared piece by piece
'    (CheckCopy, VerifyCopy). The pieces' results are the map the copy window shows (CopyMapState).
'
'Sizes and offsets are "raw" Currency: the Currency's 64-bit integer is the number of bytes (value =
'bytes / 10000), so it can be passed to the API as a LARGE_INTEGER as it is.

Public Const COPYERR_OPENSOURCE As Long = 1    'the source can't be opened or read at all
Public Const COPYERR_READ As Long = 2          'a read failed (Offset: where the failed block starts)
Public Const COPYERR_CREATETARGET As Long = 3  'the target can't be created
Public Const COPYERR_WRITE As Long = 4         'a write failed (disk full, drive gone, ...)
Public Const COPYERR_TIMESTAMPS As Long = 5    'the timestamps could not be set
Public Const COPYERR_ATTRIBUTES As Long = 6    'the attributes could not be set
'Kinds of the job runner (modRun, T2.2), asked through CopyAsk:
Public Const COPYERR_TARGETEXISTS As Long = 7  'the target exists and Overwrite is off (WinError 0)
Public Const COPYERR_DELETE As Long = 8        'a source file or folder could not be deleted ("delete source")
Public Const COPYERR_LISTFOLDER As Long = 9    'a source folder could not be listed
Public Const COPYERR_CREATEFOLDER As Long = 10 'a target folder could not be created
'Verify after copy (T6.3):
Public Const COPYERR_VERIFY As Long = 11       'the copy differs from the source, or could not be read back (Offset: the first bad piece)

Public Const COPYANSWER_RETRY As Long = 1
Public Const COPYANSWER_IGNORE As Long = 2     'read: cut the file off here (D8); timestamps/attributes: go on
Public Const COPYANSWER_SKIPFILE As Long = 3   'the file is not copied; a part already written is removed
Public Const COPYANSWER_CANCELJOB As Long = 4  'as Skip file, and the job ends
Public Const COPYANSWER_OVERWRITE As Long = 5  'only for COPYERR_TARGETEXISTS

Public Const COPYRESULT_DONE As Long = 0
Public Const COPYRESULT_CUTOFF As Long = 1     'copied up to a read error, the rest is lost
Public Const COPYRESULT_SKIPPED As Long = 2
Public Const COPYRESULT_CANCELLED As Long = 3  'the client answered Cancel job
Public Const COPYRESULT_STOPPED As Long = 4    'the client's CopyProgress returned False

Public Const COPYMETHOD_WINDOWS As Long = 1    'CopyFileExW
Public Const COPYMETHOD_OWN As Long = 2

Public Type COPY_RESULT
  Status As Long       'COPYRESULT_*
  Method As Long       'COPYMETHOD_* that wrote the target (0 = none)
  Size As Currency     'the source's size (raw)
  Written As Currency  'and when it was written (a raw FILETIME), both as the copy began
  Copied As Currency   'bytes in the target (raw)
  Lost As Currency     'bytes of a cut file not copied (raw)
  Errors As Long       'failures reported to the client for this file
  KeptOld As Boolean   'cut off, and the existing target held as many bytes or more: it was kept (T5.1)
  Verified As Boolean  'verify after copy: the copy was read back and is the same as the source (T6.3)
  VerifyFailed As Boolean  'verify after copy: it differs (or could not be read back), and Ignore kept it
End Type

'The map of the verify after copy (T6.3), for the copy window: the file in CopyMapPieces pieces, each 0 = not
'checked yet, 1 = the same as the source, 2 = differs (or could not be read back). CopyMapActive is True while
'a file is being verified.
Global CopyMapActive As Boolean
Global CopyMapPieces As Long
Global CopyMapState() As Byte      '0 to CopyMapPieces - 1

Private Const BLOCK_SIZE As Long = 4194304     '4 MB
Private Const PIECE_SIZE As Long = 4096        'reads after a failed block (D8)
Private Const ALIGN_SIZE As Long = 4096        'unbuffered I/O: offsets and lengths are multiples of this
Private Const SMALL_FILE_RAW As Currency = 104.8576@   '1 MB
Private Const SPARE_RAW As Currency = 104.8576@        'free space kept beyond a temporary file (T5.1): 1 MB
Private Const TEMP_EXT As String = ".EasyCopy3.tmp"    'the temporary file beside an existing target (T5.1)
Private Const MAX_PIECES As Long = 4096        'verify (T6.3): a file has at most this many checksums
Private Const MIN_PIECE As Long = 4096         'and each covers at least this many bytes (a power of two)

Private Const GENERIC_READ As Long = &H80000000
Private Const GENERIC_WRITE As Long = &H40000000
Private Const FILE_WRITE_ATTRIBUTES As Long = &H100
Private Const FILE_SHARE_ALL As Long = &H7
Private Const FILE_SHARE_READWRITE As Long = &H3   'the target: SetSize may open a second handle to it
Private Const CREATE_ALWAYS As Long = 2
Private Const OPEN_EXISTING As Long = 3
Private Const FILE_FLAG_NO_BUFFERING As Long = &H20000000
Private Const FILE_FLAG_SEQUENTIAL_SCAN As Long = &H8000000
Private Const INVALID_HANDLE_VALUE As Long = -1
Private Const INVALID_FILE_ATTRIBUTES As Long = -1
Private Const FILE_BEGIN As Long = 0
Private Const FILE_ATTRIBUTE_READONLY As Long = &H1
Private Const FILE_ATTRIBUTE_HIDDEN As Long = &H2
Private Const FILE_ATTRIBUTE_SYSTEM As Long = &H4
Private Const FILE_ATTRIBUTE_DIRECTORY As Long = &H10
Private Const FILE_ATTRIBUTE_ARCHIVE As Long = &H20
Private Const FILE_ATTRIBUTE_NORMAL As Long = &H80
Private Const FILE_ATTRIBUTE_NOT_CONTENT_INDEXED As Long = &H2000
Private Const MEM_COMMIT As Long = &H1000
Private Const MEM_RESERVE As Long = &H2000
Private Const MEM_RELEASE As Long = &H8000&
Private Const PAGE_READWRITE As Long = &H4
Private Const PROGRESS_CANCEL As Long = 1
Private Const MOVEFILE_REPLACE_EXISTING As Long = &H1
Private Const MOVEFILE_WRITE_THROUGH As Long = &H8
Private Const COPY_FILE_NO_BUFFERING As Long = &H1000
Private Const DELETE_ACCESS As Long = &H10000
Private Const ERROR_INVALID_FUNCTION As Long = 1
Private Const ERROR_ACCESS_DENIED As Long = 5
Private Const ERROR_NOT_SUPPORTED As Long = 50
Private Const ERROR_INVALID_PARAMETER As Long = 87
Private Const ERROR_NOT_ENOUGH_MEMORY As Long = 8
Private Const ERROR_REQUEST_ABORTED As Long = 1235

Private Type CP_FILETIME
  Low As Long
  High As Long
End Type

Private Type CP_FILEDATA          'WIN32_FILE_ATTRIBUTE_DATA
  Attributes As Long
  Created As CP_FILETIME
  Accessed As CP_FILETIME
  Written As CP_FILETIME
  SizeHigh As Long
  SizeLow As Long
End Type

Private Type CP_LONGS
  Low As Long
  High As Long
End Type

Private Type CP_CUR
  Value As Currency
End Type

Private Declare Function CP_CreateFileW Lib "kernel32" Alias "CreateFileW" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function CP_ReadFile Lib "kernel32" Alias "ReadFile" (ByVal hFile As Long, ByVal lpBuffer As Long, ByVal nNumberOfBytesToRead As Long, lpNumberOfBytesRead As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function CP_WriteFile Lib "kernel32" Alias "WriteFile" (ByVal hFile As Long, ByVal lpBuffer As Long, ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function CP_SetFilePointerEx Lib "kernel32" Alias "SetFilePointerEx" (ByVal hFile As Long, ByVal liDistanceToMove As Currency, ByVal lpNewFilePointer As Long, ByVal dwMoveMethod As Long) As Long
Private Declare Function CP_SetEndOfFile Lib "kernel32" Alias "SetEndOfFile" (ByVal hFile As Long) As Long
Private Declare Function CP_SetFileTime Lib "kernel32" Alias "SetFileTime" (ByVal hFile As Long, lpCreationTime As Any, lpLastAccessTime As Any, lpLastWriteTime As Any) As Long
Private Declare Function CP_CloseHandle Lib "kernel32" Alias "CloseHandle" (ByVal hObject As Long) As Long
Private Declare Function CP_GetFileAttributesW Lib "kernel32" Alias "GetFileAttributesW" (ByVal lpFileName As Long) As Long
Private Declare Function CP_GetFileAttributesExW Lib "kernel32" Alias "GetFileAttributesExW" (ByVal lpFileName As Long, ByVal fInfoLevelId As Long, lpFileInformation As CP_FILEDATA) As Long
Private Declare Function CP_SetFileAttributesW Lib "kernel32" Alias "SetFileAttributesW" (ByVal lpFileName As Long, ByVal dwFileAttributes As Long) As Long
Private Declare Function CP_DeleteFileW Lib "kernel32" Alias "DeleteFileW" (ByVal lpFileName As Long) As Long
Private Declare Function CP_CopyFileExW Lib "kernel32" Alias "CopyFileExW" (ByVal lpExistingFileName As Long, ByVal lpNewFileName As Long, ByVal lpProgressRoutine As Long, ByVal lpData As Long, ByVal pbCancel As Long, ByVal dwCopyFlags As Long) As Long
Private Declare Function CP_GetDiskFreeSpaceW Lib "kernel32" Alias "GetDiskFreeSpaceW" (ByVal lpRootPathName As Long, lpSectorsPerCluster As Long, lpBytesPerSector As Long, lpNumberOfFreeClusters As Long, lpTotalNumberOfClusters As Long) As Long
Private Declare Function CP_VirtualAlloc Lib "kernel32" Alias "VirtualAlloc" (ByVal lpAddress As Long, ByVal dwSize As Long, ByVal flAllocationType As Long, ByVal flProtect As Long) As Long
Private Declare Function CP_VirtualFree Lib "kernel32" Alias "VirtualFree" (ByVal lpAddress As Long, ByVal dwSize As Long, ByVal dwFreeType As Long) As Long
Private Declare Function CP_MoveFileExW Lib "kernel32" Alias "MoveFileExW" (ByVal lpExistingFileName As Long, ByVal lpNewFileName As Long, ByVal dwFlags As Long) As Long
Private Declare Function CP_GetDiskFreeSpaceExW Lib "kernel32" Alias "GetDiskFreeSpaceExW" (ByVal lpDirectoryName As Long, lpFreeBytesAvailable As Currency, lpTotalNumberOfBytes As Currency, lpTotalNumberOfFreeBytes As Currency) As Long
Private Declare Function CP_FlushFileBuffers Lib "kernel32" Alias "FlushFileBuffers" (ByVal hFile As Long) As Long
Private Declare Function CP_GetVersion Lib "kernel32" Alias "GetVersion" () As Long
Private Declare Function CP_GetFileSizeEx Lib "kernel32" Alias "GetFileSizeEx" (ByVal hFile As Long, lpFileSize As Currency) As Long
Private Declare Function CP_RtlComputeCrc32 Lib "ntdll" Alias "RtlComputeCrc32" (ByVal dwInitial As Long, ByVal pData As Long, ByVal iLen As Long) As Long
Private Declare Function CP_GetModuleHandleW Lib "kernel32" Alias "GetModuleHandleW" (ByVal lpModuleName As Long) As Long
Private Declare Function CP_GetProcAddress Lib "kernel32" Alias "GetProcAddress" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Private Declare Sub CP_CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, ByVal Source As Long, ByVal Length As Long)

Dim m_Buffer As Long              'BLOCK_SIZE bytes from VirtualAlloc (page-aligned), kept until CopyCleanup
Dim m_Client As ICopyClient       'the client during CopyFileExW (for its progress callback)
Dim m_Stopped As Boolean          'the client stopped CopyFileExW
Dim m_RootName() As String        'sector-size answers per volume root (CanUnbuffer)
Dim m_RootOK() As Boolean
Dim m_RootCount As Long
'Verify after copy (T6.3): CRC32 per piece of the source (taken while copying) and of the copy (read back).
Dim m_PieceSize As Double         'bytes per piece, a power of two
Dim m_SrcCrc() As Long            '0 to CopyMapPieces - 1
Dim m_DstCrc() As Long
Dim m_CrcWay As Long              '0 = not decided yet, 1 = ntdll's RtlComputeCrc32, 2 = own table (CrcOwn)
Dim m_CrcTable(0 To 255) As Long
Dim m_CrcBytes() As Byte          'CrcOwn's copy of the data

'--- Public ---

'The answers that make sense for a kind of failure, as bits: 2 ^ COPYANSWER_*.
Public Function CopyAnswersFor(ByVal Kind As Long) As Long
  Select Case Kind
    Case COPYERR_READ, COPYERR_VERIFY
      CopyAnswersFor = (AnswerBit(COPYANSWER_RETRY) Or AnswerBit(COPYANSWER_IGNORE) Or AnswerBit(COPYANSWER_SKIPFILE) Or AnswerBit(COPYANSWER_CANCELJOB))
    Case COPYERR_TIMESTAMPS, COPYERR_ATTRIBUTES, COPYERR_DELETE
      CopyAnswersFor = (AnswerBit(COPYANSWER_RETRY) Or AnswerBit(COPYANSWER_IGNORE) Or AnswerBit(COPYANSWER_CANCELJOB))
    Case COPYERR_TARGETEXISTS
      CopyAnswersFor = (AnswerBit(COPYANSWER_OVERWRITE) Or AnswerBit(COPYANSWER_SKIPFILE) Or AnswerBit(COPYANSWER_CANCELJOB))
    Case Else
      CopyAnswersFor = (AnswerBit(COPYANSWER_RETRY) Or AnswerBit(COPYANSWER_SKIPFILE) Or AnswerBit(COPYANSWER_CANCELJOB))
  End Select
End Function

Public Function AnswerBit(ByVal Answer As Long) As Long
  AnswerBit = CLng(2 ^ Answer)
End Function

'A path the Unicode API takes beyond 260 characters: C:\x -> \\?\C:\x, \\server\share -> \\?\UNC\server\share.
'Expects a full path without "." or ".." parts.
Public Function LongPath(Path As String) As String
  If Left$(Path, 4) = "\\?\" Then
    LongPath = Path
  ElseIf Left$(Path, 2) = "\\" Then
    LongPath = ("\\?\UNC\" & Mid$(Path, 3))
  ElseIf Mid$(Path, 2, 1) = ":" Then
    LongPath = ("\\?\" & Path)
  Else
    LongPath = Path
  End If
End Function

'Copies Source to Target (full paths), overwriting a target that exists. Returns Result.Status.
'An existing target is replaced only when the copy is done (T5.1): the copy is written to a temporary file
'beside it (TempName), which then takes its place (ReplaceTarget). Until then the old target stays as it
'was, also after Skip file, Cancel job, Stop or a crash. A copy cut off by a read error (D8) replaces it
'only if it holds more bytes than the old target, else the old target is kept (Result.KeptOld). If the
'drive has no room for the temporary file beside the old target, the old target is deleted first and the
'copy is written as a new file (DeleteOld, T5.5). A new target is written directly (there is nothing to
'protect).
'Verify (T6.3): every file goes through the own engine, which takes a checksum of each piece of the source as
'it reads it; the finished copy is then read back and compared (CheckCopy), before it replaces an old target.
'The source is still read only once.
'ToDisk: the copy has reached the disk when this returns (its source is deleted next).
Public Function CopyOneFile(Source As String, Target As String, Client As ICopyClient, ByVal ResetAttributes As Boolean, Result As COPY_RESULT, Optional ByVal Verify As Boolean = False, Optional ByVal ToDisk As Boolean = False) As Long
  Dim src As String, dst As String, tmp As String, info As CP_FILEDATA, old As CP_FILEDATA, st As Long, a As Long
  Dim hadOld As Boolean
  Result.Status = COPYRESULT_DONE
  Result.Method = 0
  Result.Size = 0
  Result.Copied = 0
  Result.Lost = 0
  Result.Errors = 0
  Result.KeptOld = False
  Result.Verified = False
  Result.VerifyFailed = False
  src = LongPath(Source)
  dst = LongPath(Target)
  'The source's attributes, times and size, without opening it.
  Do
    If CP_GetFileAttributesExW(StrPtr(src), 0, info) <> 0 Then Exit Do
    a = Ask(Client, COPYERR_OPENSOURCE, Source, 0, Err.LastDllError, Result)
    If a <> COPYANSWER_RETRY Then
      CopyOneFile = EndFile(Result, AnswerStatus(a))
      Exit Function
    End If
  Loop
  Result.Size = SizeOf(info)
  Result.Written = TimeOf(info.Written)
  tmp = dst
  If CP_GetFileAttributesExW(StrPtr(dst), 0, old) <> 0 Then
    If (old.Attributes And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
      hadOld = True
      If RoomFor(dst, Result.Size) Then tmp = TempName(dst)
    End If
  End If
  If tmp <> dst Then
    ClearFile tmp      'left by a copy that never ended (the worker was killed)
  ElseIf hadOld Then
    st = DeleteOld(dst, Target, Client, Result)
    If st <> -1 Then
      CopyOneFile = EndFile(Result, st)
      Exit Function
    End If
  Else
    PrepareTarget dst
  End If
  st = -1
  If (Result.Size < SMALL_FILE_RAW) And (Verify = False) Then st = CopyWithWindows(src, tmp, Client, Result, ToDisk)
  Do
    If st = -1 Then
      Result.Lost = 0
      st = CopyOwn(src, tmp, Source, Target, Client, Result, Verify, ToDisk)
    End If
    If Verify And ((st = COPYRESULT_DONE) Or (st = COPYRESULT_CUTOFF)) Then
      'The copy read back; -1: Retry (copy it again).
      st = CheckCopy(tmp, Target, Client, Result, st)
      If st <> -1 Then Exit Do
    Else
      Exit Do
    End If
  Loop
  If tmp <> dst Then
    If (st = COPYRESULT_DONE) Or (st = COPYRESULT_CUTOFF) Then st = ReplaceTarget(tmp, dst, Target, info, old, Client, (st = COPYRESULT_CUTOFF), Result, st, ToDisk)
  End If
  If ((st = COPYRESULT_DONE) Or (st = COPYRESULT_CUTOFF)) And (Result.KeptOld = False) Then st = FinishFile(dst, Target, info, Client, ResetAttributes, (st = COPYRESULT_CUTOFF), Result, st)
  CopyOneFile = EndFile(Result, st)
End Function

'Test programs only: which CRC-32 the verify uses (1 = ntdll's RtlComputeCrc32, 2 = CrcOwn), to check that
'both give the same sums. 0 = decide by itself (the normal case).
Public Sub CopySetCrcWay(ByVal Way As Long)
  m_CrcWay = Way
End Sub

'Frees the copy buffer (when the worker ends).
Public Sub CopyCleanup()
  If m_Buffer <> 0 Then Call CP_VirtualFree(m_Buffer, 0, MEM_RELEASE)
  m_Buffer = 0
End Sub

'CopyFileExW's progress routine (called on this thread, inside CopyFileExW).
Public Function CopyFileProgress(ByVal TotalFileSize As Currency, ByVal TotalBytesTransferred As Currency, ByVal StreamSize As Currency, ByVal StreamBytesTransferred As Currency, ByVal StreamNumber As Long, ByVal CallbackReason As Long, ByVal hSourceFile As Long, ByVal hDestinationFile As Long, ByVal lpData As Long) As Long
  On Error Resume Next
  If m_Client Is Nothing Then Exit Function
  If m_Client.CopyProgress(TotalBytesTransferred) = False Then
    m_Stopped = True
    CopyFileProgress = PROGRESS_CANCEL
  End If
End Function

'--- The two ways of copying ---

'CopyFileExW. Returns a COPYRESULT_*, or -1 if it failed (the own engine then tries the file). ToDisk: written past the
'cache (its streams too; Windows Vista and later), and on the disk when it returns.
Private Function CopyWithWindows(src As String, dst As String, Client As ICopyClient, Result As COPY_RESULT, ByVal ToDisk As Boolean) As Long
  Dim r As Long, e As Long, fl As Long
  If ToDisk And ((CP_GetVersion() And &HFF&) >= 6) Then fl = COPY_FILE_NO_BUFFERING
  Set m_Client = Client
  m_Stopped = False
  r = CP_CopyFileExW(StrPtr(src), StrPtr(dst), AddressOf CopyFileProgress, 0, 0, fl)
  e = Err.LastDllError
  If (r <> 0) And ToDisk Then
    e = FileToDisk(dst)
    If e <> 0 Then
      ClearFile dst      'the own engine writes it again
      r = 0
    End If
  End If
  Set m_Client = Nothing
  If r <> 0 Then
    Result.Method = COPYMETHOD_WINDOWS
    Result.Copied = Result.Size
    CopyWithWindows = COPYRESULT_DONE
  ElseIf m_Stopped Or (e = ERROR_REQUEST_ABORTED) Then
    Call CP_DeleteFileW(StrPtr(dst))
    CopyWithWindows = COPYRESULT_STOPPED
  Else
    CopyWithWindows = -1
  End If
End Function

'The own engine. Source and Target are the paths shown to the client; dst is the file written (the target,
'or the temporary file of CopyOneFile).
'Retry after a read or write error works also when the drive was unplugged and plugged in again (T5.2): the
'old handle can't be used any more then. The source is opened again (as before: read-only, shared, nothing
'created) and read on from where it stopped. A write handle that no longer works is replaced by a new
'target file, written again from the start: what went through the old handle may never have reached the
'disk. That file is always one of this copy (new, temporary, or an old target already overwritten in place).
Private Function CopyOwn(src As String, dst As String, Source As String, Target As String, Client As ICopyClient, Result As COPY_RESULT, ByVal Verify As Boolean, ByVal ToDisk As Boolean) As Long
  Dim hs As Long, hd As Long, srcRaw As Boolean, dstRaw As Boolean, e As Long, a As Long, st As Long
  Dim done As Currency, got As Long, wlen As Long, written As Long, ok As Long, cut As Boolean, again As Boolean
  hs = INVALID_HANDLE_VALUE
  hd = INVALID_HANDLE_VALUE
  If m_Buffer = 0 Then m_Buffer = CP_VirtualAlloc(0, BLOCK_SIZE, (MEM_COMMIT Or MEM_RESERVE), PAGE_READWRITE)
  If m_Buffer = 0 Then
    a = Ask(Client, COPYERR_READ, Source, 0, ERROR_NOT_ENOUGH_MEMORY, Result)
    If a = COPYANSWER_CANCELJOB Then CopyOwn = COPYRESULT_CANCELLED Else CopyOwn = COPYRESULT_SKIPPED
    Exit Function
  End If
  srcRaw = CanUnbuffer(Source)
  dstRaw = CanUnbuffer(Target)
  If Verify Then StartPieces Result.Size
  Do
    hs = OpenSource(src, srcRaw)
    If hs <> INVALID_HANDLE_VALUE Then Exit Do
    a = Ask(Client, COPYERR_OPENSOURCE, Source, 0, Err.LastDllError, Result)
    If a <> COPYANSWER_RETRY Then
      CopyOwn = AnswerStatus(a)
      Exit Function
    End If
  Loop
  Do
    hd = OpenTarget(dst, dstRaw)
    If hd <> INVALID_HANDLE_VALUE Then Exit Do
    a = Ask(Client, COPYERR_CREATETARGET, Target, 0, Err.LastDllError, Result)
    If a <> COPYANSWER_RETRY Then
      Call CP_CloseHandle(hs)
      CopyOwn = AnswerStatus(a)
      Exit Function
    End If
  Loop
  Result.Method = COPYMETHOD_OWN
  st = COPYRESULT_DONE

FromStart:
  done = 0
  Do
    'Read a block.
    cut = False
    Do
      got = 0
      ok = 0
      If hs <> INVALID_HANDLE_VALUE Then
        If SeekTo(hs, done) Then ok = CP_ReadFile(hs, m_Buffer, BLOCK_SIZE, got, 0)
        If ok <> 0 Then Exit Do
        e = Err.LastDllError
      End If
      a = Ask(Client, COPYERR_READ, Source, done, e, Result)
      If a = COPYANSWER_IGNORE Then
        If hs <> INVALID_HANDLE_VALUE Then
          got = ReadPieces(hs, done, cut)
        Else
          cut = True
        End If
        Exit Do
      ElseIf a <> COPYANSWER_RETRY Then
        st = AnswerStatus(a)
        GoTo Abort
      End If
      'Retry: the source again, through a new handle (T5.2). If it can't be opened (the drive is not back
      'yet), that error is the next one asked about.
      If hs <> INVALID_HANDLE_VALUE Then Call CP_CloseHandle(hs)
      hs = OpenSource(src, srcRaw)
      e = Err.LastDllError
    Loop
    'Write it.
    again = False
    If got > 0 Then
      wlen = got
      If dstRaw Then wlen = (((got + (ALIGN_SIZE - 1)) \ ALIGN_SIZE) * ALIGN_SIZE)
      Do
        written = 0
        ok = 0
        If hd <> INVALID_HANDLE_VALUE Then
          If SeekTo(hd, done) Then ok = CP_WriteFile(hd, m_Buffer, wlen, written, 0)
          If (ok <> 0) And (written = wlen) Then Exit Do
          If ok <> 0 Then e = 112 Else e = Err.LastDllError     'a short write without an error: disk full
        End If
        a = Ask(Client, COPYERR_WRITE, Target, done, e, Result)
        If a <> COPYANSWER_RETRY Then
          st = AnswerStatus(a)
          GoTo Abort
        End If
        'Retry: on the same handle while it works (a full disk that has room now); else a new target file,
        'written from the start (T5.2).
        If HandleWorks(hd) = False Then
          If hd <> INVALID_HANDLE_VALUE Then Call CP_CloseHandle(hd)
          hd = OpenTarget(dst, dstRaw)
          e = Err.LastDllError
          If hd <> INVALID_HANDLE_VALUE Then
            again = True
            Exit Do
          End If
        End If
      Loop
      If again = False Then
        If Verify Then AddCrc m_SrcCrc, done, got
        done = (done + (CCur(got) / 10000@))
      End If
    End If
    If again Then
      done = 0
      If Verify Then StartPieces Result.Size
    Else
      If cut Then
        st = COPYRESULT_CUTOFF
        Exit Do
      End If
      If Client.CopyProgress(done) = False Then
        st = COPYRESULT_STOPPED
        GoTo Abort
      End If
      If got < BLOCK_SIZE Then Exit Do     'the end of the file
    End If
  Loop
  'An unbuffered target was written in whole sectors: cut it to the exact size.
  If dstRaw Then
    If SetSize(hd, dst, done) = False Then
      Do
        a = Ask(Client, COPYERR_WRITE, Target, done, Err.LastDllError, Result)
        If a <> COPYANSWER_RETRY Then
          st = AnswerStatus(a)
          GoTo Abort
        End If
        If SetSize(hd, dst, done) Then Exit Do
      Loop
    End If
  End If
  'What Windows still holds back must reach the disk. If it can't, what was lost is not known: Retry writes the file again
  'from the start.
  If ToDisk Then
    e = EndWriting(hd)
    If e <> 0 Then
      a = Ask(Client, COPYERR_WRITE, Target, 0, e, Result)
      If a <> COPYANSWER_RETRY Then
        st = AnswerStatus(a)
        GoTo Abort
      End If
      Call CP_CloseHandle(hd)
      Do
        hd = OpenTarget(dst, dstRaw)
        If hd <> INVALID_HANDLE_VALUE Then Exit Do
        a = Ask(Client, COPYERR_CREATETARGET, Target, 0, Err.LastDllError, Result)
        If a <> COPYANSWER_RETRY Then
          st = AnswerStatus(a)
          GoTo Abort
        End If
      Loop
      If Verify Then StartPieces Result.Size
      st = COPYRESULT_DONE
      If hs = INVALID_HANDLE_VALUE Then
        hs = OpenSource(src, srcRaw)
        e = Err.LastDllError
      End If
      GoTo FromStart
    End If
  End If
  If hs <> INVALID_HANDLE_VALUE Then Call CP_CloseHandle(hs)
  Call CP_CloseHandle(hd)
  Result.Copied = done
  If st = COPYRESULT_CUTOFF Then
    If Result.Size > done Then Result.Lost = (Result.Size - done)
  End If
  CopyOwn = st
  Exit Function

Abort:
  If hs <> INVALID_HANDLE_VALUE Then Call CP_CloseHandle(hs)
  If hd <> INVALID_HANDLE_VALUE Then Call CP_CloseHandle(hd)
  Call CP_DeleteFileW(StrPtr(dst))
  Result.Copied = 0
  CopyOwn = st
End Function

'After a block failed and the client answered Ignore (D8): reads the block at Offset again in 4 KB pieces
'into the buffer, up to the first piece that fails (Cut = True) or the end of the file. Returns the bytes
'read. If every piece reads, the failure is gone and the copy goes on (Cut = False).
Private Function ReadPieces(ByVal h As Long, ByVal Offset As Currency, Cut As Boolean) As Long
  Dim p As Long, g As Long, ok As Long
  Cut = False
  For p = 0 To (BLOCK_SIZE - PIECE_SIZE) Step PIECE_SIZE
    g = 0
    ok = 0
    If SeekTo(h, (Offset + (CCur(p) / 10000@))) Then ok = CP_ReadFile(h, (m_Buffer + p), PIECE_SIZE, g, 0)
    If ok = 0 Then
      Cut = True
      ReadPieces = p
      Exit Function
    End If
    If g < PIECE_SIZE Then
      ReadPieces = (p + g)
      Exit Function
    End If
  Next
  ReadPieces = BLOCK_SIZE
End Function

'--- Verify after copy (T6.3) ---

'Splits a file of Size (raw) into pieces for the checksums: at least MIN_PIECE bytes each, a power of two, at
'most MAX_PIECES of them. The map shows nothing checked yet.
Private Sub StartPieces(ByVal Size As Currency)
  Dim b As Double, n As Long
  b = CDbl(Size * 10000@)
  m_PieceSize = MIN_PIECE
  Do While (b / m_PieceSize) > MAX_PIECES
    m_PieceSize = (m_PieceSize * 2#)
  Loop
  n = CLng(Int((b + (m_PieceSize - 1#)) / m_PieceSize))
  CopyMapActive = False
  CopyMapPieces = n
  If n < 1 Then n = 1
  ReDim m_SrcCrc(0 To (n - 1))
  ReDim m_DstCrc(0 To (n - 1))
  ReDim CopyMapState(0 To (n - 1))
End Sub

'Adds Length bytes of the buffer (data of the file from Offset, raw) to the checksums of their pieces. Bytes
'beyond the pieces (a source that grew while it was copied) have none. A raw Currency becomes bytes as
'CDbl(x * 10000@), which is exact; CDbl(x) * 10000# is not (12 MB became 12582911.999...).
Private Sub AddCrc(Crc() As Long, ByVal Offset As Currency, ByVal Length As Long)
  Dim pos As Double, p As Long, within As Double, n As Long, used As Long
  pos = CDbl(Offset * 10000@)
  Do While used < Length
    p = CLng(Int(pos / m_PieceSize))
    If p >= CopyMapPieces Then Exit Do
    within = (pos - (CDbl(p) * m_PieceSize))
    If (m_PieceSize - within) < CDbl(Length - used) Then n = CLng(m_PieceSize - within) Else n = (Length - used)
    If n < 1 Then Exit Do     'never (positions are whole bytes: Currency * 10000@ is exact); never loop
    Crc(p) = CrcOf(Crc(p), (m_Buffer + used), n)
    used = (used + n)
    pos = (pos + n)
  Loop
End Sub

'CRC-32 (the one of ZIP) of Length bytes at Address, going on from Crc. ntdll's RtlComputeCrc32 where it is
'there; else the same sum computed here (CrcOwn).
Private Function CrcOf(ByVal Crc As Long, ByVal Address As Long, ByVal Length As Long) As Long
  Dim h As Long
  If m_CrcWay = 0 Then
    h = CP_GetModuleHandleW(StrPtr("ntdll.dll"))
    If h <> 0 Then
      If CP_GetProcAddress(h, "RtlComputeCrc32") <> 0 Then m_CrcWay = 1
    End If
    If m_CrcWay = 0 Then m_CrcWay = 2
  End If
  If m_CrcWay = 1 Then
    CrcOf = CP_RtlComputeCrc32(Crc, Address, Length)
  Else
    CrcOf = CrcOwn(Crc, Address, Length)
  End If
End Function

'CRC-32 (polynomial EDB88320, the same result as RtlComputeCrc32) without ntdll.
Private Function CrcOwn(ByVal Crc As Long, ByVal Address As Long, ByVal Length As Long) As Long
  Dim i As Long, j As Long, c As Long
  If m_CrcTable(1) = 0 Then
    For i = 0 To 255
      c = i
      For j = 1 To 8
        If (c And 1) <> 0 Then
          c = (((c And &HFFFFFFFE) \ 2) And &H7FFFFFFF) Xor &HEDB88320
        Else
          c = (((c And &HFFFFFFFE) \ 2) And &H7FFFFFFF)
        End If
      Next
      m_CrcTable(i) = c
    Next
  End If
  If Length <= 0 Then
    CrcOwn = Crc
    Exit Function
  End If
  ReDim m_CrcBytes(0 To (Length - 1))
  CP_CopyMemory m_CrcBytes(0), Address, Length
  c = Not Crc
  For i = 0 To (Length - 1)
    c = ((((c And &HFFFFFF00) \ &H100&) And &HFFFFFF) Xor m_CrcTable((c Xor m_CrcBytes(i)) And &HFF&))
  Next
  CrcOwn = Not c
End Function

'After the copy (Status: done or cut off): reads the written file (dst: the target or its temporary file) back
'and compares it with the source's checksums. The same: Status (Result.Verified). Else the client is asked
'(COPYERR_VERIFY, at the first piece that differs): Retry returns -1 (copy the file again), Ignore keeps the
'copy (Result.VerifyFailed), Skip file and Cancel job remove it. Stop during the verify removes it too.
Private Function CheckCopy(dst As String, Target As String, Client As ICopyClient, Result As COPY_RESULT, ByVal Status As Long) As Long
  Dim r As Long, badAt As Currency, e As Long, a As Long
  r = VerifyCopy(dst, Target, Result.Copied, Client, badAt, e)
  'The map stays on while the question is open; it goes when this file is done with.
  If r = 0 Then
    Result.Verified = True
    CopyMapActive = False
    CheckCopy = Status
    Exit Function
  End If
  If r = 2 Then
    CopyMapActive = False
    ClearFile dst
    Result.Copied = 0
    CheckCopy = COPYRESULT_STOPPED
    Exit Function
  End If
  a = Ask(Client, COPYERR_VERIFY, Target, badAt, e, Result)
  CopyMapActive = False
  Select Case a
    Case COPYANSWER_RETRY
      CheckCopy = -1
    Case COPYANSWER_IGNORE
      Result.VerifyFailed = True
      CheckCopy = Status
    Case Else
      ClearFile dst
      Result.Copied = 0
      CheckCopy = AnswerStatus(a)
  End Select
End Function

'Reads Length bytes (raw) of the written file back (unbuffered where the volume allows it, so they come from
'the disk, not from the cache) and compares each piece's checksum with the source's. Fills CopyMapState as it
'goes and tells the client (VerifyProgress). A block that can't be read counts as different, and the next one
'is read (it never stops at a bad spot). Returns 0 = the same, 1 = differs (BadAt: where the first bad piece
'starts, raw; WinError: the read error, 0 = the data differs), 2 = stopped by the client.
Private Function VerifyCopy(dst As String, Target As String, ByVal Length As Currency, Client As ICopyClient, BadAt As Currency, WinError As Long) As Long
  Dim h As Long, raw As Boolean, total As Double, pos As Double, got As Long, ok As Long, n As Long
  Dim p As Long, nextP As Long, lastP As Long, i As Long, bad As Boolean, ends As Double, e As Long
  BadAt = 0
  WinError = 0
  total = CDbl(Length * 10000@)
  If total > (CDbl(CopyMapPieces) * m_PieceSize) Then total = (CDbl(CopyMapPieces) * m_PieceSize)
  'Pieces past the copied length (a cut-off copy) are not checked.
  lastP = (CLng(Int((total + (m_PieceSize - 1#)) / m_PieceSize)) - 1)
  For i = 0 To (CopyMapPieces - 1)
    m_DstCrc(i) = 0
    CopyMapState(i) = 0
  Next
  CopyMapActive = True
  If Client.VerifyProgress(0) = False Then
    VerifyCopy = 2
    GoTo EndVerify
  End If
  If total <= 0 Then GoTo EndVerify
  raw = CanUnbuffer(Target)
  h = OpenForVerify(dst, raw)
  If h = INVALID_HANDLE_VALUE Then
    WinError = Err.LastDllError
    For i = 0 To lastP
      CopyMapState(i) = 2
    Next
    VerifyCopy = 1
    GoTo EndVerify
  End If
  nextP = 0
  pos = 0
  Do While pos < total
    got = 0
    ok = 0
    If SeekTo(h, CCur(pos / 10000#)) Then ok = CP_ReadFile(h, m_Buffer, BLOCK_SIZE, got, 0)
    If ok = 0 Then e = Err.LastDllError
    If (total - pos) < CDbl(BLOCK_SIZE) Then n = CLng(total - pos) Else n = BLOCK_SIZE
    If (ok <> 0) And (got < n) Then
      'Shorter than it was written: the rest of the block is missing.
      e = 38   'ERROR_HANDLE_EOF
      ok = 0
    End If
    If ok = 0 Then
      'This block is bad: every piece it touches differs.
      If WinError = 0 Then WinError = e
      p = CLng(Int(pos / m_PieceSize))
      ends = (pos + n)
      Do While (p <= lastP)
        If (CDbl(p) * m_PieceSize) >= ends Then Exit Do
        CopyMapState(p) = 2
        p = (p + 1)
      Loop
    Else
      AddCrc m_DstCrc, CCur(pos / 10000#), n
    End If
    pos = (pos + n)
    'The pieces that are complete now.
    Do While nextP <= lastP
      ends = ((CDbl(nextP) + 1#) * m_PieceSize)
      If ends > total Then ends = total
      If ends > pos Then Exit Do
      If CopyMapState(nextP) <> 2 Then
        If m_DstCrc(nextP) = m_SrcCrc(nextP) Then CopyMapState(nextP) = 1 Else CopyMapState(nextP) = 2
      End If
      If (CopyMapState(nextP) = 2) And (bad = False) Then
        bad = True
        BadAt = CCur((CDbl(nextP) * m_PieceSize) / 10000#)
      End If
      nextP = (nextP + 1)
    Loop
    If Client.VerifyProgress(CCur(pos / 10000#)) = False Then
      Call CP_CloseHandle(h)
      VerifyCopy = 2
      GoTo EndVerify
    End If
  Loop
  Call CP_CloseHandle(h)
  If bad Then VerifyCopy = 1 Else WinError = 0

EndVerify:
End Function

'Opens a written file for reading it back: shared for everything, unbuffered where the volume allows it (Raw).
Private Function OpenForVerify(dst As String, Raw As Boolean) As Long
  Dim h As Long
  If Raw Then
    h = CP_CreateFileW(StrPtr(dst), GENERIC_READ, FILE_SHARE_ALL, 0, OPEN_EXISTING, FILE_FLAG_NO_BUFFERING, 0)
    If (h <> INVALID_HANDLE_VALUE) Or (Err.LastDllError <> ERROR_INVALID_PARAMETER) Then
      OpenForVerify = h
      Exit Function
    End If
    Raw = False
  End If
  OpenForVerify = CP_CreateFileW(StrPtr(dst), GENERIC_READ, FILE_SHARE_ALL, 0, OPEN_EXISTING, FILE_FLAG_SEQUENTIAL_SCAN, 0)
End Function

'--- Helpers ---

'Asks the client about a failure and counts it. An answer that does not fit the kind becomes the nearest
'one that does.
Private Function Ask(Client As ICopyClient, ByVal Kind As Long, Path As String, ByVal Offset As Currency, ByVal WinError As Long, Result As COPY_RESULT) As Long
  Result.Errors = (Result.Errors + 1)
  Ask = CopyAsk(Client, Kind, Path, Offset, WinError)
End Function

'Asks the client about a failure (also for the job runner's kinds). An answer that does not fit the kind
'becomes the nearest one that does; an unknown answer is Cancel job.
Public Function CopyAsk(Client As ICopyClient, ByVal Kind As Long, Path As String, ByVal Offset As Currency, ByVal WinError As Long) As Long
  Dim a As Long, allowed As Long
  a = Client.CopyError(Kind, Path, Offset, WinError)
  allowed = CopyAnswersFor(Kind)
  If (a < COPYANSWER_RETRY) Or (a > COPYANSWER_OVERWRITE) Then a = COPYANSWER_CANCELJOB
  If (allowed And AnswerBit(a)) = 0 Then
    If (a = COPYANSWER_IGNORE) And ((allowed And AnswerBit(COPYANSWER_SKIPFILE)) <> 0) Then
      a = COPYANSWER_SKIPFILE
    ElseIf (a = COPYANSWER_SKIPFILE) And ((allowed And AnswerBit(COPYANSWER_IGNORE)) <> 0) Then
      a = COPYANSWER_IGNORE
    Else
      a = COPYANSWER_CANCELJOB
    End If
  End If
  CopyAsk = a
End Function

Private Function AnswerStatus(ByVal Answer As Long) As Long
  If Answer = COPYANSWER_CANCELJOB Then AnswerStatus = COPYRESULT_CANCELLED Else AnswerStatus = COPYRESULT_SKIPPED
End Function

Private Function EndFile(Result As COPY_RESULT, ByVal Status As Long) As Long
  Result.Status = Status
  If (Status <> COPYRESULT_DONE) And (Status <> COPYRESULT_CUTOFF) And (Status <> COPYRESULT_CANCELLED) Then Result.Copied = 0
  EndFile = Status
End Function

Private Function SeekTo(ByVal h As Long, ByVal Offset As Currency) As Boolean
  SeekTo = (CP_SetFilePointerEx(h, Offset, 0, FILE_BEGIN) <> 0)
End Function

'Sets the end of the target. If the unbuffered handle refuses an unaligned end, it is done through a
'second, buffered handle.
Private Function SetSize(ByVal h As Long, dst As String, ByVal Size As Currency) As Boolean
  Dim h2 As Long
  If SeekTo(h, Size) Then
    If CP_SetEndOfFile(h) <> 0 Then
      SetSize = True
      Exit Function
    End If
  End If
  h2 = CP_CreateFileW(StrPtr(dst), GENERIC_WRITE, FILE_SHARE_ALL, 0, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, 0)
  If h2 = INVALID_HANDLE_VALUE Then Exit Function
  If SeekTo(h2, Size) Then SetSize = (CP_SetEndOfFile(h2) <> 0)
  Call CP_CloseHandle(h2)
End Function

'Brings what was written to an open file to the disk. Returns 0, or the Windows error (a file system without this has none).
Private Function EndWriting(ByVal h As Long) As Long
  Dim e As Long
  If CP_FlushFileBuffers(h) <> 0 Then Exit Function
  e = Err.LastDllError
  If (e <> ERROR_INVALID_FUNCTION) And (e <> ERROR_NOT_SUPPORTED) Then EndWriting = e
End Function

'The same for a finished file. A read-only one is writable meanwhile (else it can't be opened for this).
Private Function FileToDisk(Path As String) As Long
  Dim h As Long, a As Long, ro As Boolean
  a = CP_GetFileAttributesW(StrPtr(Path))
  If a <> INVALID_FILE_ATTRIBUTES Then ro = ((a And FILE_ATTRIBUTE_READONLY) <> 0)
  If ro Then Call CP_SetFileAttributesW(StrPtr(Path), (a And (Not FILE_ATTRIBUTE_READONLY)))
  h = CP_CreateFileW(StrPtr(Path), GENERIC_WRITE, FILE_SHARE_ALL, 0, OPEN_EXISTING, 0, 0)
  If h = INVALID_HANDLE_VALUE Then
    FileToDisk = Err.LastDllError
  Else
    FileToDisk = EndWriting(h)
    Call CP_CloseHandle(h)
  End If
  If ro Then Call CP_SetFileAttributesW(StrPtr(Path), a)
End Function

Private Function TimeOf(t As CP_FILETIME) As Currency
  Dim c As CP_CUR
  LSet c = t
  TimeOf = c.Value
End Function

Private Function SizeOf(Info As CP_FILEDATA) As Currency
  Dim l As CP_LONGS, c As CP_CUR
  l.Low = Info.SizeLow
  l.High = Info.SizeHigh
  LSet c = l
  SizeOf = c.Value
End Function

'A target that exists and is read-only, hidden or system can't be overwritten: those attributes go first.
Private Sub PrepareTarget(dst As String)
  Dim a As Long
  a = CP_GetFileAttributesW(StrPtr(dst))
  If a = INVALID_FILE_ATTRIBUTES Then Exit Sub
  If (a And (FILE_ATTRIBUTE_READONLY Or FILE_ATTRIBUTE_HIDDEN Or FILE_ATTRIBUTE_SYSTEM)) = 0 Then Exit Sub
  Call CP_SetFileAttributesW(StrPtr(dst), (a And (Not (FILE_ATTRIBUTE_READONLY Or FILE_ATTRIBUTE_HIDDEN Or FILE_ATTRIBUTE_SYSTEM))))
End Sub

'--- The temporary file beside an existing target (T5.1) ---

'The temporary file for an existing target: "<name>.EasyCopy3.tmp" in its folder, or "EasyCopy3.tmp" there
'when that name would be longer than a file name may be (255 characters).
Public Function TempName(dst As String) As String
  Dim i As Long
  i = InStrRev(dst, "\")
  If ((Len(dst) - i) + Len(TEMP_EXT)) <= 255 Then
    TempName = (dst & TEMP_EXT)
  Else
    TempName = (Left$(dst, i) & "EasyCopy3" & TEMP_EXT)
  End If
End Function

'True if the target's drive has room for Size bytes beside the old target (1 MB to spare), or if that can't
'be told. Else the old target is deleted before the copy (DeleteOld).
Private Function RoomFor(dst As String, ByVal Size As Currency) As Boolean
  Dim avail As Currency, total As Currency, allFree As Currency
  RoomFor = True
  If CP_GetDiskFreeSpaceExW(StrPtr(Left$(dst, InStrRev(dst, "\"))), avail, total, allFree) <> 0 Then RoomFor = (avail >= (Size + SPARE_RAW))
End Function

'No room for a second copy beside the old target (owner, 2026-12-23, T5.5): the old target is deleted first
'and the copy is written as a new file, so it is the same as a copy to a new name (as with ReplaceTarget). A
'read-only, hidden or system file loses those attributes first. A failure is asked about as "the target
'can't be created" (Retry, Skip file, Cancel job); the old target then stays as it was. Returns -1 when the
'old target is gone, else the status to end the file with.
Private Function DeleteOld(dst As String, Target As String, Client As ICopyClient, Result As COPY_RESULT) As Long
  Dim at As Long, e As Long, a As Long, special As Long
  special = (FILE_ATTRIBUTE_READONLY Or FILE_ATTRIBUTE_HIDDEN Or FILE_ATTRIBUTE_SYSTEM)
  Do
    at = CP_GetFileAttributesW(StrPtr(dst))
    If at = INVALID_FILE_ATTRIBUTES Then Exit Do
    If (at And special) <> 0 Then Call CP_SetFileAttributesW(StrPtr(dst), (at And (Not special)))
    If CP_DeleteFileW(StrPtr(dst)) <> 0 Then Exit Do
    e = Err.LastDllError
    If (at And special) <> 0 Then Call CP_SetFileAttributesW(StrPtr(dst), at)
    a = Ask(Client, COPYERR_CREATETARGET, Target, 0, e, Result)
    If a <> COPYANSWER_RETRY Then
      DeleteOld = AnswerStatus(a)
      Exit Function
    End If
  Loop
  DeleteOld = -1
End Function

'Removes a file of this copy (also when read-only); nothing happens if there is none.
Private Sub ClearFile(Path As String)
  Call CP_SetFileAttributesW(StrPtr(Path), FILE_ATTRIBUTE_NORMAL)
  Call CP_DeleteFileW(StrPtr(Path))
End Sub

'Puts the finished temporary file in the old target's place with a rename over it (MoveFileExW). The old file
'is replaced by a new one (owner, 2026-12-23, T5.4): nothing of it carries over (permissions, owner,
'compression, short name, streams); the file has what any new file in that folder gets, and FinishFile then
'sets the source's times and attributes as for every copy. A cut-off copy (IsCut) that holds no more bytes
'than the old target is dropped instead and the old target stays as it was (Result.KeptOld). A failure is
'asked about as "the target can't be created" (Retry, Skip file, Cancel job); with Skip file or Cancel job
'the old target stays.
Private Function ReplaceTarget(tmp As String, dst As String, Target As String, Info As CP_FILEDATA, Old As CP_FILEDATA, Client As ICopyClient, ByVal IsCut As Boolean, Result As COPY_RESULT, ByVal Status As Long, ByVal ToDisk As Boolean) As Long
  Dim ok As Long, e As Long, a As Long, at As Long, special As Long, fl As Long
  ReplaceTarget = Status
  fl = MOVEFILE_REPLACE_EXISTING
  If ToDisk Then fl = (fl Or MOVEFILE_WRITE_THROUGH)
  If IsCut Then
    If Result.Copied <= SizeOf(Old) Then
      ClearFile tmp
      Result.KeptOld = True
      Exit Function
    End If
  End If
  special = (FILE_ATTRIBUTE_READONLY Or FILE_ATTRIBUTE_HIDDEN Or FILE_ATTRIBUTE_SYSTEM)
  'CopyFileExW gives the temporary file the source's attributes; FinishFile sets them again afterwards.
  If (Info.Attributes And special) <> 0 Then Call CP_SetFileAttributesW(StrPtr(tmp), FILE_ATTRIBUTE_NORMAL)
  Do
    at = CP_GetFileAttributesW(StrPtr(dst))
    'A read-only, hidden or system file can't be renamed over: those attributes go first (as PrepareTarget).
    If at <> INVALID_FILE_ATTRIBUTES Then
      If (at And special) <> 0 Then Call CP_SetFileAttributesW(StrPtr(dst), (at And (Not special)))
    End If
    ok = CP_MoveFileExW(StrPtr(tmp), StrPtr(dst), fl)
    e = Err.LastDllError
    If ok <> 0 Then Exit Do
    If e = ERROR_ACCESS_DENIED Then e = WhyNoRename(dst, e)
    If at <> INVALID_FILE_ATTRIBUTES Then
      If (at And special) <> 0 Then Call CP_SetFileAttributesW(StrPtr(dst), at)
    End If
    a = Ask(Client, COPYERR_CREATETARGET, Target, 0, e, Result)
    If a <> COPYANSWER_RETRY Then
      'The old target stays. If it is gone, the copy keeps its temporary name rather than being lost too.
      If CP_GetFileAttributesW(StrPtr(dst)) <> INVALID_FILE_ATTRIBUTES Then ClearFile tmp
      Result.Copied = 0
      ReplaceTarget = AnswerStatus(a)
      Exit Function
    End If
  Loop
End Function

'MoveFileExW tells "access denied" also when the old target is open in another program. Opening it for
'deleting tells the real reason (as "in use by another process"); OldErr is kept if that open works.
Private Function WhyNoRename(dst As String, ByVal OldErr As Long) As Long
  Dim h As Long, e As Long
  WhyNoRename = OldErr
  h = CP_CreateFileW(StrPtr(dst), DELETE_ACCESS, FILE_SHARE_ALL, 0, OPEN_EXISTING, 0, 0)
  e = Err.LastDllError
  If h <> INVALID_HANDLE_VALUE Then
    Call CP_CloseHandle(h)
  ElseIf e <> 0 Then
    WhyNoRename = e
  End If
End Function

'--- Opening the files (also again on Retry, T5.2) ---

'Opens the source for reading, shared for everything, with OPEN_EXISTING: nothing on it is created, changed
'or locked. Raw: unbuffered; where the volume refuses that (ERROR_INVALID_PARAMETER), buffered, and Raw
'becomes False. Err.LastDllError tells why it failed.
Private Function OpenSource(src As String, Raw As Boolean) As Long
  Dim h As Long
  If Raw Then
    h = CP_CreateFileW(StrPtr(src), GENERIC_READ, FILE_SHARE_ALL, 0, OPEN_EXISTING, FILE_FLAG_NO_BUFFERING, 0)
    If (h <> INVALID_HANDLE_VALUE) Or (Err.LastDllError <> ERROR_INVALID_PARAMETER) Then
      OpenSource = h
      Exit Function
    End If
    Raw = False
  End If
  OpenSource = CP_CreateFileW(StrPtr(src), GENERIC_READ, FILE_SHARE_ALL, 0, OPEN_EXISTING, FILE_FLAG_SEQUENTIAL_SCAN, 0)
End Function

'Creates the file written (dst), emptying one that is there (only ever a file of this copy: new, temporary,
'or an old target overwritten in place). Raw as in OpenSource.
Private Function OpenTarget(dst As String, Raw As Boolean) As Long
  Dim h As Long
  If Raw Then
    h = CP_CreateFileW(StrPtr(dst), GENERIC_WRITE, FILE_SHARE_READWRITE, 0, CREATE_ALWAYS, (FILE_ATTRIBUTE_NORMAL Or FILE_FLAG_NO_BUFFERING), 0)
    If (h <> INVALID_HANDLE_VALUE) Or (Err.LastDllError <> ERROR_INVALID_PARAMETER) Then
      OpenTarget = h
      Exit Function
    End If
    Raw = False
  End If
  OpenTarget = CP_CreateFileW(StrPtr(dst), GENERIC_WRITE, FILE_SHARE_READWRITE, 0, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, 0)
End Function

'False if a handle can't be used any more (its drive was unplugged, even if it is back now).
Private Function HandleWorks(ByVal h As Long) As Boolean
  Dim n As Currency
  If h = INVALID_HANDLE_VALUE Then Exit Function
  HandleWorks = (CP_GetFileSizeEx(h, n) <> 0)
End Function

'The source's timestamps and attributes on the finished target. Returns the status (Cancel job ends it).
Private Function FinishFile(dst As String, Target As String, Info As CP_FILEDATA, Client As ICopyClient, ByVal ResetAttributes As Boolean, ByVal IsCut As Boolean, Result As COPY_RESULT, ByVal Status As Long) As Long
  Dim h As Long, ok As Long, e As Long, a As Long, at As Long
  FinishFile = Status
  Do
    ok = 0
    h = CP_CreateFileW(StrPtr(dst), FILE_WRITE_ATTRIBUTES, FILE_SHARE_ALL, 0, OPEN_EXISTING, 0, 0)
    If h <> INVALID_HANDLE_VALUE Then
      If IsCut Then
        ok = CP_SetFileTime(h, Info.Created, Info.Accessed, ByVal 0&)
      Else
        ok = CP_SetFileTime(h, Info.Created, Info.Accessed, Info.Written)
      End If
      e = Err.LastDllError
      Call CP_CloseHandle(h)
    Else
      e = Err.LastDllError
    End If
    If ok <> 0 Then Exit Do
    a = Ask(Client, COPYERR_TIMESTAMPS, Target, 0, e, Result)
    If a = COPYANSWER_IGNORE Then Exit Do
    If a = COPYANSWER_CANCELJOB Then
      FinishFile = COPYRESULT_CANCELLED
      Exit Function
    End If
  Loop
  If ResetAttributes Then
    at = FILE_ATTRIBUTE_NORMAL
  Else
    at = (Info.Attributes And (FILE_ATTRIBUTE_READONLY Or FILE_ATTRIBUTE_HIDDEN Or FILE_ATTRIBUTE_SYSTEM Or FILE_ATTRIBUTE_ARCHIVE Or FILE_ATTRIBUTE_NOT_CONTENT_INDEXED))
    If at = 0 Then at = FILE_ATTRIBUTE_NORMAL
  End If
  Do
    If CP_SetFileAttributesW(StrPtr(dst), at) <> 0 Then Exit Do
    a = Ask(Client, COPYERR_ATTRIBUTES, Target, 0, Err.LastDllError, Result)
    If a = COPYANSWER_IGNORE Then Exit Do
    If a = COPYANSWER_CANCELJOB Then
      FinishFile = COPYRESULT_CANCELLED
      Exit Function
    End If
  Loop
End Function

'True if unbuffered I/O works on Path's volume: its sector size divides ALIGN_SIZE. Asked once per volume.
Private Function CanUnbuffer(Path As String) As Boolean
  Dim root As String, i As Long, perCluster As Long, bps As Long, fc As Long, tc As Long, ok As Boolean
  root = VolumeRoot(Path)
  For i = 0 To (m_RootCount - 1)
    If StrComp(m_RootName(i), root, vbTextCompare) = 0 Then
      CanUnbuffer = m_RootOK(i)
      Exit Function
    End If
  Next
  If Len(root) > 0 Then
    If CP_GetDiskFreeSpaceW(StrPtr(root), perCluster, bps, fc, tc) <> 0 Then ok = ((bps > 0) And (bps <= ALIGN_SIZE) And ((ALIGN_SIZE Mod bps) = 0))
  End If
  ReDim Preserve m_RootName(0 To m_RootCount)
  ReDim Preserve m_RootOK(0 To m_RootCount)
  m_RootName(m_RootCount) = root
  m_RootOK(m_RootCount) = ok
  m_RootCount = (m_RootCount + 1)
  CanUnbuffer = ok
End Function

'C:\x\y -> C:\ ; \\server\share\x -> \\server\share\ (also from \\?\ forms); "" if unknown.
Private Function VolumeRoot(Path As String) As String
  Dim p As String, i As Long, j As Long
  p = Path
  If Left$(p, 8) = "\\?\UNC\" Then
    p = ("\\" & Mid$(p, 9))
  ElseIf Left$(p, 4) = "\\?\" Then
    p = Mid$(p, 5)
  End If
  If Mid$(p, 2, 1) = ":" Then
    VolumeRoot = (Left$(p, 2) & "\")
  ElseIf Left$(p, 2) = "\\" Then
    i = InStr(3, p, "\")
    If i = 0 Then Exit Function
    j = InStr((i + 1), p, "\")
    If j = 0 Then VolumeRoot = (p & "\") Else VolumeRoot = Left$(p, j)
  End If
End Function
