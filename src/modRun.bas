Attribute VB_Name = "modRun"
Option Explicit

'Runs a copy job in the worker (T2.2): the sources of modJob, one after another.
'  - A folder is copied into its target as a whole (Target\Name), with its subfolders if asked; a file into
'    the target folder. Folders are listed with FindFirstFileExW (basic information, large fetch) on Windows
'    7 and later, FindFirstFileW before. Folder links (junctions, symbolic links) are not followed: they
'    can point back up the tree. They are named in the log.
'  - Before copying, the job is counted (files and bytes, the same walk) so the progress has totals.
'  - Overwrite off: an existing target is a question (COPYERR_TARGETEXISTS). "Only missing or newer": a
'    file whose target exists is copied only if the source was written later (2 s tolerance, FAT) or the
'    sizes differ (a cut-off copy).
'  - "Delete source": a source file is deleted once it is copied whole; a file cut off by a read error
'    only with "delete even after errors"; a file that was not copied, never. Source folders are removed
'    when they are empty afterwards.
'  - "Delete source" on the same volume moves each file by a rename (T6.2, MoveSourceFile): no data is read
'    or written; any failure falls back to copy and delete.
'  - "Verify after copy" (T6.3): each copy is read back and compared (modCopy); a difference is an error
'    (COPYERR_VERIFY), and a copy kept by Ignore does not delete its source unless "even after errors".
'  - Folders get the source's timestamps and attributes after their content.
'  - Failures go to RunError: answered at once with "ignore errors" (never Retry, so nothing waits or
'    loops), else asked through the worker's window. Each is counted, and written once to the job's error
'    log when it has one (JobLogErrors: a file the user picked, Unicode text), with the cut-off points.
'The worker's window calls RunJob and reads the Run* counters for its progress; RunStop stops the job,
'RunPause holds it (Tick), RunIgnoreAll answers every failure from then on (T3.2).

Public Const RUN_DONE As Long = 0
Public Const RUN_STOPPED As Long = 1
Public Const RUN_CANCELLED As Long = 2

Global RunStop As Boolean           'set by the window (Stop): the job ends after the current block
Global RunIgnoreAll As Boolean      'every failure answered automatically, for all sources (T3.2 toggles it)
Global RunCounting As Boolean       'the job is still being counted
Global RunFilesTotal As Long
Global RunBytesTotal As Currency    'raw
Global RunFilesDone As Long         'files handled (copied, skipped or failed)
Global RunFilesCopied As Long
Global RunFilesSkipped As Long      'up to date, existing and not overwritten, or skipped after an error
Global RunBytesDone As Currency     'raw
Global RunErrors As Long
Global RunBytesLost As Currency     'raw
Global RunCurrentFile As String
Global RunCurrentSize As Currency   'raw: the current file's size (for the error dialog)
Global RunCurrentDone As Currency   'raw: bytes of the current file copied so far (T3.2)
Global RunPause As Boolean          'set by the window (Pause): the job waits at the next block (T3.2)
Global RunFilesCutOff As Long       'files cut off at a read error (D8)
Global RunLastError As String       'the last failure, one line (T3.2)
Global RunLogFile As String         'the error log written last, "" = none yet
Global RunWithVerify As Boolean     'a source has "verify after copy": its bytes count twice in the totals (T6.3)
Global RunVerifyDone As Currency    'raw: bytes of the current file read back and compared so far (T6.3)
Global RunFilesDiffer As Long       'files whose copy differs from the source, kept by Ignore (T6.3)

Private Const FILE_ATTRIBUTE_READONLY As Long = &H1
Private Const FILE_ATTRIBUTE_HIDDEN As Long = &H2
Private Const FILE_ATTRIBUTE_SYSTEM As Long = &H4
Private Const FILE_ATTRIBUTE_DIRECTORY As Long = &H10
Private Const FILE_ATTRIBUTE_ARCHIVE As Long = &H20
Private Const FILE_ATTRIBUTE_NORMAL As Long = &H80
Private Const FILE_ATTRIBUTE_REPARSE_POINT As Long = &H400
Private Const FILE_ATTRIBUTE_NOT_CONTENT_INDEXED As Long = &H2000
Private Const INVALID_FILE_ATTRIBUTES As Long = -1
Private Const INVALID_HANDLE_VALUE As Long = -1
Private Const FILE_WRITE_ATTRIBUTES As Long = &H100
Private Const FILE_SHARE_ALL As Long = &H7
Private Const OPEN_EXISTING As Long = 3
Private Const OPEN_ALWAYS As Long = 4
Private Const GENERIC_WRITE As Long = &H40000000
Private Const FILE_FLAG_BACKUP_SEMANTICS As Long = &H2000000
Private Const FILE_END As Long = 2
Private Const ERROR_FILE_NOT_FOUND As Long = 2
Private Const ERROR_NO_MORE_FILES As Long = 18
Private Const ERROR_ALREADY_EXISTS As Long = 183
Private Const ERROR_DIR_NOT_EMPTY As Long = 145
Private Const ERROR_NOT_SAME_DEVICE As Long = 17
Private Const MOVEFILE_REPLACE_EXISTING As Long = &H1
Private Const FIND_EX_INFO_BASIC As Long = 1
Private Const FIND_FIRST_EX_LARGE_FETCH As Long = 2
Private Const FORMAT_MESSAGE_FROM_SYSTEM As Long = &H1000
Private Const FORMAT_MESSAGE_IGNORE_INSERTS As Long = &H200
Private Const TICK_MS As Long = 50          'DoEvents at most this often while copying
Private Const FILE_ID_INFO As Long = 18
Private Const VOLUME_NAME_DOS As Long = 0
Private Const VOLUME_NAME_GUID As Long = 1
Private Const KEY_PRIME1 As Double = 2147483647#
Private Const KEY_PRIME2 As Double = 2147483629#
Private Const RUN_KINDS As Long = 11        'COPYERR_* kinds 1 to 11

Private Type RN_FILETIME
  Low As Long
  High As Long
End Type

Private Type RN_FINDDATA          'WIN32_FIND_DATAW
  Attributes As Long
  Created As RN_FILETIME
  Accessed As RN_FILETIME
  Written As RN_FILETIME
  SizeHigh As Long
  SizeLow As Long
  Reserved0 As Long
  Reserved1 As Long
  FileName(0 To 519) As Byte
  AltName(0 To 27) As Byte
End Type

Private Type RN_FILEDATA          'WIN32_FILE_ATTRIBUTE_DATA
  Attributes As Long
  Created As RN_FILETIME
  Accessed As RN_FILETIME
  Written As RN_FILETIME
  SizeHigh As Long
  SizeLow As Long
End Type

Private Type RN_HANDLEDATA        'BY_HANDLE_FILE_INFORMATION
  Attributes As Long
  Created As RN_FILETIME
  Accessed As RN_FILETIME
  Written As RN_FILETIME
  VolumeSerial As Long
  SizeHigh As Long
  SizeLow As Long
  Links As Long
  IndexHigh As Long
  IndexLow As Long
End Type

Private Type RN_FILEID            'FILE_ID_INFO
  SerialLow As Long
  SerialHigh As Long
  Id1 As Long
  Id2 As Long
  Id3 As Long
  Id4 As Long
End Type

'A text's fingerprint (TextKey).
Private Type RN_KEY
  A As Long            '0 = a free place
  B As Long
End Type

Private Type RN_LONGS
  Low As Long
  High As Long
End Type

Private Type RN_CUR
  Value As Currency
End Type

'One entry of a listed folder.
Private Type RN_ENTRY
  Name As String
  Attributes As Long
  Size As Currency     'raw
  Created As RN_FILETIME
  Accessed As RN_FILETIME
  Written As RN_FILETIME
End Type

Private Declare Function RN_FindFirstFileExW Lib "kernel32" Alias "FindFirstFileExW" (ByVal lpFileName As Long, ByVal fInfoLevelId As Long, lpFindFileData As RN_FINDDATA, ByVal fSearchOp As Long, ByVal lpSearchFilter As Long, ByVal dwAdditionalFlags As Long) As Long
Private Declare Function RN_FindFirstFileW Lib "kernel32" Alias "FindFirstFileW" (ByVal lpFileName As Long, lpFindFileData As RN_FINDDATA) As Long
Private Declare Function RN_FindNextFileW Lib "kernel32" Alias "FindNextFileW" (ByVal hFindFile As Long, lpFindFileData As RN_FINDDATA) As Long
Private Declare Function RN_FindClose Lib "kernel32" Alias "FindClose" (ByVal hFindFile As Long) As Long
Private Declare Function RN_GetFileAttributesW Lib "kernel32" Alias "GetFileAttributesW" (ByVal lpFileName As Long) As Long
Private Declare Function RN_GetFileAttributesExW Lib "kernel32" Alias "GetFileAttributesExW" (ByVal lpFileName As Long, ByVal fInfoLevelId As Long, lpFileInformation As RN_FILEDATA) As Long
Private Declare Function RN_SetFileAttributesW Lib "kernel32" Alias "SetFileAttributesW" (ByVal lpFileName As Long, ByVal dwFileAttributes As Long) As Long
Private Declare Function RN_CreateDirectoryW Lib "kernel32" Alias "CreateDirectoryW" (ByVal lpPathName As Long, ByVal lpSecurityAttributes As Long) As Long
Private Declare Function RN_RemoveDirectoryW Lib "kernel32" Alias "RemoveDirectoryW" (ByVal lpPathName As Long) As Long
Private Declare Function RN_DeleteFileW Lib "kernel32" Alias "DeleteFileW" (ByVal lpFileName As Long) As Long
Private Declare Function RN_MoveFileExW Lib "kernel32" Alias "MoveFileExW" (ByVal lpExistingFileName As Long, ByVal lpNewFileName As Long, ByVal dwFlags As Long) As Long
Private Declare Function RN_CreateFileW Lib "kernel32" Alias "CreateFileW" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function RN_SetFileTime Lib "kernel32" Alias "SetFileTime" (ByVal hFile As Long, lpCreationTime As Any, lpLastAccessTime As Any, lpLastWriteTime As Any) As Long
Private Declare Function RN_WriteFile Lib "kernel32" Alias "WriteFile" (ByVal hFile As Long, ByVal lpBuffer As Long, ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function RN_SetFilePointerEx Lib "kernel32" Alias "SetFilePointerEx" (ByVal hFile As Long, ByVal liDistanceToMove As Currency, lpNewFilePointer As Currency, ByVal dwMoveMethod As Long) As Long
Private Declare Function RN_CloseHandle Lib "kernel32" Alias "CloseHandle" (ByVal hObject As Long) As Long
Private Declare Function RN_GetFileInformationByHandle Lib "kernel32" Alias "GetFileInformationByHandle" (ByVal hFile As Long, lpFileInformation As RN_HANDLEDATA) As Long
Private Declare Function RN_GetFileInformationByHandleEx Lib "kernel32" Alias "GetFileInformationByHandleEx" (ByVal hFile As Long, ByVal FileInformationClass As Long, lpFileInformation As RN_FILEID, ByVal dwBufferSize As Long) As Long
Private Declare Function RN_GetFinalPathNameByHandleW Lib "kernel32" Alias "GetFinalPathNameByHandleW" (ByVal hFile As Long, ByVal lpszFilePath As Long, ByVal cchFilePath As Long, ByVal dwFlags As Long) As Long
Private Declare Function RN_GetTickCount Lib "kernel32" Alias "GetTickCount" () As Long
Private Declare Function RN_GetVersion Lib "kernel32" Alias "GetVersion" () As Long
Private Declare Function RN_FormatMessageW Lib "kernel32" Alias "FormatMessageW" (ByVal dwFlags As Long, ByVal lpSource As Long, ByVal dwMessageId As Long, ByVal dwLanguageId As Long, ByVal lpBuffer As Long, ByVal nSize As Long, ByVal Arguments As Long) As Long

Dim m_Client As ICopyClient
Dim m_Src As JOB_SOURCE            'the source being copied
Dim m_LogFolder As String          'its target folder
Dim m_BytesBase As Currency        'RunBytesDone before the current file
Dim m_LastTick As Long
Dim m_Cancelled As Boolean         'Cancel job was answered
Dim m_UseFindEx As Boolean         'Windows 7 or later
Dim m_KindAnswer(1 To RUN_KINDS) As Long   'per COPYERR_* kind: the answer given for all of them, 0 = ask
Dim m_AllAnswer As Long            'the error dialog's "all errors": that answer for every error that has it, 0 = ask
Dim m_NoRename As Boolean          'this source's target is on another volume: no move by rename (T6.2)
Dim m_Root As String               'what this source becomes: its target folder and name
Dim m_Keys() As RN_KEY             'the targets that are the only copy of a file (NoteOnlyCopy)
Dim m_KeyCount As Long

'--- The job ---

Public Function RunJob() As Long
  Dim i As Long, v As Long
  Set m_Client = New clsJobClient
  v = RN_GetVersion()
  m_UseFindEx = (((v And &HFF&) > 6) Or (((v And &HFF&) = 6) And (((v And &HFF00&) \ &H100&) >= 1)))
  RunStop = False
  m_Cancelled = False
  RunClearAnswers
  RunFilesTotal = 0
  RunBytesTotal = 0
  RunFilesDone = 0
  RunFilesCopied = 0
  RunFilesSkipped = 0
  RunBytesDone = 0
  RunErrors = 0
  RunBytesLost = 0
  RunFilesCutOff = 0
  RunCurrentDone = 0
  RunCurrentSize = 0
  RunCurrentFile = ""
  RunLastError = ""
  RunLogFile = ""
  RunVerifyDone = 0
  RunFilesDiffer = 0
  RunWithVerify = False
  For i = 1 To JobSourceCount
    If JobSources(i).Verify Then RunWithVerify = True
  Next
  ReDim m_Keys(0 To 1023)
  m_KeyCount = 0
  'Count first, so the progress has totals.
  RunCounting = True
  For i = 1 To JobSourceCount
    CountSource JobSources(i)
    If RunStop Then Exit For
  Next
  RunCounting = False
  For i = 1 To JobSourceCount
    If RunStop Or m_Cancelled Then Exit For
    m_Src = JobSources(i)
    m_LogFolder = StripSlash(m_Src.Target)
    m_NoRename = False
    CopySource
  Next
  CopyCleanup
  Set m_Client = Nothing
  If m_Cancelled Then
    RunJob = RUN_CANCELLED
  ElseIf RunStop Then
    RunJob = RUN_STOPPED
  Else
    RunJob = RUN_DONE
  End If
End Function

Private Sub CopySource()
  Dim src As String, dst As String, a As Long, info As RN_FILEDATA, e As RN_ENTRY, ans As Long
  src = StripSlash(m_Src.Path)
  If Len(m_LogFolder) = 0 Then
    Call RunError(COPYERR_CREATEFOLDER, "(no target)", 0, ERROR_FILE_NOT_FOUND)
    Exit Sub
  End If
  dst = JoinPath(m_LogFolder, ItemName(src))
  m_Root = dst
  Do
    If RN_GetFileAttributesExW(StrPtr(LongPath(src)), 0, info) <> 0 Then Exit Do
    ans = CopyAsk(m_Client, COPYERR_OPENSOURCE, src, 0, Err.LastDllError)
    If ans = COPYANSWER_CANCELJOB Then m_Cancelled = True
    If ans <> COPYANSWER_RETRY Then Exit Sub
  Loop
  If (info.Attributes And FILE_ATTRIBUTE_DIRECTORY) <> 0 Then
    If MakeFolderTree(m_LogFolder) Then CopyFolder src, dst, info.Attributes, info.Created, info.Accessed, info.Written
  Else
    e.Name = ItemName(src)
    e.Attributes = info.Attributes
    e.Size = SizeOf(info.SizeLow, info.SizeHigh)
    If MakeFolderTree(m_LogFolder) Then CopyFile src, dst, e
  End If
End Sub

Private Sub CopyFolder(src As String, dst As String, ByVal Attributes As Long, Created As RN_FILETIME, Accessed As RN_FILETIME, Written As RN_FILETIME)
  Dim list() As RN_ENTRY, n As Long, i As Long, itself As Boolean
  If MakeFolder(dst) = False Then Exit Sub
  itself = SameFile(src, dst)
  If ListFolder(src, list, n) = False Then Exit Sub
  For i = 1 To n
    If (list(i).Attributes And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
      CopyFile JoinPath(src, list(i).Name), JoinPath(dst, list(i).Name), list(i)
      If RunStop Or m_Cancelled Then Exit Sub
    End If
  Next
  If m_Src.Subfolders Then
    For i = 1 To n
      If (list(i).Attributes And FILE_ATTRIBUTE_DIRECTORY) <> 0 Then
        If (list(i).Attributes And FILE_ATTRIBUTE_REPARSE_POINT) <> 0 Then
          WriteLog ("Not followed (a folder link): " & JoinPath(src, list(i).Name))
        ElseIf SameFile(JoinPath(src, list(i).Name), m_Root) Then
          WriteLog ("Not copied into itself (the target): " & JoinPath(src, list(i).Name))
        Else
          CopyFolder JoinPath(src, list(i).Name), JoinPath(dst, list(i).Name), list(i).Attributes, list(i).Created, list(i).Accessed, list(i).Written
          If RunStop Or m_Cancelled Then Exit Sub
        End If
      End If
    Next
  End If
  If itself Then Exit Sub
  SetFolderInfo dst, Attributes, Created, Accessed, Written
  If m_Src.DeleteSource Then DeleteSourceFolder src
End Sub

Private Sub CopyFile(src As String, dst As String, Entry As RN_ENTRY)
  Dim r As COPY_RESULT, t As RN_FILEDATA, ans As Long, sw As Currency, tw As Currency
  RunCurrentFile = src
  RunCurrentSize = Entry.Size
  RunCurrentDone = 0
  m_BytesBase = RunBytesDone
  If RN_GetFileAttributesExW(StrPtr(LongPath(dst)), 0, t) <> 0 Then
    If (t.Attributes And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
      If m_Src.OnlyNewer Then
        sw = FileTimeValue(Entry.Written)
        tw = FileTimeValue(t.Written)
        'Raw 100 ns units: 2,000 raw = 20,000,000 x 100 ns = 2 s. A target of another size is copied
        'again whatever its time: a file cut off by a read error keeps its own, newer write time.
        If (sw <= (tw + 2000@)) And (Entry.Size = SizeOf(t.SizeLow, t.SizeHigh)) Then
          SkipFile Entry
          Exit Sub
        End If
      End If
      If SameFile(src, dst) Then
        WriteLog ("Not copied (the source and the target are the same file): " & src)
        SkipFile Entry
        Exit Sub
      End If
      If OnlyCopy(dst) Or OnlyCopy(TempName(dst)) Then
        NoteError src, "not copied, the target (or its temporary file) is the only copy of another file of this job (its source is deleted)"
        SkipFile Entry
        Exit Sub
      End If
      If (m_Src.OnlyNewer = False) And (m_Src.Overwrite = False) Then
        ans = RunError(COPYERR_TARGETEXISTS, dst, 0, 0)
        If ans = COPYANSWER_CANCELJOB Then
          m_Cancelled = True
          Exit Sub
        End If
        If ans <> COPYANSWER_OVERWRITE Then
          SkipFile Entry
          Exit Sub
        End If
      End If
    End If
  End If
  'Delete source after: on the same volume the file is moved by a rename instead (T6.2).
  If m_Src.DeleteSource And (m_NoRename = False) Then
    If MoveSourceFile(src, dst, Entry) Then Exit Sub
    If RunStop Or m_Cancelled Then Exit Sub
  End If
  RunVerifyDone = 0
  Call CopyOneFile(src, dst, m_Client, m_Src.ResetAttributes, r, m_Src.Verify, m_Src.DeleteSource)
  If (r.Status = COPYRESULT_STOPPED) Or (r.Status = COPYRESULT_CANCELLED) Then
    'Not done: the progress stays where the file was given up.
    If r.Status = COPYRESULT_STOPPED Then RunStop = True Else m_Cancelled = True
    Exit Sub
  End If
  RunFilesDone = (RunFilesDone + 1)
  RunBytesDone = (m_BytesBase + (Entry.Size * Passes(m_Src.Verify)))
  RunCurrentDone = Entry.Size
  RunBytesLost = (RunBytesLost + r.Lost)
  If r.VerifyFailed Then
    'The copy differs from the source and Ignore kept it (T6.3): it counts as a file with errors.
    RunFilesDiffer = (RunFilesDiffer + 1)
    WriteLog ("The copy differs from the source, kept: " & src)
  End If
  Select Case r.Status
    Case COPYRESULT_DONE
      RunFilesCopied = (RunFilesCopied + 1)
      If m_Src.DeleteSource And ((r.VerifyFailed = False) Or m_Src.DeleteAfterErrors) Then RemoveSource src, dst, r
    Case COPYRESULT_CUTOFF
      RunFilesCopied = (RunFilesCopied + 1)
      RunFilesCutOff = (RunFilesCutOff + 1)
      If r.KeptOld Then
        WriteLog ("Cut off at " & Bytes(r.Copied) & " of " & Bytes(r.Size) & " bytes (" & Bytes(r.Lost) & " lost), not kept: the existing target holds as much or more and stays as it was: " & src)
      Else
        WriteLog ("Cut off at " & Bytes(r.Copied) & " of " & Bytes(r.Size) & " bytes (" & Bytes(r.Lost) & " lost): " & src)
      End If
      If m_Src.DeleteSource And m_Src.DeleteAfterErrors And (r.KeptOld = False) Then RemoveSource src, dst, r
    Case COPYRESULT_SKIPPED
      RunFilesSkipped = (RunFilesSkipped + 1)
    Case COPYRESULT_CANCELLED
      m_Cancelled = True
    Case COPYRESULT_STOPPED
      RunStop = True
  End Select
  Tick True
End Sub

Private Sub SkipFile(Entry As RN_ENTRY)
  RunFilesDone = (RunFilesDone + 1)
  RunFilesSkipped = (RunFilesSkipped + 1)
  RunBytesDone = (m_BytesBase + (Entry.Size * Passes(m_Src.Verify)))
  Tick False
End Sub

'A failure without a question: there is only one thing to do.
Private Sub NoteError(Path As String, Text As String)
  RunErrors = (RunErrors + 1)
  RunLastError = (Path & ": " & Text)
  WriteLog RunLastError
End Sub

'"Delete source after" (T6.2): moves the source file into the target with a rename (MoveFileExW without
'MOVEFILE_COPY_ALLOWED), which reads and writes no data. An existing target is replaced (the overwrite and
'"only newer" questions are answered before this); read-only, hidden or system go off it first and come back
'when the rename fails. The file keeps its own permissions, owner, compression and times (owner,
'2026-12-23, as a move in Explorer); "Reset attributes" is applied to it. Returns False when it was not
'moved: then it is copied and deleted as before, and that copy asks its own errors. Error 17 (another
'volume) ends the tries for the rest of this source. Nothing is verified: no data was copied.
Private Function MoveSourceFile(src As String, dst As String, Entry As RN_ENTRY) As Boolean
  Dim s As String, d As String, at As Long, special As Long, fl As Long, e As Long, ans As Long
  s = LongPath(src)
  d = LongPath(dst)
  special = (FILE_ATTRIBUTE_READONLY Or FILE_ATTRIBUTE_HIDDEN Or FILE_ATTRIBUTE_SYSTEM)
  at = RN_GetFileAttributesW(StrPtr(d))
  If at <> INVALID_FILE_ATTRIBUTES Then
    If (at And FILE_ATTRIBUTE_DIRECTORY) <> 0 Then Exit Function   'a folder of that name: the copy says so
    fl = MOVEFILE_REPLACE_EXISTING
    If (at And special) <> 0 Then Call RN_SetFileAttributesW(StrPtr(d), (at And (Not special)))
  End If
  If RN_MoveFileExW(StrPtr(s), StrPtr(d), fl) = 0 Then
    e = Err.LastDllError
    If at <> INVALID_FILE_ATTRIBUTES Then
      If (at And special) <> 0 Then Call RN_SetFileAttributesW(StrPtr(d), at)
    End If
    If e = ERROR_NOT_SAME_DEVICE Then m_NoRename = True
    Exit Function
  End If
  MoveSourceFile = True
  NoteOnlyCopy dst
  If m_Src.ResetAttributes Then
    Do
      If RN_SetFileAttributesW(StrPtr(d), FILE_ATTRIBUTE_NORMAL) <> 0 Then Exit Do
      ans = RunError(COPYERR_ATTRIBUTES, dst, 0, Err.LastDllError)
      If ans = COPYANSWER_CANCELJOB Then m_Cancelled = True
      If ans <> COPYANSWER_RETRY Then Exit Do
    Loop
  End If
  RunFilesDone = (RunFilesDone + 1)
  RunFilesCopied = (RunFilesCopied + 1)
  RunBytesDone = (m_BytesBase + (Entry.Size * Passes(m_Src.Verify)))
  RunCurrentDone = Entry.Size
  Tick True
End Function

'--- Counting ---

Private Sub CountSource(Src As JOB_SOURCE)
  Dim p As String, info As RN_FILEDATA
  p = StripSlash(Src.Path)
  m_Root = JoinPath(StripSlash(Src.Target), ItemName(p))
  If RN_GetFileAttributesExW(StrPtr(LongPath(p)), 0, info) = 0 Then Exit Sub
  If (info.Attributes And FILE_ATTRIBUTE_DIRECTORY) <> 0 Then
    CountFolder p, Src.Subfolders, Src.Verify
  Else
    RunFilesTotal = (RunFilesTotal + 1)
    RunBytesTotal = (RunBytesTotal + (SizeOf(info.SizeLow, info.SizeHigh) * Passes(Src.Verify)))
  End If
End Sub

'How often a file's bytes go through the progress: once, or twice with the verify after copy (T6.3).
Private Function Passes(ByVal Verify As Boolean) As Long
  If Verify Then Passes = 2 Else Passes = 1
End Function

Private Sub CountFolder(Path As String, ByVal Subfolders As Boolean, ByVal Verify As Boolean)
  Dim list() As RN_ENTRY, n As Long, i As Long, p As String
  If ListFolderQuiet(Path, list, n) = False Then Exit Sub
  For i = 1 To n
    If (list(i).Attributes And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
      RunFilesTotal = (RunFilesTotal + 1)
      RunBytesTotal = (RunBytesTotal + (list(i).Size * Passes(Verify)))
    ElseIf Subfolders And ((list(i).Attributes And FILE_ATTRIBUTE_REPARSE_POINT) = 0) Then
      p = JoinPath(Path, list(i).Name)
      If SameFile(p, m_Root) = False Then CountFolder p, True, Verify
      If RunStop Then Exit Sub
    End If
  Next
  Tick False
End Sub

'--- Folders ---

'Lists a folder (without "." and ".."). A failure is asked (Retry, Skip folder, Cancel job).
Private Function ListFolder(Path As String, List() As RN_ENTRY, Count As Long) As Boolean
  Dim e As Long, ans As Long
  Do
    e = ReadFolder(Path, List, Count)
    If e = 0 Then
      ListFolder = True
      Exit Function
    End If
    ans = RunError(COPYERR_LISTFOLDER, Path, 0, e)
    If ans = COPYANSWER_CANCELJOB Then m_Cancelled = True
    If ans <> COPYANSWER_RETRY Then Exit Function
  Loop
End Function

Private Function ListFolderQuiet(Path As String, List() As RN_ENTRY, Count As Long) As Boolean
  ListFolderQuiet = (ReadFolder(Path, List, Count) = 0)
End Function

'Returns 0, or the Windows error.
Private Function ReadFolder(Path As String, List() As RN_ENTRY, Count As Long) As Long
  Dim h As Long, d As RN_FINDDATA, s As String, e As Long, k As Long
  Count = 0
  ReDim List(0 To 64)
  s = JoinPath(LongPath(Path), "*")
  If m_UseFindEx Then
    h = RN_FindFirstFileExW(StrPtr(s), FIND_EX_INFO_BASIC, d, 0, 0, FIND_FIRST_EX_LARGE_FETCH)
  Else
    h = RN_FindFirstFileW(StrPtr(s), d)
  End If
  If h = INVALID_HANDLE_VALUE Then
    e = Err.LastDllError
    If e = ERROR_FILE_NOT_FOUND Then e = 0   'an empty folder (a root without "." entries)
    ReadFolder = e
    Exit Function
  End If
  Do
    s = FindName(d)
    If (s <> ".") And (s <> "..") Then
      Count = (Count + 1)
      If Count > UBound(List) Then ReDim Preserve List(0 To (UBound(List) * 2))
      With List(Count)
        .Name = s
        .Attributes = d.Attributes
        .Size = SizeOf(d.SizeLow, d.SizeHigh)
        .Created = d.Created
        .Accessed = d.Accessed
        .Written = d.Written
      End With
    End If
    If RN_FindNextFileW(h, d) = 0 Then
      e = Err.LastDllError
      Exit Do
    End If
    k = (k + 1)
    If (k And 1023) = 0 Then Tick False
  Loop
  Call RN_FindClose(h)
  If e = ERROR_NO_MORE_FILES Then e = 0
  ReadFolder = e
End Function

Private Function FindName(d As RN_FINDDATA) As String
  Dim s As String, p As Long
  s = d.FileName
  p = InStr(s, vbNullChar)
  If p > 0 Then s = Left$(s, (p - 1))
  FindName = s
End Function

'Creates a target folder (it may exist). A failure is asked (Retry, Skip, Cancel job).
Private Function MakeFolder(Path As String) As Boolean
  Dim e As Long, ans As Long, a As Long
  Do
    If RN_CreateDirectoryW(StrPtr(LongPath(Path)), 0) <> 0 Then
      MakeFolder = True
      Exit Function
    End If
    e = Err.LastDllError
    If e = ERROR_ALREADY_EXISTS Then
      a = RN_GetFileAttributesW(StrPtr(LongPath(Path)))
      If (a <> INVALID_FILE_ATTRIBUTES) And ((a And FILE_ATTRIBUTE_DIRECTORY) <> 0) Then
        MakeFolder = True
        Exit Function
      End If
    End If
    ans = RunError(COPYERR_CREATEFOLDER, Path, 0, e)
    If ans = COPYANSWER_CANCELJOB Then m_Cancelled = True
    If ans <> COPYANSWER_RETRY Then Exit Function
  Loop
End Function

'Creates a folder and every missing folder above it.
Private Function MakeFolderTree(Path As String) As Boolean
  Dim a As Long, p As Long
  a = RN_GetFileAttributesW(StrPtr(LongPath(Path)))
  If (a <> INVALID_FILE_ATTRIBUTES) And ((a And FILE_ATTRIBUTE_DIRECTORY) <> 0) Then
    MakeFolderTree = True
    Exit Function
  End If
  p = InStrRev(Path, "\")
  If p > 3 Then
    If MakeFolderTree(Left$(Path, (p - 1))) = False Then Exit Function
  End If
  MakeFolderTree = MakeFolder(Path)
End Function

Private Sub SetFolderInfo(dst As String, ByVal Attributes As Long, Created As RN_FILETIME, Accessed As RN_FILETIME, Written As RN_FILETIME)
  Dim h As Long, ok As Long, e As Long, ans As Long, at As Long
  Do
    ok = 0
    h = RN_CreateFileW(StrPtr(LongPath(dst)), FILE_WRITE_ATTRIBUTES, FILE_SHARE_ALL, 0, OPEN_EXISTING, FILE_FLAG_BACKUP_SEMANTICS, 0)
    If h <> INVALID_HANDLE_VALUE Then
      ok = RN_SetFileTime(h, Created, Accessed, Written)
      e = Err.LastDllError
      Call RN_CloseHandle(h)
    Else
      e = Err.LastDllError
    End If
    If ok <> 0 Then Exit Do
    ans = RunError(COPYERR_TIMESTAMPS, dst, 0, e)
    If ans = COPYANSWER_CANCELJOB Then
      m_Cancelled = True
      Exit Sub
    End If
    If ans <> COPYANSWER_RETRY Then Exit Do   'Ignore: on to the attributes
  Loop
  If m_Src.ResetAttributes Then Exit Sub
  at = (Attributes And (FILE_ATTRIBUTE_READONLY Or FILE_ATTRIBUTE_HIDDEN Or FILE_ATTRIBUTE_SYSTEM Or FILE_ATTRIBUTE_ARCHIVE Or FILE_ATTRIBUTE_NOT_CONTENT_INDEXED))
  If at = 0 Then Exit Sub
  Do
    If RN_SetFileAttributesW(StrPtr(LongPath(dst)), at) <> 0 Then Exit Do
    ans = RunError(COPYERR_ATTRIBUTES, dst, 0, Err.LastDllError)
    If ans = COPYANSWER_CANCELJOB Then m_Cancelled = True
    If ans <> COPYANSWER_RETRY Then Exit Sub
  Loop
End Sub

'--- Delete source ---

'After a file was copied to dst (r). A source that is not what it was when its copy began (another program writes it) stays.
Private Sub RemoveSource(src As String, dst As String, r As COPY_RESULT)
  Dim cur As RN_FILEDATA
  If RN_GetFileAttributesExW(StrPtr(LongPath(src)), 0, cur) <> 0 Then
    If (SizeOf(cur.SizeLow, cur.SizeHigh) <> r.Size) Or (FileTimeValue(cur.Written) <> r.Written) Then
      NoteError src, "changed while it was copied, not deleted"
      Exit Sub
    End If
  End If
  If DeleteSourceFile(src) Then NoteOnlyCopy dst
End Sub

'Returns True when the file is gone (another program may have deleted it).
Private Function DeleteSourceFile(src As String) As Boolean
  Dim p As String, a As Long, ans As Long
  p = LongPath(src)
  Do
    a = RN_GetFileAttributesW(StrPtr(p))
    If (a <> INVALID_FILE_ATTRIBUTES) And ((a And FILE_ATTRIBUTE_READONLY) <> 0) Then Call RN_SetFileAttributesW(StrPtr(p), (a And (Not FILE_ATTRIBUTE_READONLY)))
    If RN_DeleteFileW(StrPtr(p)) <> 0 Then
      DeleteSourceFile = True
      Exit Function
    End If
    ans = RunError(COPYERR_DELETE, src, 0, Err.LastDllError)
    If ans = COPYANSWER_CANCELJOB Then m_Cancelled = True
    If ans <> COPYANSWER_RETRY Then
      DeleteSourceFile = (RN_GetFileAttributesW(StrPtr(p)) = INVALID_FILE_ATTRIBUTES)
      Exit Function
    End If
  Loop
End Function

'Removes a source folder if it is empty now. A folder that still has files (not copied, or errors) stays,
'and that is not a failure.
Private Sub DeleteSourceFolder(src As String)
  Dim p As String, a As Long, e As Long, ans As Long
  p = LongPath(src)
  Do
    a = RN_GetFileAttributesW(StrPtr(p))
    If (a <> INVALID_FILE_ATTRIBUTES) And ((a And FILE_ATTRIBUTE_READONLY) <> 0) Then Call RN_SetFileAttributesW(StrPtr(p), (a And (Not FILE_ATTRIBUTE_READONLY)))
    If RN_RemoveDirectoryW(StrPtr(p)) <> 0 Then Exit Sub
    e = Err.LastDllError
    If e = ERROR_DIR_NOT_EMPTY Then Exit Sub
    ans = RunError(COPYERR_DELETE, src, 0, e)
    If ans = COPYANSWER_CANCELJOB Then m_Cancelled = True
    If ans <> COPYANSWER_RETRY Then Exit Sub
  Loop
End Sub

'--- The same file ---

'True if both paths lead to one file or folder (also through links, hard links, shares and other drive letters).
Private Function SameFile(A As String, B As String) As Boolean
  Dim ha As Long, hb As Long
  If SameText(A, B) Then      'some file systems have no numbers
    SameFile = True
    Exit Function
  End If
  ha = RN_CreateFileW(StrPtr(LongPath(A)), 0, FILE_SHARE_ALL, 0, OPEN_EXISTING, FILE_FLAG_BACKUP_SEMANTICS, 0)
  If ha = INVALID_HANDLE_VALUE Then Exit Function
  hb = RN_CreateFileW(StrPtr(LongPath(B)), 0, FILE_SHARE_ALL, 0, OPEN_EXISTING, FILE_FLAG_BACKUP_SEMANTICS, 0)
  If hb <> INVALID_HANDLE_VALUE Then
    SameFile = SameHandles(ha, hb)
    Call RN_CloseHandle(hb)
  End If
  Call RN_CloseHandle(ha)
End Function

'By volume and file number. The files of a cloned disk have the same numbers as the original's: the volumes' own names tell
'them apart (a share has none, and Windows before 7 is not asked). A server that gives no numbers: by the final paths.
Private Function SameHandles(ByVal ha As Long, ByVal hb As Long) As Boolean
  Dim a As RN_FILEID, b As RN_FILEID, c As RN_HANDLEDATA, d As RN_HANDLEDATA, s As String, t As String, same As Boolean
  If m_UseFindEx Then
    'Windows 8 and later, and only where the file system has them.
    If RN_GetFileInformationByHandleEx(ha, FILE_ID_INFO, a, LenB(a)) <> 0 Then same = (RN_GetFileInformationByHandleEx(hb, FILE_ID_INFO, b, LenB(b)) <> 0)
  End If
  If same Then
    If (a.SerialLow <> b.SerialLow) Or (a.SerialHigh <> b.SerialHigh) Then Exit Function
    If (a.Id1 <> b.Id1) Or (a.Id2 <> b.Id2) Or (a.Id3 <> b.Id3) Or (a.Id4 <> b.Id4) Then Exit Function
    same = ((a.Id1 <> 0) Or (a.Id2 <> 0) Or (a.Id3 <> 0) Or (a.Id4 <> 0))
    If (a.Id1 = -1) And (a.Id2 = -1) And (a.Id3 = -1) And (a.Id4 = -1) Then same = False
  Else
    If RN_GetFileInformationByHandle(ha, c) <> 0 Then same = (RN_GetFileInformationByHandle(hb, d) <> 0)
    If same Then
      If (c.VolumeSerial <> d.VolumeSerial) Or (c.IndexLow <> d.IndexLow) Or (c.IndexHigh <> d.IndexHigh) Then Exit Function
      same = HasNumber(c)
    End If
  End If
  'same: there are numbers, and they are equal.
  If same = False Then
    s = FinalPath(ha, VOLUME_NAME_DOS)
    SameHandles = ((Len(s) > 0) And SameText(s, FinalPath(hb, VOLUME_NAME_DOS)))
    Exit Function
  End If
  s = FinalPath(ha, VOLUME_NAME_GUID)
  t = FinalPath(hb, VOLUME_NAME_GUID)
  SameHandles = True
  If (Len(s) > 0) And (Len(t) > 0) Then SameHandles = (StrComp(Left$(s, InStr(s, "}")), Left$(t, InStr(t, "}")), vbTextCompare) = 0)
End Function

'The same path as written: upper and lower case A to Z are the same, nothing else is. (vbTextCompare takes more letters as the same
'than the file systems do.)
Private Function SameText(A As String, B As String) As Boolean
  Dim i As Long, c As Long, d As Long
  If Len(A) <> Len(B) Then Exit Function
  For i = 1 To Len(A)
    c = AscW(Mid$(A, i, 1))
    d = AscW(Mid$(B, i, 1))
    If c <> d Then
      If (c >= 97) And (c <= 122) Then c = (c - 32)
      If (d >= 97) And (d <= 122) Then d = (d - 32)
      If c <> d Then Exit Function
    End If
  Next
  SameText = True
End Function

'0 and -1 are not numbers of a file.
Private Function HasNumber(d As RN_HANDLEDATA) As Boolean
  HasNumber = (((d.IndexLow <> 0) Or (d.IndexHigh <> 0)) And ((d.IndexLow <> -1) Or (d.IndexHigh <> -1)))
End Function

Private Function FinalPath(ByVal h As Long, ByVal Kind As Long) As String
  Dim s As String, n As Long
  If m_UseFindEx = False Then Exit Function
  s = String$(32768, vbNullChar)
  n = RN_GetFinalPathNameByHandleW(h, StrPtr(s), 32767, Kind)
  If (n > 0) And (n < 32767) Then FinalPath = Left$(s, n)
End Function

'A text that is the same for every path to one file, "" if there is none. (The files of a cloned disk share theirs with the
'original's.)
Private Function FileId(Path As String) As String
  Dim h As Long, d As RN_HANDLEDATA
  h = RN_CreateFileW(StrPtr(LongPath(Path)), 0, FILE_SHARE_ALL, 0, OPEN_EXISTING, FILE_FLAG_BACKUP_SEMANTICS, 0)
  If h = INVALID_HANDLE_VALUE Then Exit Function
  '(Not FILE_ID_INFO: a share may not have it, and its numbers are others.)
  If RN_GetFileInformationByHandle(h, d) <> 0 Then
    If HasNumber(d) Then FileId = (d.VolumeSerial & " " & d.IndexLow & " " & d.IndexHigh)
  End If
  Call RN_CloseHandle(h)
End Function

'--- Targets that are the only copy ---

'dst now holds a file whose source is gone. Kept by name, and by the file's own number: one target folder may
'be written in two ways (a share, a link).
Private Sub NoteOnlyCopy(dst As String)
  Dim s As String
  AddKey ("=" & dst)
  s = FileId(dst)
  If Len(s) > 0 Then AddKey ("#" & s)
End Sub

'True if the existing target dst is such a file.
Private Function OnlyCopy(dst As String) As Boolean
  Dim s As String
  If m_KeyCount = 0 Then Exit Function
  OnlyCopy = HasKey("=" & dst)
  If OnlyCopy Then Exit Function
  s = FileId(dst)
  If Len(s) > 0 Then OnlyCopy = HasKey("#" & s)
End Function

'A fingerprint of a text, 62 bits; a letter A to Z counts the same in both cases. (The Doubles hold whole numbers below 2^53.)
Private Function TextKey(Text As String) As RN_KEY
  Dim a As Double, b As Double, c As Long, i As Long
  a = 1
  b = 7
  For i = 1 To Len(Text)
    c = (AscW(Mid$(Text, i, 1)) And &HFFFF&)
    If (c >= 97) And (c <= 122) Then c = (c - 32)
    a = ((a * 65599#) + c)
    a = (a - (Int(a / KEY_PRIME1) * KEY_PRIME1))
    b = ((b * 131071#) + c)
    b = (b - (Int(b / KEY_PRIME2) * KEY_PRIME2))
  Next
  If a < 1 Then a = 1
  TextKey.A = CLng(a)
  TextKey.B = CLng(b)
End Function

'Where Key is in m_Keys, or the free place for it.
Private Function KeyPlace(Key As RN_KEY) As Long
  Dim n As Long, i As Long
  n = (UBound(m_Keys) + 1)
  i = (Key.A Mod n)
  Do While m_Keys(i).A <> 0
    If (m_Keys(i).A = Key.A) And (m_Keys(i).B = Key.B) Then Exit Do
    i = (i + 1)
    If i = n Then i = 0
  Loop
  KeyPlace = i
End Function

Private Function HasKey(Text As String) As Boolean
  HasKey = (m_Keys(KeyPlace(TextKey(Text))).A <> 0)
End Function

Private Sub AddKey(Text As String)
  Dim i As Long, k As RN_KEY, old() As RN_KEY
  If (m_KeyCount * 2) > UBound(m_Keys) Then
    old = m_Keys
    ReDim m_Keys(0 To (((UBound(old) + 1) * 2) - 1))
    For i = 0 To UBound(old)
      If old(i).A <> 0 Then m_Keys(KeyPlace(old(i))) = old(i)
    Next
  End If
  k = TextKey(Text)
  i = KeyPlace(k)
  If m_Keys(i).A = 0 Then
    m_Keys(i) = k
    m_KeyCount = (m_KeyCount + 1)
  End If
End Sub

'--- The client's calls ---

'A failure (or an existing target): counted, logged once, and answered: automatically with "ignore errors" (the source's option
'or RunIgnoreAll), else by the user.
Public Function RunError(ByVal Kind As Long, Path As String, ByVal Offset As Currency, ByVal WinError As Long) As Long
  Dim a As Long
  'An existing target is a question, not a failure: it is logged but not counted.
  If Kind <> COPYERR_TARGETEXISTS Then
    RunErrors = (RunErrors + 1)
    RunLastError = (Path & ": " & KindShortName(Kind) & IIf(Offset > 0, " at byte " & Format$(CDbl(Offset) * 10000#, "#,##0"), ""))
  End If
  If (Kind >= 1) And (Kind <= RUN_KINDS) Then a = m_KindAnswer(Kind)
  If a <> 0 Then
    'The error dialog's "all errors of this kind" (T2.3).
  ElseIf (m_AllAnswer <> 0) And (Kind <> COPYERR_TARGETEXISTS) And ((CopyAnswersFor(Kind) And AnswerBit(m_AllAnswer)) <> 0) Then
    'The error dialog's "all errors": only the errors that have that answer; the others still ask (owner,
    '2026-12-07). An existing target is a question, not an error: it has its own box.
    a = m_AllAnswer
  ElseIf m_Src.IgnoreErrors Or RunIgnoreAll Then
    Select Case Kind
      Case COPYERR_READ, COPYERR_TIMESTAMPS, COPYERR_ATTRIBUTES, COPYERR_DELETE, COPYERR_VERIFY
        a = COPYANSWER_IGNORE
      Case Else
        a = COPYANSWER_SKIPFILE
    End Select
  Else
    a = frmWorker.AskUser(Kind, Path, Offset, WinError, CopyAnswersFor(Kind))
  End If
  WriteLog (KindText(Kind) & ": " & Path & IIf(Offset > 0, " (at byte " & Bytes(Offset) & ")", "") & IIf(WinError <> 0, ": error " & WinError & ", " & WindowsText(WinError), "") & " -> " & AnswerText(a))
  RunError = a
End Function

'The error dialog's "all errors of this kind" (or "every existing file"): Answer from now on, without asking.
Public Sub SetKindAnswer(ByVal Kind As Long, ByVal Answer As Long)
  If (Kind >= 1) And (Kind <= RUN_KINDS) Then m_KindAnswer(Kind) = Answer
End Sub

'The error dialog's "all errors": Answer from now on for every error that has it, without asking.
Public Sub SetAllAnswer(ByVal Answer As Long)
  m_AllAnswer = Answer
End Sub

'Forgets the answers the error dialog's check boxes gave: every error is asked about again (the copy
'window's "Ignore all errors" turned off, and the start of a job).
Public Sub RunClearAnswers()
  Dim i As Long
  For i = 1 To RUN_KINDS
    m_KindAnswer(i) = 0
  Next
  m_AllAnswer = 0
End Sub

'Progress of the current file. Returns False to stop.
Public Function RunProgress(ByVal Done As Currency) As Boolean
  RunBytesDone = (m_BytesBase + Done)
  RunCurrentDone = Done
  Tick False
  RunProgress = ((RunStop = False) And (m_Cancelled = False))
End Function

'Progress of the verify after copy (T6.3): Done bytes of the current file are read back and compared. The
'total counts the file's copy and then its verify. Returns False to stop.
Public Function RunVerifyProgress(ByVal Done As Currency) As Boolean
  RunBytesDone = (m_BytesBase + RunCurrentSize + Done)
  RunVerifyDone = Done
  Tick False
  RunVerifyProgress = ((RunStop = False) And (m_Cancelled = False))
End Function

'Lets the window work (its timer shows the progress and takes commands), at most every TICK_MS. While
'the window's Pause is on, the job waits here, between two blocks (the current files stay open, shared).
Private Sub Tick(ByVal Always As Boolean)
  Dim t As Long
  t = RN_GetTickCount()
  If (Always = False) And (Abs(t - m_LastTick) < TICK_MS) And (RunPause = False) Then Exit Sub
  m_LastTick = t
  DoEvents
  Do While RunPause And (RunStop = False) And (m_Cancelled = False)
    Sleep 50
    DoEvents
  Loop
End Sub

'--- Texts and the log ---

Public Function KindText(ByVal Kind As Long) As String
  Select Case Kind
    Case COPYERR_OPENSOURCE: KindText = "Can't open the source"
    Case COPYERR_READ: KindText = "Read error"
    Case COPYERR_CREATETARGET: KindText = "Can't create the target"
    Case COPYERR_WRITE: KindText = "Write error"
    Case COPYERR_TIMESTAMPS: KindText = "Can't set the timestamps"
    Case COPYERR_ATTRIBUTES: KindText = "Can't set the attributes"
    Case COPYERR_TARGETEXISTS: KindText = "The target exists"
    Case COPYERR_DELETE: KindText = "Can't delete the source"
    Case COPYERR_LISTFOLDER: KindText = "Can't list the folder"
    Case COPYERR_CREATEFOLDER: KindText = "Can't create the folder"
    Case COPYERR_VERIFY: KindText = "The copy differs from the source"
    Case Else: KindText = ("Error " & Kind)
  End Select
End Function

Public Function AnswerText(ByVal Answer As Long) As String
  Select Case Answer
    Case COPYANSWER_RETRY: AnswerText = "retried"
    Case COPYANSWER_IGNORE: AnswerText = "ignored"
    Case COPYANSWER_SKIPFILE: AnswerText = "skipped"
    Case COPYANSWER_CANCELJOB: AnswerText = "job cancelled"
    Case COPYANSWER_OVERWRITE: AnswerText = "overwritten"
  End Select
End Function

'Windows' text for an error code, on one line.
Public Function WindowsText(ByVal WinError As Long) As String
  Dim b As String, n As Long
  b = String$(512, vbNullChar)
  n = RN_FormatMessageW((FORMAT_MESSAGE_FROM_SYSTEM Or FORMAT_MESSAGE_IGNORE_INSERTS), 0, WinError, 0, StrPtr(b), 512, 0)
  If n > 0 Then WindowsText = Trim$(Replace$(Replace$(Left$(b, n), vbCr, " "), vbLf, " "))
End Function

'A raw Currency as a whole number of bytes.
Public Function Bytes(ByVal Raw As Currency) As String
  Bytes = CStr(Raw * 10000@)
End Function

'One line in the job's error log, when the job has one (owner, 2026-12-07: optional, one file per job that
'the user picks: JobLogErrors, JobErrorLog). Added to the end; Unicode, made when needed.
Private Sub WriteLog(Text As String)
  Dim h As Long, s As String, n As Long, w As Long, p As Currency
  If (JobLogErrors = False) Or (Len(JobErrorLog) = 0) Then Exit Sub
  h = RN_CreateFileW(StrPtr(LongPath(JobErrorLog)), GENERIC_WRITE, FILE_SHARE_ALL, 0, OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL, 0)
  If h = INVALID_HANDLE_VALUE Then Exit Sub
  Call RN_SetFilePointerEx(h, 0, p, FILE_END)
  s = ""
  If p = 0 Then s = ChrW$(&HFEFF)
  s = (s & Format$(Now, "yyyy-mm-dd hh:nn:ss") & "  " & JobName & "  " & Text & vbCrLf)
  n = (Len(s) * 2)
  Call RN_WriteFile(h, StrPtr(s), n, w, 0)
  Call RN_CloseHandle(h)
  RunLogFile = JobErrorLog
End Sub

'--- Helpers ---

'Folder + name, also when the folder is a drive root ("D:\").
Private Function JoinPath(Folder As String, Name As String) As String
  If Right$(Folder, 1) = "\" Then JoinPath = (Folder & Name) Else JoinPath = (Folder & "\" & Name)
End Function

Private Function StripSlash(Path As String) As String
  Dim p As String
  p = Trim$(Path)
  Do While (Len(p) > 3) And (Right$(p, 1) = "\")
    p = Left$(p, (Len(p) - 1))
  Loop
  StripSlash = p
End Function

'The name a source gets in its target: the last part of its path; a drive root D:\ as "D", a share
'\\server\share as "share".
Private Function ItemName(Path As String) As String
  Dim p As String, i As Long
  p = Path
  If Right$(p, 1) = "\" Then p = Left$(p, (Len(p) - 1))
  If (Len(p) = 2) And (Mid$(p, 2, 1) = ":") Then
    ItemName = Left$(p, 1)
    Exit Function
  End If
  i = InStrRev(p, "\")
  ItemName = Mid$(p, (i + 1))
End Function

Private Function SizeOf(ByVal Low As Long, ByVal High As Long) As Currency
  Dim l As RN_LONGS, c As RN_CUR
  l.Low = Low
  l.High = High
  LSet c = l
  SizeOf = c.Value
End Function

Private Function FileTimeValue(t As RN_FILETIME) As Currency
  FileTimeValue = SizeOf(t.Low, t.High)
End Function

'The short names of the failure kinds (the error dialog's title and check boxes, the job list).
Public Function KindShortName(ByVal Kind As Long) As String
  Select Case Kind
    Case COPYERR_TARGETEXISTS: KindShortName = "file exists"
    Case Else: KindShortName = (KindNoun(Kind) & " error")
  End Select
End Function

Public Function KindNoun(ByVal Kind As Long) As String
  Select Case Kind
    Case COPYERR_OPENSOURCE: KindNoun = "open"
    Case COPYERR_READ: KindNoun = "read"
    Case COPYERR_CREATETARGET: KindNoun = "create"
    Case COPYERR_WRITE: KindNoun = "write"
    Case COPYERR_TIMESTAMPS: KindNoun = "timestamp"
    Case COPYERR_ATTRIBUTES: KindNoun = "attribute"
    Case COPYERR_DELETE: KindNoun = "delete"
    Case COPYERR_LISTFOLDER: KindNoun = "folder read"
    Case COPYERR_CREATEFOLDER: KindNoun = "folder create"
    Case COPYERR_VERIFY: KindNoun = "verify"
    Case Else: KindNoun = "other"
  End Select
End Function

