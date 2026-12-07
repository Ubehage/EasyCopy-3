Attribute VB_Name = "modSharedMemory"
Option Explicit

'Shared memory between the main windows, the launcher and the workers (WORKPLAN, Process model). It follows
'the PowerTools standard of CPU-Stress, MemEater and WindowFun: one named mapping, numbered slots of Long
'fields that each belong to one process, commands taken with InterlockedCompareExchange. What EasyCopy adds:
'  - Only a main window creates the mapping (CreateSharedMemory). An object made by an elevated process gets
'    the High label, and a main window without admin rights could not write to it. The launcher and the
'    workers only open it (OpenSharedMemory); it stays while any of them has it open.
'  - Slot 0 is the launcher, slots 1 and up the workers. A process takes a free slot by writing its process
'    ID with InterlockedCompareExchange (ClaimSharedSlot), since two main windows may start jobs at once.
'  - The connect area: a main window that finds a launcher running hands it the name of its pipe there.
'  - The progress area: one record per slot, written by that slot's worker.
'
'Layout, byte offsets from the start of the mapping:
'  0      Slots: SHAREDMEM_SLOTS x 16 bytes, fields SHAREDFIELD_*. The slot's process writes PROCESSID,
'         JOBID and STATUS. A main window writes COMMAND with PutSharedCommand (only into an empty
'         COMMAND), the slot's process empties it with TakeSharedCommand.
'  1024   Connect area: +0 the process ID of the main window that has claimed it (0 = free), +4 the
'         launcher's answer (the process ID it connected to, -1 = it could not), +8 the pipe's name,
'         Unicode, at most SHAREDCONNECT_NAMECHARS characters and a zero.
'  1536   Shut-down area ("Shut down at end", owner 2026-12-07): +0 the process ID of the worker that holds
'         the shut-down dialog (0 = none; ClaimShutdown), +4 a counter that goes up each time the user
'         cancels the shut down (CancelAllShutdowns): every worker that has "Shut down at end" on turns it
'         off when it sees the counter change. +8 the process ID of the holder while its "Don't start the
'         queued jobs" is on (HoldQueuedJobs): a queued job then doesn't start.
'  1600   Main window area: SHAREDMAIN_COUNT records of 8 bytes, one per open main window: +0 its process
'         ID (ClaimMainRecord), +4 MAINFLAG_*: it has unsaved job changes, or a dialog is open. The
'         shut-down dialog waits for these too: no instance ends before it has done what it promised
'         (owner, 2026-12-07).
'  2048   Progress area: SHAREDMEM_SLOTS records of SHAREDPROGRESS_SIZE bytes (SHAREDPROGRESS). Its first
'         Long is a change counter, odd while the worker writes the record. A reader accepts a copy when
'         the counter was even and the same before and after it (64-bit values are not written at once).
'  34816  Name area: SHAREDMEM_SLOTS records of SHAREDNAME_SIZE bytes: the slot's job name, written once by
'         its worker when it has claimed the slot: a Long (characters), then the name, Unicode.

Global Const MEMMSG_SHOW As Long = &H31     'main window to a worker: show your window
Global Const MEMMSG_HIDE As Long = &H33     'main window to a worker: hide your window
Global Const MEMMSG_STOP As Long = &H35     'main window to a worker: stop the job
Global Const MEMMSG_ACK As Long = &H37      'main window to a worker whose job has ended: the result is seen
Global Const MEMMSG_CONNECT As Long = &H39  'main window to the launcher: connect to the pipe in the connect area
Global Const MEMMSG_GO As Long = &H3B       'launcher to a waiting worker: its disks are free, start the job

Global Const MEMSTATUS_RUNNING As Long = &HA2
Global Const MEMSTATUS_EXITING As Long = &HA4     'launcher: ending (nothing to do)
Global Const MEMSTATUS_QUEUED As Long = &HA6      'worker: waits for MEMMSG_GO (another job uses one of its disks)
Global Const MEMSTATUS_NEEDSUSER As Long = &HA8   'worker: waits for the user (an error or a question)
Global Const MEMSTATUS_DONE As Long = &HAA        'worker: the job has ended (the progress record has the result)
Global Const MEMSTATUS_STOPPED As Long = &HAC     'worker: the job was stopped
Global Const MEMSTATUS_PAUSED As Long = &HAE      'worker: the user has paused the job (T3.2); it still holds its disks

Global Const SHAREDMEM_NAME As String = "Local\UbeEasyCopy3"
Global Const SHAREDMEM_SLOTS As Long = 64

Global Const SHAREDFIELD_PROCESSID As Long = 0
Global Const SHAREDFIELD_JOBID As Long = 4
Global Const SHAREDFIELD_COMMAND As Long = 8
Global Const SHAREDFIELD_STATUS As Long = 12

Global Const SHAREDCONNECT_CLAIM As Long = 0
Global Const SHAREDCONNECT_ANSWER As Long = 4

Global Const SHAREDPROGRESS_NAMECHARS As Long = 230

Private Const SHAREDMEM_DATASIZE As Long = 16
Private Const SHAREDCONNECT_OFFSET As Long = 1024
Private Const SHAREDCONNECT_NAME As Long = 8
Private Const SHAREDCONNECT_NAMECHARS As Long = 120
Private Const SHAREDPROGRESS_OFFSET As Long = 2048
Private Const SHAREDPROGRESS_SIZE As Long = 512
Private Const SHAREDSHUTDOWN_OFFSET As Long = 1536
Private Const SHAREDMAIN_OFFSET As Long = 1600
Global Const SHAREDMAIN_COUNT As Long = 8
Global Const MAINFLAG_UNSAVED As Long = 1     'the main window has job changes it will ask about
Global Const MAINFLAG_DIALOG As Long = 2      'the main window waits for the user in a dialog
Global Const MAINFLAG_DRAFTED As Long = 4     'its unsaved changes are kept in the draft (owner, 2026-12-07)
Global Const MAINFLAG_NODRAFT As Long = 8     'the draft could not be written: the changes are lost then,
                                              'and the shut down doesn't wait for them (owner, 2026-12-07)
Private Const SHAREDNAME_OFFSET As Long = (SHAREDPROGRESS_OFFSET + (SHAREDMEM_SLOTS * SHAREDPROGRESS_SIZE))
Private Const SHAREDNAME_SIZE As Long = 128
Private Const SHAREDNAME_CHARS As Long = 62
Private Const SHAREDMEM_TOTAL_SIZE As Long = (SHAREDNAME_OFFSET + (SHAREDMEM_SLOTS * SHAREDNAME_SIZE))

Private Const PAGE_READWRITE As Long = &H4&
Private Const FILE_MAP_ALL_ACCESS As Long = &HF001F
Private Const INVALID_HANDLE_VALUE As Long = -1

'A worker's progress. The 64-bit counts are kept raw in a Currency: its value x 10000 is the count.
Public Type SHAREDPROGRESS
  Counter As Long           'the change counter (written by WriteSharedProgress)
  Flags As Long             'while the worker needs the user (NEEDSUSER): the failure's kind (COPYERR_*)
  BytesDone As Currency
  BytesTotal As Currency
  FilesDone As Long
  FilesTotal As Long
  Errors As Long
  Reserved As Long
  BytesLost As Currency     'bytes not copied because of errors
  NameLength As Long        'characters in FileName
  FileName(0 To 459) As Byte  'the current file, Unicode, SHAREDPROGRESS_NAMECHARS characters at most
End Type

Private Type MEMORY_BASIC_INFORMATION
  BaseAddress As Long
  AllocationBase As Long
  AllocationProtect As Long
  RegionSize As Long
  State As Long
  Protect As Long
  lType As Long
End Type

Private Declare Function CreateFileMapping Lib "kernel32" Alias "CreateFileMappingA" (ByVal hFile As Long, ByVal lpFileMappingAttributes As Long, ByVal flProtect As Long, ByVal dwMaximumSizeHigh As Long, ByVal dwMaximumSizeLow As Long, ByVal lpName As String) As Long
Private Declare Function OpenFileMapping Lib "kernel32" Alias "OpenFileMappingA" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal lpName As String) As Long
Private Declare Function MapViewOfFile Lib "kernel32" (ByVal hFileMappingObject As Long, ByVal dwDesiredAccess As Long, ByVal dwFileOffsetHigh As Long, ByVal dwFileOffsetLow As Long, ByVal dwNumberOfBytesToMap As Long) As Long
Private Declare Function UnmapViewOfFile Lib "kernel32" (ByVal lpBaseAddress As Long) As Long
Private Declare Function InterlockedCompareExchange Lib "kernel32" (ByVal Destination As Long, ByVal Exchange As Long, ByVal Comperand As Long) As Long
Private Declare Function VirtualQuery Lib "kernel32" (ByVal lpAddress As Long, lpBuffer As MEMORY_BASIC_INFORMATION, ByVal dwLength As Long) As Long

Dim SharedMemHandle As Long
Dim SharedMemBase As Long

'Main window: makes the mapping, or opens it when it exists. False when it can't be used.
Public Function CreateSharedMemory() As Boolean
  If SharedMemBase <> 0 Then
    CreateSharedMemory = True
    Exit Function
  End If
  SharedMemHandle = CreateFileMapping(INVALID_HANDLE_VALUE, 0, PAGE_READWRITE, 0, SHAREDMEM_TOTAL_SIZE, SHAREDMEM_NAME)
  If SharedMemHandle = 0 Then Exit Function
  CreateSharedMemory = MapSharedMemory()
End Function

'Launcher and workers: opens the mapping a main window has made. False when there is none.
Public Function OpenSharedMemory() As Boolean
  If SharedMemBase <> 0 Then
    OpenSharedMemory = True
    Exit Function
  End If
  SharedMemHandle = OpenFileMapping(FILE_MAP_ALL_ACCESS, 0, SHAREDMEM_NAME)
  If SharedMemHandle = 0 Then Exit Function
  OpenSharedMemory = MapSharedMemory()
End Function

Private Function MapSharedMemory() As Boolean
  Dim mbi As MEMORY_BASIC_INFORMATION
  SharedMemBase = MapViewOfFile(SharedMemHandle, FILE_MAP_ALL_ACCESS, 0, 0, 0)
  If SharedMemBase <> 0 Then
    'A smaller mapping (made by another version) is not used.
    If VirtualQuery(SharedMemBase, mbi, LenB(mbi)) <> 0 Then
      If mbi.RegionSize >= SHAREDMEM_TOTAL_SIZE Then MapSharedMemory = True
    End If
  End If
  If MapSharedMemory = False Then Call CloseSharedMemory
End Function

Public Sub CloseSharedMemory()
  If SharedMemBase <> 0 Then
    Call UnmapViewOfFile(SharedMemBase)
    SharedMemBase = 0
  End If
  If SharedMemHandle <> 0 Then
    Call CloseHandle(SharedMemHandle)
    SharedMemHandle = 0
  End If
End Sub

Public Function HasSharedMemory() As Boolean
  HasSharedMemory = (SharedMemBase <> 0)
End Function

'--- Slots ---

Private Function FieldAddress(ByVal Slot As Long, ByVal Field As Long) As Long
  If SharedMemBase = 0 Then Exit Function
  If (Slot < 0) Or (Slot >= SHAREDMEM_SLOTS) Then Exit Function
  If (Field < 0) Or (Field > (SHAREDMEM_DATASIZE - 4)) Or ((Field Mod 4) <> 0) Then Exit Function
  FieldAddress = (SharedMemBase + (Slot * SHAREDMEM_DATASIZE) + Field)
End Function

Public Function ReadSharedField(ByVal Slot As Long, ByVal Field As Long) As Long
  Dim a As Long, v As Long
  a = FieldAddress(Slot, Field)
  If a = 0 Then Exit Function
  CopyMemory v, ByVal a, 4
  ReadSharedField = v
End Function

Public Function WriteSharedField(ByVal Slot As Long, ByVal Field As Long, ByVal Value As Long) As Boolean
  Dim a As Long
  a = FieldAddress(Slot, Field)
  If a = 0 Then Exit Function
  CopyMemory ByVal a, Value, 4
  WriteSharedField = True
End Function

'Main window: gives a slot's process a command. False while the slot still holds one it hasn't taken.
Public Function PutSharedCommand(ByVal Slot As Long, ByVal Command As Long) As Boolean
  Dim a As Long
  a = FieldAddress(Slot, SHAREDFIELD_COMMAND)
  If a = 0 Then Exit Function
  PutSharedCommand = (InterlockedCompareExchange(a, Command, 0) = 0)
End Function

'The slot's process: reads its command and empties it, but only if it is still the same command.
'Returns the command taken, or 0 when there was none (or it changed meanwhile; it is then taken next time).
Public Function TakeSharedCommand(ByVal Slot As Long) As Long
  Dim a As Long, c As Long
  a = FieldAddress(Slot, SHAREDFIELD_COMMAND)
  If a = 0 Then Exit Function
  CopyMemory c, ByVal a, 4
  If c = 0 Then Exit Function
  If InterlockedCompareExchange(a, 0, c) = c Then TakeSharedCommand = c
End Function

'Writes ProcessID into the first free slot from FirstSlot to LastSlot and empties the slot's other fields
'and its progress record. A slot whose process has ended (a crash) counts as free. Returns the slot, or -1.
Public Function ClaimSharedSlot(ByVal FirstSlot As Long, ByVal LastSlot As Long, ByVal ProcessID As Long) As Long
  Dim s As Long, a As Long, p As Long
  ClaimSharedSlot = -1
  For s = FirstSlot To LastSlot
    a = FieldAddress(s, SHAREDFIELD_PROCESSID)
    If a = 0 Then Exit Function
    p = InterlockedCompareExchange(a, ProcessID, 0)
    If (p <> 0) And (p <> ProcessID) Then
      If IsProcessRunning(p) = False Then
        If InterlockedCompareExchange(a, ProcessID, p) = p Then p = 0
      End If
    End If
    If (p = 0) Or (p = ProcessID) Then
      Call WriteSharedField(s, SHAREDFIELD_JOBID, 0)
      Call WriteSharedField(s, SHAREDFIELD_COMMAND, 0)
      Call WriteSharedField(s, SHAREDFIELD_STATUS, 0)
      ClearSharedProgress s
      Call WriteSharedJobName(s, "")
      ClaimSharedSlot = s
      Exit Function
    End If
  Next
End Function

'The slot's process: empties its slot, the process ID last.
Public Sub ReleaseSharedSlot(ByVal Slot As Long, ByVal ProcessID As Long)
  Dim a As Long
  a = FieldAddress(Slot, SHAREDFIELD_PROCESSID)
  If a = 0 Then Exit Sub
  If ReadSharedField(Slot, SHAREDFIELD_PROCESSID) <> ProcessID Then Exit Sub
  Call WriteSharedField(Slot, SHAREDFIELD_STATUS, 0)
  Call WriteSharedField(Slot, SHAREDFIELD_COMMAND, 0)
  Call WriteSharedField(Slot, SHAREDFIELD_JOBID, 0)
  Call InterlockedCompareExchange(a, 0, ProcessID)
End Sub

'The slot whose worker runs the job JobID, or 0.
Public Function FindSharedJob(ByVal JobID As Long) As Long
  Dim s As Long
  If (SharedMemBase = 0) Or (JobID = 0) Then Exit Function
  For s = 1 To (SHAREDMEM_SLOTS - 1)
    If ReadSharedField(s, SHAREDFIELD_JOBID) = JobID Then
      If ReadSharedField(s, SHAREDFIELD_PROCESSID) <> 0 Then
        FindSharedJob = s
        Exit Function
      End If
    End If
  Next
End Function

'--- Connect area ---

Private Function ConnectAddress(ByVal Offset As Long) As Long
  If SharedMemBase = 0 Then Exit Function
  ConnectAddress = (SharedMemBase + SHAREDCONNECT_OFFSET + Offset)
End Function

Public Function ReadSharedConnect(ByVal Field As Long) As Long
  Dim v As Long
  If SharedMemBase = 0 Then Exit Function
  CopyMemory v, ByVal ConnectAddress(Field), 4
  ReadSharedConnect = v
End Function

Public Sub WriteSharedConnect(ByVal Field As Long, ByVal Value As Long)
  If SharedMemBase = 0 Then Exit Sub
  CopyMemory ByVal ConnectAddress(Field), Value, 4
End Sub

'Main window: claims the connect area and puts its pipe's name there. False when another main window
'has it (a claim whose process has ended is taken over).
Public Function ClaimSharedConnect(ByVal ProcessID As Long, PipeName As String) As Boolean
  Dim a As Long, p As Long, s As String
  a = ConnectAddress(SHAREDCONNECT_CLAIM)
  If a = 0 Then Exit Function
  p = InterlockedCompareExchange(a, ProcessID, 0)
  If (p <> 0) And (p <> ProcessID) Then
    If IsProcessRunning(p) Then Exit Function
    If InterlockedCompareExchange(a, ProcessID, p) <> p Then Exit Function
  End If
  WriteSharedConnect SHAREDCONNECT_ANSWER, 0
  s = Left$(PipeName, SHAREDCONNECT_NAMECHARS) & vbNullChar
  CopyMemory ByVal ConnectAddress(SHAREDCONNECT_NAME), ByVal StrPtr(s), LenB(s)
  ClaimSharedConnect = True
End Function

Public Sub ReleaseSharedConnect(ByVal ProcessID As Long)
  Dim a As Long
  a = ConnectAddress(SHAREDCONNECT_CLAIM)
  If a = 0 Then Exit Sub
  Call InterlockedCompareExchange(a, 0, ProcessID)
End Sub

Public Function ReadSharedConnectName() As String
  Dim s As String, p As Long
  If SharedMemBase = 0 Then Exit Function
  s = String$(SHAREDCONNECT_NAMECHARS + 1, vbNullChar)
  CopyMemory ByVal StrPtr(s), ByVal ConnectAddress(SHAREDCONNECT_NAME), ((SHAREDCONNECT_NAMECHARS + 1) * 2)
  p = InStr(s, vbNullChar)
  If p > 0 Then s = Left$(s, (p - 1))
  ReadSharedConnectName = s
End Function

'--- Progress area ---

Private Function ProgressAddress(ByVal Slot As Long) As Long
  If SharedMemBase = 0 Then Exit Function
  If (Slot < 1) Or (Slot >= SHAREDMEM_SLOTS) Then Exit Function
  ProgressAddress = (SharedMemBase + SHAREDPROGRESS_OFFSET + (Slot * SHAREDPROGRESS_SIZE))
End Function

Private Sub ClearSharedProgress(ByVal Slot As Long)
  Dim a As Long
  a = ProgressAddress(Slot)
  If a = 0 Then Exit Sub
  ZeroMemory ByVal a, SHAREDPROGRESS_SIZE
End Sub

'The worker of Slot: publishes Rec (its Counter is not used).
Public Function WriteSharedProgress(ByVal Slot As Long, Rec As SHAREDPROGRESS) As Boolean
  Dim a As Long, c As Long
  a = ProgressAddress(Slot)
  If a = 0 Then Exit Function
  CopyMemory c, ByVal a, 4
  If c >= &H7FFFFFF0 Then c = 0
  c = (c Or 1)
  CopyMemory ByVal a, c, 4
  CopyMemory ByVal (a + 4), ByVal (VarPtr(Rec) + 4), (SHAREDPROGRESS_SIZE - 4)
  c = (c + 1)
  CopyMemory ByVal a, c, 4
  WriteSharedProgress = True
End Function

'Main window: a consistent copy of the progress of Slot's worker. False when none could be had.
Public Function ReadSharedProgress(ByVal Slot As Long, Rec As SHAREDPROGRESS) As Boolean
  Dim a As Long, c1 As Long, c2 As Long, i As Long
  a = ProgressAddress(Slot)
  If a = 0 Then Exit Function
  For i = 1 To 20
    CopyMemory c1, ByVal a, 4
    If (c1 And 1) = 0 Then
      CopyMemory ByVal VarPtr(Rec), ByVal a, SHAREDPROGRESS_SIZE
      CopyMemory c2, ByVal a, 4
      If c1 = c2 Then
        ReadSharedProgress = True
        Exit Function
      End If
    End If
    Sleep 0
  Next
End Function

Public Sub SetProgressName(Rec As SHAREDPROGRESS, FileName As String)
  Dim s As String
  s = FileName
  If Len(s) > SHAREDPROGRESS_NAMECHARS Then s = ("..." & Right$(s, (SHAREDPROGRESS_NAMECHARS - 3)))
  Rec.NameLength = Len(s)
  If Len(s) > 0 Then CopyMemory Rec.FileName(0), ByVal StrPtr(s), LenB(s)
End Sub

Public Function GetProgressName(Rec As SHAREDPROGRESS) As String
  Dim s As String, n As Long
  n = Rec.NameLength
  If (n <= 0) Or (n > SHAREDPROGRESS_NAMECHARS) Then Exit Function
  s = String$(n, vbNullChar)
  CopyMemory ByVal StrPtr(s), Rec.FileName(0), (n * 2)
  GetProgressName = s
End Function

'--- Name area ---

Private Function NameAddress(ByVal Slot As Long) As Long
  If SharedMemBase = 0 Then Exit Function
  If (Slot < 1) Or (Slot >= SHAREDMEM_SLOTS) Then Exit Function
  NameAddress = (SharedMemBase + SHAREDNAME_OFFSET + (Slot * SHAREDNAME_SIZE))
End Function

'The slot's worker: its job's name (cut to SHAREDNAME_CHARS characters), for the other processes.
Public Sub WriteSharedJobName(ByVal Slot As Long, JobName As String)
  Dim a As Long, s As String, n As Long
  a = NameAddress(Slot)
  If a = 0 Then Exit Sub
  s = Left$(JobName, SHAREDNAME_CHARS)
  n = 0
  CopyMemory ByVal a, n, 4
  If Len(s) > 0 Then CopyMemory ByVal (a + 4), ByVal StrPtr(s), LenB(s)
  n = Len(s)
  CopyMemory ByVal a, n, 4
End Sub

Public Function ReadSharedJobName(ByVal Slot As Long) As String
  Dim a As Long, s As String, n As Long
  a = NameAddress(Slot)
  If a = 0 Then Exit Function
  CopyMemory n, ByVal a, 4
  If (n <= 0) Or (n > SHAREDNAME_CHARS) Then Exit Function
  s = String$(n, vbNullChar)
  CopyMemory ByVal StrPtr(s), ByVal (a + 4), (n * 2)
  ReadSharedJobName = s
End Function

'--- Shut-down area ---

'A worker whose job is done with "Shut down at end" on: becomes the one that holds the shut-down dialog.
'False when another worker that still runs holds it (one that has ended counts as gone).
Public Function ClaimShutdown(ByVal ProcessID As Long) As Boolean
  Dim a As Long, p As Long
  If SharedMemBase = 0 Then
    ClaimShutdown = True
    Exit Function
  End If
  a = (SharedMemBase + SHAREDSHUTDOWN_OFFSET)
  p = InterlockedCompareExchange(a, ProcessID, 0)
  If (p <> 0) And (p <> ProcessID) Then
    If IsProcessRunning(p) Then Exit Function
    If InterlockedCompareExchange(a, ProcessID, p) <> p Then Exit Function
  End If
  ClaimShutdown = True
End Function

Public Sub ReleaseShutdown(ByVal ProcessID As Long)
  If SharedMemBase = 0 Then Exit Sub
  Call InterlockedCompareExchange((SharedMemBase + SHAREDSHUTDOWN_OFFSET), 0, ProcessID)
End Sub

'True while a worker that still runs holds the shut-down dialog (a main window then keeps its unsaved
'changes in the draft).
Public Function ShutdownHeld() As Boolean
  Dim p As Long
  If SharedMemBase = 0 Then Exit Function
  CopyMemory p, ByVal (SharedMemBase + SHAREDSHUTDOWN_OFFSET), 4
  If p = 0 Then Exit Function
  ShutdownHeld = IsProcessRunning(p)
End Function

'The cancel counter: a worker notes it when "Shut down at end" is turned on and turns the option off when
'it has changed.
Public Function ShutdownCancels() As Long
  Dim v As Long
  If SharedMemBase = 0 Then Exit Function
  CopyMemory v, ByVal (SharedMemBase + SHAREDSHUTDOWN_OFFSET + 4), 4
  ShutdownCancels = v
End Function

'The user has cancelled the shut down: every job's "Shut down at end" goes off (owner, 2026-12-07).
Public Sub CancelAllShutdowns()
  Dim a As Long, v As Long, i As Long
  If SharedMemBase = 0 Then Exit Sub
  a = (SharedMemBase + SHAREDSHUTDOWN_OFFSET + 4)
  For i = 1 To 100
    CopyMemory v, ByVal a, 4
    If InterlockedCompareExchange(a, ((v + 1) And &H7FFFFFFF), v) = v Then Exit Sub
  Next
End Sub

'"Don't start the queued jobs" (owner, 2026-12-07): while the holder of the shut-down dialog has it on, a
'queued job doesn't start, even with MEMMSG_GO; unticked, it starts as usual. The flag is the holder's
'process ID, so it is void once that process has ended.
Public Sub HoldQueuedJobs(ByVal ProcessID As Long, ByVal Hold As Boolean)
  Dim a As Long, v As Long
  If SharedMemBase = 0 Then Exit Sub
  a = (SharedMemBase + SHAREDSHUTDOWN_OFFSET + 8)
  If Hold Then
    CopyMemory ByVal a, ProcessID, 4
  Else
    Call InterlockedCompareExchange(a, 0, ProcessID)
  End If
End Sub

Public Function QueuedJobsHeld() As Boolean
  Dim p As Long
  If SharedMemBase = 0 Then Exit Function
  CopyMemory p, ByVal (SharedMemBase + SHAREDSHUTDOWN_OFFSET + 8), 4
  If p = 0 Then Exit Function
  QueuedJobsHeld = IsProcessRunning(p)
End Function

'--- Main window area ---

'A main window: takes a free record (one whose process has ended counts as free). Returns it, or -1.
Public Function ClaimMainRecord(ByVal ProcessID As Long) As Long
  Dim i As Long, a As Long, p As Long
  ClaimMainRecord = -1
  If SharedMemBase = 0 Then Exit Function
  For i = 0 To (SHAREDMAIN_COUNT - 1)
    a = (SharedMemBase + SHAREDMAIN_OFFSET + (i * 8))
    p = InterlockedCompareExchange(a, ProcessID, 0)
    If (p <> 0) And (p <> ProcessID) Then
      If IsProcessRunning(p) = False Then
        If InterlockedCompareExchange(a, ProcessID, p) = p Then p = 0
      End If
    End If
    If (p = 0) Or (p = ProcessID) Then
      p = 0
      CopyMemory ByVal (a + 4), p, 4
      ClaimMainRecord = i
      Exit Function
    End If
  Next
End Function

Public Sub WriteMainFlags(ByVal Record As Long, ByVal Flags As Long)
  If (SharedMemBase = 0) Or (Record < 0) Or (Record >= SHAREDMAIN_COUNT) Then Exit Sub
  CopyMemory ByVal (SharedMemBase + SHAREDMAIN_OFFSET + (Record * 8) + 4), Flags, 4
End Sub

Public Sub ReleaseMainRecord(ByVal Record As Long, ByVal ProcessID As Long)
  Dim a As Long, z As Long
  If (SharedMemBase = 0) Or (Record < 0) Or (Record >= SHAREDMAIN_COUNT) Then Exit Sub
  a = (SharedMemBase + SHAREDMAIN_OFFSET + (Record * 8))
  CopyMemory ByVal (a + 4), z, 4
  Call InterlockedCompareExchange(a, 0, ProcessID)
End Sub

'A record's process ID and flags; False when it is free.
Public Function ReadMainRecord(ByVal Record As Long, ProcessID As Long, Flags As Long) As Boolean
  Dim a As Long
  ProcessID = 0
  Flags = 0
  If (SharedMemBase = 0) Or (Record < 0) Or (Record >= SHAREDMAIN_COUNT) Then Exit Function
  a = (SharedMemBase + SHAREDMAIN_OFFSET + (Record * 8))
  CopyMemory ProcessID, ByVal a, 4
  CopyMemory Flags, ByVal (a + 4), 4
  ReadMainRecord = (ProcessID <> 0)
End Function
