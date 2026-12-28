Attribute VB_Name = "modLauncher"
Option Explicit

'The launcher role (WORKPLAN, Process model). Started with admin rights by the first main window that
'starts a job:   EasyCopy3.exe /launcher "<pipe name>" <main window's process ID>
'It has no window. It reads job orders from the pipes of the main windows connected to it and starts one
'worker per job; the workers have admin rights without a prompt because the launcher has. It holds slot 0
'of the shared memory, and a main window opened later connects through the connect area (MEMMSG_CONNECT).
'It ends when no main window is connected and none of its workers runs.
'A job order is one line:  JOB <tab> job ID <tab> start hidden (0/1) <tab> job file
'The queue (D9): the launcher reads each job's disks (modDisks). A job that shares a disk with a running job,
'or with an earlier job still waiting, gets a worker at once that waits (/job ... 1, MEMSTATUS_QUEUED) until
'the launcher sends it MEMMSG_GO; so a waiting job already has its window and its row in the job list. A job
'frees its disks when it has ended (DONE or STOPPED, even if its window stays open) or its process has.

Private Const WORKER_NOSLOT_MS As Long = 10000   'a waiting worker that has no slot by then runs by itself

Private Type LAUNCHERLINK
  hPipe As Long
  MainPID As Long
  Buffer As String
End Type

Private Type LAUNCHERWORKER
  hProcess As Long
  JobID As Long
  Disks As Long         'modDisks mask
  Waiting As Boolean    'queued, MEMMSG_GO not given yet
  Slot As Long          'its slot, 0 = not found yet
  Since As Long         'GetTickCount when started
End Type

Private Declare Function GetTickCount Lib "kernel32" () As Long

Dim m_Links() As LAUNCHERLINK
Dim m_LinkCount As Long
Dim m_Workers() As LAUNCHERWORKER   'the workers started, until their processes end
Dim m_WorkerCount As Long

Public Sub RunLauncher(PipeName As String, ByVal MainPID As Long)
  Dim myPID As Long
  If OpenSharedMemory() = False Then Exit Sub
  myPID = GetCurrentProcessId()
  If ClaimSharedSlot(0, 0, myPID) <> 0 Then
    'Another launcher runs.
    Call CloseSharedMemory
    Exit Sub
  End If
  Call WriteSharedField(0, SHAREDFIELD_STATUS, MEMSTATUS_RUNNING)
  Call AddLink(PipeName, MainPID)
  Do
    If TakeSharedCommand(0) = MEMMSG_CONNECT Then HandleConnect
    ReadLinks
    CheckWorkers
    If (m_LinkCount = 0) And (m_WorkerCount = 0) Then
      'Nothing to do: end, unless a main window has just asked to connect.
      Call WriteSharedField(0, SHAREDFIELD_STATUS, MEMSTATUS_EXITING)
      If TakeSharedCommand(0) = MEMMSG_CONNECT Then HandleConnect
      If m_LinkCount = 0 Then Exit Do
      Call WriteSharedField(0, SHAREDFIELD_STATUS, MEMSTATUS_RUNNING)
    End If
    Sleep 50
  Loop
  Call ReleaseSharedSlot(0, myPID)
  Call CloseSharedMemory
End Sub

'A main window has put its process ID and its pipe's name in the connect area.
Private Sub HandleConnect()
  Dim pid As Long, sName As String
  pid = ReadSharedConnect(SHAREDCONNECT_CLAIM)
  sName = ReadSharedConnectName()
  If (pid = 0) Or (Len(sName) = 0) Then Exit Sub
  If AddLink(sName, pid) Then
    WriteSharedConnect SHAREDCONNECT_ANSWER, pid
  Else
    WriteSharedConnect SHAREDCONNECT_ANSWER, -1
  End If
End Sub

Private Function AddLink(PipeName As String, ByVal MainPID As Long) As Boolean
  Dim h As Long
  h = OpenPipeClient(PipeName, MainPID)
  If h = 0 Then Exit Function
  ReDim Preserve m_Links(0 To m_LinkCount)
  With m_Links(m_LinkCount)
    .hPipe = h
    .MainPID = MainPID
    .Buffer = ""
  End With
  m_LinkCount = (m_LinkCount + 1)
  AddLink = True
End Function

Private Sub ReadLinks()
  Dim i As Long, j As Long, lines As Collection, v As Variant
  For i = (m_LinkCount - 1) To 0 Step -1
    Set lines = New Collection
    If ReadPipeLines(m_Links(i).hPipe, m_Links(i).Buffer, lines) Then
      For Each v In lines
        DoOrder CStr(v), m_Links(i).MainPID
      Next
    Else
      'The main window has closed its pipe or has ended.
      Call CloseHandle(m_Links(i).hPipe)
      For j = i To (m_LinkCount - 2)
        m_Links(j) = m_Links(j + 1)
      Next
      m_LinkCount = (m_LinkCount - 1)
    End If
  Next
End Sub

'A job order: reads the job's disks from its file (before the worker deletes it), and starts the worker,
'at once or, when a running or earlier waiting job shares a disk, queued (it waits for MEMMSG_GO).
Private Sub DoOrder(Line As String, ByVal MainPID As Long)
  Dim f() As String, h As Long, pid As Long, sParams As String, t As String, m As Long, q As Boolean
  f = Split(Line, vbTab)
  If UBound(f) < 3 Then Exit Sub
  If f(0) <> "JOB" Then Exit Sub
  If ReadUnicodeFile(f(3), t) Then
    ParseJob t
    m = JobDiskMask()
  Else
    m = DISKS_ALL   'the worker will find no job; it ends at once
  End If
  q = ((BusyDisks(m_WorkerCount) And m) <> 0)
  sParams = ("/job " & CLng(Val(f(1))) & " " & MainPID & " " & IIf(Val(f(2)) <> 0, "1", "0") & " " & QuoteArgument(f(3)) & IIf(q, " 1", ""))
  h = StartProcess(sParams, pid)
  If h = 0 Then Exit Sub
  ReDim Preserve m_Workers(0 To m_WorkerCount)
  With m_Workers(m_WorkerCount)
    .hProcess = h
    .JobID = CLng(Val(f(1)))
    .Disks = m
    .Waiting = q
    .Slot = 0
    .Since = GetTickCount()
  End With
  m_WorkerCount = (m_WorkerCount + 1)
End Sub

'The disks held by the first Count workers: those running a job, and those waiting (an earlier job keeps
'its place: a later one that shares a disk with it waits behind it).
Private Function BusyDisks(ByVal Count As Long) As Long
  Dim i As Long, m As Long
  For i = 0 To (Count - 1)
    If HoldsDisks(i) Then m = (m Or m_Workers(i).Disks)
  Next
  BusyDisks = m
End Function

'A worker holds its disks while it waits or runs; no more once its job has ended (its window may stay
'open with the result) or its slot is given back.
Private Function HoldsDisks(ByVal Index As Long) As Boolean
  Dim s As Long
  With m_Workers(Index)
    If .Waiting Then
      HoldsDisks = True
      Exit Function
    End If
    If .Slot = 0 Then .Slot = FindSharedJob(.JobID)
    If .Slot > 0 Then
      If ReadSharedField(.Slot, SHAREDFIELD_JOBID) <> .JobID Then Exit Function
      s = ReadSharedField(.Slot, SHAREDFIELD_STATUS)
      If (s = MEMSTATUS_DONE) Or (s = MEMSTATUS_STOPPED) Then Exit Function
    End If
    HoldsDisks = True
  End With
End Function

'Ends the workers that have ended, and starts the waiting jobs whose disks are free now, in their order.
'Every worker's slot is looked up as soon as it has one: a job that ends and gives its slot back before the
'next order comes would else look as if it still held its disks (its window may stay open with the result).
Private Sub CheckWorkers()
  Dim i As Long, j As Long
  For i = (m_WorkerCount - 1) To 0 Step -1
    If HasProcessEnded(m_Workers(i).hProcess) Then
      Call CloseHandle(m_Workers(i).hProcess)
      For j = i To (m_WorkerCount - 2)
        m_Workers(j) = m_Workers(j + 1)
      Next
      m_WorkerCount = (m_WorkerCount - 1)
    ElseIf m_Workers(i).Slot = 0 Then
      m_Workers(i).Slot = FindSharedJob(m_Workers(i).JobID)
    End If
  Next
  For i = 0 To (m_WorkerCount - 1)
    If m_Workers(i).Waiting Then
      If (BusyDisks(i) And m_Workers(i).Disks) = 0 Then StartWaiting i
    End If
  Next
End Sub

Private Sub StartWaiting(ByVal Index As Long)
  With m_Workers(Index)
    If .Slot = 0 Then .Slot = FindSharedJob(.JobID)
    If .Slot > 0 Then
      'Only into an empty command field; else next time.
      If PutSharedCommand(.Slot, MEMMSG_GO) Then .Waiting = False
    ElseIf Abs(GetTickCount() - .Since) > WORKER_NOSLOT_MS Then
      'A worker without a slot can't wait for a command: it has started its job by itself.
      .Waiting = False
    End If
  End With
End Sub
