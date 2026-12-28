Attribute VB_Name = "modWorker"
Option Explicit

'The worker role: one copy job in its own process with admin rights (WORKPLAN D10, D11). Started by the
'launcher:   EasyCopy3.exe /job <job ID> <main window's process ID> <start hidden 0/1> "<job file>" [1]
'The last argument 1: queued (D9, modLauncher); the worker waits for MEMMSG_GO before it starts the job.
'The job file (modJob: the job's text, Unicode) is written by the main window into the user's temporary
'folder; the worker reads and deletes it. frmWorker runs the job (modRun, T2.2).

Global WorkerSlot As Long         'this worker's slot in the shared memory, or -1 (no shared memory)
Global WorkerJobID As Long
Global WorkerMainPID As Long
Global WorkerStartHidden As Boolean
Global WorkerJobRead As Boolean   'the job file could be read
Global WorkerQueued As Boolean    'started queued (D9): waits for the launcher's MEMMSG_GO

Public Sub RunWorker(Args() As String)
  Dim f As String, t As String
  If UBound(Args) < 5 Then Exit Sub
  WorkerJobID = CLng(Val(Args(2)))
  WorkerMainPID = CLng(Val(Args(3)))
  WorkerStartHidden = (Val(Args(4)) <> 0)
  f = Args(5)
  If UBound(Args) >= 6 Then WorkerQueued = (Val(Args(6)) <> 0)
  WorkerJobRead = ReadUnicodeFile(f, t)
  If WorkerJobRead Then Call DeleteUnicodeFile(f)
  ParseJob t
  WorkerSlot = -1
  If OpenSharedMemory() Then
    WorkerSlot = ClaimSharedSlot(1, (SHAREDMEM_SLOTS - 1), GetCurrentProcessId())
    If WorkerSlot > 0 Then
      WriteSharedJobName WorkerSlot, JobName
      Call WriteSharedField(WorkerSlot, SHAREDFIELD_STATUS, IIf(WorkerQueued, MEMSTATUS_QUEUED, MEMSTATUS_RUNNING))
      Call WriteSharedField(WorkerSlot, SHAREDFIELD_JOBID, WorkerJobID)
    End If
  End If
  Call LoadLibrary("comctl32.dll")    'kept loaded, never freed: VB6.md, "Common controls"
  Call InitCommonControls
  Load frmWorker
  frmWorker.StartJob
End Sub
