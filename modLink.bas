Attribute VB_Name = "modLink"
Option Explicit

'The main window's link to the launcher (WORKPLAN, Process model). The main window makes a pipe with a
'random name. A launcher that runs already (slot 0 of the shared memory) is asked through the connect area
'to connect to it; otherwise a new launcher is started with admin rights and the pipe's name (the one UAC
'prompt). Lines for the launcher wait in a queue until the pipe is connected. LinkStep, called by the main
'window's timer, does the waiting; nothing here blocks except the UAC prompt itself.

Global Const LINK_NONE As Long = 0
Global Const LINK_STARTING As Long = 1    'a new launcher is starting
Global Const LINK_ASKING As Long = 2      'a running launcher is asked to connect
Global Const LINK_CONNECTED As Long = 3

Private Const LINK_STEPS_TIMEOUT As Long = 80   'LinkStep calls to wait for a launcher (20 s at 250 ms)

Global LinkError As String    'why the last link failed, for the status bar

Dim m_State As Long
Dim m_Pipe As Long
Dim m_PipeName As String
Dim m_LauncherPID As Long
Dim m_hLauncher As Long       'only for a launcher this window started
Dim m_Claimed As Boolean      'this window holds the connect area
Dim m_Steps As Long
Dim m_Queue As Collection
Dim m_hWndOwner As Long

Public Function LinkState() As Long
  LinkState = m_State
End Function

Public Function LinkLauncherPID() As Long
  LinkLauncherPID = m_LauncherPID
End Function

'Queues a line for the launcher and starts the link when there is none. False when it can't be started
'(LinkError says why); the line is then dropped.
Public Function SendToLauncher(Line As String, ByVal hWndOwner As Long) As Boolean
  If m_Queue Is Nothing Then Set m_Queue = New Collection
  m_hWndOwner = hWndOwner
  If m_State = LINK_NONE Then
    If StartLink() = False Then Exit Function
  End If
  m_Queue.Add Line
  LinkStep
  SendToLauncher = True
End Function

Private Function StartLink() As Boolean
  Dim pid As Long
  LinkError = ""
  If HasSharedMemory() = False Then
    LinkError = "No shared memory."
    Exit Function
  End If
  Randomize
  m_PipeName = ("\\.\pipe\UbeEasyCopy3-" & GetCurrentProcessId() & "-" & Hex$(Int(Rnd * 2147483647#)) & Hex$(Int(Rnd * 2147483647#)))
  m_Pipe = CreatePipeServer(m_PipeName)
  If m_Pipe = 0 Then
    LinkError = ("Could not make the pipe (error " & Err.LastDllError & ").")
    Exit Function
  End If
  m_Steps = 0
  pid = ReadSharedField(0, SHAREDFIELD_PROCESSID)
  If pid <> 0 Then
    If IsProcessRunning(pid) Then
      m_LauncherPID = pid
      m_Claimed = False
      m_State = LINK_ASKING
      StartLink = True
      Exit Function
    End If
  End If
  StartLink = StartLauncher()
End Function

Private Function StartLauncher() As Boolean
  Dim e As Long
  m_hLauncher = StartElevated(("/launcher " & QuoteArgument(m_PipeName) & " " & GetCurrentProcessId()), m_hWndOwner, e)
  If m_hLauncher = 0 Then
    If e = ERROR_CANCELLED Then
      LinkError = "Windows' prompt for admin rights was refused."
    Else
      LinkError = ("Could not start the launcher (error " & e & ").")
    End If
    CloseLink
    Exit Function
  End If
  m_LauncherPID = GetProcessIdOf(m_hLauncher)
  m_Steps = 0
  m_State = LINK_STARTING
  StartLauncher = True
End Function

'Called by the main window's timer: waits for the launcher, then sends what is queued.
Public Sub LinkStep()
  Dim a As Long, myPID As Long
  myPID = GetCurrentProcessId()
  Select Case m_State
    Case LINK_STARTING
      m_Steps = (m_Steps + 1)
      If PipeConnected(m_Pipe, m_LauncherPID) Then
        m_State = LINK_CONNECTED
      ElseIf HasProcessEnded(m_hLauncher) Or (m_Steps > LINK_STEPS_TIMEOUT) Then
        FailLink "The launcher did not connect."
      End If
    Case LINK_ASKING
      m_Steps = (m_Steps + 1)
      If m_Claimed = False Then
        If ClaimSharedConnect(myPID, m_PipeName) Then
          If PutSharedCommand(0, MEMMSG_CONNECT) Then
            m_Claimed = True
          Else
            ReleaseSharedConnect myPID
          End If
        End If
      Else
        a = ReadSharedConnect(SHAREDCONNECT_ANSWER)
        If a = myPID Then
          ReleaseSharedConnect myPID
          m_Claimed = False
          If PipeConnected(m_Pipe, m_LauncherPID) Then
            m_State = LINK_CONNECTED
          Else
            FailLink "The launcher connected, but the pipe is not connected."
          End If
        ElseIf a = -1 Then
          FailLink "The launcher could not connect."
        End If
      End If
      If m_State = LINK_ASKING Then
        If (IsProcessRunning(m_LauncherPID) = False) Or (m_Steps > LINK_STEPS_TIMEOUT) Then
          'The launcher has ended meanwhile: start a new one with the same pipe.
          If m_Claimed Then ReleaseSharedConnect myPID
          m_Claimed = False
          If StartLauncher() = False Then ClearQueue
        End If
      End If
  End Select
  If m_State = LINK_CONNECTED Then
    Do While m_Queue.Count > 0
      If WritePipeLine(m_Pipe, CStr(m_Queue.Item(1))) = False Then
        FailLink "The launcher has ended."
        Exit Do
      End If
      m_Queue.Remove 1
    Loop
    If m_State = LINK_CONNECTED Then
      If IsProcessRunning(m_LauncherPID) = False Then FailLink ""
    End If
  End If
End Sub

Private Sub FailLink(Reason As String)
  LinkError = Reason
  CloseLink
  ClearQueue
End Sub

Private Sub ClearQueue()
  If m_Queue Is Nothing Then Exit Sub
  Do While m_Queue.Count > 0
    m_Queue.Remove 1
  Loop
End Sub

'Ends the link (the main window closes): the launcher sees its pipe break.
Public Sub CloseLink()
  If m_Claimed Then ReleaseSharedConnect GetCurrentProcessId()
  m_Claimed = False
  If m_Pipe <> 0 Then
    Call CloseHandle(m_Pipe)
    m_Pipe = 0
  End If
  If m_hLauncher <> 0 Then
    Call CloseHandle(m_hLauncher)
    m_hLauncher = 0
  End If
  m_LauncherPID = 0
  m_State = LINK_NONE
End Sub
