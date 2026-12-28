VERSION 5.00
Begin VB.Form frmWorker
   BackColor       =   &H00202020&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "EasyCopy3"
   ClientHeight    =   5535
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   9900
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   -1  'True
   ScaleHeight     =   5535
   ScaleWidth      =   9900
   ShowInTaskbar   =   -1  'True
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer tmrTick
      Enabled         =   0   'False
      Interval        =   100
      Left            =   0
      Top             =   0
   End
   Begin EasyCopy3.StatusBar Status1
      Align           =   2  'Align Bottom
      Height          =   315
      Left            =   0
      TabIndex        =   10
      Top             =   5220
      Width           =   9900
      _ExtentX        =   17463
      _ExtentY        =   556
   End
   Begin EasyCopy3.Frame fraProgress
      Height          =   3090
      Left            =   45
      TabIndex        =   0
      Top             =   45
      Width           =   6600
      _ExtentX        =   11642
      _ExtentY        =   5450
      Caption         =   "Progress"
      Begin VB.PictureBox picProg
         Appearance      =   0  'Flat
         AutoRedraw      =   -1  'True
         BackColor       =   &H00202020&
         BorderStyle     =   0  'None
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   2640
         Left            =   150
         ScaleHeight     =   2640
         ScaleWidth      =   6300
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   360
         Width           =   6300
      End
   End
   Begin EasyCopy3.Frame fraErrors
      Height          =   1935
      Left            =   45
      TabIndex        =   2
      Top             =   3225
      Width           =   6600
      _ExtentX        =   11642
      _ExtentY        =   3413
      Caption         =   "Errors"
      Begin VB.PictureBox picErr
         Appearance      =   0  'Flat
         AutoRedraw      =   -1  'True
         BackColor       =   &H00202020&
         BorderStyle     =   0  'None
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   1035
         Left            =   150
         ScaleHeight     =   1035
         ScaleWidth      =   6300
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   360
         Width           =   6300
      End
      Begin EasyCopy3.Button cmdLog
         Height          =   315
         Left            =   150
         TabIndex        =   4
         Top             =   1470
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         Caption         =   "Open log"
         Enabled         =   0   'False
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
   End
   Begin EasyCopy3.Button cmdPause
      Height          =   795
      Left            =   6735
      TabIndex        =   5
      Top             =   195
      Width           =   3120
      _ExtentX        =   5503
      _ExtentY        =   1402
      Caption         =   "Pause"
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
   Begin EasyCopy3.Button cmdStop
      Height          =   795
      Left            =   6735
      TabIndex        =   6
      Top             =   1140
      Width           =   3120
      _ExtentX        =   5503
      _ExtentY        =   1402
      Caption         =   "Stop"
      ButtonStyle     =   1
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
   Begin EasyCopy3.Frame fraOptions
      Height          =   3075
      Left            =   6735
      TabIndex        =   7
      Top             =   2085
      Width           =   3120
      _ExtentX        =   5503
      _ExtentY        =   5424
      Caption         =   "Options"
      Begin EasyCopy3.CheckBox chkIgnore
         Height          =   300
         Left            =   150
         TabIndex        =   8
         Top             =   480
         Width           =   2700
         _ExtentX        =   4763
         _ExtentY        =   529
         Caption         =   "Ignore all errors"
      End
      Begin EasyCopy3.CheckBox chkShutdown
         Height          =   300
         Left            =   150
         TabIndex        =   9
         Top             =   885
         Width           =   2700
         _ExtentX        =   4763
         _ExtentY        =   529
         Caption         =   "Shut down at end"
      End
      Begin EasyCopy3.CheckBox chkOnTop
         Height          =   300
         Left            =   150
         TabIndex        =   11
         Top             =   1290
         Width           =   2700
         _ExtentX        =   4763
         _ExtentY        =   529
         Caption         =   "Keep on top"
      End
   End
End
Attribute VB_Name = "frmWorker"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'A worker's window, the copy view (WORKPLAN D10, D11, T3.2, mock-up mockups/worker.png): bars for the
'total bytes, the files and the current file, speed and time left, the errors so far (count, cut-off
'files, lost bytes, skipped files, the last one, the log), Pause and Stop, and the options "Ignore all
'errors" (on and off during the copy), "Shut down at end" and "Keep on top".
'The main window hides and shows it with MEMMSG_HIDE and MEMMSG_SHOW, and it shows itself as soon as the
'main window's process ends, however it ends.
'StartJob runs the whole job (modRun.RunJob); modRun lets the window work with DoEvents, so the timer shows
'the progress, takes the main window's commands and watches the main window meanwhile. Stop, MEMMSG_STOP
'and closing the window set RunStop; the job ends after the current block. Pause sets RunPause: the job
'waits between two blocks (modRun.Tick) until Go on.
'A question is the error dialog (frmError, AskUser).
'A worker started queued (D9) first waits for the launcher's MEMMSG_GO; Stop meanwhile ends it unstarted.
'"Shut down at end": the first job that ends by itself (not stopped or cancelled) with the option on holds
'the PC's one shut-down dialog (frmCountdown, owner 2026-12-07): it lists the other jobs while they run,
'wait or are queued, then counts down SHUTDOWN_SECONDS and turns the PC off (modShutdown). A job that ends
'while another holds the dialog just ends. Cancelling turns the option off in every job. Rule 9: test only
'in the VM.
'A job that is done closes its window when the main window has seen the result (owner, 2026-12-07), and
'the holder of the dialog when its shut down is cancelled; a stopped or cancelled job keeps its window.

Private Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function WK_GetTickCount Lib "kernel32" Alias "GetTickCount" () As Long
Private Declare Function WK_ShellExecuteW Lib "shell32" Alias "ShellExecuteW" (ByVal hWnd As Long, ByVal lpOperation As Long, ByVal lpFile As Long, ByVal lpParameters As Long, ByVal lpDirectory As Long, ByVal nShowCmd As Long) As Long
Private Declare Function WK_LoadImage Lib "user32" Alias "LoadImageW" (ByVal hInst As Long, ByVal lpsz As Long, ByVal uType As Long, ByVal cxDesired As Long, ByVal cyDesired As Long, ByVal fuLoad As Long) As Long
Private Declare Function WK_SendMessage Lib "user32" Alias "SendMessageW" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function WK_ShowWindow Lib "user32" Alias "ShowWindow" (ByVal hWnd As Long, ByVal nCmdShow As Long) As Long

Private Const WM_SETICON As Long = &H80
Private Const IMAGE_ICON As Long = 1
Private Const SW_HIDE As Long = 0
Private Const SW_SHOWNORMAL As Long = 1
Private Const SW_SHOW As Long = 5
Private Const SPEED_SAMPLES As Long = 10        'one every SPEED_STEP_MS: the speed of the last 5 s
Private Const SPEED_STEP_MS As Long = 500
Private Const SHUTDOWN_SECONDS As Long = 10   'owner, 2026-12-07: 10 s, shown in frmCountdown
Private Const SETTINGS_WORKERONTOP As String = "WorkerOnTop"
Private Const BAR_W As Long = 370               'the bars, pixels (mock-up)
Private Const ITEM_H As Long = 46               'from one bar's label to the next

Dim m_hMain As Long          'the main window's process, to watch
Dim m_MainGone As Boolean
Dim m_State As Long          'MEMSTATUS_*
Dim m_Running As Boolean     'the job is waiting its turn (D9) or RunJob is running
Dim m_Go As Boolean          'the launcher's MEMMSG_GO has come
Dim m_CloseAfter As Boolean  'the window was closed during the job: unload when it has ended
Dim m_CloseWhenSeen As Boolean  'the job is done: unload once the main window has its result (or is gone)
Dim m_Acked As Boolean       'the main window has seen the result
Dim m_Released As Boolean    'the slot is given back
Dim m_Prog As SHAREDPROGRESS
Dim m_EndText As String      'how the job ended, "" while it runs
Dim m_Asking As String       'the failure the job waits for an answer to, "" = none
Dim m_hDialog As Long        'the error dialog's window while it is open (modal), 0 = none
Dim m_DialogHid As Boolean   'the main window hid this window while the error dialog was open
Dim m_SpT(0 To (SPEED_SAMPLES - 1)) As Long    'the speed's samples: tick and bytes done
Dim m_SpB(0 To (SPEED_SAMPLES - 1)) As Double
Dim m_SpN As Long            'samples taken (up to SPEED_SAMPLES)
Dim m_SpHead As Long         'the next sample's index
Dim m_Shutdown As Long       '0 = no, 1 = waiting for the other jobs, 2 = counting down
Dim m_ShutdownAt As Long     'tick count at which the PC is turned off
Dim m_CountdownShown As Boolean  'frmCountdown is loaded
Dim m_ShutCancels As Long    'the shared cancel counter when "Shut down at end" was turned on
Dim m_LastStatus As String

Friend Sub StartJob()
  Dim r As Long, h As Long
  Me.Caption = (GetApplicationName() & " - " & JobName)
  h = WK_LoadImage(App.hInstance, 1, IMAGE_ICON, 16, 16, 0)
  If h <> 0 Then Call WK_SendMessage(Me.hWnd, WM_SETICON, 0, h)
  h = WK_LoadImage(App.hInstance, 1, IMAGE_ICON, 32, 32, 0)
  If h <> 0 Then Call WK_SendMessage(Me.hWnd, WM_SETICON, 1, h)
  Layout
  ChangedByCode = True
  If GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_WORKERONTOP, "0") = "1" Then chkOnTop.Value = vbChecked
  If RunIgnoreAll Then chkIgnore.Value = vbChecked
  ChangedByCode = False
  m_hMain = OpenProcessToWatch(WorkerMainPID)
  If m_hMain = 0 Then
    m_MainGone = True
  ElseIf HasProcessEnded(m_hMain) Then
    m_MainGone = True
  End If
  m_State = MEMSTATUS_RUNNING
  ShowProgress
  'Hidden only while a main window can show it again. A queued job stays hidden until its turn (owner,
  '2026-12-07: an open window that does nothing looks stalled); the main window can still show it.
  If WorkerJobRead = False Then
    ShowWorker
  ElseIf (WorkerQueued = False) Or (WorkerSlot < 1) Then
    If (WorkerStartHidden = False) Or m_MainGone Or (WorkerSlot < 1) Then ShowWorker
  End If
  tmrTick.Enabled = True
  If WorkerJobRead = False Then
    EndJob MEMSTATUS_STOPPED, "The job file could not be read."
    Exit Sub
  End If
  m_Running = True
  If WorkerQueued And (WorkerSlot > 0) Then
    'D9: another job uses one of this job's disks; the launcher says when they are free.
    m_State = MEMSTATUS_QUEUED
    UpdateButtons
    RunStop = False
    'A shut-down dialog's "Don't start the queued jobs" holds it even after MEMMSG_GO (owner, 2026-12-07).
    Do While ((m_Go = False) Or QueuedJobsHeld()) And (RunStop = False)
      DoEvents
      Sleep 50
    Loop
    If RunStop Then
      m_Running = False
      EndJob MEMSTATUS_STOPPED, "Stopped before it started."
      WriteResult RUN_STOPPED
      If m_CloseAfter Or JobExitWhenDone Then Unload Me
      Exit Sub
    End If
    SetState MEMSTATUS_RUNNING
    'Its turn: the window pops up (unless the job starts hidden and a main window can show it).
    If (WorkerStartHidden = False) Or m_MainGone Then ShowWorker
  End If
  UpdateButtons
  r = RunJob()
  m_Running = False
  RunPause = False
  TakeProgress
  Select Case r
    Case RUN_DONE
      If RunErrors = 0 Then
        EndJob MEMSTATUS_DONE, "Done."
      ElseIf RunErrors = 1 Then
        EndJob MEMSTATUS_DONE, "Done, 1 error (see the log)."
      Else
        EndJob MEMSTATUS_DONE, ("Done, " & RunErrors & " errors (see the log).")
      End If
    Case RUN_STOPPED
      EndJob MEMSTATUS_STOPPED, "Stopped."
    Case Else
      EndJob MEMSTATUS_STOPPED, "Cancelled."
  End Select
  WriteResult r
  'Shut down only after a job that has ended by itself, and only the first such job holds the shut-down
  'dialog (owner, 2026-12-07); a job that is done while another one holds it just ends.
  If (r = RUN_DONE) And (chkShutdown.Value = vbChecked) And (m_CloseAfter = False) Then
    CheckCancels
    If chkShutdown.Value = vbChecked Then
      If ClaimShutdown(GetCurrentProcessId()) Then
        m_Shutdown = 1
        'The job's window goes when the dialog comes (owner, 2026-12-07); it comes back only if the shut down
        'fails. Cancelled, the done job closes (tmrTick).
        Me.Hide
        Load frmCountdown
        m_CountdownShown = True
        frmCountdown.Setup JobName
        If frmCountdown.Watch(GetCurrentProcessId()) = 0 Then
          'No other job: the countdown at once (the visible timer, owner 2026-12-07, on top of everything).
          m_Shutdown = 2
          m_ShutdownAt = (WK_GetTickCount() + (SHUTDOWN_SECONDS * 1000))
          frmCountdown.StartCountdown (SHUTDOWN_SECONDS * 1000)
          frmCountdown.Show
          WindowOnTop frmCountdown.hWnd, True
        Else
          frmCountdown.Show
        End If
        Call SetForegroundWindow(frmCountdown.hWnd)
        UpdateButtons
        ShowStatus
        Exit Sub
      End If
    End If
  End If
  'A job that is done closes its window by itself (owner, 2026-12-07), whatever its errors were answered
  'with, once the main window has its result (tmrTick). A stopped or cancelled job keeps its window.
  If r = RUN_DONE Then m_CloseWhenSeen = True
  If m_CloseAfter Or JobExitWhenDone Then Unload Me
End Sub

'Positions as the mock-up (pixels): progress and errors at the left, the buttons and options at the right.
Private Sub Layout()
  Dim pX As Long, pY As Long, eh As Long, rx As Long, rw As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  fraProgress.Move (pX * 3), (pY * 3), (pX * 440), (pY * 206)
  picProg.Move (pX * 10), (pY * 24), (pX * 420), (pY * 178)
  eh = ((((Me.ScaleHeight - Status1.Height) \ pY) - 4) - 215)
  fraErrors.Move (pX * 3), (pY * 215), (pX * 440), (pY * eh)
  picErr.Move (pX * 10), (pY * 24), (pX * 420), (pY * (eh - 60))
  cmdLog.Move (pX * 10), (pY * (eh - 31)), (pX * 120), (pY * 21)
  rx = 449
  rw = (((Me.ScaleWidth \ pX) - 3) - rx)
  cmdPause.Move (pX * rx), (pY * 13), (pX * rw), (pY * 53)
  cmdStop.Move (pX * rx), (pY * 76), (pX * rw), (pY * 53)
  fraOptions.Move (pX * rx), (pY * 139), (pX * rw), (pY * ((215 + eh) - 139))
  chkIgnore.Move (pX * 10), (pY * 32)
  chkShutdown.Move (pX * 10), (pY * 59)
  chkOnTop.Move (pX * 10), (pY * 86)
End Sub

'Shown and hidden by the main window (D11). While the error dialog is open (modal) VB can't show or hide
'this form (run-time errors 401 and 402, which would end the job), so then both windows are shown or hidden
'through Windows, and VB's own state follows when the dialog has closed (AskUser).
Private Sub ShowWorker()
  If m_hDialog <> 0 Then
    Call WK_ShowWindow(Me.hWnd, SW_SHOW)
    Call WK_ShowWindow(m_hDialog, SW_SHOW)
    m_DialogHid = False
    Call SetForegroundWindow(m_hDialog)
    Exit Sub
  End If
  If Me.WindowState = vbMinimized Then Me.WindowState = vbNormal
  Me.Show
  WindowOnTop Me.hWnd, (chkOnTop.Value = vbChecked)
  Call SetForegroundWindow(Me.hWnd)
End Sub

Private Sub HideWorker()
  If m_hDialog <> 0 Then
    Call WK_ShowWindow(m_hDialog, SW_HIDE)
    Call WK_ShowWindow(Me.hWnd, SW_HIDE)
    m_DialogHid = True
    Exit Sub
  End If
  Me.Hide
End Sub

Private Sub SetState(ByVal NewState As Long)
  m_State = NewState
  If (WorkerSlot > 0) And (m_Released = False) Then Call WriteSharedField(WorkerSlot, SHAREDFIELD_STATUS, NewState)
End Sub

Private Sub tmrTick_Timer()
  Dim c As Long
  If (WorkerSlot > 0) And (m_Released = False) Then c = TakeSharedCommand(WorkerSlot)
  Select Case c
    Case MEMMSG_SHOW
      ShowWorker
    Case MEMMSG_HIDE
      If (m_MainGone = False) And (m_Shutdown = 0) Then HideWorker
    Case MEMMSG_STOP
      If m_Running Then RunStop = True
    Case MEMMSG_ACK
      m_Acked = True
    Case MEMMSG_GO
      m_Go = True
  End Select
  If m_MainGone = False Then
    If HasProcessEnded(m_hMain) Then
      m_MainGone = True
      'A queued job shows itself when its turn comes (StartJob).
      If m_State <> MEMSTATUS_QUEUED Then ShowWorker
    End If
  End If
  Select Case m_State
    Case MEMSTATUS_RUNNING, MEMSTATUS_NEEDSUSER, MEMSTATUS_PAUSED
      If m_Running Then
        TakeProgress
        SpeedSample
        ShowProgress
      End If
    Case MEMSTATUS_DONE, MEMSTATUS_STOPPED
      'The result stays in the slot until the main window has seen it. The holder of the shut-down
      'dialog stays (m_Shutdown) and closes on a later tick when it is cancelled.
      If (m_Acked Or m_MainGone) And (m_Released = False) Then ReleaseSlot
      If m_Released And ((Me.Visible = False) Or m_CloseWhenSeen) And (m_Shutdown = 0) Then
        Unload Me
        Exit Sub
      End If
  End Select
  ShutdownStep
  ShowStatus
End Sub

'Copies modRun's counters into the progress record and the shared memory.
Private Sub TakeProgress()
  m_Prog.BytesDone = RunBytesDone
  m_Prog.BytesTotal = RunBytesTotal
  m_Prog.FilesDone = RunFilesDone
  m_Prog.FilesTotal = RunFilesTotal
  m_Prog.Errors = RunErrors
  m_Prog.BytesLost = RunBytesLost
  SetProgressName m_Prog, RunCurrentFile
  If (WorkerSlot > 0) And (m_Released = False) Then Call WriteSharedProgress(WorkerSlot, m_Prog)
End Sub

'--- The progress ---

Private Function RawD(ByVal Raw As Currency) As Double
  RawD = (CDbl(Raw) * 10000#)
End Function

'A sample for the speed, every SPEED_STEP_MS while the job copies. Paused, counting or asking: no speed.
Private Sub SpeedSample()
  Dim t As Long, last As Long
  If (m_State <> MEMSTATUS_RUNNING) Or RunCounting Or RunPause Then
    m_SpN = 0
    Exit Sub
  End If
  t = WK_GetTickCount()
  If m_SpN > 0 Then
    last = (m_SpHead - 1)
    If last < 0 Then last = (SPEED_SAMPLES - 1)
    If Abs(t - m_SpT(last)) < SPEED_STEP_MS Then Exit Sub
  End If
  m_SpT(m_SpHead) = t
  m_SpB(m_SpHead) = RawD(RunBytesDone)
  m_SpHead = ((m_SpHead + 1) Mod SPEED_SAMPLES)
  If m_SpN < SPEED_SAMPLES Then m_SpN = (m_SpN + 1)
End Sub

'Bytes per second over the samples, or -1 when there are too few (under 2 s).
Private Function Speed() As Double
  Dim first As Long, last As Long, ms As Long
  Speed = -1
  If m_SpN < 5 Then Exit Function
  last = (m_SpHead - 1)
  If last < 0 Then last = (SPEED_SAMPLES - 1)
  If m_SpN < SPEED_SAMPLES Then first = 0 Else first = m_SpHead
  ms = Abs(m_SpT(last) - m_SpT(first))
  If ms < 1000 Then Exit Function
  Speed = ((m_SpB(last) - m_SpB(first)) * 1000#) / ms
  If Speed < 0 Then Speed = 0
End Function

'The progress frame: three bars with their labels and percentages, the current file's path, the speed and
'the time left.
Private Sub ShowProgress()
  Dim pY As Long, tot As Double, don As Double, f As Double, s As String, sp As Double, y As Long, u As Long
  pY = Screen.TwipsPerPixelY
  picProg.Cls
  tot = RawD(RunBytesTotal)
  don = RawD(RunBytesDone)
  If RunCounting And m_Running Then
    DrawItem 0, "Total", ("counting: " & SizeText(tot, UnitOf(tot))), -1
    DrawItem 1, "Files", ("counting: " & Format$(RunFilesTotal, "#,##0")), -1
    DrawItem 2, "", "", -1
  Else
    u = UnitOf(tot)
    If tot > 0 Then
      f = (don / tot)
    ElseIf RunFilesTotal > 0 Then
      f = (RunFilesDone / RunFilesTotal)
    End If
    DrawItem 0, IIf(RunWithVerify, "Total (with verify)", "Total"), (SizeText(don, u, False) & " / " & SizeText(tot, u)), f
    If RunFilesTotal > 0 Then f = (RunFilesDone / RunFilesTotal) Else f = 0
    DrawItem 1, "Files", (Format$(RunFilesDone, "#,##0") & " / " & Format$(RunFilesTotal, "#,##0")), f
    If (Len(RunCurrentFile) > 0) And CopyMapActive Then
      'The verify after copy (T6.3): the bar is the map of the copy, green where it is the same, red where it
      'differs.
      tot = RawD(RunCurrentSize)
      don = RawD(RunVerifyDone)
      u = UnitOf(tot)
      If tot > 0 Then f = (don / tot) Else f = 1
      DrawItem 2, ("Verifying: " & FileNameOf(RunCurrentFile)), (SizeText(don, u, False) & " / " & SizeText(tot, u)), f, True
    ElseIf Len(RunCurrentFile) > 0 Then
      tot = RawD(RunCurrentSize)
      don = RawD(RunCurrentDone)
      u = UnitOf(tot)
      If tot > 0 Then f = (don / tot) Else f = 1
      DrawItem 2, FileNameOf(RunCurrentFile), (SizeText(don, u, False) & " / " & SizeText(tot, u)), f
    Else
      DrawItem 2, "", "", -1
    End If
  End If
  y = ((3 * ITEM_H) + 8)
  picProg.FontBold = False
  picProg.ForeColor = COLOR_TEXT_DISABLED
  picProg.CurrentX = 0
  picProg.CurrentY = (pY * y)
  If Len(m_EndText) > 0 Then
    picProg.Print FitTail(m_EndText, BAR_W + 50)
  Else
    picProg.Print FitTail(RunCurrentFile, BAR_W + 50)
  End If
  If Len(m_EndText) = 0 Then
    sp = Speed()
    If RunPause Then
      s = "Speed: paused"
    ElseIf sp < 0 Then
      s = "Speed: measuring..."
    Else
      s = ("Speed: " & SizeText(sp, UnitOf(sp)) & "/s")
      If sp > 0 Then s = (s & "    Time left: " & TimeText((RawD(RunBytesTotal) - RawD(RunBytesDone)) / sp))
    End If
    If RunCounting Then s = "Speed: counting first..."
    picProg.ForeColor = COLOR_TEXT
    picProg.CurrentX = 0
    picProg.CurrentY = (pY * (y + 18))
    picProg.Print s
  End If
  ShowErrors
End Sub

'Bar k (0-2): its label at the left, the numbers at the right, the bar and the percentage. f < 0: no bar.
'AsMap: the bar is the verify's map (DrawMap) instead of a filled part.
Private Sub DrawItem(ByVal k As Long, Label As String, Numbers As String, ByVal f As Double, Optional ByVal AsMap As Boolean = False)
  Dim pX As Long, pY As Long, y As Long, w As Long, fw As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  y = (6 + (k * ITEM_H))
  picProg.FontSize = 9
  picProg.FontBold = True
  picProg.ForeColor = COLOR_TEXT
  w = picProg.TextWidth(Numbers)
  picProg.CurrentX = ((pX * BAR_W) - w)
  picProg.CurrentY = (pY * y)
  picProg.Print Numbers
  picProg.CurrentX = 0
  picProg.CurrentY = (pY * y)
  picProg.Print FitEnd(Label, (((pX * BAR_W) - w) - (pX * 12)))
  picProg.Line (0, (pY * (y + 18)))-((pX * (BAR_W - 1)), (pY * (y + 32))), COLOR_CONTROLS, BF
  If f > 1 Then f = 1
  If AsMap Then
    DrawMap y
  ElseIf f > 0 Then
    fw = CLng((BAR_W - 2) * f)
    If fw > 0 Then picProg.Line (pX, (pY * (y + 19)))-((pX * fw), (pY * (y + 31))), COLOR_GREEN, BF
  End If
  picProg.Line (0, (pY * (y + 18)))-((pX * (BAR_W - 1)), (pY * (y + 32))), COLOR_OUTLINE_LIGHT, B
  If f >= 0 Then
    picProg.FontSize = 11.25
    picProg.ForeColor = COLOR_GREEN
    picProg.CurrentX = (pX * (BAR_W + 8))
    picProg.CurrentY = (pY * (y + 16))
    picProg.Print (Int(f * 100) & "%")
    picProg.FontSize = 9
  End If
End Sub

'The verify's map (T6.3, idea 6) inside bar y's edge: one pixel column per part of the file (several pieces,
'or one piece over several columns for a small file). A column is red if a piece in it differs, green when all
'its pieces are checked and the same, and empty while it is not checked yet. Columns of one color are drawn
'as one rectangle.
Private Sub DrawMap(ByVal y As Long)
  Dim pX As Long, pY As Long, w As Long, n As Long, x As Long, a As Long, b As Long, i As Long
  Dim c As Long, runC As Long, runX As Long, bad As Boolean, notYet As Boolean
  n = CopyMapPieces
  If n < 1 Then Exit Sub
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  w = (BAR_W - 2)
  runC = -1
  For x = 0 To w
    If x < w Then
      a = CLng(Int((CDbl(x) * n) / w))
      b = (CLng(Int((CDbl(x + 1) * n) / w)) - 1)
      If b < a Then b = a
      If b > (n - 1) Then b = (n - 1)
      bad = False
      notYet = False
      For i = a To b
        If CopyMapState(i) = 2 Then
          bad = True
          Exit For
        ElseIf CopyMapState(i) = 0 Then
          notYet = True
        End If
      Next
      If bad Then
        c = COLOR_RED
      ElseIf notYet Then
        c = COLOR_CONTROLS
      Else
        c = COLOR_GREEN
      End If
    Else
      c = -2   'the end: draws the last run
    End If
    If c <> runC Then
      If (runC >= 0) And (runC <> COLOR_CONTROLS) Then picProg.Line ((pX * (runX + 1)), (pY * (y + 19)))-((pX * x), (pY * (y + 31))), runC, BF
      runC = c
      runX = x
    End If
  Next
End Sub

'The errors frame: counts, lost bytes and the last failure.
Private Sub ShowErrors()
  Dim pX As Long, pY As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  picErr.Cls
  picErr.FontBold = True
  If RunErrors > 0 Then picErr.ForeColor = COLOR_RED Else picErr.ForeColor = COLOR_TEXT
  picErr.CurrentX = 0
  picErr.CurrentY = (pY * 6)
  picErr.Print ("Errors:   " & Format$(RunErrors, "#,##0"))
  picErr.ForeColor = COLOR_TEXT
  picErr.CurrentX = (pX * 150)
  picErr.CurrentY = (pY * 6)
  picErr.Print ("Cut off:  " & Format$(RunFilesCutOff, "#,##0") & IIf(RunFilesCutOff = 1, " file", " files"))
  If RunWithVerify Then
    'Copies that differ from the source and were kept (T6.3).
    picErr.CurrentX = (pX * 290)
    picErr.CurrentY = (pY * 6)
    picErr.Print ("Differ: " & Format$(RunFilesDiffer, "#,##0") & IIf(RunFilesDiffer = 1, " file", " files"))
  End If
  picErr.CurrentX = 0
  picErr.CurrentY = (pY * 24)
  picErr.Print ("Lost:     " & SizeText(RawD(RunBytesLost), UnitOf(RawD(RunBytesLost))))
  picErr.CurrentX = (pX * 150)
  picErr.CurrentY = (pY * 24)
  picErr.Print ("Skipped:  " & Format$(RunFilesSkipped, "#,##0") & IIf(RunFilesSkipped = 1, " file", " files"))
  If Len(RunLastError) > 0 Then
    picErr.FontBold = False
    picErr.ForeColor = COLOR_TEXT_DISABLED
    picErr.CurrentX = 0
    picErr.CurrentY = (pY * 48)
    picErr.Print FitEndPic(picErr, ("Last: " & RunLastError), (pX * 415))
  End If
  If cmdLog.Enabled <> (Len(RunLogFile) > 0) Then cmdLog.Enabled = (Len(RunLogFile) > 0)
End Sub

'The unit for a size: 0 B, 1 KB, 2 MB, 3 GB, 4 TB.
Private Function UnitOf(ByVal Bytes As Double) As Long
  Do While (Bytes >= 1024#) And (UnitOf < 4)
    Bytes = (Bytes / 1024#)
    UnitOf = (UnitOf + 1)
  Loop
End Function

'A size in a given unit with one decimal ("12,4 GB"; bytes without decimals), the unit's name optional.
Private Function SizeText(ByVal Bytes As Double, ByVal Unit As Long, Optional ByVal WithUnit As Boolean = True) As String
  Dim v As Double, n As Variant
  n = Array("B", "KB", "MB", "GB", "TB")
  v = (Bytes / (1024# ^ Unit))
  If Unit = 0 Then SizeText = Format$(v, "#,##0") Else SizeText = Format$(v, "#,##0.0")
  If WithUnit Then SizeText = (SizeText & " " & n(Unit))
End Function

'"1 min 34 s", "2 h 05 min", "12 s".
Private Function TimeText(ByVal Seconds As Double) As String
  Dim s As Long
  If Seconds > 3600000# Then
    TimeText = "more than 1000 h"
    Exit Function
  End If
  s = CLng(Seconds)
  If s >= 3600 Then
    TimeText = ((s \ 3600) & " h " & Format$(((s Mod 3600) \ 60), "00") & " min")
  ElseIf s >= 60 Then
    TimeText = ((s \ 60) & " min " & (s Mod 60) & " s")
  Else
    TimeText = (s & " s")
  End If
End Function

Private Function FileNameOf(Path As String) As String
  FileNameOf = Mid$(Path, (InStrRev(Path, "\") + 1))
End Function

'Text cut at the end with "..." to fit Width (twips) in picProg's font.
Private Function FitEnd(Text As String, ByVal Width As Long) As String
  FitEnd = FitEndPic(picProg, Text, Width)
End Function

Private Function FitEndPic(Pic As PictureBox, Text As String, ByVal Width As Long) As String
  Dim s As String
  s = Text
  If Pic.TextWidth(s) <= Width Then
    FitEndPic = s
    Exit Function
  End If
  Do While (Len(s) > 1) And (Pic.TextWidth(s & "...") > Width)
    s = Left$(s, (Len(s) - 1))
  Loop
  FitEndPic = (s & "...")
End Function

'A path cut at the front ("...\Summer\IMG_0042.CR2") to fit WidthPx pixels in picProg's font.
Private Function FitTail(Text As String, ByVal WidthPx As Long) As String
  Dim s As String, w As Long
  w = (Screen.TwipsPerPixelX * WidthPx)
  s = Text
  If picProg.TextWidth(s) <= w Then
    FitTail = s
    Exit Function
  End If
  Do While (Len(s) > 1) And (picProg.TextWidth("..." & s) > w)
    s = Mid$(s, 2)
  Loop
  FitTail = ("..." & s)
End Function

'--- The status bar ---

'What the job does, and the other jobs (from the shared memory).
Private Sub ShowStatus()
  Dim t As String, s As Long, n As Long, run As Long, que As Long, st As Long
  Select Case m_State
    Case MEMSTATUS_QUEUED
      If m_Go Then
        t = "Held: the shut-down dialog says not to start the queued jobs."
      Else
        t = "Waiting: another job uses the same disk."
      End If
    Case MEMSTATUS_PAUSED: t = "Paused. Click Go on to go on."
    Case MEMSTATUS_NEEDSUSER: t = ("Needs you: " & m_Asking & ".")
    Case MEMSTATUS_DONE, MEMSTATUS_STOPPED: t = m_EndText
    Case Else
      If RunCounting Then t = "Counting the files..." Else t = "Copying."
  End Select
  If m_Shutdown = 1 Then t = "Done. Shuts down when the other jobs have ended."
  If m_Shutdown = 2 Then
    n = ((m_ShutdownAt - WK_GetTickCount()) \ 1000)
    If n < 0 Then n = 0
    t = ("Done. Shutting down in " & n & " s. Click Cancel shut down to stay on.")
  End If
  If (WorkerSlot > 0) And (m_Shutdown <> 2) Then
    For s = 1 To (SHAREDMEM_SLOTS - 1)
      If s <> WorkerSlot Then
        If ReadSharedField(s, SHAREDFIELD_PROCESSID) <> 0 Then
          st = ReadSharedField(s, SHAREDFIELD_STATUS)
          If (st = MEMSTATUS_RUNNING) Or (st = MEMSTATUS_NEEDSUSER) Or (st = MEMSTATUS_PAUSED) Then run = (run + 1)
          If st = MEMSTATUS_QUEUED Then que = (que + 1)
        End If
      End If
    Next
    If run = 1 Then t = (t & " 1 other job runs")
    If run > 1 Then t = (t & " " & run & " other jobs run")
    If (run > 0) And (que > 0) Then t = (t & ",")
    If que = 1 Then t = (t & " 1 waits")
    If que > 1 Then t = (t & " " & que & " wait")
    If (run + que) > 0 Then t = (t & ".")
  End If
  If t <> m_LastStatus Then
    m_LastStatus = t
    Status1.Text = t
  End If
End Sub

'--- Buttons and options ---

Private Sub UpdateButtons()
  Dim canPause As Boolean
  canPause = (m_Running And ((m_State = MEMSTATUS_RUNNING) Or (m_State = MEMSTATUS_PAUSED)))
  If cmdPause.Enabled <> canPause Then cmdPause.Enabled = canPause
  If RunPause Then cmdPause.Caption = "Go on" Else cmdPause.Caption = "Pause"
  If m_Shutdown <> 0 Then
    cmdStop.Caption = "Cancel shut down"
    cmdStop.Enabled = True
  Else
    cmdStop.Caption = "Stop"
    If cmdStop.Enabled <> m_Running Then cmdStop.Enabled = m_Running
  End If
End Sub

Private Sub cmdPause_Click()
  If m_Running = False Then Exit Sub
  If (m_State <> MEMSTATUS_RUNNING) And (m_State <> MEMSTATUS_PAUSED) Then Exit Sub
  RunPause = (Not RunPause)
  m_SpN = 0
  If RunPause Then SetState MEMSTATUS_PAUSED Else SetState MEMSTATUS_RUNNING
  UpdateButtons
  ShowProgress
  ShowStatus
End Sub

Private Sub cmdStop_Click()
  If m_Shutdown <> 0 Then
    CancelShutdown
    Exit Sub
  End If
  If m_Running Then RunStop = True
End Sub

'"Ignore all errors" can be turned on and off at any time (CLAUDE.md): from the next failure on. Turned
'off, every error is asked about again, also those the error dialog's check boxes answered (owner,
'2026-12-07).
Private Sub chkIgnore_Click()
  RunIgnoreAll = (chkIgnore.Value = vbChecked)
  If RunIgnoreAll = False Then RunClearAnswers
End Sub

Private Sub chkShutdown_Click()
  'Turned on: only a cancel from now on turns it off again (CheckCancels).
  If chkShutdown.Value = vbChecked Then m_ShutCancels = ShutdownCancels()
  If (chkShutdown.Value = vbUnchecked) And (m_Shutdown <> 0) Then CancelShutdown
End Sub

Private Sub chkOnTop_Click()
  WindowOnTop Me.hWnd, (chkOnTop.Value = vbChecked)
  On Error Resume Next
  Call SaveSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_WORKERONTOP, IIf(chkOnTop.Value = vbChecked, "1", "0"))
  On Error GoTo 0
End Sub

Private Sub cmdLog_Click()
  If Len(RunLogFile) = 0 Then Exit Sub
  Call WK_ShellExecuteW(Me.hWnd, StrPtr("open"), StrPtr(RunLogFile), 0, 0, SW_SHOWNORMAL)
End Sub

'--- Shut down at end ---

'The holder of the shut-down dialog (frmCountdown) waits until no other job runs, waits or is queued (it
'would be cut off), then counts down and turns the PC off. A job that starts during the countdown makes
'it wait again. Every other job only turns its option off when a holder's shut down is cancelled.
Private Sub ShutdownStep()
  Dim e As Long, n As Long
  Select Case m_Shutdown
    Case 0
      CheckCancels
    Case 1
      If frmCountdown.Cancelled Then
        CancelShutdown
        Exit Sub
      End If
      If frmCountdown.Watch(GetCurrentProcessId()) = 0 Then
        m_Shutdown = 2
        m_ShutdownAt = (WK_GetTickCount() + (SHUTDOWN_SECONDS * 1000))
        'The visible timer (owner, 2026-12-07), on top of everything.
        frmCountdown.StartCountdown (SHUTDOWN_SECONDS * 1000)
        WindowOnTop frmCountdown.hWnd, True
        Call SetForegroundWindow(frmCountdown.hWnd)
      End If
    Case 2
      If frmCountdown.Cancelled Then
        CancelShutdown
        Exit Sub
      End If
      n = frmCountdown.Watch(GetCurrentProcessId())
      If n > 0 Then
        m_Shutdown = 1
        WindowOnTop frmCountdown.hWnd, False
        frmCountdown.StopCountdown
        Exit Sub
      End If
      frmCountdown.ShowLeft (m_ShutdownAt - WK_GetTickCount())
      If (m_ShutdownAt - WK_GetTickCount()) <= 0 Then
        m_Shutdown = 0
        UpdateButtons
        e = ShutDownPC()
        If e <> 0 Then
          CloseCountdown
          ReleaseShutdown GetCurrentProcessId()
          m_EndText = ("Could not shut down: error " & e & ", " & WindowsText(e))
          m_State = MEMSTATUS_DONE
          m_CloseWhenSeen = False
          ShowProgress
          ShowWorker
        End If
      End If
  End Select
End Sub

Private Sub CloseCountdown()
  If m_CountdownShown = False Then Exit Sub
  m_CountdownShown = False
  Unload frmCountdown
End Sub

'The user has cancelled the shut down (the dialog, this window's button or box, or closing this window):
'"Shut down at end" goes off in every job (owner, 2026-12-07: one cancel ends all). The job is done, so
'its window then closes as a done job's does.
Private Sub CancelShutdown()
  m_Shutdown = 0
  CancelAllShutdowns
  ReleaseShutdown GetCurrentProcessId()
  CloseCountdown
  ChangedByCode = True
  chkShutdown.Value = vbUnchecked
  ChangedByCode = False
  m_ShutCancels = ShutdownCancels()
  If m_State = MEMSTATUS_DONE Then m_CloseWhenSeen = True
  UpdateButtons
  ShowStatus
End Sub

'Another job's shut-down dialog was cancelled since this job's "Shut down at end" was turned on: off.
Private Sub CheckCancels()
  If chkShutdown.Value = vbUnchecked Then Exit Sub
  If ShutdownCancels() = m_ShutCancels Then Exit Sub
  ChangedByCode = True
  chkShutdown.Value = vbUnchecked
  ChangedByCode = False
End Sub

'--- The job's end ---

Private Sub EndJob(ByVal NewState As Long, Text As String)
  m_EndText = Text
  m_Asking = ""
  SetState NewState
  UpdateButtons
  ShowProgress
  ShowStatus
  If (WorkerSlot > 0) And (m_Released = False) Then Call WriteSharedProgress(WorkerSlot, m_Prog)
End Sub

'The job's result, for scripts and tests (the job's ResultFile): Unicode, one "Key=Value" per line.
Private Sub WriteResult(ByVal Result As Long)
  Dim t As String
  If Len(JobResultFile) = 0 Then Exit Sub
  Select Case Result
    Case RUN_DONE: t = "Done"
    Case RUN_STOPPED: t = "Stopped"
    Case Else: t = "Cancelled"
  End Select
  t = ("Result=" & t & vbCrLf & "FilesTotal=" & RunFilesTotal & vbCrLf & "FilesDone=" & RunFilesDone & vbCrLf)
  t = (t & "FilesCopied=" & RunFilesCopied & vbCrLf & "FilesSkipped=" & RunFilesSkipped & vbCrLf & "Errors=" & RunErrors & vbCrLf)
  t = (t & "BytesTotal=" & Bytes(RunBytesTotal) & vbCrLf & "BytesDone=" & Bytes(RunBytesDone) & vbCrLf & "BytesLost=" & Bytes(RunBytesLost) & vbCrLf)
  t = (t & "FilesCutOff=" & RunFilesCutOff & vbCrLf & "LogFile=" & RunLogFile & vbCrLf)
  If RunWithVerify Then t = (t & "FilesDiffer=" & RunFilesDiffer & vbCrLf)
  Call WriteUnicodeFile(JobResultFile, t)
End Sub

Private Sub ReleaseSlot()
  If m_Released Then Exit Sub
  m_Released = True
  If WorkerSlot > 0 Then Call ReleaseSharedSlot(WorkerSlot, GetCurrentProcessId())
End Sub

'A failure the job can't answer by itself (modRun.RunError). Allowed: the answers that fit (AnswerBit).
'A hidden window waits until the main window shows it, or is gone; then the error dialog (frmError, T2.3)
'asks, modal over this window.
Friend Function AskUser(ByVal Kind As Long, Path As String, ByVal Offset As Currency, ByVal WinError As Long, ByVal Allowed As Long) As Long
  Dim a As Long
  'The main window shows the kind in the job list ("Needs you: read error").
  m_Prog.Flags = Kind
  m_Asking = KindShortName(Kind)
  SetState MEMSTATUS_NEEDSUSER
  TakeProgress
  m_SpN = 0
  UpdateButtons
  ShowProgress
  ShowStatus
  Do While (Me.Visible = False) And (m_MainGone = False) And (RunStop = False)
    DoEvents
    Sleep 50
  Loop
  If RunStop Then
    'Stopping: the answer that ends the file quickest.
    If (Allowed And AnswerBit(COPYANSWER_IGNORE)) <> 0 Then a = COPYANSWER_IGNORE Else a = COPYANSWER_SKIPFILE
  Else
    Load frmError
    frmError.Setup Kind, Path, Offset, RunCurrentSize, WinError, Allowed
    m_hDialog = frmError.hWnd
    frmError.Show vbModal, Me
    m_hDialog = 0
    a = frmError.Answer
    Unload frmError
    If m_DialogHid Then
      'Hidden through Windows while the dialog was open: VB's own state follows now.
      m_DialogHid = False
      Me.Hide
    End If
  End If
  m_Prog.Flags = 0
  m_Asking = ""
  SetState MEMSTATUS_RUNNING
  UpdateButtons
  AskUser = a
End Function

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  'Closing during the job stops it; the window closes when the job has ended (StartJob).
  If m_Running Then
    RunStop = True
    m_CloseAfter = True
    Cancel = 1
  End If
  'Closing during "shut down at end" cancels the shutdown, of every job (CancelShutdown).
  If m_Shutdown <> 0 Then CancelShutdown
  CloseCountdown
End Sub

Private Sub Form_Unload(Cancel As Integer)
  tmrTick.Enabled = False
  CloseCountdown
  If (m_State = MEMSTATUS_RUNNING) Or (m_State = MEMSTATUS_NEEDSUSER) Or (m_State = MEMSTATUS_PAUSED) Then EndJob MEMSTATUS_STOPPED, "Stopped."
  ReleaseShutdown GetCurrentProcessId()
  ReleaseSlot
  Call CloseSharedMemory
  If m_hMain <> 0 Then
    Call CloseHandle(m_hMain)
    m_hMain = 0
  End If
End Sub
