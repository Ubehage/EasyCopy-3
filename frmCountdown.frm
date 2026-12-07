VERSION 5.00
Begin VB.Form frmCountdown
   AutoRedraw      =   -1  'True
   BackColor       =   &H00202020&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "EasyCopy3"
   ClientHeight    =   3300
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   6000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3300
   ScaleWidth      =   6000
   ShowInTaskbar   =   -1  'True
   StartUpPosition =   2  'CenterScreen
   Begin EasyCopy3.Button cmdStopJob
      Height          =   390
      Index           =   0
      Left            =   4680
      TabIndex        =   2
      Top             =   120
      Visible         =   0   'False
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   688
      Caption         =   "Stop"
      ButtonStyle     =   1
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin EasyCopy3.CheckBox chkQueued
      Height          =   300
      Left            =   210
      TabIndex        =   1
      Top             =   1800
      Visible         =   0   'False
      Width           =   4000
      _ExtentX        =   7056
      _ExtentY        =   529
      Caption         =   "Don't start the queued jobs"
   End
   Begin EasyCopy3.Button cmdCancel
      Height          =   795
      Left            =   210
      TabIndex        =   0
      Top             =   2280
      Width           =   5580
      _ExtentX        =   9843
      _ExtentY        =   1402
      Caption         =   "Cancel shut down"
      ButtonStyle     =   2
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
End
Attribute VB_Name = "frmCountdown"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'"Shut down at end" (T3.2): the one shut-down dialog of the PC. The first job that is done with "Shut down
'at end" on holds it (frmWorker.ShutdownStep, modSharedMemory.ClaimShutdown); the jobs that end after it
'don't show one (owner, 2026-12-07).
'  - Waiting (Watch): while other jobs run, wait for the user, are paused or queued, it lists them with a
'    red Stop button each, which stops that job at once (MEMMSG_STOP, sent again until the job has taken
'    it). "Don't start the queued jobs" (off at the start) first only holds the queued jobs: they don't
'    start, even when their disk is free (modSharedMemory.HoldQueuedJobs). Unticked again, they go on and
'    the shut down waits for them. Still ticked when the last other job has ended, they are stopped (they
'    stay in the main window's list for next time) and the countdown starts (owner, 2026-12-07).
'    More than MAX_ROWS jobs: the rest are counted.
'    A main window that has unsaved job changes or a dialog open is waited for too, as a row with "Show"
'    (owner, 2026-12-07: no instance ends before it has done what it promised; the PC is never shut down
'    while the user is in a dialog or before the main window could ask about its changes).
'  - Counting down (StartCountdown, ShowLeft): 10 s with a visible timer, after Reboot-and-Shutdown's
'    countdown window. Topmost, in the middle of the screen.
'"Cancel shut down" has the focus in both: Enter, Space, Esc and the close button all cancel, and the
'worker then turns "Shut down at end" off in every job (owner: one cancel ends all).

Private Type CD_RECT
  Left As Long
  Top As Long
  Right As Long
  Bottom As Long
End Type

Private Const DT_CENTER As Long = &H1
Private Const DT_VCENTER As Long = &H4
Private Const DT_WORDBREAK As Long = &H10
Private Const DT_SINGLELINE As Long = &H20
Private Const DT_NOPREFIX As Long = &H800
Private Const DT_CALCRECT As Long = &H400
Private Const DT_END_ELLIPSIS As Long = &H8000&
Private Const TRANSPARENT_BK As Long = 1
Private Const WM_SETICON As Long = &H80
Private Const IMAGE_ICON As Long = 1
Private Const MARGIN_PX As Long = 14
Private Const GAP_PX As Long = 10
Private Const WIDTH_PX As Long = 420
Private Const BAR_H_PX As Long = 15
Private Const BUTTON_H_PX As Long = 53
Private Const MAX_ROWS As Long = 8          'jobs listed while waiting; the rest are counted
Private Const ROW_H_PX As Long = 40
Private Const ROW_GAP_PX As Long = 4
Private Const STOP_W_PX As Long = 74
Private Const STOP_H_PX As Long = 26
Private Const CHECK_H_PX As Long = 20

Private Declare Function CD_DrawTextW Lib "user32" Alias "DrawTextW" (ByVal hDC As Long, ByVal lpStr As Long, ByVal nCount As Long, lpRect As CD_RECT, ByVal wFormat As Long) As Long
Private Declare Function CD_SelectObject Lib "gdi32" Alias "SelectObject" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function CD_SetTextColor Lib "gdi32" Alias "SetTextColor" (ByVal hDC As Long, ByVal crColor As Long) As Long
Private Declare Function CD_SetBkMode Lib "gdi32" Alias "SetBkMode" (ByVal hDC As Long, ByVal nBkMode As Long) As Long
Private Declare Function CD_LoadImage Lib "user32" Alias "LoadImageW" (ByVal hInst As Long, ByVal lpsz As Long, ByVal uType As Long, ByVal cxDesired As Long, ByVal cyDesired As Long, ByVal fuLoad As Long) As Long
Private Declare Function CD_SendMessage Lib "user32" Alias "SendMessageW" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function CD_FindWindowEx Lib "user32" Alias "FindWindowExW" (ByVal hWndParent As Long, ByVal hWndChildAfter As Long, ByVal lpszClass As Long, ByVal lpszWindow As Long) As Long
Private Declare Function CD_GetWindowThreadProcessId Lib "user32" Alias "GetWindowThreadProcessId" (ByVal hWnd As Long, lpdwProcessId As Long) As Long
Private Declare Function CD_ShowWindow Lib "user32" Alias "ShowWindow" (ByVal hWnd As Long, ByVal nCmdShow As Long) As Long
Private Declare Function CD_SetForegroundWindow Lib "user32" Alias "SetForegroundWindow" (ByVal hWnd As Long) As Long
Private Declare Function CD_IsIconic Lib "user32" Alias "IsIconic" (ByVal hWnd As Long) As Long

Private Const SW_RESTORE As Long = 9

Dim m_JobName As String
Dim m_Counting As Boolean   'False = waiting for the other jobs, True = counting down
Dim m_TotalMs As Long
Dim m_LeftMs As Long
Dim m_Cancelled As Boolean
Dim m_fHead As StdFont
Dim m_fText As StdFont
Dim m_fName As StdFont
Dim m_fBig As StdFont
'The jobs listed while waiting (1 to m_Rows); Stop button i - 1 belongs to row i.
Dim m_Rows As Long
Dim m_More As Long          'busy jobs not listed
Dim m_RowSlot(1 To MAX_ROWS) As Long
Dim m_RowPID(1 To MAX_ROWS) As Long
Dim m_RowName(1 To MAX_ROWS) As String
Dim m_RowState(1 To MAX_ROWS) As String
Dim m_RowColor(1 To MAX_ROWS) As Long
Dim m_RowStopping(1 To MAX_ROWS) As Boolean
Dim m_LastSig As String     'what the list showed last, to paint only on a change
'Stops asked for, per slot: the process to stop (a slot can be taken by another job later) and whether
'the command has been put into the slot.
Dim m_StopPID(1 To (SHAREDMEM_SLOTS - 1)) As Long
Dim m_StopSent(1 To (SHAREDMEM_SLOTS - 1)) As Boolean

'True once the user has cancelled here. The worker reads it each tick.
Friend Property Get Cancelled() As Boolean
  Cancelled = m_Cancelled
End Property

'Starts in the waiting state; the worker calls Watch at once and on each tick.
Friend Sub Setup(JobName As String)
  Dim h As Long, i As Long
  m_JobName = JobName
  m_Cancelled = False
  m_Counting = False
  h = CD_LoadImage(App.hInstance, 1, IMAGE_ICON, 16, 16, 0)
  If h <> 0 Then Call CD_SendMessage(Me.hWnd, WM_SETICON, 0, h)
  Set m_fHead = New StdFont
  m_fHead.Name = FONT_SECONDARY
  m_fHead.Size = 10
  m_fHead.Bold = True
  Set m_fText = New StdFont
  m_fText.Name = FONT_SECONDARY
  m_fText.Size = 9
  Set m_fName = New StdFont
  m_fName.Name = FONT_SECONDARY
  m_fName.Size = 9
  m_fName.Bold = True
  Set m_fBig = New StdFont
  m_fBig.Name = FONT_SECONDARY
  m_fBig.Size = 21.75
  m_fBig.Bold = True
  For i = 1 To (MAX_ROWS - 1)
    Load cmdStopJob(i)
    cmdStopJob(i).TabIndex = (2 + i)
  Next
  Me.Width = ((Me.Width - Me.ScaleWidth) + (WIDTH_PX * Screen.TwipsPerPixelX))
  ShowMode
End Sub

'All 10 s left: counts down from TotalMs (the worker calls ShowLeft).
Friend Sub StartCountdown(ByVal TotalMs As Long)
  m_TotalMs = TotalMs
  m_LeftMs = TotalMs
  m_Counting = True
  ShowMode
End Sub

'Another job has started during the countdown: wait again.
Friend Sub StopCountdown()
  m_Counting = False
  ShowMode
End Sub

Private Sub ShowMode()
  Dim i As Long
  If m_Counting Then
    Me.Caption = (GetApplicationName() & " - Shutting down")
  Else
    Me.Caption = (GetApplicationName() & " - Waiting to shut down")
  End If
  For i = 0 To (MAX_ROWS - 1)
    If cmdStopJob(i).Visible Then cmdStopJob(i).Visible = False
  Next
  chkQueued.Visible = (m_Counting = False)
  m_LastSig = ""
  Paint
  Me.Move ((Screen.Width - Me.Width) \ 2), ((Screen.Height - Me.Height) \ 2)
End Sub

'The time left, from the worker's timer.
Friend Sub ShowLeft(ByVal LeftMs As Long)
  If LeftMs < 0 Then LeftMs = 0
  m_LeftMs = LeftMs
  Paint
End Sub

'Looks at the other jobs (every slot but OwnPID's): sends the Stops asked for, stops the held queued jobs
'once no other job is left, and shows the list (waiting only). Returns how many jobs still run, wait for
'the user, are paused or queued: the PC is shut down only when none is left.
Friend Function Watch(ByVal OwnPID As Long) As Long
  Dim s As Long, p As Long, st As Long, n As Long, r As Long, sig As String, act As Long, hold As Boolean
  hold = (chkQueued.Value = vbChecked)
  If hold Then
    'Held queued jobs wait only for the others (and the main windows): when none is left, they are stopped.
    For s = 1 To (SHAREDMEM_SLOTS - 1)
      p = ReadSharedField(s, SHAREDFIELD_PROCESSID)
      If (p <> 0) And (p <> OwnPID) Then
        st = ReadSharedField(s, SHAREDFIELD_STATUS)
        If (st = MEMSTATUS_RUNNING) Or (st = MEMSTATUS_NEEDSUSER) Or (st = MEMSTATUS_PAUSED) Then act = (act + 1)
      End If
    Next
    act = (act + MainWindowsWaiting(-1))
  End If
  m_Rows = 0
  'The main windows that still owe the user something come first (owner, 2026-12-07: no instance ends
  'before it has done what it promised): unsaved job changes, or a dialog open.
  n = MainWindowsWaiting(0)
  For r = 1 To m_Rows
    sig = (sig & m_RowSlot(r) & "|" & m_RowPID(r) & "|" & m_RowState(r) & vbLf)
  Next
  For s = 1 To (SHAREDMEM_SLOTS - 1)
    p = ReadSharedField(s, SHAREDFIELD_PROCESSID)
    If (p <> 0) And (p <> OwnPID) Then
      st = ReadSharedField(s, SHAREDFIELD_STATUS)
      If (st = MEMSTATUS_RUNNING) Or (st = MEMSTATUS_NEEDSUSER) Or (st = MEMSTATUS_PAUSED) Or (st = MEMSTATUS_QUEUED) Then
        n = (n + 1)
        If (st = MEMSTATUS_QUEUED) And hold And (act = 0) Then AskStop s, p
        SendStop s, p
        If m_Rows < MAX_ROWS Then
          m_Rows = (m_Rows + 1)
          r = m_Rows
          m_RowSlot(r) = s
          m_RowPID(r) = p
          m_RowName(r) = ReadSharedJobName(s)
          If Len(m_RowName(r)) = 0 Then m_RowName(r) = "A job"
          m_RowStopping(r) = (m_StopPID(s) = p)
          RowState r, st
          sig = (sig & s & "|" & p & "|" & m_RowName(r) & "|" & m_RowState(r) & "|" & m_RowColor(r) & vbLf)
        End If
      End If
    End If
  Next
  m_More = (n - m_Rows)
  Watch = n
  If m_Counting Then Exit Function
  sig = (sig & m_More)
  If sig <> m_LastSig Then
    m_LastSig = sig
    Paint
    If Me.Visible = False Then Me.Move ((Screen.Width - Me.Width) \ 2), ((Screen.Height - Me.Height) \ 2)
  End If
End Function

'The main windows that have a dialog open, or unsaved job changes they have not yet tried to keep in the
'draft (owner, 2026-12-07: a drafted window is loaded with them at the next start; when no draft can be
'written, the changes are lost: never keep the PC from shutting down for them); their count. Mode 0 also
'adds them as rows (their slot is -1 - record), mode -1 only counts.
Private Function MainWindowsWaiting(ByVal Mode As Long) As Long
  Dim i As Long, p As Long, f As Long, r As Long, w As Boolean
  For i = 0 To (SHAREDMAIN_COUNT - 1)
    If ReadMainRecord(i, p, f) Then
      w = ((f And MAINFLAG_DIALOG) <> 0)
      If ((f And MAINFLAG_UNSAVED) <> 0) And ((f And (MAINFLAG_DRAFTED Or MAINFLAG_NODRAFT)) = 0) Then w = True
      If w Then w = IsProcessRunning(p)
      If w Then
        MainWindowsWaiting = (MainWindowsWaiting + 1)
        If (Mode = 0) And (m_Rows < MAX_ROWS) Then
          m_Rows = (m_Rows + 1)
          r = m_Rows
          m_RowSlot(r) = (-1 - i)
          m_RowPID(r) = p
          m_RowName(r) = "The main window"
          m_RowStopping(r) = False
          m_RowColor(r) = COLOR_YELLOW
          If (f And MAINFLAG_DIALOG) <> 0 Then
            m_RowState(r) = "Waits for you: a dialog is open."
          Else
            m_RowColor(r) = COLOR_TEXT
            m_RowState(r) = "Keeping its unsaved job changes as a draft..."
          End If
        End If
      End If
    End If
  Next
End Function

'Brings the main window of process p to the front (with its dialog, if one is open).
Private Sub ShowMainWindow(ByVal p As Long)
  Dim h As Long, wp As Long, t As String, cls As String
  cls = "ThunderRT6FormDC"
  t = GetApplicationName()
  Do
    h = CD_FindWindowEx(0, h, StrPtr(cls), StrPtr(t))
    If h = 0 Then Exit Do
    Call CD_GetWindowThreadProcessId(h, wp)
    If wp = p Then
      If CD_IsIconic(h) <> 0 Then Call CD_ShowWindow(h, SW_RESTORE)
      Call CD_SetForegroundWindow(h)
      Exit Do
    End If
  Loop
End Sub

'What row r's job does, in words and a color.
Private Sub RowState(ByVal r As Long, ByVal Status As Long)
  Dim pr As SHAREDPROGRESS, pct As String
  m_RowColor(r) = COLOR_TEXT
  If ReadSharedProgress(m_RowSlot(r), pr) Then
    If (pr.BytesTotal > 0) And (pr.BytesDone >= 0) Then pct = (Int((CDbl(pr.BytesDone) / CDbl(pr.BytesTotal)) * 100#) & "%")
  End If
  If m_RowStopping(r) Then
    m_RowState(r) = "Stopping..."
    m_RowColor(r) = COLOR_TEXT_DISABLED
    Exit Sub
  End If
  Select Case Status
    Case MEMSTATUS_QUEUED
      If chkQueued.Value = vbChecked Then
        m_RowState(r) = "Queued, held: it won't start."
        m_RowColor(r) = COLOR_YELLOW
      Else
        m_RowState(r) = "Queued: starts after another job."
      End If
    Case MEMSTATUS_PAUSED
      m_RowState(r) = "Paused"
      If Len(pct) > 0 Then m_RowState(r) = (m_RowState(r) & " at " & pct)
      m_RowState(r) = (m_RowState(r) & ".")
      m_RowColor(r) = COLOR_YELLOW
    Case MEMSTATUS_NEEDSUSER
      m_RowState(r) = "Needs you: it waits for your answer."
      m_RowColor(r) = COLOR_YELLOW
    Case Else
      m_RowState(r) = "Copying"
      If Len(pct) > 0 Then m_RowState(r) = (m_RowState(r) & ", " & pct)
      m_RowState(r) = (m_RowState(r) & ".")
  End Select
End Sub

'The job of slot s (process p) is to be stopped.
Private Sub AskStop(ByVal s As Long, ByVal p As Long)
  If m_StopPID(s) = p Then Exit Sub
  m_StopPID(s) = p
  m_StopSent(s) = False
End Sub

'Puts the Stop into the slot; while the slot still holds another command, again on the next tick.
Private Sub SendStop(ByVal s As Long, ByVal p As Long)
  If m_StopPID(s) <> p Then Exit Sub
  If m_StopSent(s) Then Exit Sub
  If ReadSharedField(s, SHAREDFIELD_PROCESSID) <> p Then Exit Sub
  m_StopSent(s) = PutSharedCommand(s, MEMMSG_STOP)
End Sub

'Draws everything and places the controls; the window's height follows the content.
Private Sub Paint()
  Dim pX As Long, pY As Long, y As Long, w As Long, bw As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  w = WIDTH_PX
  bw = (w - (2 * MARGIN_PX))
  Me.Cls
  Call CD_SetBkMode(Me.hDC, TRANSPARENT_BK)
  Me.Line ((MARGIN_PX * pX), (19 * pY))-((24 * pX) - pX, (29 * pY) - pY), COLOR_RED, BF
  y = MARGIN_PX
  If m_Counting Then
    y = (y + PaintText("Shutting down the PC", 32, y, (w - 32 - MARGIN_PX), m_fHead, COLOR_TEXT, False))
    y = (y + GAP_PX)
    y = (y + PaintText((m_JobName & " is done, and ""Shut down at end"" is on. The PC shuts down in:"), MARGIN_PX, y, bw, m_fText, COLOR_TEXT, False))
    y = PaintCountdown(y, bw)
  Else
    y = (y + PaintText("Waiting to shut down the PC", 32, y, (w - 32 - MARGIN_PX), m_fHead, COLOR_TEXT, False))
    y = (y + GAP_PX)
    y = (y + PaintText((m_JobName & " is done, and ""Shut down at end"" is on. The PC shuts down when these jobs have ended:"), MARGIN_PX, y, bw, m_fText, COLOR_TEXT, False))
    y = PaintRows((y + GAP_PX), bw)
    If (chkQueued.Top <> (y * pY)) Or (chkQueued.Width <> (bw * pX)) Then
      chkQueued.Move (MARGIN_PX * pX), (y * pY), (bw * pX), (CHECK_H_PX * pY)
    End If
    y = (y + CHECK_H_PX + GAP_PX)
  End If
  If (cmdCancel.Top <> (y * pY)) Or (cmdCancel.Width <> (bw * pX)) Then
    cmdCancel.Move (MARGIN_PX * pX), (y * pY), (bw * pX), (BUTTON_H_PX * pY)
  End If
  y = (y + BUTTON_H_PX + MARGIN_PX)
  If Me.ScaleHeight <> (y * pY) Then Me.Height = ((Me.Height - Me.ScaleHeight) + (y * pY))
  Me.Refresh
End Sub

'The seconds left and the bar, from y; returns where the button goes.
Private Function PaintCountdown(ByVal y As Long, ByVal bw As Long) As Long
  Dim pX As Long, pY As Long, s As Long, share As Double, fw As Long, c As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  y = (y + GAP_PX)
  'The seconds left, rounded up: 10 s at the start, 1 s in the last second.
  s = ((m_LeftMs + 999) \ 1000)
  y = (y + PaintText((s & IIf(s = 1, " second", " seconds")), MARGIN_PX, y, bw, m_fBig, COLOR_TEXT, True))
  y = (y + 6)
  'The bar fills as the time runs out, in the load colors (Design.md: green, yellow from 70%, red from 90%).
  If m_TotalMs > 0 Then share = (1# - (m_LeftMs / m_TotalMs))
  If share < 0 Then share = 0
  If share > 1 Then share = 1
  If share >= 0.9 Then
    c = COLOR_RED
  ElseIf share >= 0.7 Then
    c = COLOR_YELLOW
  Else
    c = COLOR_GREEN
  End If
  fw = CLng((bw - 2) * share)
  Me.Line ((MARGIN_PX * pX), (y * pY))-(((MARGIN_PX + bw) * pX) - pX, ((y + BAR_H_PX) * pY) - pY), COLOR_OUTLINE_LIGHT, B
  Me.Line (((MARGIN_PX + 1) * pX), ((y + 1) * pY))-(((MARGIN_PX + bw - 1) * pX) - pX, ((y + BAR_H_PX - 1) * pY) - pY), COLOR_CONTROLS, BF
  If fw > 0 Then Me.Line (((MARGIN_PX + 1) * pX), ((y + 1) * pY))-(((MARGIN_PX + 1 + fw) * pX) - pX, ((y + BAR_H_PX - 1) * pY) - pY), c, BF
  y = (y + BAR_H_PX + 6)
  y = (y + PaintText("(Unsaved work in other programs will be lost.)", MARGIN_PX, y, bw, m_fText, COLOR_TEXT, True))
  PaintCountdown = (y + GAP_PX + 4)
End Function

'The waiting jobs, one row each: name and state at the left, Stop at the right. Returns the next y.
Private Function PaintRows(ByVal y As Long, ByVal bw As Long) As Long
  Dim pX As Long, pY As Long, r As Long, i As Long, tw As Long, by As Long, x2 As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  tw = (bw - STOP_W_PX - 16)
  x2 = (MARGIN_PX + bw)
  For r = 1 To m_Rows
    Me.Line ((MARGIN_PX * pX), (y * pY))-((x2 * pX) - pX, ((y + ROW_H_PX) * pY) - pY), COLOR_CONTROLS, BF
    Call PaintLine(m_RowName(r), (MARGIN_PX + 8), (y + 3), tw, 17, m_fName, COLOR_TEXT)
    Call PaintLine(m_RowState(r), (MARGIN_PX + 8), (y + 20), tw, 17, m_fText, m_RowColor(r))
    by = (y + ((ROW_H_PX - STOP_H_PX) \ 2))
    i = (r - 1)
    If (cmdStopJob(i).Top <> (by * pY)) Or (cmdStopJob(i).Left <> ((x2 - 7 - STOP_W_PX) * pX)) Then
      cmdStopJob(i).Move ((x2 - 7 - STOP_W_PX) * pX), (by * pY), (STOP_W_PX * pX), (STOP_H_PX * pY)
    End If
    'A job's row has a red Stop; a main window's row a Show that brings it to the front.
    If m_RowSlot(r) < 0 Then
      If cmdStopJob(i).Caption <> "Show" Then cmdStopJob(i).Caption = "Show"
      If cmdStopJob(i).ButtonStyle <> bsNormalDark Then cmdStopJob(i).ButtonStyle = bsNormalDark
    Else
      If cmdStopJob(i).Caption <> "Stop" Then cmdStopJob(i).Caption = "Stop"
      If cmdStopJob(i).ButtonStyle <> bsRed Then cmdStopJob(i).ButtonStyle = bsRed
    End If
    If cmdStopJob(i).Enabled = m_RowStopping(r) Then cmdStopJob(i).Enabled = (Not m_RowStopping(r))
    If cmdStopJob(i).Visible = False Then cmdStopJob(i).Visible = True
    y = (y + ROW_H_PX + ROW_GAP_PX)
  Next
  For i = m_Rows To (MAX_ROWS - 1)
    If cmdStopJob(i).Visible Then cmdStopJob(i).Visible = False
  Next
  If m_Rows = 0 Then
    y = (y + PaintText("(none left)", MARGIN_PX, y, bw, m_fText, COLOR_TEXT_DISABLED, False) + ROW_GAP_PX)
  End If
  If m_More = 1 Then
    y = (y + PaintText("And 1 more job (see the main window).", MARGIN_PX, y, bw, m_fText, COLOR_TEXT, False) + ROW_GAP_PX)
  ElseIf m_More > 1 Then
    y = (y + PaintText(("And " & m_More & " more jobs (see the main window)."), MARGIN_PX, y, bw, m_fText, COLOR_TEXT, False) + ROW_GAP_PX)
  End If
  PaintRows = (y + GAP_PX - ROW_GAP_PX)
End Function

'Draws word-wrapped text at (X, Y) in pixels (centered if asked); returns its height.
Private Function PaintText(Text As String, ByVal X As Long, ByVal Y As Long, ByVal Width As Long, Font As StdFont, ByVal Color As Long, ByVal Centered As Boolean) As Long
  Dim r As CD_RECT, f As IFont, hOld As Long, fl As Long
  r.Left = X
  r.Top = Y
  r.Right = (X + Width)
  r.Bottom = (Y + 1000)
  fl = (DT_WORDBREAK Or DT_NOPREFIX)
  If Centered Then fl = (fl Or DT_CENTER)
  Set f = Font
  hOld = CD_SelectObject(Me.hDC, f.hFont)
  Call CD_SetTextColor(Me.hDC, Color)
  Call CD_DrawTextW(Me.hDC, StrPtr(Text), Len(Text), r, (fl Or DT_CALCRECT))
  r.Left = X
  r.Right = (X + Width)
  Call CD_DrawTextW(Me.hDC, StrPtr(Text), Len(Text), r, fl)
  If hOld <> 0 Then Call CD_SelectObject(Me.hDC, hOld)
  PaintText = (r.Bottom - r.Top)
End Function

'One line in a box of Width x Height pixels, cut with "..." when it doesn't fit.
Private Sub PaintLine(Text As String, ByVal X As Long, ByVal Y As Long, ByVal Width As Long, ByVal Height As Long, Font As StdFont, ByVal Color As Long)
  Dim r As CD_RECT, f As IFont, hOld As Long
  r.Left = X
  r.Top = Y
  r.Right = (X + Width)
  r.Bottom = (Y + Height)
  Set f = Font
  hOld = CD_SelectObject(Me.hDC, f.hFont)
  Call CD_SetTextColor(Me.hDC, Color)
  Call CD_DrawTextW(Me.hDC, StrPtr(Text), Len(Text), r, (DT_SINGLELINE Or DT_VCENTER Or DT_NOPREFIX Or DT_END_ELLIPSIS))
  If hOld <> 0 Then Call CD_SelectObject(Me.hDC, hOld)
End Sub

Private Sub cmdCancel_Click()
  m_Cancelled = True
End Sub

'Stops that row's job at once (owner, 2026-12-07); the row says "Stopping..." until it has ended.
Private Sub cmdStopJob_Click(Index As Integer)
  Dim r As Long
  r = (Index + 1)
  If (r < 1) Or (r > m_Rows) Then Exit Sub
  If m_RowSlot(r) < 0 Then
    ShowMainWindow m_RowPID(r)
    Exit Sub
  End If
  AskStop m_RowSlot(r), m_RowPID(r)
  SendStop m_RowSlot(r), m_RowPID(r)
  Call Watch(GetCurrentProcessId())
End Sub

'Holds the queued jobs (ticked) or lets them start again (unticked).
Private Sub chkQueued_Click()
  HoldQueuedJobs GetCurrentProcessId(), (chkQueued.Value = vbChecked)
  Call Watch(GetCurrentProcessId())
End Sub

Private Sub Form_Unload(Cancel As Integer)
  HoldQueuedJobs GetCurrentProcessId(), False
End Sub

Private Sub Form_Activate()
  On Error Resume Next
  cmdCancel.SetFocus
  On Error GoTo 0
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyEscape Then
    KeyCode = 0
    m_Cancelled = True
  End If
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  'The close button cancels the shut down; the worker then unloads this window.
  If UnloadMode = vbFormControlMenu Then
    Cancel = 1
    m_Cancelled = True
  End If
End Sub
