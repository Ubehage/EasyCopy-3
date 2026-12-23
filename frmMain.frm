VERSION 5.00
Begin VB.Form frmMain
   BackColor       =   &H00202020&
   BorderStyle     =   5  'Sizable ToolWindow
   Caption         =   "EasyCopy3"
   ClientHeight    =   8655
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   15165
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8655
   ScaleWidth      =   15165
   ShowInTaskbar   =   -1  'True
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer tmrPoll
      Enabled         =   0   'False
      Interval        =   250
      Left            =   0
      Top             =   0
   End
   Begin EasyCopy3.StatusBar Status1
      Align           =   2  'Align Bottom
      Height          =   315
      Left            =   0
      TabIndex        =   34
      Top             =   8340
      Width           =   15165
      _ExtentX        =   26750
      _ExtentY        =   556
   End
   Begin EasyCopy3.Frame fraJobs
      Height          =   8250
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   3750
      _ExtentX        =   6615
      _ExtentY        =   14552
      Caption         =   "Copy jobs"
      Begin VB.PictureBox picJobs
         Appearance      =   0  'Flat
         AutoRedraw      =   -1  'True
         BackColor       =   &H00202020&
         BorderStyle     =   0  'None
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00787878&
         Height          =   6600
         Left            =   90
         ScaleHeight     =   6600
         ScaleWidth      =   3570
         TabIndex        =   1
         Top             =   360
         Width           =   3570
         Begin EasyCopy3.Button cmdSaveJob
            Height          =   285
            Left            =   2790
            TabIndex        =   36
            TabStop         =   0   'False
            Top             =   45
            Visible         =   0   'False
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   503
            Caption         =   "Save"
            FontName        =   "Consolas"
            FontSize        =   9
         End
      End
      Begin EasyCopy3.Button cmdShow
         Height          =   315
         Left            =   90
         TabIndex        =   2
         Top             =   7110
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   556
         Caption         =   "Show window"
         Enabled         =   0   'False
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin EasyCopy3.Button cmdHide
         Height          =   315
         Left            =   1920
         TabIndex        =   3
         Top             =   7110
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   556
         Caption         =   "Hide window"
         Enabled         =   0   'False
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin EasyCopy3.Button cmdNewJob
         Height          =   315
         Left            =   90
         TabIndex        =   4
         Top             =   7515
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   556
         Caption         =   "New job"
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin EasyCopy3.Button cmdDeleteJob
         Height          =   315
         Left            =   1920
         TabIndex        =   5
         Top             =   7515
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   556
         Caption         =   "Delete job"
         Enabled         =   0   'False
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
   End
   Begin EasyCopy3.Frame fraJob
      Height          =   4950
      Left            =   3900
      TabIndex        =   6
      Top             =   30
      Width           =   11220
      _ExtentX        =   19791
      _ExtentY        =   8731
      Caption         =   "Job"
      Begin VB.TextBox txtName
         Appearance      =   0  'Flat
         BackColor       =   &H00202020&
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
         Height          =   315
         Left            =   825
         TabIndex        =   8
         Top             =   450
         Width           =   4500
      End
      Begin EasyCopy3.CheckBox chkHidden
         Height          =   300
         Left            =   5550
         TabIndex        =   9
         Top             =   450
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   529
         Caption         =   "Start hidden"
      End
      Begin EasyCopy3.ListView lvSources
         Height          =   3480
         Left            =   150
         TabIndex        =   11
         Top             =   900
         Width           =   10920
         _ExtentX        =   19262
         _ExtentY        =   6138
      End
      Begin EasyCopy3.Button cmdAddFolder
         Height          =   315
         Left            =   150
         TabIndex        =   12
         Top             =   4500
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         Caption         =   "Add folder..."
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin EasyCopy3.Button cmdAddFiles
         Height          =   315
         Left            =   2040
         TabIndex        =   13
         Top             =   4500
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         Caption         =   "Add files..."
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin EasyCopy3.Button cmdRemove
         Height          =   315
         Left            =   3930
         TabIndex        =   14
         Top             =   4500
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         Caption         =   "Remove"
         Enabled         =   0   'False
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin VB.Label lblDrop
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Drop files and folders on the list to add them."
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00787878&
         Height          =   210
         Left            =   6000
         TabIndex        =   15
         Top             =   4545
         Width           =   4935
      End
      Begin VB.Label lblJobState
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ready"
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00787878&
         Height          =   210
         Left            =   10500
         TabIndex        =   10
         Top             =   495
         Width           =   450
      End
      Begin VB.Label lblName
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Name:"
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
         Height          =   210
         Left            =   150
         TabIndex        =   7
         Top             =   495
         Width           =   525
      End
   End
   Begin EasyCopy3.Frame fraOptions
      Height          =   3120
      Left            =   3900
      TabIndex        =   16
      Top             =   5160
      Width           =   8400
      _ExtentX        =   14817
      _ExtentY        =   5503
      Caption         =   "Options"
      Begin VB.TextBox txtTarget
         Appearance      =   0  'Flat
         BackColor       =   &H00202020&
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
         Height          =   315
         Left            =   1080
         TabIndex        =   18
         Top             =   450
         Width           =   6570
      End
      Begin EasyCopy3.Button cmdBrowse
         Height          =   315
         Left            =   7710
         TabIndex        =   19
         Top             =   450
         Width           =   540
         _ExtentX        =   953
         _ExtentY        =   556
         Caption         =   "..."
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin EasyCopy3.CheckBox chkSubfolders
         Height          =   300
         Left            =   150
         TabIndex        =   20
         Top             =   960
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   529
         Caption         =   "Include subfolders"
         Value           =   1
      End
      Begin EasyCopy3.CheckBox chkOverwrite
         Height          =   300
         Left            =   150
         TabIndex        =   21
         Top             =   1365
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   529
         Caption         =   "Overwrite without asking"
      End
      Begin EasyCopy3.CheckBox chkNewer
         Height          =   300
         Left            =   150
         TabIndex        =   22
         Top             =   1770
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   529
         Caption         =   "Only missing or newer"
      End
      Begin EasyCopy3.CheckBox chkAttributes
         Height          =   300
         Left            =   150
         TabIndex        =   23
         Top             =   2175
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   529
         Caption         =   "Reset attributes"
      End
      Begin EasyCopy3.CheckBox chkIgnore
         Height          =   300
         Left            =   4350
         TabIndex        =   24
         Top             =   960
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   529
         Caption         =   "Ignore all errors"
      End
      Begin EasyCopy3.CheckBox chkDelete
         Height          =   300
         Left            =   4350
         TabIndex        =   25
         Top             =   1365
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   529
         Caption         =   "Delete source after"
      End
      Begin EasyCopy3.CheckBox chkDelErrors
         Height          =   300
         Left            =   4725
         TabIndex        =   26
         Top             =   1770
         Width           =   3240
         _ExtentX        =   5715
         _ExtentY        =   529
         Caption         =   "Even after errors"
         Enabled         =   0   'False
      End
      Begin EasyCopy3.CheckBox chkVerify
         Height          =   300
         Left            =   4350
         TabIndex        =   37
         Top             =   2175
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   529
         Caption         =   "Verify after copy"
      End
      Begin EasyCopy3.CheckBox chkLog
         Height          =   300
         Left            =   4350
         TabIndex        =   27
         Top             =   2580
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   529
         Caption         =   "Log errors to:"
      End
      Begin EasyCopy3.Button cmdLogFile
         Height          =   315
         Left            =   6825
         TabIndex        =   35
         Top             =   2580
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         Caption         =   "Choose file..."
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin VB.Label lblTarget
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Target:"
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
         Height          =   210
         Left            =   150
         TabIndex        =   17
         Top             =   495
         Width           =   735
      End
      Begin VB.Label lblFlagsNote
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(S O N R I D E V in the list)"
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00787878&
         Height          =   210
         Left            =   525
         TabIndex        =   28
         Top             =   2625
         Width           =   3465
      End
   End
   Begin EasyCopy3.Button cmdStart
      Height          =   795
      Left            =   12420
      TabIndex        =   29
      Top             =   5310
      Width           =   2700
      _ExtentX        =   4763
      _ExtentY        =   1402
      Caption         =   "Start job"
      Enabled         =   0   'False
      ButtonStyle     =   2
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
   Begin EasyCopy3.Button cmdStop
      Height          =   795
      Left            =   12420
      TabIndex        =   30
      Top             =   6255
      Width           =   2700
      _ExtentX        =   4763
      _ExtentY        =   1402
      Caption         =   "Stop job"
      Enabled         =   0   'False
      ButtonStyle     =   1
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
   Begin EasyCopy3.Button cmdStartAll
      Height          =   795
      Left            =   12420
      TabIndex        =   31
      Top             =   7200
      Width           =   2700
      _ExtentX        =   4763
      _ExtentY        =   1402
      Caption         =   "Start all"
      Enabled         =   0   'False
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'EasyCopy3's main window (WORKPLAN T3.1, mock-up mockups/main.png): the copy jobs at the left, the selected
'job's sources in the own ListView, the options of the selected sources, and the main actions.
'  - Jobs live in this window (saving them is T3.3). Each source has its own target and options (D4, as
'    v2); the Options frame shows the first selected source and a change goes to every selected one.
'    New sources take the options of the job's last source, or in a new job the last target used.
'  - A started job is handed to the launcher as a job file (modJob); its worker's state comes from the
'    shared memory (D10, D11): progress, queued (D9), needs you (with the failure's kind), done, hidden.
'    Its sources and options can't be changed while it runs; when it has ended it can be started again.
'  - Folder sizes are counted in the background (modCount), a little per timer tick: "counting...".
'  - Sources come from "Add folder...", "Add files..." (Windows' dialogs, modShellUI) or are dropped on the
'    list (modWindow.DropHook: Unicode names).

Private Type MAINSOURCE
  Src As JOB_SOURCE
  IsFolder As Boolean
  Icon As Long             'in the shell's small icon list, -1 = none
  Size As Double           'bytes; a folder's once Counted
  Counted As Boolean
  Missing As Boolean       'a saved source that was not found when the jobs were loaded
  CheckedTarget As String  'the target TargetOK is for (SourceTargetOK checks again when it differs)
  TargetOK As Boolean
End Type

Private Type MAINJOB
  Name As String
  StartHidden As Boolean
  LogErrors As Boolean     'the job writes its errors (ignored ones too) to ErrorLog
  ErrorLog As String       'the file the user chose; kept when the log is turned off
  Sources() As MAINSOURCE  '1 to SourceCount
  SourceCount As Long
  JobID As Long            '0 = not started (or ended and seen)
  Slot As Long             'its worker's slot: 0 = not seen yet, -1 = the worker has given it back
  WorkerPID As Long
  Status As Long           'the worker's last MEMSTATUS_*, 0 = none yet
  Hidden As Boolean        'its window is hidden, as far as this window knows
  PendingCommand As Long   'a command that could not be put yet
  Acked As Boolean         'MEMMSG_ACK is given
  Prog As SHAREDPROGRESS   'the last progress read
  EndTime As String        'when it ended ("14:32"), "" while it runs or before
  Failed As String         'why it could not be started, or ""
  SavedText As String      'the job as it is in the jobs file (JobTextOf), "" = not saved
End Type

Private Const ROW_HEIGHT As Long = 48     'pixels per job in the list: the name and the state
Private Const BAR_WIDTH As Long = 150     'the progress bar in a job's row, pixels
Private Const COL_NAME As Long = 0
Private Const COL_FOLDER As Long = 1
Private Const COL_SIZE As Long = 2
Private Const COL_OPTIONS As Long = 3
Private Const COL_TARGET As Long = 4
Private Const COUNT_MS As Long = 40       'counting folder sizes, per timer tick

Private Type FM_FILETIME
  Low As Long
  High As Long
End Type

Private Type FM_FILEDATA          'WIN32_FILE_ATTRIBUTE_DATA
  Attributes As Long
  Created As FM_FILETIME
  Accessed As FM_FILETIME
  Written As FM_FILETIME
  SizeHigh As Long
  SizeLow As Long
End Type

Private Type FM_POINT
  X As Long
  Y As Long
End Type

Private Type FM_RECT
  Left As Long
  Top As Long
  Right As Long
  Bottom As Long
End Type

Private Const FILE_ATTRIBUTE_DIRECTORY As Long = &H10

Private Declare Function DragQueryFileW Lib "shell32" (ByVal hDrop As Long, ByVal iFile As Long, ByVal lpszFile As Long, ByVal cch As Long) As Long
Private Declare Function AllowSetForegroundWindow Lib "user32" (ByVal dwProcessId As Long) As Long
Private Declare Function FM_GetFileAttributesExW Lib "kernel32" Alias "GetFileAttributesExW" (ByVal lpFileName As Long, ByVal fInfoLevelId As Long, lpFileInformation As FM_FILEDATA) As Long
Private Declare Function FM_GetCursorPos Lib "user32" Alias "GetCursorPos" (lpPoint As FM_POINT) As Long
Private Declare Function FM_GetWindowRect Lib "user32" Alias "GetWindowRect" (ByVal hWnd As Long, lpRect As FM_RECT) As Long
Private Declare Function FM_IsWindowEnabled Lib "user32" Alias "IsWindowEnabled" (ByVal hWnd As Long) As Long

Dim m_Jobs() As MAINJOB     '1 to m_JobCount
Dim m_JobCount As Long
Dim m_Selected As Long      '0 = none
Dim m_JobTop As Long        'the first job row shown (0-based)
Dim m_NextJob As Long
Dim m_SharedOK As Boolean
Dim m_LastStatus As String
Dim m_Order() As Long       'the selected job's rows: row (0-based) -> source index
Dim m_SortCol As Long
Dim m_SortUp As Boolean
Dim m_CountJob As Long      'the folder being counted: job and source, 0 = none
Dim m_CountSrc As Long
Dim m_CountPath As String
Dim m_JobsSaved As String   'the saved jobs' text as last loaded or saved (T3.3)
Dim m_NoSave As Boolean     'the jobs file is there but could not be read: it is never overwritten
Dim m_StartNote As String   'what /start could not do, kept in the status bar until a job is started by hand
Dim m_Gone() As String      'saved jobs deleted since (1 to m_GoneCount): they stay in the file until all is saved
Dim m_GoneCount As Long
Dim m_SaveJob As Long       'the job whose row shows the Save button, 0 = none
Dim m_MainRec As Long       'this window's record in the shared memory's main window area, -1 = none
Dim m_MainFlags As Long     'MAINFLAG_* last written there
Dim m_DraftText As String   'the draft this window has written (while a shut-down dialog waits), "" = none
Dim m_DraftLoaded As Boolean  'the jobs came from a draft at the start; its file stays until resolved
Dim m_DraftCancels As Long  'the shut-down cancel counter when the draft was first written

Private Const JOBS_HEAD As String = "; EasyCopy3 jobs. One Key=Value per line; each Name= starts a job, each Source= a source with its options."
Private Const SAVE_W As Long = 46          'the job row's Save button, pixels
Private Const SAVE_H As Long = 19

'The source options' check boxes (LoadOptions, T6.1).
Private Const OPTION_SUBFOLDERS As Long = 1
Private Const OPTION_OVERWRITE As Long = 2
Private Const OPTION_NEWER As Long = 3
Private Const OPTION_ATTRIBUTES As Long = 4
Private Const OPTION_IGNORE As Long = 5
Private Const OPTION_DELETE As Long = 6
Private Const OPTION_DELERRORS As Long = 7
Private Const OPTION_VERIFY As Long = 8
Private Const OPTION_COUNT As Long = 8
Private Const TARGET_MIXED As String = "[multiple selected]"   'the selected sources have different targets
Dim m_TargetMixed As Boolean   'txtTarget shows TARGET_MIXED: no target is changed until it is edited

Private Const JOBS_WIDTH As Long = 230     'the "Copy jobs" frame, pixels
Private Const OPTIONS_WIDTH As Long = 500  'the "Options" frame, pixels
Private Const ACTIONS_WIDTH As Long = 180  'the big buttons, pixels (Design.md: about 180 x 53)
Private Const SOURCES_MIN_HEIGHT As Long = 120  'the source list, pixels, at the smallest window
Private Const DEFAULT_WIDTH As Long = 1000      'the client area at the first start (the mock-up), pixels,
Private Const DEFAULT_HEIGHT As Long = 577      'if the screen has room for it

Dim m_MinWidth As Long      'the smallest client area, twips (MoveObjects)
Dim m_MinHeight As Long
Dim m_SavedLeft As Long     'the window of the last run, twips (m_SavedWidth = 0: none)
Dim m_SavedTop As Long
Dim m_SavedWidth As Long
Dim m_SavedHeight As Long

Friend Sub SetForm()
  LoadUISettings
  Me.Caption = GetApplicationName
  ReDim m_Jobs(0 To 0)
  ReDim m_Order(0 To 0)
  m_SortCol = -1
  m_SortUp = True
  With lvSources
    .AddColumn "Name", 170
    .AddColumn "Source folder", 190, lvaLeft, True
    .AddColumn "Size", 90, lvaRight
    .AddColumn "Options", 70
    .AddColumn "Target", 160, lvaLeft, True
    .ImageList = SmallIconList()
    .EmptyText = "No sources yet: add folders or files, or drop them here."
  End With
  m_SharedOK = CreateSharedMemory()
  If m_SharedOK Then m_MainRec = ClaimMainRecord(GetCurrentProcessId()) Else m_MainRec = -1
  If m_SharedOK Then
    m_LastStatus = "Ready. Make a job: add folders or files, or drop them on the list."
  Else
    m_LastStatus = "No shared memory: jobs can't be started."
  End If
  LoadJobs
  Status1.Text = m_LastStatus
  MoveObjects
  SizeWindow
  WindowHook Me.hWnd
  DropHook lvSources.hWnd
  ShowSources
  DrawJobs
  Me.Show
  tmrPoll.Enabled = True
  If StartAsked Then StartNamedJobs
End Sub

'--- Saved jobs (T3.3) ---

'Loads the saved jobs (modJob: JobsFilePath), then a draft of unsaved changes if the PC was shut down with
'some (LoadDraft). A source that is not found stays in its job, marked.
Private Sub LoadJobs()
  Dim t As String, jt() As String, n As Long, j As Long, d As FM_FILEDATA, p As String
  ReDim m_Jobs(0 To 0)
  m_JobCount = 0
  m_Selected = 0
  'Changes are saved only when the user says so (a row's Save, or the question on closing).
  m_JobsSaved = AllJobsText()
  p = JobsFilePath()
  If Len(p) = 0 Then Exit Sub
  If ReadTextFile(p, t) = False Then
    'There but not readable: never overwrite it with an empty list (and leave a draft alone).
    If FM_GetFileAttributesExW(StrPtr(p), 0, d) <> 0 Then
      m_NoSave = True
      m_LastStatus = ("The saved jobs could not be read (" & p & "): changes are not saved.")
      Exit Sub
    End If
  Else
    n = SplitJobs(t, jt)
    For j = 1 To n
      ParseJob jt(j)
      AddParsedJob
    Next
  End If
  m_JobsSaved = AllJobsText()
  MarkAllSaved
  If m_JobCount > 0 Then
    If m_SharedOK Then m_LastStatus = (m_JobCount & IIf(m_JobCount = 1, " saved job", " saved jobs") & " loaded. Select one and start it, or make a new job.")
  End If
  LoadDraft
  If m_JobCount > 0 Then
    m_Selected = 1
    ChangedByCode = True
    txtName.Text = m_Jobs(1).Name
    If m_Jobs(1).StartHidden Then chkHidden.Value = vbChecked Else chkHidden.Value = vbUnchecked
    ChangedByCode = False
  End If
End Sub

'Adds the job modJob has just parsed (Job*) to the list; its sources are looked up on disk.
Private Sub AddParsedJob()
  Dim i As Long, d As FM_FILEDATA, k As Long
  m_JobCount = (m_JobCount + 1)
  ReDim Preserve m_Jobs(0 To m_JobCount)
  With m_Jobs(m_JobCount)
    .Name = JobName
    .StartHidden = JobStartHidden
    .LogErrors = JobLogErrors
    .ErrorLog = JobErrorLog
    .SourceCount = JobSourceCount
    ReDim .Sources(0 To JobSourceCount)
    For i = 1 To JobSourceCount
      With .Sources(i)
        .Src = JobSources(i)
        If FM_GetFileAttributesExW(StrPtr(LongPath(.Src.Path)), 0, d) = 0 Then
          'Not there now (a drive that is not plugged in): a guess from the name, for the icon.
          .Missing = True
          .Counted = True
          k = InStrRev(.Src.Path, "\")
          .IsFolder = (InStr((k + 1), .Src.Path, ".") = 0)
        Else
          .IsFolder = ((d.Attributes And FILE_ATTRIBUTE_DIRECTORY) <> 0)
          If .IsFolder Then
            .Counted = False
          Else
            .Size = ((CDbl(d.SizeHigh) * 4294967296#) + ULongD(d.SizeLow))
            .Counted = True
          End If
        End If
        .Icon = SmallIconIndex(.Src.Path, .IsFolder)
      End With
    Next
  End With
End Sub

'--- The draft (owner, 2026-12-07) ---
'When the PC is shut down while this window has unsaved job changes, they are kept as a draft beside the
'jobs file (modJob.DraftFilePath) and loaded at the next start as unsaved changes: the user still decides
'(a row's Save, or the question on closing; "Don't save" drops the draft). A draft is written while a
'shut-down dialog waits (PublishMainState: then the dialog need not wait for this window) and when Windows
'ends this window (QueryUnload). It is deleted when the user closes this window, when the changes are
'saved or undone, and when the shut down is cancelled (the user is here).

'The current jobs as a draft: each with the saved job it came from (DraftOf=, its place in the saved file;
'0 = new) and the saved file's fingerprint (DraftBase=), so a row's Save still keeps the other jobs as saved.
Private Function DraftText() As String
  Dim t As String, j As Long, i As Long, k As Long, n As Long, sj() As String, saved() As String, used() As Boolean
  t = ("; EasyCopy3 draft: job changes that were not saved when the PC was shut down. They are loaded at the next start as unsaved changes." & vbCrLf)
  t = (t & "DraftBase=" & TextPrint(m_JobsSaved) & vbCrLf)
  n = SplitJobs(m_JobsSaved, sj)
  ReDim saved(0 To n)
  ReDim used(0 To n)
  For i = 1 To n
    ParseJob sj(i)
    JobResultFile = ""
    JobExitWhenDone = False
    saved(i) = JobText()
  Next
  For j = 1 To m_JobCount
    k = 0
    If Len(m_Jobs(j).SavedText) > 0 Then
      For i = 1 To n
        If (used(i) = False) And (saved(i) = m_Jobs(j).SavedText) Then
          k = i
          used(i) = True
          Exit For
        End If
      Next
    End If
    t = (t & vbCrLf & JobTextOf(j) & "DraftOf=" & k & vbCrLf)
  Next
  DraftText = t
End Function

'A draft from the last session: its jobs replace the loaded ones and count as unsaved changes.
Private Sub LoadDraft()
  Dim p As String, t As String, jt() As String, n As Long, j As Long, i As Long, k As Long
  Dim sc As Long, saved() As String, used() As Boolean, same As Boolean
  If m_NoSave Then Exit Sub
  p = DraftFilePath()
  If Len(p) = 0 Then Exit Sub
  If ReadTextFile(p, t) = False Then Exit Sub
  'The saved jobs as loaded, in their order in the file.
  sc = m_JobCount
  ReDim saved(0 To sc)
  ReDim used(0 To sc)
  For i = 1 To sc
    saved(i) = m_Jobs(i).SavedText
  Next
  'Based on the saved jobs as they are now? Else every saved job stays as it is in the file (m_Gone).
  same = (JobKeyValue(t, "DraftBase") = TextPrint(m_JobsSaved))
  ReDim m_Jobs(0 To 0)
  m_JobCount = 0
  n = SplitJobs(t, jt)
  For j = 1 To n
    ParseJob jt(j)
    AddParsedJob
    k = CLng(Val(JobKeyValue(jt(j), "DraftOf")))
    If same And (k >= 1) And (k <= sc) Then
      If used(k) = False Then
        m_Jobs(m_JobCount).SavedText = saved(k)
        used(k) = True
      End If
    End If
  Next
  m_GoneCount = 0
  ReDim m_Gone(0 To 0)
  For i = 1 To sc
    If used(i) = False Then
      m_GoneCount = (m_GoneCount + 1)
      ReDim Preserve m_Gone(0 To m_GoneCount)
      m_Gone(m_GoneCount) = saved(i)
    End If
  Next
  m_DraftLoaded = True
  m_LastStatus = "The PC was shut down while the jobs had unsaved changes: they are back, still unsaved. Save them, or close without saving to drop them."
End Sub

'All jobs as the saved jobs' text.
'(One piece per job, joined at the end, as modJob.JobText.)
Private Function AllJobsText() As String
  Dim p() As String, j As Long
  ReDim p(0 To m_JobCount)
  p(0) = (JOBS_HEAD & vbCrLf)
  For j = 1 To m_JobCount
    p(j) = (vbCrLf & JobTextOf(j))
  Next
  AllJobsText = Join(p, "")
End Function

'Job j as its part of the jobs file (modJob.JobText).
Private Function JobTextOf(ByVal j As Long) As String
  Dim i As Long
  With m_Jobs(j)
    JobName = .Name
    JobResultFile = ""
    JobExitWhenDone = False
    JobStartHidden = .StartHidden
    JobLogErrors = .LogErrors
    JobErrorLog = .ErrorLog
    JobSourceCount = .SourceCount
    ReDim JobSources(0 To .SourceCount)
    For i = 1 To .SourceCount
      JobSources(i) = .Sources(i).Src
    Next
  End With
  JobTextOf = JobText()
End Function

'Every job is as in the file now (after loading, or after saving all).
Private Sub MarkAllSaved()
  Dim j As Long
  For j = 1 To m_JobCount
    m_Jobs(j).SavedText = JobTextOf(j)
  Next
  m_GoneCount = 0
  ReDim m_Gone(0 To 0)
End Sub

'Job j has changes that are not in the jobs file (a new job: always).
Private Function JobUnsaved(ByVal j As Long) As Boolean
  If m_NoSave Then Exit Function
  If (j < 1) Or (j > m_JobCount) Then Exit Function
  JobUnsaved = (JobTextOf(j) <> m_Jobs(j).SavedText)
End Function

'The jobs file as it is saved now, with job j (0 = none) as it is now: every other job as it was saved
'(new jobs not, the saved jobs in m_Gone still).
Private Function SavedFileText(ByVal j As Long) As String
  Dim p() As String, i As Long, s As String
  ReDim p(0 To (m_JobCount + m_GoneCount))
  p(0) = (JOBS_HEAD & vbCrLf)
  For i = 1 To m_JobCount
    If i = j Then s = JobTextOf(i) Else s = m_Jobs(i).SavedText
    If Len(s) > 0 Then p(i) = (vbCrLf & s)
  Next
  For i = 1 To m_GoneCount
    p(m_JobCount + i) = (vbCrLf & m_Gone(i))
  Next
  SavedFileText = Join(p, "")
End Function

'The row's Save button (owner, 2026-12-07): saves only job j. The file gets job j as it is now and every
'other job as it was saved (new jobs not yet, deleted ones still); the rest is for the question on closing.
Private Sub SaveOneJob(ByVal j As Long)
  Dim t As String
  If (j < 1) Or (j > m_JobCount) Or m_NoSave Then Exit Sub
  t = SavedFileText(j)
  If SaveJobsFile(t) Then
    m_Jobs(j).SavedText = JobTextOf(j)
    m_JobsSaved = t
    ShowStatus (m_Jobs(j).Name & " saved.")
  Else
    ShowStatus (m_Jobs(j).Name & " could not be saved to " & JobsFilePath() & ".")
  End If
  UpdateSaveButton
End Sub

'Shows the Save button on the job row under the mouse when that job has unsaved changes, else hides it.
Private Sub UpdateSaveButton()
  Dim p As FM_POINT, r As FM_RECT, j As Long, pX As Long, pY As Long, y As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  Call FM_GetCursorPos(p)
  Call FM_GetWindowRect(picJobs.hWnd, r)
  If (p.X >= r.Left) And (p.X < r.Right) And (p.Y >= r.Top) And (p.Y < r.Bottom) And Me.Enabled Then
    j = (((p.Y - r.Top) \ ROW_HEIGHT) + 1 + m_JobTop)
    If (j > m_JobCount) Or (((p.Y - r.Top) Mod ROW_HEIGHT) >= (ROW_HEIGHT - 4)) Then j = 0
  End If
  If j > 0 Then
    If JobUnsaved(j) = False Then j = 0
  End If
  m_SaveJob = j
  If j = 0 Then
    If cmdSaveJob.Visible Then cmdSaveJob.Visible = False
    Exit Sub
  End If
  y = (pY * (((j - 1 - m_JobTop) * ROW_HEIGHT) + 3))
  If (cmdSaveJob.Top <> y) Or (cmdSaveJob.Left <> (picJobs.ScaleWidth - (pX * (SAVE_W + 6)))) Then
    cmdSaveJob.Move (picJobs.ScaleWidth - (pX * (SAVE_W + 6))), y, (pX * SAVE_W), (pY * SAVE_H)
  End If
  If cmdSaveJob.Visible = False Then cmdSaveJob.Visible = True
End Sub

'What this window still owes the user, for a shut-down dialog (owner, 2026-12-07: no instance ends before
'it has done what it promised): unsaved job changes (it asks on closing), or a dialog that is open (every
'modal one here, VB's or Windows', disables this window; the timer still runs meanwhile). While a
'shut-down dialog waits, unsaved changes are kept current in the draft (MAINFLAG_DRAFTED): then they
'don't hold the shut down. A dialog the user is in always does.
Private Sub PublishMainState()
  Dim f As Long, t As String
  If JobsChanged() Then
    f = MAINFLAG_UNSAVED
    If ShutdownHeld() Then
      t = DraftText()
      If t <> m_DraftText Then
        If Len(m_DraftText) = 0 Then m_DraftCancels = ShutdownCancels()
        If SaveJobsFile(t, True) Then m_DraftText = t Else m_DraftText = ""
      End If
      If Len(m_DraftText) > 0 Then f = (f Or MAINFLAG_DRAFTED) Else f = (f Or MAINFLAG_NODRAFT)
    ElseIf (Len(m_DraftText) > 0) And (m_DraftLoaded = False) Then
      'The shut down was cancelled: the user is here, the draft is not needed. (Only then: when the PC
      'shuts down, the holder may end before this window does.)
      If ShutdownCancels() <> m_DraftCancels Then
        DeleteDraftFile
        m_DraftText = ""
      End If
    End If
  ElseIf (Len(m_DraftText) > 0) Or m_DraftLoaded Then
    'Saved or undone: no draft.
    DeleteDraftFile
    m_DraftText = ""
    m_DraftLoaded = False
  End If
  If m_MainRec < 0 Then Exit Sub
  If FM_IsWindowEnabled(Me.hWnd) = 0 Then f = (f Or MAINFLAG_DIALOG)
  If f <> m_MainFlags Then
    m_MainFlags = f
    WriteMainFlags m_MainRec, f
  End If
End Sub

Private Sub cmdSaveJob_Click()
  SaveOneJob m_SaveJob
End Sub

Private Sub picJobs_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
  UpdateSaveButton
End Sub

'The jobs have changed since they were loaded or saved (and may be saved: a file that could not be read
'is never overwritten).
Private Function JobsChanged() As Boolean
  If m_NoSave Then Exit Function
  JobsChanged = (AllJobsText() <> m_JobsSaved)
End Function

'Saving is the user's choice (owner, 2026-12-07): on closing, changed jobs bring a question whose easy
'answer (Enter, Esc, the close button) is "Don't save". The window closes either way.
Private Sub AskSaveJobs()
  Dim doSave As Boolean
  If JobsChanged() = False Then Exit Sub
  Load frmAsk
  frmAsk.Setup "EasyCopy3", "Save the changes to the jobs?", _
    "The jobs have been changed since they were loaded. Save them, so they are here the next time?" & vbCrLf & vbCrLf & _
    "Don't save: the changes are dropped and the jobs stay as they were saved.", _
    "Save", "Don't save", False, True
  frmAsk.Show vbModal, Me
  doSave = frmAsk.Answer
  Unload frmAsk
  Do While doSave
    If SaveJobsFile(AllJobsText()) Then
      m_JobsSaved = AllJobsText()
      MarkAllSaved
      Exit Sub
    End If
    Load frmAsk
    frmAsk.Setup "EasyCopy3", "The jobs could not be saved.", _
      "They could not be written to " & JobsFilePath() & "." & vbCrLf & vbCrLf & _
      "Try again, or close without saving them.", _
      "Try again", "Close without saving", False, True
    frmAsk.Show vbModal, Me
    doSave = frmAsk.Answer
    Unload frmAsk
  Loop
End Sub

'EasyCopy3 /start "name" ...: starts the saved jobs with these names (not case-sensitive; every job of
'that name). Names that are not found are told in the status bar.
Private Sub StartNamedJobs()
  Dim i As Long, j As Long, found As Boolean, miss As String
  If StartNameCount = 0 Then
    m_StartNote = "/start needs the name of a saved job."
  End If
  For i = 1 To StartNameCount
    found = False
    For j = 1 To m_JobCount
      If StrComp(Trim$(m_Jobs(j).Name), Trim$(StartNames(i)), vbTextCompare) = 0 Then
        found = True
        If (IsActive(j) = False) And (m_Jobs(j).SourceCount > 0) Then StartJob j
      End If
    Next
    If found = False Then
      If Len(miss) > 0 Then miss = (miss & ", ")
      miss = (miss & Chr$(34) & StartNames(i) & Chr$(34))
    End If
  Next
  If Len(miss) > 0 Then m_StartNote = ("/start: no saved job named " & miss & ".")
  If Len(m_StartNote) > 0 Then ShowStatus m_StartNote
End Sub

'The smallest size is the size at which everything fits. The window starts in the size of the last run,
'or the first time in the mock-up's size as far as the screen has room for it.
Private Sub SizeWindow()
  Dim bw As Long, bh As Long, w As Long, h As Long, dw As Long, dh As Long
  bw = (Me.Width - Me.ScaleWidth)
  bh = (Me.Height - Me.ScaleHeight)
  w = (m_MinWidth + bw)
  h = (m_MinHeight + bh)
  MinTrackWidth = (w \ Screen.TwipsPerPixelX)
  MinTrackHeight = (h \ Screen.TwipsPerPixelY)
  If m_SavedWidth > 0 Then
    If m_SavedWidth > w Then w = m_SavedWidth
    If m_SavedHeight > h Then h = m_SavedHeight
    Me.Move m_SavedLeft, m_SavedTop, w, h
  Else
    dw = ((Screen.TwipsPerPixelX * DEFAULT_WIDTH) + bw)
    dh = ((Screen.TwipsPerPixelY * DEFAULT_HEIGHT) + bh)
    If dw > (Screen.Width - (Screen.TwipsPerPixelX * 40)) Then dw = (Screen.Width - (Screen.TwipsPerPixelX * 40))
    If dh > (Screen.Height - (Screen.TwipsPerPixelY * 80)) Then dh = (Screen.Height - (Screen.TwipsPerPixelY * 80))
    If dw > w Then w = dw
    If dh > h Then h = dh
    Me.Move Me.Left, Me.Top, w, h
  End If
End Sub

'The mouse wheel (modWindow): the job list when the cursor is over it, else the source list.
Friend Sub WheelScroll(ByVal Notches As Double)
  Dim p As FM_POINT, r As FM_RECT, n As Long
  Call FM_GetCursorPos(p)
  Call FM_GetWindowRect(picJobs.hWnd, r)
  If (p.X >= r.Left) And (p.X < r.Right) And (p.Y >= r.Top) And (p.Y < r.Bottom) Then
    n = (m_JobTop - CLng(Notches))
    If n > (m_JobCount - JobRowsVisible()) Then n = (m_JobCount - JobRowsVisible())
    If n < 0 Then n = 0
    If n <> m_JobTop Then
      m_JobTop = n
      DrawJobs
    End If
  Else
    lvSources.Wheel Notches
  End If
End Sub

'All positions come from here (Design.md, section 4). "Copy jobs" keeps its width at the left and takes
'the full height; "Options" and the big buttons keep their size at the bottom right; the job frame with
'the source list takes the rest.
Private Sub MoveObjects()
  Static Busy As Boolean
  Dim pX As Long, pY As Long, t As Long, w As Long, h As Long, rowH As Long
  Dim bottom As Long, rx As Long, optH As Long, bw As Long
  If Busy = True Then Exit Sub
  Busy = True
  On Error GoTo MoveError
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY

  'Options: the contents first, to know the frame's height.
  fraOptions.Width = (pX * OPTIONS_WIDTH)
  w = fraOptions.Width
  t = (pY * 24)
  lblTarget.Move (pX * 8), (t + (((pY * 21) - lblTarget.Height) \ 2))
  cmdBrowse.Move (w - (pX * 46)), t, (pX * 36), (pY * 21)
  txtTarget.Move ((lblTarget.Left + lblTarget.Width) + (pX * 5)), t, ((cmdBrowse.Left - (pX * 4)) - ((lblTarget.Left + lblTarget.Width) + (pX * 5))), (pY * 21)
  rowH = (chkSubfolders.Height + (pY * 7))
  t = ((txtTarget.Top + txtTarget.Height) + (pY * 12))
  chkSubfolders.Move (pX * 8), t
  chkOverwrite.Move (pX * 8), (t + rowH)
  chkNewer.Move (pX * 8), (t + (rowH * 2))
  chkAttributes.Move (pX * 8), (t + (rowH * 3))
  lblFlagsNote.Move ((pX * 8) + chkAttributes.Height + (pX * 5)), ((t + (rowH * 4)) + pY)
  chkIgnore.Move (pX * 270), t
  chkDelete.Move chkIgnore.Left, (t + rowH)
  chkDelErrors.Move (chkIgnore.Left + (pX * 25)), (t + (rowH * 2))
  chkVerify.Move chkIgnore.Left, (t + (rowH * 3))
  'The job's error log, where "Keep window on top" was (owner, 2026-12-07): the check box, and a button with
  'the chosen file's name that opens the Save-as dialog.
  chkLog.Move chkIgnore.Left, (t + (rowH * 4))
  cmdLogFile.Move ((chkLog.Left + chkLog.Width) + (pX * 6)), (chkLog.Top + ((chkLog.Height - (pY * 21)) \ 2)), ((fraOptions.Width - (pX * 10)) - ((chkLog.Left + chkLog.Width) + (pX * 6))), (pY * 21)
  optH = ((chkLog.Top + chkLog.Height) + (pY * 10))
  If optH < ((lblFlagsNote.Top + lblFlagsNote.Height) + (pY * 10)) Then optH = ((lblFlagsNote.Top + lblFlagsNote.Height) + (pY * 10))

  'The smallest client area: everything fits and the source list has SOURCES_MIN_HEIGHT.
  m_MinWidth = (pX * (2 + JOBS_WIDTH + 8 + OPTIONS_WIDTH + 8 + ACTIONS_WIDTH + 3))
  h = ((pY * (2 + 53 + 8 + SOURCES_MIN_HEIGHT + 8 + 21 + 8 + 6 + 5)) + optH + Status1.Height)
  t = ((pY * (10 + (3 * 53) + (2 * 10) + 10 + 5)) + Status1.Height)
  If h < t Then h = t
  m_MinHeight = h

  bottom = ((Me.ScaleHeight - Status1.Height) - (pY * 5))
  If bottom < (m_MinHeight - Status1.Height - (pY * 5)) Then bottom = (m_MinHeight - Status1.Height - (pY * 5))

  'Copy jobs, at the left, full height.
  fraJobs.Move (pX * 2), (pY * 2), (pX * JOBS_WIDTH), (bottom - (pY * 2))
  w = fraJobs.Width
  h = fraJobs.Height
  bw = ((w - (pX * 18)) \ 2)
  cmdNewJob.Move (pX * 6), (h - (pY * 29)), bw, (pY * 21)
  cmdDeleteJob.Move (w - (pX * 6) - bw), cmdNewJob.Top, bw, (pY * 21)
  cmdShow.Move cmdNewJob.Left, (cmdNewJob.Top - (pY * 27)), bw, (pY * 21)
  cmdHide.Move cmdDeleteJob.Left, cmdShow.Top, bw, (pY * 21)
  picJobs.Move (pX * 6), (pY * 24), (w - (pX * 12)), ((cmdShow.Top - (pY * 8)) - (pY * 24))

  'Options and the big buttons, at the bottom right.
  rx = ((fraJobs.Left + fraJobs.Width) + (pX * 8))
  fraOptions.Move rx, (bottom - optH), (pX * OPTIONS_WIDTH), optH
  t = ((fraOptions.Left + fraOptions.Width) + (pX * 8))
  w = ((Me.ScaleWidth - (pX * 3)) - t)
  If w < (pX * ACTIONS_WIDTH) Then w = (pX * ACTIONS_WIDTH)
  cmdStart.Move t, (fraOptions.Top + (pY * 10)), w, (pY * 53)
  cmdStop.Move t, ((cmdStart.Top + cmdStart.Height) + (pY * 10)), w, (pY * 53)
  cmdStartAll.Move t, ((cmdStop.Top + cmdStop.Height) + (pY * 10)), w, (pY * 53)

  'The job, above them, with the source list taking the rest.
  w = ((Me.ScaleWidth - (pX * 3)) - rx)
  If w < ((t + (pX * ACTIONS_WIDTH)) - rx) Then w = ((t + (pX * ACTIONS_WIDTH)) - rx)
  fraJob.Move rx, (pY * 2), w, ((fraOptions.Top - (pY * 6)) - (pY * 2))
  w = fraJob.Width
  h = fraJob.Height
  t = (pY * 24)
  lblName.Move (pX * 8), (t + (((pY * 21) - lblName.Height) \ 2))
  txtName.Move ((lblName.Left + lblName.Width) + (pX * 5)), t, (pX * 300), (pY * 21)
  chkHidden.Move ((txtName.Left + txtName.Width) + (pX * 15)), (t + (((pY * 21) - chkHidden.Height) \ 2))
  lblJobState.Move ((w - (pX * 10)) - lblJobState.Width), lblName.Top
  cmdAddFolder.Move (pX * 8), (h - (pY * 29)), (pX * 120), (pY * 21)
  cmdAddFiles.Move ((cmdAddFolder.Left + cmdAddFolder.Width) + (pX * 6)), cmdAddFolder.Top, cmdAddFolder.Width, (pY * 21)
  cmdRemove.Move ((cmdAddFiles.Left + cmdAddFiles.Width) + (pX * 6)), cmdAddFolder.Top, cmdAddFolder.Width, (pY * 21)
  lblDrop.Move ((w - (pX * 10)) - lblDrop.Width), (cmdAddFolder.Top + (((pY * 21) - lblDrop.Height) \ 2))
  lblDrop.Visible = (lblDrop.Left > ((cmdRemove.Left + cmdRemove.Width) + (pX * 10)))
  t = ((txtName.Top + txtName.Height) + (pY * 8))
  lvSources.Move (pX * 8), t, (w - (pX * 16)), ((cmdAddFolder.Top - (pY * 8)) - t)

  DrawJobs
MoveError:
  On Error GoTo 0
  Busy = False
End Sub

'--- Jobs ---

Private Function AddJob() As Long
  m_JobCount = (m_JobCount + 1)
  ReDim Preserve m_Jobs(0 To m_JobCount)
  With m_Jobs(m_JobCount)
    .Name = ("Job " & m_JobCount)
    ReDim .Sources(0 To 0)
  End With
  SelectJob m_JobCount
  AddJob = m_JobCount
End Function

Private Sub SelectJob(ByVal Index As Long)
  If (Index < 1) Or (Index > m_JobCount) Then Exit Sub
  m_Selected = Index
  If (Index - 1) < m_JobTop Then m_JobTop = (Index - 1)
  If (Index - 1) >= (m_JobTop + JobRowsVisible()) Then m_JobTop = (Index - JobRowsVisible())
  If m_JobTop < 0 Then m_JobTop = 0
  ChangedByCode = True
  txtName.Text = m_Jobs(Index).Name
  If m_Jobs(Index).StartHidden Then chkHidden.Value = vbChecked Else chkHidden.Value = vbUnchecked
  ChangedByCode = False
  lvSources.ClearSelection
  ShowSources
  DrawJobs
End Sub

'The job runs (or is being started): its sources and options can't change.
Private Function IsActive(ByVal Index As Long) As Boolean
  If (Index < 1) Or (Index > m_JobCount) Then Exit Function
  With m_Jobs(Index)
    If .JobID = 0 Then Exit Function
    If Len(.Failed) > 0 Then Exit Function
    If .Slot < 0 Then Exit Function
    If (.Slot > 0) And ((.Status = MEMSTATUS_DONE) Or (.Status = MEMSTATUS_STOPPED)) Then Exit Function
    IsActive = True
  End With
End Function

'Its worker can be shown, hidden or stopped.
Private Function IsLive(ByVal Index As Long) As Boolean
  If (Index < 1) Or (Index > m_JobCount) Then Exit Function
  IsLive = (m_Jobs(Index).Slot > 0) And (m_Jobs(Index).JobID <> 0)
End Function

'Deleting a job is immediate and permanent (owner, 2026-12-07): a saved job is taken out of the jobs file at
'once, without a question on closing. Only the deletion is written: the other jobs stay in the file as
'they were saved, so their unsaved changes still come to the question.
Private Sub DeleteJob(ByVal Index As Long)
  Dim i As Long, st As String, t As String
  If (Index < 1) Or (Index > m_JobCount) Then Exit Sub
  If IsActive(Index) Then Exit Sub
  StopCounting
  st = m_Jobs(Index).SavedText
  For i = Index To (m_JobCount - 1)
    m_Jobs(i) = m_Jobs(i + 1)
  Next
  m_JobCount = (m_JobCount - 1)
  ReDim Preserve m_Jobs(0 To m_JobCount)
  If (Len(st) > 0) And (m_NoSave = False) Then
    t = SavedFileText(0)
    If SaveJobsFile(t) Then
      m_JobsSaved = t
    Else
      'The file can't be written now: it stays there until all is saved (the question on closing).
      m_GoneCount = (m_GoneCount + 1)
      ReDim Preserve m_Gone(0 To m_GoneCount)
      m_Gone(m_GoneCount) = st
      ShowStatus ("Deleted, but it could not be removed from " & JobsFilePath() & " yet: it is asked about on closing.")
    End If
  End If
  If m_JobCount = 0 Then
    m_Selected = 0
    m_JobTop = 0
    ChangedByCode = True
    txtName.Text = ""
    chkHidden.Value = vbUnchecked
    ChangedByCode = False
    ShowSources
    DrawJobs
  Else
    If Index > m_JobCount Then Index = m_JobCount
    If m_JobTop > 0 And (m_JobTop > (m_JobCount - JobRowsVisible())) Then m_JobTop = (m_JobCount - JobRowsVisible())
    If m_JobTop < 0 Then m_JobTop = 0
    SelectJob Index
  End If
End Sub

Private Sub StartJob(ByVal Index As Long)
  Dim f As String, i As Long, t As String
  If (Index < 1) Or (Index > m_JobCount) Then Exit Sub
  If (m_SharedOK = False) Or IsActive(Index) Then Exit Sub
  With m_Jobs(Index)
    If .SourceCount = 0 Then Exit Sub
    'Every source needs a valid target (owner, 2026-12-07). /start "name" can still ask for such a job.
    If TargetsState(Index, t) = False Then
      ShowStatus (.Name & ": not started. " & t & ": every source needs a valid target folder.")
      Exit Sub
    End If
    'The job's text, through modJob (the worker reads the same format).
    JobName = .Name
    JobResultFile = ""
    JobExitWhenDone = False
    JobStartHidden = False
    JobLogErrors = .LogErrors
    If .LogErrors Then JobErrorLog = .ErrorLog Else JobErrorLog = ""
    JobSourceCount = .SourceCount
    ReDim JobSources(0 To .SourceCount)
    For i = 1 To .SourceCount
      JobSources(i) = .Sources(i).Src
      'The worker gets the target as a full path ("/" as "\", "." and ".." resolved); saved as typed.
      Call ValidTarget(.Sources(i).Src.Target, JobSources(i).Target)
    Next
    m_NextJob = (m_NextJob + 1)
    .JobID = (((GetCurrentProcessId() And &H7FFF&) * &H10000) + (m_NextJob And &HFFFF&))
    f = (GetTempFolder() & "EasyCopy3-" & Hex$(.JobID) & ".job")
    .Slot = 0
    .Status = 0
    .Acked = False
    .Hidden = .StartHidden
    .EndTime = ""
    .Failed = ""
    .PendingCommand = 0
    Call ClearProgress(.Prog)
    If WriteUnicodeFile(f, JobText()) = False Then
      .Failed = "Not started: the job file could not be written."
    ElseIf SendToLauncher(("JOB" & vbTab & .JobID & vbTab & IIf(.StartHidden, "1", "0") & vbTab & f), Me.hWnd) = False Then
      Call DeleteUnicodeFile(f)
      .Failed = ("Not started: " & LinkError)
    End If
  End With
  If Index = m_Selected Then ShowSources
  DrawJobs
  UpdateJobControls
End Sub

Private Sub ClearProgress(p As SHAREDPROGRESS)
  Dim e As SHAREDPROGRESS
  p = e
End Sub

Private Sub SendJobCommand(ByVal Index As Long, ByVal Command As Long)
  If IsLive(Index) = False Then Exit Sub
  With m_Jobs(Index)
    If Command = MEMMSG_SHOW Then Call AllowSetForegroundWindow(.WorkerPID)
    If PutSharedCommand(.Slot, Command) = False Then .PendingCommand = Command
    If Command = MEMMSG_SHOW Then .Hidden = False
    If Command = MEMMSG_HIDE Then .Hidden = True
  End With
  DrawJobs
  UpdateJobControls
End Sub

'Reads the state of a started job's worker from the shared memory.
Private Sub PollJob(ByVal Index As Long)
  Dim s As Long
  With m_Jobs(Index)
    If (.JobID = 0) Or (Len(.Failed) > 0) Then Exit Sub
    If .Slot > 0 Then
      If ReadSharedField(.Slot, SHAREDFIELD_JOBID) <> .JobID Then
        'The worker has given its slot back.
        .Slot = -1
        .Hidden = False
        If Len(.EndTime) = 0 Then .EndTime = Format$(Now, "hh:nn")
        If (.Status <> MEMSTATUS_DONE) And (.Status <> MEMSTATUS_STOPPED) Then .Status = MEMSTATUS_STOPPED
      End If
    ElseIf .Slot = 0 Then
      s = FindSharedJob(.JobID)
      If s > 0 Then
        .Slot = s
        .WorkerPID = ReadSharedField(s, SHAREDFIELD_PROCESSID)
      ElseIf (LinkState() = LINK_NONE) And (Len(LinkError) > 0) Then
        .Failed = ("Not started: " & LinkError)
      End If
    End If
    If .Slot < 1 Then Exit Sub
    If .PendingCommand <> 0 Then
      If PutSharedCommand(.Slot, .PendingCommand) Then .PendingCommand = 0
    End If
    .Status = ReadSharedField(.Slot, SHAREDFIELD_STATUS)
    Call ReadSharedProgress(.Slot, .Prog)
    If (.Status = MEMSTATUS_DONE) Or (.Status = MEMSTATUS_STOPPED) Then
      If Len(.EndTime) = 0 Then .EndTime = Format$(Now, "hh:nn")
      If .Acked = False Then .Acked = PutSharedCommand(.Slot, MEMMSG_ACK)
    End If
  End With
End Sub

'Has source i of job j a valid target (modJob.ValidTarget)? Kept per source until its target changes (the
'job list is drawn four times a second).
Private Function SourceTargetOK(ByVal j As Long, ByVal i As Long) As Boolean
  With m_Jobs(j).Sources(i)
    'A new source has both empty: not valid, which TargetOK already says.
    If .Src.Target <> .CheckedTarget Then
      .CheckedTarget = .Src.Target
      .TargetOK = ValidTarget(.Src.Target)
    End If
    SourceTargetOK = .TargetOK
  End With
End Function

'Every source of job j has a valid target (owner, 2026-12-07: only then is the job ready and can it start).
'Else Text says what is missing: "Needs a target" (a source has none) or "Target not valid".
Private Function TargetsState(ByVal j As Long, Text As String) As Boolean
  Dim i As Long, noTarget As Boolean, bad As Boolean
  Text = ""
  With m_Jobs(j)
    For i = 1 To .SourceCount
      If SourceTargetOK(j, i) = False Then
        If Len(Trim$(.Sources(i).Src.Target)) = 0 Then noTarget = True Else bad = True
      End If
    Next
  End With
  If noTarget Then
    Text = "Needs a target"
  ElseIf bad Then
    Text = "Target not valid"
  Else
    TargetsState = True
  End If
End Function

Private Function CanStartJob(ByVal j As Long) As Boolean
  Dim t As String
  If IsActive(j) Then Exit Function
  If m_Jobs(j).SourceCount = 0 Then Exit Function
  CanStartJob = TargetsState(j, t)
End Function

'A job's state as text and color (the job list's second line, the job frame's state).
Private Function JobState(ByVal Index As Long, Color As Long, Optional ByVal LongText As Boolean = False) As String
  Dim t As String, pct As Double
  Color = COLOR_TEXT_DISABLED
  With m_Jobs(Index)
    If Len(.Failed) > 0 Then
      Color = COLOR_RED
      JobState = .Failed
      Exit Function
    End If
    If .JobID = 0 Then
      If .SourceCount = 0 Then
        JobState = "No sources"
      ElseIf TargetsState(Index, t) Then
        JobState = "Ready"
      Else
        Color = COLOR_YELLOW
        JobState = t
      End If
      Exit Function
    End If
    If .Prog.BytesTotal > 0 Then pct = ((CDbl(.Prog.BytesDone) / CDbl(.Prog.BytesTotal)) * 100#)
    If .Slot = 0 Then
      JobState = "Starting..."
      Exit Function
    End If
    Select Case .Status
      Case MEMSTATUS_RUNNING
        Color = COLOR_GREEN
        If .Prog.BytesTotal = 0 And .Prog.FilesTotal = 0 Then
          t = "Counting..."
        Else
          t = (Format$(pct, "0") & "%")
        End If
        If LongText Then t = ("Running: " & t)
        If .Prog.Errors > 0 Then t = (t & ", " & .Prog.Errors & IIf(.Prog.Errors = 1, " error", " errors"))
        JobState = t
      Case MEMSTATUS_QUEUED
        Color = COLOR_YELLOW
        JobState = "Queued: after another job"
      Case MEMSTATUS_PAUSED
        Color = COLOR_YELLOW
        JobState = ("Paused at " & Format$(pct, "0") & "%")
      Case MEMSTATUS_NEEDSUSER
        Color = COLOR_RED
        If .Prog.Flags > 0 Then JobState = ("Needs you: " & KindShortName(.Prog.Flags)) Else JobState = "Needs you"
      Case MEMSTATUS_DONE, MEMSTATUS_STOPPED
        If .Status = MEMSTATUS_DONE Then t = "Done " Else t = "Stopped "
        t = (t & .EndTime)
        If .Prog.Errors > 0 Then
          t = (t & ", " & .Prog.Errors & IIf(.Prog.Errors = 1, " error", " errors"))
          Color = COLOR_RED
        ElseIf .Status = MEMSTATUS_STOPPED Then
          Color = COLOR_YELLOW
        End If
        JobState = t
      Case Else
        JobState = "Starting..."
    End Select
  End With
End Function

'--- The job list ---

Private Function JobRowsVisible() As Long
  JobRowsVisible = ((picJobs.ScaleHeight \ Screen.TwipsPerPixelY) \ ROW_HEIGHT)
  If JobRowsVisible < 1 Then JobRowsVisible = 1
End Function

'One row per job (mock-up): the name ("hidden" at the right), then a progress bar with its percentage or
'the state in its color. The selected job has a band and a green square; a job that needs the user a red
'bar along the row and a yellow warning sign (D11).
Private Sub DrawJobs()
  Dim pX As Long, pY As Long, i As Long, y As Long, w As Long, t As String, c As Long, x As Long, f As Double, r As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  w = picJobs.ScaleWidth
  picJobs.Cls
  If m_JobCount = 0 Then
    picJobs.ForeColor = COLOR_TEXT_DISABLED
    picJobs.FontBold = False
    picJobs.CurrentX = (pX * 10)
    picJobs.CurrentY = (pY * 8)
    picJobs.Print "No jobs yet."
  End If
  For i = (m_JobTop + 1) To m_JobCount
    y = (pY * ((i - 1 - m_JobTop) * ROW_HEIGHT))
    If y > picJobs.ScaleHeight Then Exit For
    With m_Jobs(i)
      t = JobState(i, c)
      If i = m_Selected Then
        picJobs.Line (0, y)-((w - pX), (y + (pY * (ROW_HEIGHT - 4)))), COLOR_BUTTON_HOVER, BF
        picJobs.Line ((pX * 5), (y + (pY * 9)))-((pX * 9), (y + (pY * 13))), COLOR_GREEN, BF
      End If
      If (.Status = MEMSTATUS_NEEDSUSER) And IsLive(i) Then
        picJobs.Line (0, y)-((pX * 3), (y + (pY * (ROW_HEIGHT - 4)))), COLOR_RED, BF
        DrawWarning (w - (pX * 18)), (y + (pY * 25))
      End If
      picJobs.FontBold = True
      picJobs.ForeColor = COLOR_TEXT
      picJobs.CurrentX = (pX * 16)
      picJobs.CurrentY = (y + (pY * 4))
      picJobs.Print FitText(.Name, (w - (pX * 80)))
      picJobs.FontBold = False
      If .Hidden And IsLive(i) Then
        picJobs.ForeColor = COLOR_TEXT_DISABLED
        picJobs.CurrentX = ((w - (pX * 8)) - picJobs.TextWidth("hidden"))
        picJobs.CurrentY = (y + (pY * 4))
        picJobs.Print "hidden"
      End If
      If (.Status = MEMSTATUS_RUNNING) And IsLive(i) And (.Prog.BytesTotal > 0) Then
        'The bar and the percentage.
        x = (pX * 16)
        r = (y + (pY * 25))
        f = (CDbl(.Prog.BytesDone) / CDbl(.Prog.BytesTotal))
        If f > 1 Then f = 1
        picJobs.Line (x, r)-((x + (pX * (BAR_WIDTH - 1))), (r + (pY * 13))), COLOR_OUTLINE_LIGHT, B
        picJobs.Line ((x + pX), (r + pY))-((x + (pX * (BAR_WIDTH - 2))), (r + (pY * 12))), COLOR_CONTROLS, BF
        If f > 0 Then picJobs.Line ((x + pX), (r + pY))-((x + pX) + CLng((pX * (BAR_WIDTH - 3)) * f), (r + (pY * 12))), COLOR_GREEN, BF
        picJobs.ForeColor = c
        picJobs.CurrentX = (x + (pX * (BAR_WIDTH + 6)))
        picJobs.CurrentY = (y + (pY * 24))
        picJobs.Print Format$(f * 100#, "0") & "%"
      Else
        picJobs.ForeColor = c
        picJobs.CurrentX = (pX * 16)
        picJobs.CurrentY = (y + (pY * 24))
        picJobs.Print FitText(t, (w - (pX * 40)))
      End If
    End With
  Next
  UpdateSaveButton
End Sub

'A yellow warning triangle (13 px wide) with its top at (X, Y), twips.
Private Sub DrawWarning(ByVal X As Long, ByVal Y As Long)
  Dim pX As Long, pY As Long, r As Long, hw As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  For r = 0 To 11
    hw = ((r + 1) \ 2)
    picJobs.Line ((X - (pX * hw)), (Y + (pY * r)))-((X + (pX * (hw + 1))), (Y + (pY * r))), COLOR_YELLOW
  Next
  picJobs.Line (X, (Y + (pY * 4)))-((X + pX), (Y + (pY * 7))), COLOR_BACKGROUND, BF
  picJobs.Line (X, (Y + (pY * 9)))-((X + pX), (Y + (pY * 10))), COLOR_BACKGROUND, BF
End Sub

'Text cut with "..." to fit Width (twips) in the job list's font.
Private Function FitText(Text As String, ByVal Width As Long) As String
  Dim s As String
  s = Text
  If picJobs.TextWidth(s) <= Width Then
    FitText = s
    Exit Function
  End If
  Do While (Len(s) > 1) And (picJobs.TextWidth(s & "...") > Width)
    s = Left$(s, (Len(s) - 1))
  Loop
  FitText = (s & "...")
End Function

'--- Sources ---

'Adds paths to the selected job, or to a new one when there is none or it runs. Each gets the options of
'the job's last source (or, in a job without sources, the last target used).
Private Sub AddSources(Paths() As String, ByVal Count As Long)
  Dim i As Long, j As Long, n As Long, p As String, d As FM_FILEDATA, ns As MAINSOURCE, first As Long, dup As Boolean, missing As Long
  If Count < 1 Then Exit Sub
  If (m_Selected = 0) Or IsActive(m_Selected) Then Call AddJob
  With m_Jobs(m_Selected)
    first = (.SourceCount + 1)
    For i = 1 To Count
      p = Paths(i)
      If (Len(p) > 3) And (Right$(p, 1) = "\") Then p = Left$(p, (Len(p) - 1))
      dup = False
      For j = 1 To .SourceCount
        If StrComp(.Sources(j).Src.Path, p, vbTextCompare) = 0 Then dup = True
      Next
      If dup = False Then
        If FM_GetFileAttributesExW(StrPtr(LongPath(p)), 0, d) = 0 Then
          missing = (missing + 1)
        Else
          ns = NewSource(m_Selected)
          ns.Src.Path = p
          ns.IsFolder = ((d.Attributes And FILE_ATTRIBUTE_DIRECTORY) <> 0)
          ns.Icon = SmallIconIndex(p, ns.IsFolder)
          If ns.IsFolder Then
            ns.Counted = False
          Else
            ns.Size = ((CDbl(d.SizeHigh) * 4294967296#) + ULongD(d.SizeLow))
            ns.Counted = True
          End If
          .SourceCount = (.SourceCount + 1)
          ReDim Preserve .Sources(0 To .SourceCount)
          .Sources(.SourceCount) = ns
          n = (n + 1)
        End If
      End If
    Next
    ShowSources
    'Select what was added, so the options show it.
    lvSources.ClearSelection
    For i = 0 To (lvSources.RowCount - 1)
      If m_Order(i) >= first Then lvSources.Selected(i) = True
    Next
    LoadOptions
    lvSources.Refresh
    AddedStatus n, missing, .Name
  End With
  DrawJobs
  UpdateJobControls
End Sub

Private Sub AddedStatus(ByVal Added As Long, ByVal Missing As Long, Who As String)
  Dim s As String
  s = (Added & IIf(Added = 1, " source", " sources") & " added to " & Who & ".")
  If Missing > 0 Then s = (s & " " & Missing & " not found.")
  ShowStatus s
End Sub

'A new source's options: the job's last source's, else the defaults. Its target is always empty: the user
'fills it in (owner, 2026-12-07: no target is remembered or carried over).
Private Function NewSource(ByVal Index As Long) As MAINSOURCE
  Dim s As MAINSOURCE
  With m_Jobs(Index)
    If .SourceCount > 0 Then
      s.Src = .Sources(.SourceCount).Src
    Else
      s.Src.Subfolders = True
    End If
  End With
  s.Src.Path = ""
  s.Src.Target = ""
  NewSource = s
End Function

Private Sub RemoveSelectedSources()
  Dim i As Long, j As Long, keep() As Boolean, n As Long
  If (m_Selected = 0) Or IsActive(m_Selected) Then Exit Sub
  If lvSources.SelectedCount = 0 Then Exit Sub
  StopCounting
  With m_Jobs(m_Selected)
    ReDim keep(0 To .SourceCount)
    For i = 1 To .SourceCount
      keep(i) = True
    Next
    i = lvSources.NextSelected(-1)
    Do While i >= 0
      keep(m_Order(i)) = False
      i = lvSources.NextSelected(i)
    Loop
    j = 0
    For i = 1 To .SourceCount
      If keep(i) Then
        j = (j + 1)
        .Sources(j) = .Sources(i)
      Else
        n = (n + 1)
      End If
    Next
    .SourceCount = j
    ReDim Preserve .Sources(0 To j)
    ShowStatus (n & IIf(n = 1, " source", " sources") & " removed from " & .Name & ".")
  End With
  lvSources.ClearSelection
  ShowSources
  DrawJobs
End Sub

'Fills the source list from the selected job (sorted as the header says) and the controls that go with it.
Private Sub ShowSources()
  Dim n As Long
  If m_Selected > 0 Then n = m_Jobs(m_Selected).SourceCount
  SortSources
  lvSources.RowCount = n
  lvSources.Refresh
  If m_Selected > 0 Then fraJob.Caption = ("Job: " & m_Jobs(m_Selected).Name) Else fraJob.Caption = "Job"
  ShowLogFile
  LoadOptions
  UpdateJobControls
End Sub

'm_Order: the rows in the order of the sort column. A merge sort, stable (equal rows keep their order, as
'with the insertion sort before it): a job may have thousands of sources, and the list is sorted every time
'it is shown (T4.2: the insertion sort took 2.5 s for 3,000 rows in reverse order).
Private Sub SortSources()
  Dim n As Long, i As Long, w As Long, lo As Long, md As Long, hi As Long, a As Long, b As Long, k As Long, tmp() As Long
  If m_Selected > 0 Then n = m_Jobs(m_Selected).SourceCount
  ReDim m_Order(0 To n)
  For i = 0 To (n - 1)
    m_Order(i) = (i + 1)
  Next
  If (m_SortCol < 0) Or (n < 2) Then Exit Sub
  ReDim tmp(0 To (n - 1))
  w = 1
  Do While w < n
    lo = 0
    Do While lo < n
      md = (lo + w)
      If md > n Then md = n
      hi = (lo + (2 * w))
      If hi > n Then hi = n
      a = lo
      b = md
      k = lo
      Do While (a < md) And (b < hi)
        'The right-hand row goes first only when it is smaller: so the sort stays stable.
        If CompareSources(m_Order(b), m_Order(a)) < 0 Then
          tmp(k) = m_Order(b)
          b = (b + 1)
        Else
          tmp(k) = m_Order(a)
          a = (a + 1)
        End If
        k = (k + 1)
      Loop
      Do While a < md
        tmp(k) = m_Order(a)
        a = (a + 1)
        k = (k + 1)
      Loop
      Do While b < hi
        tmp(k) = m_Order(b)
        b = (b + 1)
        k = (k + 1)
      Loop
      lo = hi
    Loop
    For i = 0 To (n - 1)
      m_Order(i) = tmp(i)
    Next
    w = (w * 2)
  Loop
End Sub

Private Function CompareSources(ByVal A As Long, ByVal B As Long) As Long
  Dim r As Long
  With m_Jobs(m_Selected)
    Select Case m_SortCol
      Case COL_SIZE
        If .Sources(A).Size < .Sources(B).Size Then
          r = -1
        ElseIf .Sources(A).Size > .Sources(B).Size Then
          r = 1
        End If
      Case Else
        r = StrComp(SourceText(A, m_SortCol), SourceText(B, m_SortCol), vbTextCompare)
    End Select
  End With
  If m_SortUp Then CompareSources = r Else CompareSources = -r
End Function

'A cell of the source list.
Private Function SourceText(ByVal Src As Long, ByVal Column As Long) As String
  Dim p As String, k As Long
  With m_Jobs(m_Selected).Sources(Src)
    Select Case Column
      Case COL_NAME
        p = .Src.Path
        k = InStrRev(p, "\")
        If (Len(p) <= 3) Or (k = 0) Then SourceText = p Else SourceText = Mid$(p, (k + 1))
      Case COL_FOLDER
        p = .Src.Path
        k = InStrRev(p, "\")
        If (Len(p) <= 3) Or (k = 0) Then SourceText = "" Else SourceText = Left$(p, k)
      Case COL_SIZE
        If .Missing Then
          SourceText = "not found"
        ElseIf .Counted Then
          SourceText = SizeText(.Size)
        Else
          SourceText = "counting..."
        End If
      Case COL_OPTIONS
        SourceText = OptionLetters(.Src, .IsFolder)
      Case COL_TARGET
        SourceText = .Src.Target
    End Select
  End With
End Function

'The options in short (lblFlagsNote): S subfolders, O overwrite, N only missing or newer, R reset
'attributes, I ignore errors, D delete source, E even after errors, V verify after copy. S only for a folder.
Private Function OptionLetters(s As JOB_SOURCE, ByVal IsFolder As Boolean) As String
  Dim t As String
  If s.Subfolders And IsFolder Then t = (t & " S")
  If s.Overwrite Then t = (t & " O")
  If s.OnlyNewer Then t = (t & " N")
  If s.ResetAttributes Then t = (t & " R")
  If s.IgnoreErrors Then t = (t & " I")
  If s.DeleteSource Then t = (t & " D")
  If s.DeleteSource And s.DeleteAfterErrors Then t = (t & " E")
  If s.Verify Then t = (t & " V")
  OptionLetters = Trim$(t)
End Function

'Bytes as "337,4 MB" (three digits, the user's decimal sign).
Private Function SizeText(ByVal Bytes As Double) As String
  Dim u As Variant, i As Long, v As Double
  If Bytes < 1024 Then
    SizeText = (Format$(Bytes, "0") & " B")
    Exit Function
  End If
  u = Array("KB", "MB", "GB", "TB", "PB")
  v = (Bytes / 1024#)
  Do While (v >= 1000#) And (i < 4)
    v = (v / 1024#)
    i = (i + 1)
  Loop
  If v < 10 Then
    SizeText = (Format$(v, "0.00") & " " & u(i))
  ElseIf v < 100 Then
    SizeText = (Format$(v, "0.0") & " " & u(i))
  Else
    SizeText = (Format$(v, "0") & " " & u(i))
  End If
End Function

Private Function ULongD(ByVal Value As Long) As Double
  If Value < 0 Then ULongD = (CDbl(Value) + 4294967296#) Else ULongD = Value
End Function

Private Sub lvSources_GetCell(ByVal Row As Long, ByVal Column As Long, Text As String, Icon As Long)
  If m_Selected = 0 Then Exit Sub
  If (Row < 0) Or (Row >= m_Jobs(m_Selected).SourceCount) Or (Row > UBound(m_Order)) Then Exit Sub
  If (m_Order(Row) < 1) Or (m_Order(Row) > m_Jobs(m_Selected).SourceCount) Then Exit Sub
  Text = SourceText(m_Order(Row), Column)
  If Column = COL_NAME Then Icon = m_Jobs(m_Selected).Sources(m_Order(Row)).Icon
End Sub

Private Sub lvSources_ColumnClick(ByVal Column As Long)
  If m_SortCol = Column Then
    m_SortUp = Not m_SortUp
  Else
    m_SortCol = Column
    m_SortUp = True
  End If
  lvSources.SortColumn = m_SortCol
  lvSources.SortAscending = m_SortUp
  lvSources.ClearSelection
  ShowSources
End Sub

Private Sub lvSources_SelectionChanged()
  LoadOptions
  UpdateJobControls
End Sub

Private Sub lvSources_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyDelete Then RemoveSelectedSources
End Sub

'--- Counting folder sizes ---

'A step of the count; a new count for the next folder not counted yet (the selected job's first).
Private Sub CountTick()
  Dim j As Long, i As Long, k As Long
  If m_CountJob > 0 Then
    If CountStep(COUNT_MS) = False Then Exit Sub
    'Done: the result goes to the source, if it is still there and unchanged.
    If m_CountJob <= m_JobCount Then
      With m_Jobs(m_CountJob)
        If m_CountSrc <= .SourceCount Then
          If .Sources(m_CountSrc).Src.Path = m_CountPath Then
            .Sources(m_CountSrc).Size = CountBytes()
            .Sources(m_CountSrc).Counted = True
            If m_CountJob = m_Selected Then lvSources.Refresh
          End If
        End If
      End With
    End If
    m_CountJob = 0
  End If
  For k = 0 To m_JobCount
    If k = 0 Then j = m_Selected Else j = k
    If (j > 0) And (j <= m_JobCount) Then
      For i = 1 To m_Jobs(j).SourceCount
        If m_Jobs(j).Sources(i).Counted = False Then
          m_CountJob = j
          m_CountSrc = i
          m_CountPath = m_Jobs(j).Sources(i).Src.Path
          CountStart m_CountPath, m_Jobs(j).Sources(i).Src.Subfolders
          Exit Sub
        End If
      Next
    End If
  Next
End Sub

Private Sub StopCounting()
  CountStop
  m_CountJob = 0
End Sub

'--- Options of the selected sources ---

'Shows the selected sources' options; the frame's title says how many are selected. With several selected
'(idea 2, T6.1), an option that differs between them is grey ("mixed": each keeps its own until the box is
'clicked) and differing targets show TARGET_MIXED. Nothing selected, or the job runs: the source options
'can't be changed. "Include subfolders" is only for folders: a file counts as off (folders with it on and
'files selected = grey), and it is disabled when only files are selected; a click changes only the folders.
Private Sub LoadOptions()
  Dim n As Long, r As Long, ok As Boolean, k As Long, i As Long, t As String, nFolders As Long
  Dim cnt(1 To OPTION_COUNT) As Long
  If m_Selected > 0 Then n = lvSources.SelectedCount
  Select Case n
    Case 0: fraOptions.Caption = "Options (no source selected)"
    Case 1: fraOptions.Caption = "Options (1 source selected)"
    Case Else: fraOptions.Caption = ("Options (" & n & " sources selected)")
  End Select
  ok = ((n > 0) And (IsActive(m_Selected) = False))
  m_TargetMixed = False
  'Per option: how many of the selected sources have it on.
  If n > 0 Then
    r = lvSources.NextSelected(-1)
    t = m_Jobs(m_Selected).Sources(m_Order(r)).Src.Target
    Do While r >= 0
      i = m_Order(r)
      If m_Jobs(m_Selected).Sources(i).Src.Target <> t Then m_TargetMixed = True
      If m_Jobs(m_Selected).Sources(i).IsFolder Then nFolders = (nFolders + 1)
      For k = 1 To OPTION_COUNT
        If (k <> OPTION_SUBFOLDERS) Or m_Jobs(m_Selected).Sources(i).IsFolder Then
          If OptionValue(m_Jobs(m_Selected).Sources(i).Src, k) Then cnt(k) = (cnt(k) + 1)
        End If
      Next
      r = lvSources.NextSelected(r)
    Loop
  End If
  ChangedByCode = True
  If m_TargetMixed Then
    txtTarget.ForeColor = COLOR_TEXT_DISABLED
    txtTarget.Text = TARGET_MIXED
  Else
    txtTarget.ForeColor = COLOR_TEXT
    txtTarget.Text = t
  End If
  'Nothing selected: the boxes show nothing (not the last source's options).
  For k = 1 To OPTION_COUNT
    If cnt(k) = 0 Then
      i = vbUnchecked
    ElseIf cnt(k) = n Then
      i = vbChecked
    Else
      i = vbGrayed
    End If
    If OptionBox(k).Value <> i Then OptionBox(k).Value = i
  Next
  ChangedByCode = False
  SetEnabled txtTarget, ok
  SetEnabled cmdBrowse, ok
  For k = 1 To OPTION_COUNT
    If k = OPTION_DELERRORS Then
      SetEnabled OptionBox(k), (ok And (chkDelete.Value = vbChecked))
    ElseIf k = OPTION_SUBFOLDERS Then
      SetEnabled OptionBox(k), (ok And (nFolders > 0))
    Else
      SetEnabled OptionBox(k), ok
    End If
  Next
End Sub

'The check box of option k (OPTION_*).
Private Function OptionBox(ByVal k As Long) As CheckBox
  Select Case k
    Case OPTION_SUBFOLDERS: Set OptionBox = chkSubfolders
    Case OPTION_OVERWRITE: Set OptionBox = chkOverwrite
    Case OPTION_NEWER: Set OptionBox = chkNewer
    Case OPTION_ATTRIBUTES: Set OptionBox = chkAttributes
    Case OPTION_IGNORE: Set OptionBox = chkIgnore
    Case OPTION_DELETE: Set OptionBox = chkDelete
    Case OPTION_DELERRORS: Set OptionBox = chkDelErrors
    Case OPTION_VERIFY: Set OptionBox = chkVerify
  End Select
End Function

'A source's option k (OPTION_*).
Private Function OptionValue(s As JOB_SOURCE, ByVal k As Long) As Boolean
  Select Case k
    Case OPTION_SUBFOLDERS: OptionValue = s.Subfolders
    Case OPTION_OVERWRITE: OptionValue = s.Overwrite
    Case OPTION_NEWER: OptionValue = s.OnlyNewer
    Case OPTION_ATTRIBUTES: OptionValue = s.ResetAttributes
    Case OPTION_IGNORE: OptionValue = s.IgnoreErrors
    Case OPTION_DELETE: OptionValue = s.DeleteSource
    Case OPTION_DELERRORS: OptionValue = s.DeleteAfterErrors
    Case OPTION_VERIFY: OptionValue = s.Verify
  End Select
End Function

'The placeholder is taken as a whole: typing replaces it (T6.1). On focus (Tab) and after a click, which
'would otherwise put the caret into it.
Private Sub txtTarget_GotFocus()
  SelectPlaceholder
End Sub

Private Sub txtTarget_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
  SelectPlaceholder
End Sub

Private Sub SelectPlaceholder()
  If m_TargetMixed Then
    txtTarget.SelStart = 0
    txtTarget.SelLength = Len(txtTarget.Text)
  End If
End Sub

'Puts an option into every selected source. Which: the COL_*-free option number below.
Private Sub ApplyOption(ByVal Which As Long)
  Dim r As Long, i As Long, v As Boolean
  If ChangedByCode Or (m_Selected = 0) Then Exit Sub
  If IsActive(m_Selected) Then Exit Sub
  r = lvSources.NextSelected(-1)
  Do While r >= 0
    i = m_Order(r)
    With m_Jobs(m_Selected).Sources(i)
      Select Case Which
        Case 1: .Src.Target = Trim$(txtTarget.Text)
        Case 2
          v = (chkSubfolders.Value = vbChecked)
          If .IsFolder And (.Src.Subfolders <> v) Then   'only for folders: a file keeps its own
            .Src.Subfolders = v
            If .IsFolder Then
              .Counted = False
              If (m_CountJob = m_Selected) And (m_CountSrc = i) Then StopCounting
            End If
          End If
        Case 3: .Src.Overwrite = (chkOverwrite.Value = vbChecked)
        Case 4: .Src.OnlyNewer = (chkNewer.Value = vbChecked)
        Case 5: .Src.ResetAttributes = (chkAttributes.Value = vbChecked)
        Case 6: .Src.IgnoreErrors = (chkIgnore.Value = vbChecked)
        Case 7
          .Src.DeleteSource = (chkDelete.Value = vbChecked)
          If .Src.DeleteSource = False Then .Src.DeleteAfterErrors = False
        Case 8: .Src.DeleteAfterErrors = (chkDelErrors.Value = vbChecked)
        Case 9: .Src.Verify = (chkVerify.Value = vbChecked)
      End Select
    End With
    r = lvSources.NextSelected(r)
  Loop
  lvSources.Refresh
  UpdateJobControls
End Sub

'An edit of the placeholder (T6.1) makes the text the target of every selected source.
Private Sub txtTarget_Change()
  If ChangedByCode Then Exit Sub
  If m_TargetMixed Then
    m_TargetMixed = False
    txtTarget.ForeColor = COLOR_TEXT
  End If
  ApplyOption 1
End Sub

Private Sub chkVerify_Click()
  ApplyOption 9
End Sub

Private Sub cmdBrowse_Click()
  Dim s As String
  s = BrowseFolder(Me.hWnd, "The target folder: the sources are copied into it.")
  If Len(s) > 0 Then txtTarget.Text = s
End Sub

Private Sub chkSubfolders_Click()
  ApplyOption 2
End Sub

Private Sub chkOverwrite_Click()
  ApplyOption 3
End Sub

Private Sub chkNewer_Click()
  ApplyOption 4
End Sub

Private Sub chkAttributes_Click()
  ApplyOption 5
End Sub

Private Sub chkIgnore_Click()
  ApplyOption 6
End Sub

'"Even after errors" belongs to "Delete source after" (D4).
Private Sub chkDelete_Click()
  If ChangedByCode Then Exit Sub
  If chkDelete.Value = vbUnchecked Then
    ChangedByCode = True
    chkDelErrors.Value = vbUnchecked
    ChangedByCode = False
  End If
  SetEnabled chkDelErrors, (chkDelete.Value = vbChecked)
  ApplyOption 7
End Sub

'Turning on "even after errors" warns first (D4).
Private Sub chkDelErrors_Click()
  Dim ok As Boolean
  If ChangedByCode Then Exit Sub
  If chkDelErrors.Value = vbChecked Then
    Load frmAsk
    frmAsk.Setup "EasyCopy3", "Delete the source even after errors?", _
      "A file that can't be read to the end is cut off in the copy (the part after the bad spot is missing). " & _
      "With this option its source is deleted anyway, and that part is lost for good." & vbCrLf & vbCrLf & _
      "Use it only when the source is worth nothing after the copy, for example a disk that is to be wiped.", _
      "Turn it on", "Cancel", True
    frmAsk.Show vbModal, Me
    ok = frmAsk.Answer
    Unload frmAsk
    If ok = False Then
      ChangedByCode = True
      chkDelErrors.Value = vbUnchecked
      ChangedByCode = False
      Exit Sub
    End If
  End If
  ApplyOption 8
End Sub

'--- Controls and state ---

Private Sub SetEnabled(ctl As Object, ByVal Value As Boolean)
  If ctl.Enabled <> Value Then ctl.Enabled = Value
End Sub

Private Sub UpdateJobControls()
  Dim active As Boolean, live As Boolean, hasJob As Boolean, canStart As Boolean, c As Long, t As String, i As Long, anyIdle As Boolean
  hasJob = (m_Selected > 0)
  If hasJob Then
    active = IsActive(m_Selected)
    live = IsLive(m_Selected)
    With m_Jobs(m_Selected)
      canStart = (CanStartJob(m_Selected) And m_SharedOK)
      t = JobState(m_Selected, c, True)
      If lblJobState.Caption <> t Then lblJobState.Caption = t
      If lblJobState.ForeColor <> c Then lblJobState.ForeColor = c
      SetEnabled cmdStop, (live And ((.Status = MEMSTATUS_RUNNING) Or (.Status = MEMSTATUS_NEEDSUSER) Or (.Status = MEMSTATUS_QUEUED) Or (.Status = MEMSTATUS_PAUSED)))
    End With
  Else
    If lblJobState.Caption <> "" Then lblJobState.Caption = ""
    SetEnabled cmdStop, False
  End If
  For i = 1 To m_JobCount
    If CanStartJob(i) Then anyIdle = True
  Next
  SetEnabled cmdStart, canStart
  SetEnabled cmdStartAll, (anyIdle And m_SharedOK)
  SetEnabled cmdShow, (live And m_Jobs(IIf(hasJob, m_Selected, 0)).Hidden)
  SetEnabled cmdHide, (live And (Not m_Jobs(IIf(hasJob, m_Selected, 0)).Hidden))
  SetEnabled cmdDeleteJob, (hasJob And (Not active))
  SetEnabled txtName, (hasJob And (Not active))
  SetEnabled chkHidden, (hasJob And (Not active))
  SetEnabled chkLog, (hasJob And (Not active))
  SetEnabled cmdLogFile, (hasJob And (Not active))
  SetEnabled cmdAddFolder, True
  SetEnabled cmdAddFiles, True
  SetEnabled cmdRemove, (hasJob And (Not active) And (lvSources.SelectedCount > 0))
  lblJobState.Move ((fraJob.Width - (Screen.TwipsPerPixelX * 10)) - lblJobState.Width), lblJobState.Top
End Sub

Private Sub ShowStatus(Text As String)
  If Text = m_LastStatus Then Exit Sub
  m_LastStatus = Text
  Status1.Text = Text
End Sub

'The status bar's summary of the jobs, as the mock-up: "6 jobs: 2 running (1 hidden), 1 queued. 1 job
'needs you: Rescue old laptop disk."
Private Function JobsSummary() As String
  Dim i As Long, run As Long, hid As Long, que As Long, need As Long, names As String, t As String
  If m_JobCount = 0 Then Exit Function
  For i = 1 To m_JobCount
    If IsLive(i) Then
      Select Case m_Jobs(i).Status
        Case MEMSTATUS_RUNNING, MEMSTATUS_NEEDSUSER, MEMSTATUS_PAUSED
          run = (run + 1)
          If m_Jobs(i).Hidden Then hid = (hid + 1)
          If m_Jobs(i).Status = MEMSTATUS_NEEDSUSER Then
            need = (need + 1)
            If Len(names) > 0 Then names = (names & ", ")
            names = (names & m_Jobs(i).Name)
          End If
        Case MEMSTATUS_QUEUED
          que = (que + 1)
      End Select
    End If
  Next
  t = (m_JobCount & IIf(m_JobCount = 1, " job", " jobs"))
  If (run = 0) And (que = 0) Then
    JobsSummary = (t & ", none running.")
    Exit Function
  End If
  t = (t & ": " & run & " running")
  If hid > 0 Then t = (t & " (" & hid & " hidden)")
  If que > 0 Then t = (t & ", " & que & " queued")
  t = (t & ".")
  If need > 0 Then t = (t & " " & need & IIf(need = 1, " job needs", " jobs need") & " you: " & names & ".")
  JobsSummary = t
End Function

Private Sub tmrPoll_Timer()
  Dim i As Long, busy As Boolean
  UpdateSaveButton           'the mouse may have left the job list, or a change made the job unsaved
  PublishMainState
  LinkStep
  For i = 1 To m_JobCount
    PollJob i
    If IsActive(i) Then busy = True
  Next
  DrawJobs
  UpdateJobControls
  If m_Selected > 0 Then
    'Options and the list follow a job that has just ended (editable again).
    If fraOptions.Tag <> CStr(IsActive(m_Selected)) Then
      fraOptions.Tag = CStr(IsActive(m_Selected))
      LoadOptions
    End If
  End If
  CountTick
  Select Case LinkState()
    Case LINK_STARTING
      ShowStatus "Starting the launcher..."
    Case LINK_ASKING
      ShowStatus ("Connecting to the launcher (process " & LinkLauncherPID() & ")...")
    Case Else
      If busy Then
        If Len(m_StartNote) > 0 Then ShowStatus (JobsSummary() & " " & m_StartNote) Else ShowStatus JobsSummary()
      End If
  End Select
End Sub

Private Sub picJobs_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
  Dim i As Long
  i = ((((Y / Screen.TwipsPerPixelY)) \ ROW_HEIGHT) + 1 + m_JobTop)
  If (i >= 1) And (i <= m_JobCount) Then SelectJob i
End Sub

Private Sub cmdNewJob_Click()
  Call AddJob
  ShowStatus (m_Jobs(m_Selected).Name & " made. Add folders or files to it.")
End Sub

Private Sub cmdDeleteJob_Click()
  If m_Selected = 0 Then Exit Sub
  ShowStatus (m_Jobs(m_Selected).Name & " deleted.")
  DeleteJob m_Selected
  UpdateJobControls
End Sub

Private Sub cmdAddFolder_Click()
  Dim s As String, p(1 To 1) As String
  s = BrowseFolder(Me.hWnd, "A folder to copy (with its contents).")
  If Len(s) = 0 Then Exit Sub
  p(1) = s
  AddSources p, 1
End Sub

Private Sub cmdAddFiles_Click()
  Dim f() As String, n As Long
  n = BrowseFiles(Me.hWnd, "Files to copy", f)
  If n > 0 Then AddSources f, n
End Sub

Private Sub cmdRemove_Click()
  RemoveSelectedSources
End Sub

'Files dropped on the source list (modWindow.DropProc).
Friend Sub FilesDropped(ByVal hDrop As Long)
  Dim n As Long, i As Long, l As Long, s As String, p() As String, k As Long
  n = DragQueryFileW(hDrop, -1, 0, 0)
  If n < 1 Then Exit Sub
  ReDim p(1 To n)
  For i = 0 To (n - 1)
    l = DragQueryFileW(hDrop, i, 0, 0)
    s = String$((l + 1), vbNullChar)
    l = DragQueryFileW(hDrop, i, StrPtr(s), (l + 1))
    If l > 0 Then
      k = (k + 1)
      p(k) = Left$(s, l)
    End If
  Next
  AddSources p, k
End Sub

Private Sub cmdStart_Click()
  m_StartNote = ""
  StartJob m_Selected
End Sub

Private Sub cmdStartAll_Click()
  Dim i As Long
  m_StartNote = ""
  For i = 1 To m_JobCount
    If CanStartJob(i) Then StartJob i
  Next
End Sub

Private Sub cmdStop_Click()
  SendJobCommand m_Selected, MEMMSG_STOP
End Sub

Private Sub cmdShow_Click()
  SendJobCommand m_Selected, MEMMSG_SHOW
End Sub

Private Sub cmdHide_Click()
  SendJobCommand m_Selected, MEMMSG_HIDE
End Sub

Private Sub txtName_Change()
  If ChangedByCode Or (m_Selected = 0) Then Exit Sub
  If IsActive(m_Selected) Then Exit Sub
  m_Jobs(m_Selected).Name = txtName.Text
  fraJob.Caption = ("Job: " & txtName.Text)
  DrawJobs
End Sub

Private Sub chkHidden_Click()
  If ChangedByCode Or (m_Selected = 0) Then Exit Sub
  If IsActive(m_Selected) Then Exit Sub
  m_Jobs(m_Selected).StartHidden = (chkHidden.Value = vbChecked)
End Sub

'--- Settings ---

Private Sub LoadUISettings()
  'The last target used is not remembered (owner, 2026-12-07): the value earlier previews kept goes.
  On Error Resume Next
  Call DeleteSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_OLDLASTTARGET)
  On Error GoTo 0
  m_SavedLeft = Val(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LEFT, "0"))
  m_SavedTop = Val(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_TOP, "0"))
  m_SavedWidth = Val(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_WIDTH, "0"))
  m_SavedHeight = Val(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_HEIGHT, "0"))
  'A window that would start off the screen (a monitor that is gone) starts where Windows puts it.
  If (m_SavedLeft < 0) Or (m_SavedTop < 0) Or (m_SavedLeft > (Screen.Width - (Screen.TwipsPerPixelX * 100))) Or (m_SavedTop > (Screen.Height - (Screen.TwipsPerPixelY * 100))) Then
    m_SavedWidth = 0
  End If
End Sub

Private Sub SaveUISettings()
  On Error Resume Next
  If Me.WindowState = vbNormal Then
    Call SaveSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LEFT, CStr(Me.Left))
    Call SaveSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_TOP, CStr(Me.Top))
    Call SaveSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_WIDTH, CStr(Me.Width))
    Call SaveSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_HEIGHT, CStr(Me.Height))
  End If
  On Error GoTo 0
End Sub

'--- The job's error log (owner, 2026-12-07: optional, a file the user picks) ---

'Turned on without a file: the Save-as dialog asks for one; cancelled, the box stays off.
Private Sub chkLog_Click()
  Dim f As String
  If ChangedByCode Or (m_Selected = 0) Then Exit Sub
  If IsActive(m_Selected) Then Exit Sub
  With m_Jobs(m_Selected)
    If chkLog.Value = vbChecked Then
      If Len(.ErrorLog) = 0 Then
        f = BrowseSaveFile(Me.hWnd, "The error log of " & .Name, "", "EasyCopy3 errors.log")
        If Len(f) = 0 Then
          ChangedByCode = True
          chkLog.Value = vbUnchecked
          ChangedByCode = False
          Exit Sub
        End If
        .ErrorLog = f
      End If
      .LogErrors = True
      ShowStatus (.Name & ": errors are logged to " & .ErrorLog & ".")
    Else
      .LogErrors = False
      ShowStatus (.Name & ": errors are not logged.")
    End If
  End With
  ShowLogFile
End Sub

'Choose (or change) the job's log file; a file chosen here also turns the log on.
Private Sub cmdLogFile_Click()
  Dim f As String
  If (m_Selected = 0) Or IsActive(m_Selected) Then Exit Sub
  With m_Jobs(m_Selected)
    f = BrowseSaveFile(Me.hWnd, "The error log of " & .Name, .ErrorLog, "EasyCopy3 errors.log")
    If Len(f) = 0 Then Exit Sub
    .ErrorLog = f
    .LogErrors = True
    ShowStatus (.Name & ": errors are logged to " & .ErrorLog & ".")
  End With
  ShowLogFile
End Sub

'The selected job's log setting: the box, and the file's name on the button (cut to fit).
Private Sub ShowLogFile()
  Dim t As String, k As Long, n As Long
  ChangedByCode = True
  If m_Selected = 0 Then
    chkLog.Value = vbUnchecked
    t = "Choose file..."
  Else
    If m_Jobs(m_Selected).LogErrors Then chkLog.Value = vbChecked Else chkLog.Value = vbUnchecked
    t = m_Jobs(m_Selected).ErrorLog
    k = InStrRev(t, "\")
    If k > 0 Then t = Mid$(t, (k + 1))
    If Len(t) = 0 Then t = "Choose file..."
  End If
  ChangedByCode = False
  'Consolas 9 bold: about 7 px a character, 10 px of margin.
  n = (((cmdLogFile.Width \ Screen.TwipsPerPixelX) - 10) \ 7)
  If n < 4 Then n = 4
  If Len(t) > n Then t = (Left$(t, (n - 3)) & "...")
  If cmdLogFile.Caption <> t Then cmdLogFile.Caption = t
End Sub

Private Sub Form_Resize()
  MoveObjects
End Sub

'Closed by the user or the program: changed jobs bring the save question. Windows ending the session or
'the task manager: no question (it could hold up the shut down), the changes are kept as a draft.
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If (UnloadMode = vbFormControlMenu) Or (UnloadMode = vbFormCode) Then
    AskSaveJobs
    'Closed by the user: saved or dropped, a draft is done with.
    If (Len(m_DraftText) > 0) Or m_DraftLoaded Then DeleteDraftFile
  ElseIf JobsChanged() Then
    'Windows ends (shut down, log off) or the task manager ends this window: no one to ask, so the changes
    'become a draft for the next start (owner, 2026-12-07).
    Call SaveJobsFile(DraftText(), True)
  End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
  tmrPoll.Enabled = False
  ReleaseMainRecord m_MainRec, GetCurrentProcessId()
  m_MainRec = -1
  StopCounting
  CloseLink
  DropUnhook
  WindowUnhook
  SaveUISettings
End Sub
