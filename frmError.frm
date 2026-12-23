VERSION 5.00
Begin VB.Form frmError
   AutoRedraw      =   -1  'True
   BackColor       =   &H00202020&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "EasyCopy3"
   ClientHeight    =   4950
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   9000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4950
   ScaleWidth      =   9000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Timer tmrStop
      Interval        =   100
      Left            =   0
      Top             =   0
   End
   Begin EasyCopy3.CheckBox chkKind
      Height          =   390
      Left            =   210
      TabIndex        =   0
      Top             =   2700
      Width           =   8580
      _ExtentX        =   15134
      _ExtentY        =   688
      Caption         =   "Do the same for all errors of this kind in this job"
   End
   Begin EasyCopy3.CheckBox chkAll
      Height          =   390
      Left            =   210
      TabIndex        =   1
      Top             =   3150
      Width           =   8580
      _ExtentX        =   15134
      _ExtentY        =   688
      Caption         =   "Do the same for all errors in this job"
   End
   Begin EasyCopy3.Button cmdRetry
      Height          =   600
      Left            =   210
      TabIndex        =   2
      Top             =   4140
      Width           =   1980
      _ExtentX        =   3493
      _ExtentY        =   1058
      Caption         =   "Retry"
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin EasyCopy3.Button cmdOverwrite
      Height          =   600
      Left            =   2400
      TabIndex        =   3
      Top             =   4140
      Width           =   1980
      _ExtentX        =   3493
      _ExtentY        =   1058
      Caption         =   "Overwrite"
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin EasyCopy3.Button cmdIgnore
      Height          =   600
      Left            =   2400
      TabIndex        =   4
      Top             =   4140
      Width           =   1980
      _ExtentX        =   3493
      _ExtentY        =   1058
      Caption         =   "Ignore"
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin EasyCopy3.Button cmdSkip
      Height          =   600
      Left            =   4590
      TabIndex        =   5
      Top             =   4140
      Width           =   1980
      _ExtentX        =   3493
      _ExtentY        =   1058
      Caption         =   "Skip file"
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin EasyCopy3.Button cmdCancel
      Height          =   600
      Left            =   6780
      TabIndex        =   6
      Top             =   4140
      Width           =   1980
      _ExtentX        =   3493
      _ExtentY        =   1058
      Caption         =   "Cancel job"
      ButtonStyle     =   1
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
End
Attribute VB_Name = "frmError"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'The error dialog (T2.3, D2, mock-up mockups/error-read.png): what failed, where, Windows' text, and only
'the answers that fit the kind of failure (modCopy.CopyAnswersFor). Shown modal over the worker's window
'by frmWorker.AskUser, so it pauses only its own job (D10).
'Check boxes (owner, 2026-12-07, as the Readme promises): "Do the same for all ... errors of this kind" and
'"Do the same for all errors", taken with the answer clicked when it is Ignore, Skip or Overwrite. Retry
'and Cancel job answer only this error (a standing Retry could loop on a bad spot), so the boxes are dimmed
'while the mouse is on them. "All errors" covers only the errors that have that answer; the others still
'ask (modRun.RunError). An existing target has one check box: "do the same for every existing file".
'The text is drawn with DrawTextW (paths may have any characters). Stop of the job (RunStop) closes the
'dialog with the answer that ends the file quickest. The close button does nothing: an answer is needed.

Private Type ER_RECT
  Left As Long
  Top As Long
  Right As Long
  Bottom As Long
End Type

Private Const DT_WORDBREAK As Long = &H10
Private Const DT_SINGLELINE As Long = &H20
Private Const DT_NOPREFIX As Long = &H800
Private Const DT_CALCRECT As Long = &H400
Private Const DT_PATH_ELLIPSIS As Long = &H4000
Private Const TRANSPARENT_BK As Long = 1
Private Const WM_SETICON As Long = &H80
Private Const IMAGE_ICON As Long = 1

Private Const MARGIN_PX As Long = 14
Private Const GAP_PX As Long = 12
Private Const BUTTON_H_PX As Long = 40
Private Const CHECK_H_PX As Long = 26

Private Declare Function ER_DrawTextW Lib "user32" Alias "DrawTextW" (ByVal hDC As Long, ByVal lpStr As Long, ByVal nCount As Long, lpRect As ER_RECT, ByVal wFormat As Long) As Long
Private Declare Function ER_SelectObject Lib "gdi32" Alias "SelectObject" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function ER_SetTextColor Lib "gdi32" Alias "SetTextColor" (ByVal hDC As Long, ByVal crColor As Long) As Long
Private Declare Function ER_SetBkMode Lib "gdi32" Alias "SetBkMode" (ByVal hDC As Long, ByVal nBkMode As Long) As Long
Private Declare Function ER_LoadImage Lib "user32" Alias "LoadImageW" (ByVal hInst As Long, ByVal lpsz As Long, ByVal uType As Long, ByVal cxDesired As Long, ByVal cyDesired As Long, ByVal fuLoad As Long) As Long
Private Declare Function ER_SendMessage Lib "user32" Alias "SendMessageW" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Dim m_Kind As Long
Dim m_Allowed As Long
Dim m_Answer As Long
Dim m_HasAll As Boolean      'the "all errors" box is offered (not for an existing target)
Dim m_HoverRetry As Boolean  'the mouse is on Retry / Cancel job: the check boxes are dimmed
Dim m_HoverCancel As Boolean
Dim m_FontHead As StdFont
Dim m_FontText As StdFont

'The answer chosen (COPYANSWER_*), once the dialog has been hidden.
Friend Property Get Answer() As Long
  Answer = m_Answer
End Property

Friend Sub Setup(ByVal Kind As Long, Path As String, ByVal Offset As Currency, ByVal Size As Currency, ByVal WinError As Long, ByVal Allowed As Long)
  Dim pX As Long, pY As Long, w As Long, y As Long, lineH As Long, t As String, n As Long, i As Long, x As Long, bw As Long
  Dim btn(0 To 4) As Object   'Object: Visible and Move belong to the control's extender
  Dim vis(0 To 4) As Boolean
  m_Kind = Kind
  m_Allowed = Allowed
  m_Answer = 0
  m_HasAll = True
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  Set m_FontHead = NewFont(10, True)
  Set m_FontText = NewFont(9, False)
  Me.Caption = ("EasyCopy3 - " & JobName & ": " & KindShortName(Kind))
  SetIcon
  w = 600
  'Draw on a surface higher than needed; the window shrinks to fit at the end (shrinking keeps the drawing).
  Me.Width = ((Me.Width - Me.ScaleWidth) + (w * pX))
  Me.Height = ((Me.Height - Me.ScaleHeight) + (700 * pY))
  Me.Cls
  Call ER_SetBkMode(Me.hDC, TRANSPARENT_BK)
  'Heading with a red square.
  Me.Line ((MARGIN_PX * pX), (19 * pY))-((24 * pX) - pX, (29 * pY) - pY), COLOR_RED, BF
  y = MARGIN_PX
  y = (y + PaintText(Heading(Kind), 32, y, (w - 32 - MARGIN_PX), m_FontHead, COLOR_TEXT, DT_SINGLELINE))
  y = (y + GAP_PX)
  'What and where.
  lineH = PaintText("X", 0, 0, 10, m_FontText, COLOR_TEXT, (DT_SINGLELINE Or DT_CALCRECT))
  If (Kind = COPYERR_LISTFOLDER) Or (Kind = COPYERR_CREATEFOLDER) Then t = "Folder: " Else t = "File:  "
  Call PaintText((t & Path), MARGIN_PX, y, (w - (2 * MARGIN_PX)), m_FontText, COLOR_TEXT, (DT_SINGLELINE Or DT_PATH_ELLIPSIS))
  y = (y + lineH + 3)
  If ((Kind = COPYERR_READ) Or (Kind = COPYERR_WRITE) Or (Kind = COPYERR_VERIFY)) And (Size > 0) Then
    t = ("Where: at " & Num(Offset) & " of " & Num(Size) & " bytes (" & Format$((CDbl(Offset) / CDbl(Size)) * 100#, "0") & "%)")
    Call PaintText(t, MARGIN_PX, y, (w - (2 * MARGIN_PX)), m_FontText, COLOR_TEXT, DT_SINGLELINE)
    y = (y + lineH + 3)
  End If
  If WinError <> 0 Then
    t = ("Error: " & WinError & ", " & WindowsText(WinError))
    If Right$(t, 1) <> "." Then t = (t & ".")
    y = (y + PaintText(t, MARGIN_PX, y, (w - (2 * MARGIN_PX)), m_FontText, COLOR_TEXT, DT_WORDBREAK) + 3)
  End If
  y = (y + GAP_PX)
  y = (y + PaintText(Explain(Kind), MARGIN_PX, y, (w - (2 * MARGIN_PX)), m_FontText, COLOR_TEXT_DISABLED, DT_WORDBREAK))
  y = (y + GAP_PX)
  'Check boxes.
  If Kind = COPYERR_TARGETEXISTS Then
    chkKind.Caption = "Do the same for every existing file in this job"
    m_HasAll = False
  Else
    chkKind.Caption = ("Do the same for all " & KindNoun(Kind) & " errors in this job")
    chkAll.Caption = "Do the same for all errors in this job"
  End If
  chkKind.Enabled = True
  chkAll.Enabled = True
  chkKind.Move (MARGIN_PX * pX), (y * pY), ((w - (2 * MARGIN_PX)) * pX), (CHECK_H_PX * pY)
  y = (y + CHECK_H_PX + 4)
  chkAll.Visible = m_HasAll
  If m_HasAll Then
    chkAll.Move (MARGIN_PX * pX), (y * pY), ((w - (2 * MARGIN_PX)) * pX), (CHECK_H_PX * pY)
    y = (y + CHECK_H_PX + 4)
  End If
  'Which answers the boxes go with: those of Overwrite, Ignore and Skip that this error has.
  t = ""
  If Has(COPYANSWER_OVERWRITE) Then t = "Overwrite"
  If Has(COPYANSWER_IGNORE) Then t = (t & IIf(Len(t) > 0, " or ", "") & "Ignore")
  If Has(COPYANSWER_SKIPFILE) Then t = (t & IIf(Len(t) > 0, " or ", "") & SkipCaption(Kind))
  If m_HasAll Then t = ("The check boxes count when you click " & t & ".") Else t = ("The check box counts when you click " & t & ".")
  If Has(COPYANSWER_RETRY) Then t = (t & " Retry and Cancel job answer only this error.") Else t = (t & " Cancel job ends the job.")
  y = (y + PaintText(t, (MARGIN_PX + 26), y, (w - (2 * MARGIN_PX) - 26), m_FontText, COLOR_TEXT_DISABLED, DT_WORDBREAK))
  y = (y + GAP_PX + 6)
  'The answers that fit, in a row: Retry, Overwrite, Ignore, Skip, Cancel job (red, last).
  cmdSkip.Caption = SkipCaption(Kind)
  Set btn(0) = cmdRetry
  Set btn(1) = cmdOverwrite
  Set btn(2) = cmdIgnore
  Set btn(3) = cmdSkip
  Set btn(4) = cmdCancel
  'A control's Visible reads False until the form is shown: keep the choice in vis().
  n = 0
  For i = 0 To 4
    vis(i) = Has(Choose((i + 1), COPYANSWER_RETRY, COPYANSWER_OVERWRITE, COPYANSWER_IGNORE, COPYANSWER_SKIPFILE, COPYANSWER_CANCELJOB))
    btn(i).Visible = vis(i)
    If vis(i) Then n = (n + 1)
  Next
  If n > 0 Then
    bw = (((w - (2 * MARGIN_PX)) - ((n - 1) * GAP_PX)) \ n)
    x = MARGIN_PX
    For i = 0 To 4
      If vis(i) Then
        btn(i).Move (x * pX), (y * pY), (bw * pX), (BUTTON_H_PX * pY)
        x = (x + bw + GAP_PX)
      End If
    Next
  End If
  y = (y + BUTTON_H_PX + MARGIN_PX)
  Me.Width = ((Me.Width - Me.ScaleWidth) + (w * pX))
  Me.Height = ((Me.Height - Me.ScaleHeight) + (y * pY))
  Me.Refresh
End Sub

'Draws Text at (X, Y) in pixels, at most Width wide; returns its height in pixels. With DT_CALCRECT it only
'measures.
Private Function PaintText(Text As String, ByVal X As Long, ByVal Y As Long, ByVal Width As Long, Font As StdFont, ByVal Color As Long, ByVal Flags As Long) As Long
  Dim r As ER_RECT, f As IFont, hOld As Long
  r.Left = X
  r.Top = Y
  r.Right = (X + Width)
  r.Bottom = (Y + 1000)
  Set f = Font
  hOld = ER_SelectObject(Me.hDC, f.hFont)
  Call ER_SetTextColor(Me.hDC, Color)
  If (Flags And DT_CALCRECT) = 0 Then
    'Measure first (word-wrapped text), then draw.
    Call ER_DrawTextW(Me.hDC, StrPtr(Text), Len(Text), r, (Flags Or DT_NOPREFIX Or DT_CALCRECT))
    If (Flags And DT_PATH_ELLIPSIS) <> 0 Then r.Right = (X + Width)
    Call ER_DrawTextW(Me.hDC, StrPtr(Text), Len(Text), r, (Flags Or DT_NOPREFIX))
  Else
    Call ER_DrawTextW(Me.hDC, StrPtr(Text), Len(Text), r, (Flags Or DT_NOPREFIX))
  End If
  If hOld <> 0 Then Call ER_SelectObject(Me.hDC, hOld)
  PaintText = (r.Bottom - r.Top)
End Function

Private Function NewFont(ByVal Size As Single, ByVal Bold As Boolean) As StdFont
  Set NewFont = New StdFont
  NewFont.Name = "Consolas"
  NewFont.Size = Size
  NewFont.Bold = Bold
End Function

'The program's icon (the EXE's first icon) in the title bar.
Private Sub SetIcon()
  Dim h As Long
  h = ER_LoadImage(App.hInstance, 1, IMAGE_ICON, 16, 16, 0)
  If h <> 0 Then Call ER_SendMessage(Me.hWnd, WM_SETICON, 0, h)
End Sub

Private Function Has(ByVal Answer As Long) As Boolean
  Has = ((m_Allowed And AnswerBit(Answer)) <> 0)
End Function

'A whole number of bytes, with the user's thousands separator.
Private Function Num(ByVal Raw As Currency) As String
  Num = Format$((Raw * 10000@), "#,##0")
End Function

Private Function Heading(ByVal Kind As Long) As String
  Select Case Kind
    Case COPYERR_OPENSOURCE: Heading = "The source file could not be opened."
    Case COPYERR_READ: Heading = "The source file could not be read."
    Case COPYERR_CREATETARGET: Heading = "The target file could not be created."
    Case COPYERR_WRITE: Heading = "The target file could not be written."
    Case COPYERR_TIMESTAMPS: Heading = "The timestamps could not be set."
    Case COPYERR_ATTRIBUTES: Heading = "The attributes could not be set."
    Case COPYERR_TARGETEXISTS: Heading = "The target file exists already."
    Case COPYERR_DELETE: Heading = "The source could not be deleted."
    Case COPYERR_LISTFOLDER: Heading = "The folder could not be read."
    Case COPYERR_CREATEFOLDER: Heading = "The target folder could not be created."
    Case COPYERR_VERIFY: Heading = "The copy differs from the source."
    Case Else: Heading = KindText(Kind)
  End Select
End Function

Private Function SkipCaption(ByVal Kind As Long) As String
  If (Kind = COPYERR_LISTFOLDER) Or (Kind = COPYERR_CREATEFOLDER) Then SkipCaption = "Skip folder" Else SkipCaption = "Skip file"
End Function

Private Function Explain(ByVal Kind As Long) As String
  Select Case Kind
    Case COPYERR_OPENSOURCE: Explain = "Retry when the program that uses the file has let go of it. Skip file goes on with the next file."
    Case COPYERR_READ: Explain = "Ignore keeps the part read before the bad spot and goes on with the next file. Skip file deletes the part already copied."
    Case COPYERR_CREATETARGET: Explain = "Retry after fixing the target (rights, a file in use, the drive). Skip file goes on with the next file."
    Case COPYERR_WRITE: Explain = "Retry after making room on the target drive. Skip file deletes the part already copied."
    Case COPYERR_TIMESTAMPS: Explain = "The data is copied. Ignore keeps the copy with its own times."
    Case COPYERR_ATTRIBUTES: Explain = "The data is copied. Ignore keeps the copy with plain attributes."
    Case COPYERR_TARGETEXISTS: Explain = "Overwrite replaces it with the source. Skip file keeps it and goes on with the next file."
    Case COPYERR_DELETE: Explain = "The copy is made. Ignore leaves the source where it is."
    Case COPYERR_LISTFOLDER: Explain = "Skip folder leaves out everything in it (its target folder stays empty) and goes on."
    Case COPYERR_CREATEFOLDER: Explain = "Retry after fixing the target. Skip folder leaves out everything in it."
    Case COPYERR_VERIFY: Explain = "The copy was read back and does not match what was read from the source (the place is red in the copy window). Retry copies the file again. Ignore keeps the copy as it is. Skip file deletes the copy."
  End Select
End Function

'Does the answer take the check boxes? Ignore, Skip and Overwrite do; Retry and Cancel job answer only this
'error.
Private Function TakesChecks(ByVal Answer As Long) As Boolean
  TakesChecks = ((Answer = COPYANSWER_IGNORE) Or (Answer = COPYANSWER_SKIPFILE) Or (Answer = COPYANSWER_OVERWRITE))
End Function

Private Sub Answered(ByVal Answer As Long)
  If TakesChecks(Answer) Then
    If chkKind.Value = vbChecked Then SetKindAnswer m_Kind, Answer
    If m_HasAll And (chkAll.Value = vbChecked) Then SetAllAnswer Answer
  End If
  m_Answer = Answer
  tmrStop.Enabled = False
  Me.Hide
End Sub

Private Sub cmdRetry_Click()
  Answered COPYANSWER_RETRY
End Sub

Private Sub cmdOverwrite_Click()
  Answered COPYANSWER_OVERWRITE
End Sub

Private Sub cmdIgnore_Click()
  Answered COPYANSWER_IGNORE
End Sub

Private Sub cmdSkip_Click()
  Answered COPYANSWER_SKIPFILE
End Sub

Private Sub cmdCancel_Click()
  Answered COPYANSWER_CANCELJOB
End Sub

'Retry and Cancel job don't take the check boxes: dimmed while the mouse is on them.
'Each button's own state: going straight from one to the other, the enter may come before the leave.
Private Sub cmdRetry_HoverChanged(ByVal Hovering As Boolean)
  m_HoverRetry = Hovering
  DimChecks
End Sub

Private Sub cmdCancel_HoverChanged(ByVal Hovering As Boolean)
  m_HoverCancel = Hovering
  DimChecks
End Sub

Private Sub DimChecks()
  chkKind.Enabled = Not (m_HoverRetry Or m_HoverCancel)
  chkAll.Enabled = Not (m_HoverRetry Or m_HoverCancel)
End Sub

'The job is being stopped: the answer that ends the file quickest, without the check boxes.
Private Sub tmrStop_Timer()
  If RunStop = False Then Exit Sub
  tmrStop.Enabled = False
  If Has(COPYANSWER_IGNORE) Then m_Answer = COPYANSWER_IGNORE Else m_Answer = COPYANSWER_SKIPFILE
  Me.Hide
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If UnloadMode = vbFormControlMenu Then Cancel = 1
End Sub
