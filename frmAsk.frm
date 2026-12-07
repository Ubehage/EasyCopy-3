VERSION 5.00
Begin VB.Form frmAsk
   AutoRedraw      =   -1  'True
   BackColor       =   &H00202020&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "EasyCopy3"
   ClientHeight    =   2700
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   7200
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2700
   ScaleWidth      =   7200
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin EasyCopy3.Button cmdYes
      Height          =   600
      Left            =   210
      TabIndex        =   0
      Top             =   1890
      Width           =   3300
      _ExtentX        =   5821
      _ExtentY        =   1058
      Caption         =   "Yes"
      ButtonStyle     =   1
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin EasyCopy3.Button cmdNo
      Height          =   600
      Left            =   3690
      TabIndex        =   1
      Top             =   1890
      Width           =   3300
      _ExtentX        =   5821
      _ExtentY        =   1058
      Caption         =   "Cancel"
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
End
Attribute VB_Name = "frmAsk"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'A question with two answers in the look of the error dialog (frmError): a heading with a square in the
'warning color, a text, and two buttons. The first button is red when it is the risky answer. Used for
'warnings such as "delete the source even after errors" (D4). Closing the window counts as the second
'button.

Private Type AK_RECT
  Left As Long
  Top As Long
  Right As Long
  Bottom As Long
End Type

Private Const DT_WORDBREAK As Long = &H10
Private Const DT_NOPREFIX As Long = &H800
Private Const DT_CALCRECT As Long = &H400
Private Const TRANSPARENT_BK As Long = 1
Private Const WM_SETICON As Long = &H80
Private Const IMAGE_ICON As Long = 1
Private Const MARGIN_PX As Long = 14
Private Const GAP_PX As Long = 12
Private Const BUTTON_H_PX As Long = 40
Private Const WIDTH_PX As Long = 480

Private Declare Function AK_DrawTextW Lib "user32" Alias "DrawTextW" (ByVal hDC As Long, ByVal lpStr As Long, ByVal nCount As Long, lpRect As AK_RECT, ByVal wFormat As Long) As Long
Private Declare Function AK_SelectObject Lib "gdi32" Alias "SelectObject" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function AK_SetTextColor Lib "gdi32" Alias "SetTextColor" (ByVal hDC As Long, ByVal crColor As Long) As Long
Private Declare Function AK_SetBkMode Lib "gdi32" Alias "SetBkMode" (ByVal hDC As Long, ByVal nBkMode As Long) As Long
Private Declare Function AK_LoadImage Lib "user32" Alias "LoadImageW" (ByVal hInst As Long, ByVal lpsz As Long, ByVal uType As Long, ByVal cxDesired As Long, ByVal cyDesired As Long, ByVal fuLoad As Long) As Long
Private Declare Function AK_SendMessage Lib "user32" Alias "SendMessageW" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Dim m_Yes As Boolean
Dim m_NoIsEasy As Boolean

'True when the first button was clicked.
Friend Property Get Answer() As Boolean
  Answer = m_Yes
End Property

'NoIsEasy: the second button is green, has the focus (Enter answers it) and Esc answers it too, for questions where
'the second answer is the easy way out (T3.3: "Don't save" when the main window closes).
Friend Sub Setup(Title As String, Heading As String, Text As String, YesCaption As String, NoCaption As String, ByVal YesIsRisky As Boolean, Optional ByVal NoIsEasy As Boolean = False)
  Dim pX As Long, pY As Long, y As Long, w As Long, bw As Long, h As Long
  Dim fHead As StdFont, fText As StdFont
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  m_Yes = False
  m_NoIsEasy = NoIsEasy
  Me.KeyPreview = NoIsEasy
  If NoIsEasy Then
    cmdNo.TabIndex = 0
    cmdYes.TabIndex = 1
  End If
  Me.Caption = Title
  h = AK_LoadImage(App.hInstance, 1, IMAGE_ICON, 16, 16, 0)
  If h <> 0 Then Call AK_SendMessage(Me.hWnd, WM_SETICON, 0, h)
  Set fHead = New StdFont
  fHead.Name = "Consolas"
  fHead.Size = 10
  fHead.Bold = True
  Set fText = New StdFont
  fText.Name = "Consolas"
  fText.Size = 9
  w = WIDTH_PX
  Me.Width = ((Me.Width - Me.ScaleWidth) + (w * pX))
  Me.Height = ((Me.Height - Me.ScaleHeight) + (500 * pY))
  Me.Cls
  Call AK_SetBkMode(Me.hDC, TRANSPARENT_BK)
  Me.Line ((MARGIN_PX * pX), (19 * pY))-((24 * pX) - pX, (29 * pY) - pY), IIf(YesIsRisky, COLOR_RED, COLOR_YELLOW), BF
  y = MARGIN_PX
  y = (y + PaintText(Heading, 32, y, (w - 32 - MARGIN_PX), fHead, COLOR_TEXT))
  y = (y + GAP_PX)
  y = (y + PaintText(Text, MARGIN_PX, y, (w - (2 * MARGIN_PX)), fText, COLOR_TEXT))
  y = (y + GAP_PX + 6)
  cmdYes.Caption = YesCaption
  cmdNo.Caption = NoCaption
  If YesIsRisky Then cmdYes.ButtonStyle = bsRed Else cmdYes.ButtonStyle = bsNormalDark
  'The easy answer is green (Design.md: green = safe), so it shows which button Enter presses.
  If NoIsEasy Then cmdNo.ButtonStyle = bsGreen Else cmdNo.ButtonStyle = bsNormalDark
  bw = (((w - (2 * MARGIN_PX)) - GAP_PX) \ 2)
  cmdYes.Move (MARGIN_PX * pX), (y * pY), (bw * pX), (BUTTON_H_PX * pY)
  cmdNo.Move ((MARGIN_PX + bw + GAP_PX) * pX), (y * pY), (bw * pX), (BUTTON_H_PX * pY)
  y = (y + BUTTON_H_PX + MARGIN_PX)
  Me.Height = ((Me.Height - Me.ScaleHeight) + (y * pY))
  Me.Refresh
End Sub

'Draws word-wrapped text at (X, Y) in pixels; returns its height.
Private Function PaintText(Text As String, ByVal X As Long, ByVal Y As Long, ByVal Width As Long, Font As StdFont, ByVal Color As Long) As Long
  Dim r As AK_RECT, f As IFont, hOld As Long
  r.Left = X
  r.Top = Y
  r.Right = (X + Width)
  r.Bottom = (Y + 1000)
  Set f = Font
  hOld = AK_SelectObject(Me.hDC, f.hFont)
  Call AK_SetTextColor(Me.hDC, Color)
  Call AK_DrawTextW(Me.hDC, StrPtr(Text), Len(Text), r, (DT_WORDBREAK Or DT_NOPREFIX Or DT_CALCRECT))
  Call AK_DrawTextW(Me.hDC, StrPtr(Text), Len(Text), r, (DT_WORDBREAK Or DT_NOPREFIX))
  If hOld <> 0 Then Call AK_SelectObject(Me.hDC, hOld)
  PaintText = (r.Bottom - r.Top)
End Function

Private Sub cmdYes_Click()
  m_Yes = True
  Me.Hide
End Sub

Private Sub cmdNo_Click()
  m_Yes = False
  Me.Hide
End Sub

Private Sub Form_Activate()
  On Error Resume Next
  If m_NoIsEasy Then cmdNo.SetFocus
  On Error GoTo 0
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
  If m_NoIsEasy And (KeyCode = vbKeyEscape) Then
    KeyCode = 0
    cmdNo_Click
  End If
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If UnloadMode = vbFormControlMenu Then
    'The close button: the safe answer.
    Cancel = 1
    m_Yes = False
    Me.Hide
  End If
End Sub
