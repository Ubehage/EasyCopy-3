VERSION 5.00
Begin VB.UserControl ListView
   AutoRedraw      =   0   'False
   BackColor       =   &H00202020&
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4800
   ScaleHeight     =   3600
   ScaleWidth      =   4800
   Begin VB.Timer tmrTrack
      Enabled         =   0   'False
      Interval        =   30
      Left            =   0
      Top             =   0
   End
   Begin EasyCopy3.ScrollBar sbV
      Height          =   3000
      Left            =   4500
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   330
      Visible         =   0   'False
      Width           =   255
      _ExtentX        =   450
      _ExtentY        =   5292
   End
   Begin EasyCopy3.ScrollBar sbH
      Height          =   255
      Left            =   0
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   3330
      Visible         =   0   'False
      Width           =   4500
      _ExtentX        =   7938
      _ExtentY        =   450
      Orientation     =   1
   End
End
Attribute VB_Name = "ListView"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'An owner-drawn list view, report view only (EasyCopy3 T1.2; Design.md, section 5).
'  - Virtual: the program keeps the data. The control asks for each visible cell with GetCell, so it costs
'    the same with 10 rows or 100,000. After the data has changed, the program calls Refresh.
'  - Columns with a header: a click raises ColumnClick (the program sorts and sets SortColumn and
'    SortAscending, which draw the arrow); dragging a column's right edge resizes it (ColumnResized).
'  - An icon in the first column from an image list (ImageList; the shell's small icons, SHGetFileInfoW).
'  - Single or multiple selection (MultiSelect) as Windows' list view: click, Ctrl+click, Shift+click,
'    arrow keys, Page Up/Down, Home, End (with Shift: a range, with Ctrl: only the focus moves),
'    Ctrl+Space, Ctrl+A. SelectionChanged after each change made by the user.
'  - A selection rectangle (MultiSelect): a drag that starts on an empty place (below the last row, or to
'    the right of the last column) selects every row it touches; with Ctrl it turns them over, with Shift
'    it adds them. The list scrolls while the cursor is beyond its edge.
'  - ItemDblClick, ItemRightClick (a right click on an unselected row selects it first), KeyDown for the
'    keys the list does not use (Delete, Enter, ...).
'  - Text is Unicode (DrawTextW) and cut with "..." (in the middle for a column of paths: PathColumn).
'  - Scrolling with the own ScrollBar control; the mouse wheel through Wheel, called by the parent.
'Needs ScrollBar.ctl, modDraw.bas, modMouse.bas, IMouseClient.cls and the palette constants (modMain.bas).
'The scroll bars are written "EasyCopy3.ScrollBar" above: a project of another name changes that word.

Implements IMouseClient

Public Enum ListView_Align
  lvaLeft = 0
  lvaRight = 1
End Enum

Public Event GetCell(ByVal Row As Long, ByVal Column As Long, Text As String, Icon As Long)
Public Event ColumnClick(ByVal Column As Long)
Public Event ColumnResized(ByVal Column As Long)
Public Event SelectionChanged()
Public Event ItemDblClick(ByVal Row As Long)
Public Event ItemRightClick(ByVal Row As Long, ByVal ScreenX As Long, ByVal ScreenY As Long)
Public Event KeyDown(KeyCode As Integer, Shift As Integer)

Private Const HEADER_HEIGHT As Long = 22   'pixels
Private Const ROW_HEIGHT As Long = 20
Private Const BAR_SIZE As Long = 17             'scroll bar thickness
Private Const CELL_PAD As Long = 5
Private Const MARK_SIZE As Long = 5        'the green square of a selected row
Private Const MARK_GUTTER As Long = 6      'room for it before the first column's content
Private Const ICON_SIZE As Long = 16
Private Const MIN_COLUMN As Long = 24
Private Const EDGE_GRAB As Long = 4        'pixels either side of a column's edge that start a resize

Private Const MODE_NONE As Long = 0
Private Const MODE_HEADER As Long = 1      'a column header is pressed
Private Const MODE_RESIZE As Long = 2      'a column's edge is dragged
Private Const MODE_RIGHT As Long = 3       'the right button is down on the rows
Private Const MODE_MARQUEE As Long = 4     'the left button is down on an empty place: a selection rectangle

Private Const MARQUEE_ALPHA As Long = 48   'the rectangle's fill: green, 48 of 255 over the rows
Private Const SCROLL_MS As Long = 60       'while the cursor is beyond the list's edge: a scroll step this often

Private Const DT_RIGHT As Long = &H2
Private Const DT_VCENTER As Long = &H4
Private Const DT_SINGLELINE As Long = &H20
Private Const DT_CALCRECT As Long = &H400
Private Const DT_NOPREFIX As Long = &H800
Private Const DT_PATH_ELLIPSIS As Long = &H4000
Private Const DT_END_ELLIPSIS As Long = &H8000&
Private Const ILD_TRANSPARENT As Long = &H1
Private Const VK_SHIFT As Long = &H10
Private Const VK_CONTROL As Long = &H11
Private Const SM_CXDOUBLECLK As Long = 36
Private Const SM_CYDOUBLECLK As Long = 37
Private Const SM_CXDRAG As Long = 68
Private Const SM_CYDRAG As Long = 69

Private Const PROPNAME_MULTISELECT As String = "MultiSelect"
Private Const PROPNAME_EMPTYTEXT As String = "EmptyText"

Private Type LV_RECT
  Left As Long
  Top As Long
  Right As Long
  Bottom As Long
End Type

Private Type LV_POINT
  X As Long
  Y As Long
End Type

Private Declare Function LV_DrawTextW Lib "user32" Alias "DrawTextW" (ByVal hDC As Long, ByVal lpStr As Long, ByVal nCount As Long, lpRect As LV_RECT, ByVal wFormat As Long) As Long
Private Declare Function LV_SelectObject Lib "gdi32" Alias "SelectObject" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function LV_SetTextColor Lib "gdi32" Alias "SetTextColor" (ByVal hDC As Long, ByVal crColor As Long) As Long
Private Declare Function LV_SetBkMode Lib "gdi32" Alias "SetBkMode" (ByVal hDC As Long, ByVal nBkMode As Long) As Long
Private Declare Function LV_IntersectClipRect Lib "gdi32" Alias "IntersectClipRect" (ByVal hDC As Long, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long) As Long
Private Declare Function LV_SelectClipRgn Lib "gdi32" Alias "SelectClipRgn" (ByVal hDC As Long, ByVal hRgn As Long) As Long
Private Declare Function LV_ImageList_Draw Lib "comctl32" Alias "ImageList_Draw" (ByVal himl As Long, ByVal i As Long, ByVal hdcDst As Long, ByVal X As Long, ByVal Y As Long, ByVal fStyle As Long) As Long
Private Declare Function LV_GetKeyState Lib "user32" Alias "GetKeyState" (ByVal nVirtKey As Long) As Integer
Private Declare Function LV_GetCursorPos Lib "user32" Alias "GetCursorPos" (lpPoint As LV_POINT) As Long
Private Declare Function LV_ScreenToClient Lib "user32" Alias "ScreenToClient" (ByVal hWnd As Long, lpPoint As LV_POINT) As Long
Private Declare Function LV_ClientToScreen Lib "user32" Alias "ClientToScreen" (ByVal hWnd As Long, lpPoint As LV_POINT) As Long
Private Declare Function LV_GetTickCount Lib "kernel32" Alias "GetTickCount" () As Long
Private Declare Function LV_GetDoubleClickTime Lib "user32" Alias "GetDoubleClickTime" () As Long
Private Declare Function LV_GetSystemMetrics Lib "user32" Alias "GetSystemMetrics" (ByVal nIndex As Long) As Long
Private Declare Function LV_CreateCompatibleDC Lib "gdi32" Alias "CreateCompatibleDC" (ByVal hDC As Long) As Long
Private Declare Function LV_CreateCompatibleBitmap Lib "gdi32" Alias "CreateCompatibleBitmap" (ByVal hDC As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
Private Declare Function LV_DeleteDC Lib "gdi32" Alias "DeleteDC" (ByVal hDC As Long) As Long
Private Declare Function LV_DeleteObject Lib "gdi32" Alias "DeleteObject" (ByVal hObject As Long) As Long
Private Declare Function LV_SetPixelV Lib "gdi32" Alias "SetPixelV" (ByVal hDC As Long, ByVal X As Long, ByVal Y As Long, ByVal crColor As Long) As Long
'BlendFunction is a BLENDFUNCTION in a Long: the constant alpha in the third byte.
Private Declare Function LV_AlphaBlend Lib "msimg32" Alias "AlphaBlend" (ByVal hdcDest As Long, ByVal xDest As Long, ByVal yDest As Long, ByVal wDest As Long, ByVal hDest As Long, ByVal hdcSrc As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal wSrc As Long, ByVal hSrc As Long, ByVal BlendFunction As Long) As Long

Dim m_Buffer As DRAW_BUFFER
Dim m_MouseModule As Boolean
Dim m_Font As StdFont
Dim m_HeadFont As StdFont

Dim m_RowCount As Long
Dim m_Sel() As Byte            '0 to m_RowCount - 1 (one element when there are no rows)
Dim m_SelCount As Long
Dim m_Focus As Long            'the row with the focus, -1 = none
Dim m_Anchor As Long           'where a Shift range starts, -1 = none
Dim m_Top As Long              'the first visible row
Dim m_ScrollX As Long          'pixels scrolled to the right
Dim m_MultiSelect As Boolean
Dim m_ImageList As Long
Dim m_EmptyText As String
Dim m_SortColumn As Long       '-1 = no arrow
Dim m_SortAscending As Boolean
Dim m_HasFocus As Boolean

Dim m_ColCount As Long
Dim m_ColCaption() As String
Dim m_ColWidth() As Long
Dim m_ColAlign() As Long
Dim m_ColPath() As Boolean

Dim m_HotRow As Long
Dim m_HotCol As Long
Dim m_Mode As Long
Dim m_PressCol As Long
Dim m_ResizeCol As Long
Dim m_ResizeX0 As Long
Dim m_ResizeW0 As Long
Dim m_RightRow As Long
Dim m_LastClickTime As Long
Dim m_LastClickRow As Long
Dim m_LastClickX As Long
Dim m_LastClickY As Long
Dim m_Updating As Boolean      'Layout is setting the scroll bars: their events are ignored

'The selection rectangle (MODE_MARQUEE). Its corners are in list pixels: X from the first column's left
'edge, Y from the first row's top, so they stay put when the list scrolls.
Dim m_MqOn As Boolean          'the cursor has moved far enough: the rectangle is shown
Dim m_MqDownX As Long          'where the button went down (client pixels)
Dim m_MqDownY As Long
Dim m_MqX0 As Long             'the corner where it started
Dim m_MqY0 As Long
Dim m_MqX1 As Long             'the corner at the cursor
Dim m_MqY1 As Long
Dim m_MqToggle As Boolean      'Ctrl: the rows it touches are turned over
Dim m_Sel0() As Byte           'the selection when it started
Dim m_MqScrollTime As Long     'the last scroll step (GetTickCount)

'The layout in pixels (Layout). Right and Bottom are exclusive.
Dim m_W As Long
Dim m_H As Long
Dim m_ListLeft As Long
Dim m_ListTop As Long
Dim m_ListRight As Long
Dim m_ListBottom As Long
Dim m_VisibleRows As Long      'whole rows that fit
Dim m_TotalWidth As Long
Dim m_ShowV As Boolean
Dim m_ShowH As Boolean

'--- Columns ---

Public Sub AddColumn(Caption As String, ByVal WidthPixels As Long, Optional ByVal Align As ListView_Align = lvaLeft, Optional ByVal PathColumn As Boolean = False)
  ReDim Preserve m_ColCaption(0 To m_ColCount)
  ReDim Preserve m_ColWidth(0 To m_ColCount)
  ReDim Preserve m_ColAlign(0 To m_ColCount)
  ReDim Preserve m_ColPath(0 To m_ColCount)
  m_ColCaption(m_ColCount) = Caption
  If WidthPixels < MIN_COLUMN Then WidthPixels = MIN_COLUMN
  m_ColWidth(m_ColCount) = WidthPixels
  m_ColAlign(m_ColCount) = Align
  m_ColPath(m_ColCount) = PathColumn
  m_ColCount = (m_ColCount + 1)
  Refresh
End Sub

Public Sub ClearColumns()
  m_ColCount = 0
  Erase m_ColCaption
  Erase m_ColWidth
  Erase m_ColAlign
  Erase m_ColPath
  m_ScrollX = 0
  Refresh
End Sub

Public Property Get ColumnCount() As Long
  ColumnCount = m_ColCount
End Property

Public Property Get ColumnWidth(ByVal Column As Long) As Long
  If (Column < 0) Or (Column >= m_ColCount) Then Exit Property
  ColumnWidth = m_ColWidth(Column)
End Property

Public Property Let ColumnWidth(ByVal Column As Long, ByVal WidthPixels As Long)
  If (Column < 0) Or (Column >= m_ColCount) Then Exit Property
  If WidthPixels < MIN_COLUMN Then WidthPixels = MIN_COLUMN
  m_ColWidth(Column) = WidthPixels
  Refresh
End Property

Public Property Get ColumnCaption(ByVal Column As Long) As String
  If (Column < 0) Or (Column >= m_ColCount) Then Exit Property
  ColumnCaption = m_ColCaption(Column)
End Property

Public Property Let ColumnCaption(ByVal Column As Long, Caption As String)
  If (Column < 0) Or (Column >= m_ColCount) Then Exit Property
  m_ColCaption(Column) = Caption
  Refresh
End Property

Public Property Get SortColumn() As Long
  SortColumn = m_SortColumn
End Property

Public Property Let SortColumn(ByVal Column As Long)
  m_SortColumn = Column
  Refresh
End Property

Public Property Get SortAscending() As Boolean
  SortAscending = m_SortAscending
End Property

Public Property Let SortAscending(ByVal Ascending As Boolean)
  m_SortAscending = Ascending
  Refresh
End Property

'--- Rows and selection ---

Public Property Get RowCount() As Long
  RowCount = m_RowCount
End Property

'A new number of rows. Rows that remain keep their selection; the program calls Refresh when it has
'changed what the rows show.
Public Property Let RowCount(ByVal Rows As Long)
  Dim i As Long
  If Rows < 0 Then Rows = 0
  If Rows = m_RowCount Then Exit Property
  If Rows = 0 Then
    ReDim m_Sel(0 To 0)
  Else
    ReDim Preserve m_Sel(0 To (Rows - 1))
  End If
  If Rows < m_RowCount Then
    m_SelCount = 0
    For i = 0 To (Rows - 1)
      If m_Sel(i) <> 0 Then m_SelCount = (m_SelCount + 1)
    Next
  End If
  m_RowCount = Rows
  If m_Focus >= Rows Then m_Focus = (Rows - 1)
  If m_Anchor >= Rows Then m_Anchor = (Rows - 1)
  If m_HotRow >= Rows Then m_HotRow = -1
  Refresh
End Property

Public Property Get Selected(ByVal Row As Long) As Boolean
  If (Row < 0) Or (Row >= m_RowCount) Then Exit Property
  Selected = (m_Sel(Row) <> 0)
End Property

Public Property Let Selected(ByVal Row As Long, ByVal Value As Boolean)
  If (Row < 0) Or (Row >= m_RowCount) Then Exit Property
  SetSel Row, Value
  Refresh
End Property

Public Property Get SelectedCount() As Long
  SelectedCount = m_SelCount
End Property

'The first selected row after After (-1: from the start), or -1.
Public Function NextSelected(ByVal After As Long) As Long
  Dim i As Long
  NextSelected = -1
  If m_SelCount = 0 Then Exit Function
  For i = (After + 1) To (m_RowCount - 1)
    If m_Sel(i) <> 0 Then
      NextSelected = i
      Exit Function
    End If
  Next
End Function

Public Sub ClearSelection()
  ClearSel
  Refresh
End Sub

Public Sub SelectAll()
  SelectRange 0, (m_RowCount - 1)
  Refresh
End Sub

Public Property Get FocusRow() As Long
  FocusRow = m_Focus
End Property

Public Property Let FocusRow(ByVal Row As Long)
  If Row >= m_RowCount Then Row = (m_RowCount - 1)
  If Row < -1 Then Row = -1
  m_Focus = Row
  m_Anchor = Row
  Refresh
End Property

Public Property Get TopRow() As Long
  TopRow = m_Top
End Property

Public Property Let TopRow(ByVal Row As Long)
  m_Top = Row
  Refresh
End Property

'Pixels the columns are scrolled to the right.
Public Property Get ScrollLeft() As Long
  ScrollLeft = m_ScrollX
End Property

Public Property Get VisibleRows() As Long
  Layout
  VisibleRows = m_VisibleRows
End Property

Public Sub EnsureVisible(ByVal Row As Long)
  If (Row < 0) Or (Row >= m_RowCount) Then Exit Sub
  Layout
  If Row < m_Top Then
    m_Top = Row
  ElseIf Row >= (m_Top + m_VisibleRows) Then
    m_Top = ((Row - m_VisibleRows) + 1)
  End If
  Refresh
End Sub

'The mouse wheel: Notches as modWindow gives them (positive = away from the user = up).
Public Sub Wheel(ByVal Notches As Double)
  If m_ShowV Then sbV.Wheel Notches
End Sub

Public Property Get MultiSelect() As Boolean
  MultiSelect = m_MultiSelect
End Property

Public Property Let MultiSelect(ByVal Value As Boolean)
  m_MultiSelect = Value
  UserControl.PropertyChanged PROPNAME_MULTISELECT
End Property

'An image list (HIMAGELIST) for the icons of the first column, e.g. the shell's small icons.
Public Property Get ImageList() As Long
  ImageList = m_ImageList
End Property

Public Property Let ImageList(ByVal hImageList As Long)
  m_ImageList = hImageList
  Refresh
End Property

'Shown in the middle while the list has no rows.
Public Property Get EmptyText() As String
  EmptyText = m_EmptyText
End Property

Public Property Let EmptyText(Text As String)
  m_EmptyText = Text
  UserControl.PropertyChanged PROPNAME_EMPTYTEXT
  Refresh
End Property

Private Sub SetSel(ByVal Row As Long, ByVal Value As Boolean)
  If Value Then
    If m_Sel(Row) = 0 Then
      m_Sel(Row) = 1
      m_SelCount = (m_SelCount + 1)
    End If
  ElseIf m_Sel(Row) <> 0 Then
    m_Sel(Row) = 0
    m_SelCount = (m_SelCount - 1)
  End If
End Sub

Private Sub ClearSel()
  If m_SelCount = 0 Then Exit Sub
  If m_RowCount = 0 Then
    ReDim m_Sel(0 To 0)
  Else
    ReDim m_Sel(0 To (m_RowCount - 1))
  End If
  m_SelCount = 0
End Sub

Private Sub SelectRange(ByVal FromRow As Long, ByVal ToRow As Long)
  Dim i As Long, t As Long
  If FromRow > ToRow Then
    t = FromRow
    FromRow = ToRow
    ToRow = t
  End If
  If FromRow < 0 Then FromRow = 0
  If ToRow >= m_RowCount Then ToRow = (m_RowCount - 1)
  For i = FromRow To ToRow
    If m_Sel(i) = 0 Then
      m_Sel(i) = 1
      m_SelCount = (m_SelCount + 1)
    End If
  Next
End Sub

'--- Layout ---

Private Sub Layout()
  Dim i As Long, k As Long, areaW As Long, areaH As Long, maxTop As Long, maxX As Long
  Dim pX As Long, pY As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  m_W = (UserControl.ScaleWidth \ pX)
  m_H = (UserControl.ScaleHeight \ pY)
  m_TotalWidth = 0
  For i = 0 To (m_ColCount - 1)
    m_TotalWidth = (m_TotalWidth + m_ColWidth(i))
  Next
  'Each scroll bar takes room and may make the other one necessary.
  m_ShowV = False
  m_ShowH = False
  For k = 1 To 3
    areaW = (m_W - 2)
    If m_ShowV Then areaW = (areaW - BAR_SIZE)
    areaH = ((m_H - 2) - HEADER_HEIGHT)
    If m_ShowH Then areaH = (areaH - BAR_SIZE)
    m_ShowH = (m_TotalWidth > areaW)
    m_ShowV = (m_RowCount > (areaH \ ROW_HEIGHT))
  Next
  areaW = (m_W - 2)
  If m_ShowV Then areaW = (areaW - BAR_SIZE)
  areaH = ((m_H - 2) - HEADER_HEIGHT)
  If m_ShowH Then areaH = (areaH - BAR_SIZE)
  If areaW < 1 Then areaW = 1
  If areaH < 1 Then areaH = 1
  m_ListLeft = 1
  m_ListTop = (1 + HEADER_HEIGHT)
  m_ListRight = (m_ListLeft + areaW)
  m_ListBottom = (m_ListTop + areaH)
  m_VisibleRows = (areaH \ ROW_HEIGHT)
  If m_VisibleRows < 1 Then m_VisibleRows = 1
  maxTop = (m_RowCount - m_VisibleRows)
  If maxTop < 0 Then maxTop = 0
  If m_Top > maxTop Then m_Top = maxTop
  If m_Top < 0 Then m_Top = 0
  maxX = (m_TotalWidth - areaW)
  If maxX < 0 Then maxX = 0
  If m_ScrollX > maxX Then m_ScrollX = maxX
  If m_ScrollX < 0 Then m_ScrollX = 0
  If UserControl.Ambient.UserMode = False Then Exit Sub
  m_Updating = True
  If m_ShowV Then
    MoveBar sbV, m_ListRight, m_ListTop, BAR_SIZE, areaH
    sbV.Max = maxTop
    sbV.LargeChange = m_VisibleRows
    sbV.Value = m_Top
  End If
  If sbV.Visible <> m_ShowV Then sbV.Visible = m_ShowV
  If m_ShowH Then
    MoveBar sbH, m_ListLeft, m_ListBottom, areaW, BAR_SIZE
    sbH.Max = maxX
    sbH.LargeChange = areaW
    sbH.SmallChange = 20
    sbH.Value = m_ScrollX
  End If
  If sbH.Visible <> m_ShowH Then sbH.Visible = m_ShowH
  m_Updating = False
End Sub

Private Sub MoveBar(Ctl As Object, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long)
  Dim pX As Long, pY As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  If (Ctl.Left <> (X * pX)) Or (Ctl.Top <> (Y * pY)) Or (Ctl.Width <> (W * pX)) Or (Ctl.Height <> (H * pY)) Then
    Ctl.Move (X * pX), (Y * pY), (W * pX), (H * pY)
  End If
End Sub

'--- Drawing ---

Public Sub Refresh()
  If DrawEnsure(m_Buffer, UserControl.hWnd, UserControl.ScaleWidth, UserControl.ScaleHeight, COLOR_BACKGROUND) = False Then Exit Sub
  Layout
  DrawClear m_Buffer, COLOR_BACKGROUND
  DrawRows
  If m_MqOn Then DrawMarquee
  DrawHeader
  If m_ShowV And m_ShowH Then FillPx m_ListRight, m_ListBottom, ((m_W - 2)), ((m_H - 2)), COLOR_CONTROLS
  If m_ShowV Then FillPx m_ListRight, 1, (m_W - 2), (m_ListTop - 1), COLOR_CONTROLS
  DrawFrame m_Buffer, 0, 0, (UserControl.ScaleWidth - Screen.TwipsPerPixelX), (UserControl.ScaleHeight - Screen.TwipsPerPixelY), COLOR_OUTLINE_LIGHT
  DrawPresent m_Buffer
End Sub

'A filled rectangle in pixels, inclusive.
Private Sub FillPx(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long)
  If (X2 < X1) Or (Y2 < Y1) Then Exit Sub
  DrawFill m_Buffer, (X1 * Screen.TwipsPerPixelX), (Y1 * Screen.TwipsPerPixelY), (X2 * Screen.TwipsPerPixelX), (Y2 * Screen.TwipsPerPixelY), Color
End Sub

'Text in the rectangle (pixels; Right and Bottom exclusive), one line, centered in height.
Private Sub CellText(Text As String, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long, ByVal Flags As Long, Font As StdFont)
  Dim r As LV_RECT, f As IFont, hOld As Long
  If (X2 <= X1) Or (Len(Text) = 0) Then Exit Sub
  r.Left = X1
  r.Top = Y1
  r.Right = X2
  r.Bottom = Y2
  Set f = Font
  hOld = LV_SelectObject(m_Buffer.hDC, f.hFont)
  Call LV_SetBkMode(m_Buffer.hDC, 1)
  Call LV_SetTextColor(m_Buffer.hDC, Color)
  Call LV_DrawTextW(m_Buffer.hDC, StrPtr(Text), Len(Text), r, (Flags Or DT_SINGLELINE Or DT_VCENTER Or DT_NOPREFIX))
  Call LV_SelectObject(m_Buffer.hDC, hOld)
End Sub

'The width of a header caption in pixels.
Private Function CaptionWidth(Text As String) As Long
  Dim r As LV_RECT, f As IFont, hOld As Long
  If Len(Text) = 0 Then Exit Function
  Set f = m_HeadFont
  hOld = LV_SelectObject(m_Buffer.hDC, f.hFont)
  Call LV_DrawTextW(m_Buffer.hDC, StrPtr(Text), Len(Text), r, (DT_CALCRECT Or DT_SINGLELINE Or DT_NOPREFIX))
  Call LV_SelectObject(m_Buffer.hDC, hOld)
  CaptionWidth = (r.Right - r.Left)
End Function

Private Sub DrawRows()
  Dim i As Long, r As Long, c As Long, y As Long, y2 As Long, x As Long, cx2 As Long, tx As Long
  Dim t As String, ic As Long, back As Long, fore As Long, fl As Long, isSel As Boolean
  If m_RowCount = 0 Then
    CellText m_EmptyText, m_ListLeft, m_ListTop, m_ListRight, m_ListBottom, COLOR_TEXT_DISABLED, &H1, m_Font
    Exit Sub
  End If
  Call LV_IntersectClipRect(m_Buffer.hDC, m_ListLeft, m_ListTop, m_ListRight, m_ListBottom)
  For i = 0 To m_VisibleRows
    r = (m_Top + i)
    If r >= m_RowCount Then Exit For
    y = (m_ListTop + (i * ROW_HEIGHT))
    y2 = ((y + ROW_HEIGHT) - 1)
    isSel = (m_Sel(r) <> 0)
    'As the approved mock-up (and the popup menu): a selected row is a hover band with a small green
    'square at the left (a dimmer green while the list has no focus); the row under the cursor is a
    'fainter band.
    back = -1
    If isSel Then
      back = COLOR_BUTTON_HOVER
    ElseIf r = m_HotRow Then
      back = COLOR_CONTROLS
    End If
    If back <> -1 Then FillPx m_ListLeft, y, (m_ListRight - 1), y2, back
    If isSel Then fore = COLOR_TEXT_HOVER Else fore = COLOR_TEXT
    x = (m_ListLeft - m_ScrollX)
    For c = 0 To (m_ColCount - 1)
      cx2 = ((x + m_ColWidth(c)) - 1)
      If (cx2 >= m_ListLeft) And (x < m_ListRight) Then
        t = ""
        ic = -1
        RaiseEvent GetCell(r, c, t, ic)
        tx = (x + CELL_PAD)
        If c = 0 Then tx = (tx + MARK_GUTTER)
        If (c = 0) And (m_ImageList <> 0) Then
          If ic >= 0 Then Call LV_ImageList_Draw(m_ImageList, ic, m_Buffer.hDC, tx, (y + ((ROW_HEIGHT - ICON_SIZE) \ 2)), ILD_TRANSPARENT)
          tx = ((tx + ICON_SIZE) + 4)
        End If
        If m_ColPath(c) Then fl = DT_PATH_ELLIPSIS Else fl = DT_END_ELLIPSIS
        If m_ColAlign(c) = lvaRight Then fl = (fl Or DT_RIGHT)
        CellText t, tx, y, ((cx2 - CELL_PAD) + 1), (y2 + 1), fore, fl, m_Font
      End If
      x = (cx2 + 1)
      If x >= m_ListRight Then Exit For
    Next
    If isSel Then
      If m_HasFocus Then fl = COLOR_GREEN Else fl = COLOR_GREEN_DISABLED
      FillPx (m_ListLeft + 3), (y + ((ROW_HEIGHT - MARK_SIZE) \ 2)), ((m_ListLeft + 3) + (MARK_SIZE - 1)), ((y + ((ROW_HEIGHT - MARK_SIZE) \ 2)) + (MARK_SIZE - 1)), fl
    End If
    If (r = m_Focus) And m_HasFocus Then
      DrawFrame m_Buffer, (m_ListLeft * Screen.TwipsPerPixelX), (y * Screen.TwipsPerPixelY), ((m_ListRight - 1) * Screen.TwipsPerPixelX), (y2 * Screen.TwipsPerPixelY), COLOR_OUTLINE_LIGHT
    End If
  Next
  Call LV_SelectClipRgn(m_Buffer.hDC, 0)
End Sub

'The selection rectangle: a faint green fill over the rows and a green frame, cut at the list's edges.
Private Sub DrawMarquee()
  Dim x1 As Long, y1 As Long, x2 As Long, y2 As Long, fx1 As Long, fy1 As Long, fx2 As Long, fy2 As Long
  Dim hSrc As Long, hBmp As Long, hOld As Long
  'Client pixels, inclusive.
  x1 = ((m_ListLeft - m_ScrollX) + IIf(m_MqX0 < m_MqX1, m_MqX0, m_MqX1))
  x2 = ((m_ListLeft - m_ScrollX) + IIf(m_MqX0 < m_MqX1, m_MqX1, m_MqX0))
  y1 = ((m_ListTop - (m_Top * ROW_HEIGHT)) + IIf(m_MqY0 < m_MqY1, m_MqY0, m_MqY1))
  y2 = ((m_ListTop - (m_Top * ROW_HEIGHT)) + IIf(m_MqY0 < m_MqY1, m_MqY1, m_MqY0))
  fx1 = x1
  fy1 = y1
  fx2 = x2
  fy2 = y2
  If fx1 < m_ListLeft Then fx1 = m_ListLeft
  If fy1 < m_ListTop Then fy1 = m_ListTop
  If fx2 > (m_ListRight - 1) Then fx2 = (m_ListRight - 1)
  If fy2 > (m_ListBottom - 1) Then fy2 = (m_ListBottom - 1)
  If (fx2 < fx1) Or (fy2 < fy1) Then Exit Sub
  hSrc = LV_CreateCompatibleDC(m_Buffer.hDC)
  If hSrc <> 0 Then
    hBmp = LV_CreateCompatibleBitmap(m_Buffer.hDC, 1, 1)
    If hBmp <> 0 Then
      hOld = LV_SelectObject(hSrc, hBmp)
      Call LV_SetPixelV(hSrc, 0, 0, COLOR_GREEN)
      Call LV_AlphaBlend(m_Buffer.hDC, fx1, fy1, ((fx2 - fx1) + 1), ((fy2 - fy1) + 1), hSrc, 0, 0, 1, 1, (MARQUEE_ALPHA * &H10000))
      Call LV_SelectObject(hSrc, hOld)
      Call LV_DeleteObject(hBmp)
    End If
    Call LV_DeleteDC(hSrc)
  End If
  Call LV_IntersectClipRect(m_Buffer.hDC, m_ListLeft, m_ListTop, m_ListRight, m_ListBottom)
  DrawFrame m_Buffer, (x1 * Screen.TwipsPerPixelX), (y1 * Screen.TwipsPerPixelY), (x2 * Screen.TwipsPerPixelX), (y2 * Screen.TwipsPerPixelY), COLOR_GREEN
  Call LV_SelectClipRgn(m_Buffer.hDC, 0)
End Sub

Private Sub DrawHeader()
  Dim c As Long, x As Long, cx2 As Long, back As Long, fl As Long, rx As Long, s As Long, i As Long, ay As Long
  Dim lx As Long, ax As Long
  Call LV_IntersectClipRect(m_Buffer.hDC, m_ListLeft, 1, m_ListRight, m_ListTop)
  FillPx m_ListLeft, 1, (m_ListRight - 1), (m_ListTop - 2), COLOR_CONTROLS
  x = (m_ListLeft - m_ScrollX)
  For c = 0 To (m_ColCount - 1)
    cx2 = ((x + m_ColWidth(c)) - 1)
    If (cx2 >= m_ListLeft) And (x < m_ListRight) Then
      back = -1
      If (m_Mode = MODE_HEADER) And (c = m_PressCol) Then
        back = COLOR_BUTTON_PRESSED
      ElseIf (m_Mode = MODE_NONE) And (c = m_HotCol) Then
        back = COLOR_BUTTON_HOVER
      End If
      If back <> -1 Then FillPx x, 1, (cx2 - 1), (m_ListTop - 2), back
      lx = (x + CELL_PAD)
      If c = 0 Then lx = (lx + MARK_GUTTER)
      rx = ((cx2 - CELL_PAD) + 1)
      If c = m_SortColumn Then
        'The sort arrow, as the approved mock-up: a small triangle right after the caption (point up for
        'ascending); at the column's right edge when the caption fills the column or is right-aligned.
        ax = ((lx + CaptionWidth(m_ColCaption(c))) + 6)
        If (m_ColAlign(c) = lvaRight) Or ((ax + 7) > rx) Then
          ax = (rx - 7)
          rx = (ax - 5)
        End If
        s = 4
        ay = (((1 + m_ListTop) \ 2) - 2)
        For i = 0 To (s - 1)
          If m_SortAscending Then
            FillPx ((ax + 3) - i), (ay + i), ((ax + 3) + i), (ay + i), COLOR_TEXT
          Else
            FillPx ((ax + 3) - i), (((ay + s) - 1) - i), ((ax + 3) + i), (((ay + s) - 1) - i), COLOR_TEXT
          End If
        Next
      End If
      If m_ColAlign(c) = lvaRight Then fl = (DT_END_ELLIPSIS Or DT_RIGHT) Else fl = DT_END_ELLIPSIS
      CellText m_ColCaption(c), lx, 1, rx, (m_ListTop - 1), COLOR_TEXT, fl, m_HeadFont
      FillPx cx2, 3, cx2, (m_ListTop - 4), COLOR_OUTLINE_LIGHT
    End If
    x = (cx2 + 1)
  Next
  FillPx m_ListLeft, (m_ListTop - 1), (m_ListRight - 1), (m_ListTop - 1), COLOR_OUTLINE_LIGHT
  Call LV_SelectClipRgn(m_Buffer.hDC, 0)
End Sub

'--- Hit tests (pixels) ---

Private Function InHeader(ByVal X As Long, ByVal Y As Long) As Boolean
  InHeader = ((Y >= 1) And (Y < m_ListTop) And (X >= m_ListLeft) And (X < m_ListRight))
End Function

Private Function InRows(ByVal X As Long, ByVal Y As Long) As Boolean
  InRows = ((Y >= m_ListTop) And (Y < m_ListBottom) And (X >= m_ListLeft) And (X < m_ListRight))
End Function

Private Function ColumnAt(ByVal X As Long) As Long
  Dim c As Long, xx As Long
  ColumnAt = -1
  xx = (m_ListLeft - m_ScrollX)
  For c = 0 To (m_ColCount - 1)
    If (X >= xx) And (X < (xx + m_ColWidth(c))) Then
      ColumnAt = c
      Exit Function
    End If
    xx = (xx + m_ColWidth(c))
  Next
End Function

'The column whose right edge is within EDGE_GRAB pixels of X, or -1.
Private Function EdgeAt(ByVal X As Long) As Long
  Dim c As Long, e As Long
  EdgeAt = -1
  e = (m_ListLeft - m_ScrollX)
  For c = 0 To (m_ColCount - 1)
    e = (e + m_ColWidth(c))
    If Abs(X - (e - 1)) <= EDGE_GRAB Then
      EdgeAt = c
      Exit Function
    End If
  Next
End Function

'The row at Y, or -1 below the last row.
Private Function RowAt(ByVal Y As Long) As Long
  Dim r As Long
  r = (m_Top + ((Y - m_ListTop) \ ROW_HEIGHT))
  If (r < 0) Or (r >= m_RowCount) Then r = -1
  RowAt = r
End Function

'--- The mouse ---

Private Function KeyIsDown(ByVal VirtKey As Long) As Boolean
  KeyIsDown = ((LV_GetKeyState(VirtKey) And &H8000) <> 0)
End Function

Private Sub TakeFocus()
  On Error Resume Next
  UserControl.SetFocus
  On Error GoTo 0
End Sub

'Milliseconds since an earlier GetTickCount, safe when the count wraps.
Private Function TicksSince(ByVal Earlier As Long) As Double
  Dim d As Double
  d = (CDbl(LV_GetTickCount()) - CDbl(Earlier))
  If d < 0 Then d = (d + 4294967296#)
  TicksSince = d
End Function

Private Sub HandleDown(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
  Dim c As Long, r As Long, dbl As Boolean
  TakeFocus
  Layout
  If InHeader(X, Y) Then
    If MouseButton <> mcbLeft Then Exit Sub
    c = EdgeAt(X)
    If c >= 0 Then
      m_Mode = MODE_RESIZE
      m_ResizeCol = c
      m_ResizeX0 = CursorX()
      m_ResizeW0 = m_ColWidth(c)
      tmrTrack.Enabled = True
      Exit Sub
    End If
    c = ColumnAt(X)
    If c >= 0 Then
      m_Mode = MODE_HEADER
      m_PressCol = c
      Refresh
    End If
    Exit Sub
  End If
  If InRows(X, Y) = False Then Exit Sub
  r = RowAt(Y)
  If (MouseButton = mcbLeft) And (r >= 0) And (((X - m_ListLeft) + m_ScrollX) >= m_TotalWidth) Then r = -1   'right of the last column: an empty place
  If (MouseButton = mcbLeft) And (r < 0) Then
    m_LastClickRow = -1
    ClickRow -1, KeyIsDown(VK_SHIFT), KeyIsDown(VK_CONTROL)
    If m_MultiSelect And (m_RowCount > 0) Then StartMarquee X, Y
    Exit Sub
  End If
  If MouseButton = mcbLeft Then
    dbl =((r >= 0) And (r = m_LastClickRow) And (TicksSince(m_LastClickTime) <= LV_GetDoubleClickTime()))
    If dbl Then dbl = ((Abs(X - m_LastClickX) <= LV_GetSystemMetrics(SM_CXDOUBLECLK)) And (Abs(Y - m_LastClickY) <= LV_GetSystemMetrics(SM_CYDOUBLECLK)))
    ClickRow r, KeyIsDown(VK_SHIFT), KeyIsDown(VK_CONTROL)
    If dbl Then
      m_LastClickRow = -1
      RaiseEvent ItemDblClick(r)
    Else
      m_LastClickRow = r
      m_LastClickTime = LV_GetTickCount()
      m_LastClickX = X
      m_LastClickY = Y
    End If
  Else
    'A right click on an unselected row selects only that row first, as Windows does.
    If r >= 0 Then
      If m_Sel(r) = 0 Then
        ClearSel
        SetSel r, True
        m_Focus = r
        m_Anchor = r
        Refresh
        RaiseEvent SelectionChanged
      End If
    End If
    m_Mode = MODE_RIGHT
    m_RightRow = r
  End If
End Sub

Private Sub ClickRow(ByVal Row As Long, ByVal ShiftDown As Boolean, ByVal CtrlDown As Boolean)
  If Row < 0 Then
    'Below the last row: a plain click clears the selection.
    If (ShiftDown = False) And (CtrlDown = False) And (m_SelCount > 0) Then
      ClearSel
      Refresh
      RaiseEvent SelectionChanged
    End If
    Exit Sub
  End If
  If m_MultiSelect = False Then
    ClearSel
    SetSel Row, True
    m_Anchor = Row
  ElseIf ShiftDown Then
    If CtrlDown = False Then ClearSel
    If m_Anchor < 0 Then m_Anchor = Row
    SelectRange m_Anchor, Row
  ElseIf CtrlDown Then
    SetSel Row, (m_Sel(Row) = 0)
    m_Anchor = Row
  Else
    ClearSel
    SetSel Row, True
    m_Anchor = Row
  End If
  m_Focus = Row
  EnsureVisible Row
  RaiseEvent SelectionChanged
End Sub

'--- The selection rectangle ---

'The left button went down on an empty place (X, Y: client pixels). The rectangle shows once the cursor
'has moved as far as Windows' drag distance; a plain click has already cleared the selection (ClickRow).
Private Sub StartMarquee(ByVal X As Long, ByVal Y As Long)
  m_Mode = MODE_MARQUEE
  m_MqOn = False
  m_MqDownX = X
  m_MqDownY = Y
  m_MqToggle = KeyIsDown(VK_CONTROL)
  m_MqX0 = ((ClampX(X) - m_ListLeft) + m_ScrollX)
  m_MqY0 = ((ClampY(Y) - m_ListTop) + (m_Top * ROW_HEIGHT))
  m_MqX1 = m_MqX0
  m_MqY1 = m_MqY0
  m_Sel0 = m_Sel
  m_MqScrollTime = LV_GetTickCount()
  tmrTrack.Enabled = True
End Sub

Private Function ClampX(ByVal X As Long) As Long
  If X < m_ListLeft Then X = m_ListLeft
  If X > (m_ListRight - 1) Then X = (m_ListRight - 1)
  ClampX = X
End Function

Private Function ClampY(ByVal Y As Long) As Long
  If Y < m_ListTop Then Y = m_ListTop
  If Y > (m_ListBottom - 1) Then Y = (m_ListBottom - 1)
  ClampY = Y
End Function

'Follows the cursor (read directly: modMouse reports no moves outside the control), scrolls while it is
'beyond the list's edge, and selects the rows the rectangle touches.
Private Sub TrackMarquee(ByVal MayScroll As Boolean)
  Dim p As LV_POINT, d As Long, changed As Boolean
  Call LV_GetCursorPos(p)
  Call LV_ScreenToClient(UserControl.hWnd, p)
  Layout
  If m_MqOn = False Then
    If (Abs(p.X - m_MqDownX) <= LV_GetSystemMetrics(SM_CXDRAG)) And (Abs(p.Y - m_MqDownY) <= LV_GetSystemMetrics(SM_CYDRAG)) Then Exit Sub
    m_MqOn = True
    m_HotRow = -1
  End If
  If MayScroll And (TicksSince(m_MqScrollTime) >= SCROLL_MS) Then
    'Further beyond the edge: faster.
    If p.Y < m_ListTop Then
      d = (1 + ((m_ListTop - p.Y) \ ROW_HEIGHT))
      m_Top = (m_Top - d)
    ElseIf p.Y >= m_ListBottom Then
      d = (1 + ((p.Y - m_ListBottom) \ ROW_HEIGHT))
      m_Top = (m_Top + d)
    End If
    If p.X < m_ListLeft Then
      m_ScrollX = (m_ScrollX - (20 + (m_ListLeft - p.X)))
    ElseIf p.X >= m_ListRight Then
      m_ScrollX = (m_ScrollX + (20 + (p.X - m_ListRight)))
    End If
    m_MqScrollTime = LV_GetTickCount()
    Layout
  End If
  m_MqX1 = ((ClampX(p.X) - m_ListLeft) + m_ScrollX)
  m_MqY1 = ((ClampY(p.Y) - m_ListTop) + (m_Top * ROW_HEIGHT))
  changed = MarqueeSelect()
  Refresh
  If changed Then RaiseEvent SelectionChanged
End Sub

'The selection: as it was when the drag started, with the rows the rectangle touches selected (Ctrl:
'turned over). A row counts when the rectangle reaches into its height and its columns. True when the
'selection changed.
Private Function MarqueeSelect() As Boolean
  Dim i As Long, r1 As Long, r2 As Long, b As Byte, v As Byte, n0 As Long
  r1 = (IIf(m_MqY0 < m_MqY1, m_MqY0, m_MqY1) \ ROW_HEIGHT)
  r2 = (IIf(m_MqY0 < m_MqY1, m_MqY1, m_MqY0) \ ROW_HEIGHT)
  If IIf(m_MqX0 < m_MqX1, m_MqX0, m_MqX1) >= m_TotalWidth Then r2 = -1   'only right of the columns: no row
  n0 = (UBound(m_Sel0) + 1)
  For i = 0 To (m_RowCount - 1)
    b = 0
    If i < n0 Then b = m_Sel0(i)
    v = b
    If (i >= r1) And (i <= r2) Then
      If m_MqToggle Then v = (1 - b) Else v = 1
    End If
    If m_Sel(i) <> v Then
      m_Sel(i) = v
      If v <> 0 Then m_SelCount = (m_SelCount + 1) Else m_SelCount = (m_SelCount - 1)
      MarqueeSelect = True
    End If
  Next
End Function

Private Sub EndMarquee()
  If m_MqOn Then TrackMarquee False
  m_MqOn = False
  Erase m_Sel0
  Refresh
End Sub

Private Sub HandleMove(ByVal X As Long, ByVal Y As Long)
  Dim r As Long, c As Long, changed As Boolean, ptr As Integer
  If m_Mode = MODE_MARQUEE Then
    TrackMarquee True
    Exit Sub
  End If
  If m_Mode = MODE_RESIZE Then
    ResizeTo CursorX()
    Exit Sub
  End If
  If m_Mode <> MODE_NONE Then Exit Sub
  Layout
  r = -1
  c = -1
  ptr = vbDefault
  If InRows(X, Y) Then
    r = RowAt(Y)
  ElseIf InHeader(X, Y) Then
    If EdgeAt(X) >= 0 Then ptr = vbSizeWE Else c = ColumnAt(X)
  End If
  If UserControl.MousePointer <> ptr Then UserControl.MousePointer = ptr
  If r <> m_HotRow Then
    m_HotRow = r
    changed = True
  End If
  If c <> m_HotCol Then
    m_HotCol = c
    changed = True
  End If
  If changed Then Refresh
End Sub

Private Sub ResizeTo(ByVal X As Long)
  Dim w As Long
  w = (m_ResizeW0 + (X - m_ResizeX0))
  If w < MIN_COLUMN Then w = MIN_COLUMN
  If w <> m_ColWidth(m_ResizeCol) Then
    m_ColWidth(m_ResizeCol) = w
    Refresh
  End If
End Sub

Private Sub HandleUp(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
  Dim m As Long, p As LV_POINT
  m = m_Mode
  m_Mode = MODE_NONE
  tmrTrack.Enabled = False
  Select Case m
    Case MODE_RESIZE
      ResizeTo CursorX()
      UserControl.MousePointer = vbDefault
      Refresh
      RaiseEvent ColumnResized(m_ResizeCol)
    Case MODE_MARQUEE
      EndMarquee
    Case MODE_HEADER
      Refresh
      If InHeader(X, Y) And (ColumnAt(X) = m_PressCol) Then RaiseEvent ColumnClick(m_PressCol)
    Case MODE_RIGHT
      If MouseButton = mcbRight Then
        p.X = X
        p.Y = Y
        Call LV_ClientToScreen(UserControl.hWnd, p)
        RaiseEvent ItemRightClick(m_RightRow, p.X, p.Y)
      End If
  End Select
End Sub

'The cursor's X in the control, read directly. A resize takes every position from here, also outside the
'control (modMouse reports moves only inside, and its X may differ from the cursor's by a pixel).
Private Function CursorX() As Long
  Dim p As LV_POINT
  Call LV_GetCursorPos(p)
  Call LV_ScreenToClient(UserControl.hWnd, p)
  CursorX = p.X
End Function

'While a column's edge or the selection rectangle is dragged.
Private Sub tmrTrack_Timer()
  If m_Mode = MODE_MARQUEE Then
    TrackMarquee True
    Exit Sub
  End If
  If m_Mode <> MODE_RESIZE Then
    tmrTrack.Enabled = False
    Exit Sub
  End If
  ResizeTo CursorX()
End Sub

Private Sub IMouseClient_MouseEnter()
End Sub

Private Sub IMouseClient_MouseExit()
  If (m_Mode = MODE_RESIZE) Or (m_Mode = MODE_MARQUEE) Then Exit Sub
  If UserControl.MousePointer <> vbDefault Then UserControl.MousePointer = vbDefault
  If (m_HotRow <> -1) Or (m_HotCol <> -1) Then
    m_HotRow = -1
    m_HotCol = -1
    Refresh
  End If
End Sub

Private Sub IMouseClient_MouseMove(ByVal X As Long, ByVal Y As Long)
  HandleMove X, Y
End Sub

Private Sub IMouseClient_MouseDown(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
  HandleDown MouseButton, X, Y
End Sub

Private Sub IMouseClient_MouseUp(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
  HandleUp MouseButton, X, Y
End Sub

Private Sub IMouseClient_Click()
End Sub

Private Sub RegisterMouse()
  If m_MouseModule = True Then Exit Sub
  If UserControl.Ambient.UserMode = False Then Exit Sub
  m_MouseModule = MouseRegister(UserControl.hWnd, Me)
End Sub

'--- Own mouse handling, used when modMouse is not available (IDE) ---

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
  If m_MouseModule Then Exit Sub
  If Button = vbLeftButton Then
    HandleDown mcbLeft, (X \ Screen.TwipsPerPixelX), (Y \ Screen.TwipsPerPixelY)
  ElseIf Button = vbRightButton Then
    HandleDown mcbRight, (X \ Screen.TwipsPerPixelX), (Y \ Screen.TwipsPerPixelY)
  End If
End Sub

Private Sub UserControl_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
  If m_MouseModule Then Exit Sub
  HandleMove (X \ Screen.TwipsPerPixelX), (Y \ Screen.TwipsPerPixelY)
End Sub

Private Sub UserControl_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
  If m_MouseModule Then Exit Sub
  If Button = vbLeftButton Then
    HandleUp mcbLeft, (X \ Screen.TwipsPerPixelX), (Y \ Screen.TwipsPerPixelY)
  ElseIf Button = vbRightButton Then
    HandleUp mcbRight, (X \ Screen.TwipsPerPixelX), (Y \ Screen.TwipsPerPixelY)
  End If
End Sub

'--- The keyboard ---

Private Sub UserControl_KeyDown(KeyCode As Integer, Shift As Integer)
  HandleKey KeyCode, Shift
End Sub

'The scroll bars take the focus when they are shown (a UserControl with constituents that can have the
'focus cannot have it itself): they pass every key here first and never use one themselves.
Private Sub sbV_KeyDown(KeyCode As Integer, Shift As Integer)
  HandleKey KeyCode, Shift
  KeyCode = 0
End Sub

Private Sub sbH_KeyDown(KeyCode As Integer, Shift As Integer)
  HandleKey KeyCode, Shift
  KeyCode = 0
End Sub

Private Sub HandleKey(KeyCode As Integer, Shift As Integer)
  Dim f As Long, nf As Long, shiftDown As Boolean, ctrlDown As Boolean
  If KeyCode = 0 Then Exit Sub
  shiftDown = ((Shift And vbShiftMask) <> 0)
  ctrlDown = ((Shift And vbCtrlMask) <> 0)
  If (KeyCode = vbKeyLeft) Or (KeyCode = vbKeyRight) Then
    'As Windows' list view: left and right scroll the columns.
    If KeyCode = vbKeyLeft Then m_ScrollX = (m_ScrollX - 20) Else m_ScrollX = (m_ScrollX + 20)
    KeyCode = 0
    Refresh
    Exit Sub
  End If
  If m_RowCount = 0 Then
    RaiseEvent KeyDown(KeyCode, Shift)
    Exit Sub
  End If
  Layout
  f = m_Focus
  Select Case KeyCode
    Case vbKeyUp: nf = (f - 1)
    Case vbKeyDown: nf = (f + 1)
    Case vbKeyPageUp: nf = (f - (m_VisibleRows - 1))
    Case vbKeyPageDown: nf = (f + (m_VisibleRows - 1))
    Case vbKeyHome: nf = 0
    Case vbKeyEnd: nf = (m_RowCount - 1)
    Case vbKeySpace
      If f >= 0 Then
        If ctrlDown And m_MultiSelect Then
          SetSel f, (m_Sel(f) = 0)
        Else
          ClearSel
          SetSel f, True
        End If
        m_Anchor = f
        KeyCode = 0
        Refresh
        RaiseEvent SelectionChanged
      End If
      Exit Sub
    Case vbKeyA
      If ctrlDown And m_MultiSelect Then
        SelectRange 0, (m_RowCount - 1)
        KeyCode = 0
        Refresh
        RaiseEvent SelectionChanged
        Exit Sub
      End If
      RaiseEvent KeyDown(KeyCode, Shift)
      Exit Sub
    Case Else
      RaiseEvent KeyDown(KeyCode, Shift)
      Exit Sub
  End Select
  KeyCode = 0
  If f < 0 Then nf = 0
  If nf < 0 Then nf = 0
  If nf >= m_RowCount Then nf = (m_RowCount - 1)
  If ctrlDown And (shiftDown = False) And m_MultiSelect Then
    'Ctrl moves only the focus.
    m_Focus = nf
    EnsureVisible nf
    Exit Sub
  End If
  If shiftDown And m_MultiSelect Then
    If ctrlDown = False Then ClearSel
    If m_Anchor < 0 Then m_Anchor = nf
    SelectRange m_Anchor, nf
  Else
    ClearSel
    SetSel nf, True
    m_Anchor = nf
  End If
  m_Focus = nf
  EnsureVisible nf
  RaiseEvent SelectionChanged
End Sub

'--- The scroll bars ---

Private Sub sbV_Change()
  If m_Updating Then Exit Sub
  m_Top = sbV.Value
  Refresh
End Sub

Private Sub sbV_Scroll()
  sbV_Change
End Sub

Private Sub sbH_Change()
  If m_Updating Then Exit Sub
  m_ScrollX = sbH.Value
  Refresh
End Sub

Private Sub sbH_Scroll()
  sbH_Change
End Sub

'--- The control ---

'The control's window (e.g. to accept dropped files).
Public Property Get hWnd() As Long
  hWnd = UserControl.hWnd
End Property

Private Sub UserControl_Initialize()
  Set m_Font = New StdFont
  m_Font.Name = "Consolas"
  m_Font.Size = 9
  Set m_HeadFont = New StdFont
  m_HeadFont.Name = "Consolas"
  m_HeadFont.Size = 9
  m_HeadFont.Bold = False
  ReDim m_Sel(0 To 0)
  m_Focus = -1
  m_Anchor = -1
  m_HotRow = -1
  m_HotCol = -1
  m_SortColumn = -1
  m_SortAscending = True
  m_LastClickRow = -1
End Sub

Private Sub UserControl_InitProperties()
  m_MultiSelect = True
  m_EmptyText = ""
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
  m_MultiSelect = PropBag.ReadProperty(PROPNAME_MULTISELECT, True)
  m_EmptyText = PropBag.ReadProperty(PROPNAME_EMPTYTEXT, "")
  RegisterMouse
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
  PropBag.WriteProperty PROPNAME_MULTISELECT, m_MultiSelect, True
  PropBag.WriteProperty PROPNAME_EMPTYTEXT, m_EmptyText, ""
End Sub

Private Sub UserControl_EnterFocus()
  m_HasFocus = True
  Refresh
End Sub

Private Sub UserControl_ExitFocus()
  m_HasFocus = False
  Refresh
End Sub

Private Sub UserControl_Resize()
  Refresh
End Sub

Private Sub UserControl_Show()
  Refresh
End Sub

Private Sub UserControl_Paint()
  If DrawIsCurrent(m_Buffer, UserControl.ScaleWidth, UserControl.ScaleHeight) Then
    DrawPresent m_Buffer
  Else
    Refresh
  End If
End Sub

Private Sub UserControl_Terminate()
  tmrTrack.Enabled = False
  If m_MouseModule = True Then MouseUnregister UserControl.hWnd
  DrawFree m_Buffer
End Sub
