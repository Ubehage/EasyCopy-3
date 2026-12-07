Attribute VB_Name = "modShellUI"
Option Explicit

'Windows' own dialogs and icons for the main window, all Unicode: "Add folder..." and the target's "..."
'(SHBrowseForFolderW), "Add files..." (GetOpenFileNameW, several files), and the shell's small icons for the
'source list (SHGetFileInfoW). Icons are looked up by name and attributes only (SHGFI_USEFILEATTRIBUTES), so
'the source disk is never read for them.

Private Const BIF_RETURNONLYFSDIRS As Long = &H1
Private Const BIF_NEWDIALOGSTYLE As Long = &H40
Private Const MAX_PATH_W As Long = 32768

Private Const OFN_ALLOWMULTISELECT As Long = &H200
Private Const OFN_EXPLORER As Long = &H80000
Private Const OFN_FILEMUSTEXIST As Long = &H1000
Private Const OFN_HIDEREADONLY As Long = &H4
Private Const OFN_NOCHANGEDIR As Long = &H8
Private Const OFN_PATHMUSTEXIST As Long = &H800

Private Const SHGFI_SYSICONINDEX As Long = &H4000
Private Const SHGFI_SMALLICON As Long = &H1
Private Const SHGFI_USEFILEATTRIBUTES As Long = &H10
Private Const FILE_ATTRIBUTE_DIRECTORY As Long = &H10
Private Const FILE_ATTRIBUTE_NORMAL As Long = &H80

Private Type BROWSEINFOW
  hwndOwner As Long
  pidlRoot As Long
  pszDisplayName As Long
  lpszTitle As Long
  ulFlags As Long
  lpfn As Long
  lParam As Long
  iImage As Long
End Type

Private Type OPENFILENAMEW
  lStructSize As Long
  hwndOwner As Long
  hInstance As Long
  lpstrFilter As Long
  lpstrCustomFilter As Long
  nMaxCustFilter As Long
  nFilterIndex As Long
  lpstrFile As Long
  nMaxFile As Long
  lpstrFileTitle As Long
  nMaxFileTitle As Long
  lpstrInitialDir As Long
  lpstrTitle As Long
  Flags As Long
  nFileOffset As Integer
  nFileExtension As Integer
  lpstrDefExt As Long
  lCustData As Long
  lpfnHook As Long
  lpTemplateName As Long
End Type

Private Type SHFILEINFOW
  hIcon As Long
  iIcon As Long
  dwAttributes As Long
  szDisplayName(0 To 519) As Byte
  szTypeName(0 To 159) As Byte
End Type

Private Declare Function SU_SHBrowseForFolderW Lib "shell32" Alias "SHBrowseForFolderW" (lpbi As BROWSEINFOW) As Long
Private Declare Function SU_SHGetPathFromIDListW Lib "shell32" Alias "SHGetPathFromIDListW" (ByVal pidl As Long, ByVal pszPath As Long) As Long
Private Declare Sub SU_CoTaskMemFree Lib "ole32" Alias "CoTaskMemFree" (ByVal pv As Long)
Private Declare Function SU_GetOpenFileNameW Lib "comdlg32" Alias "GetOpenFileNameW" (ofn As OPENFILENAMEW) As Long
Private Declare Function SU_GetSaveFileNameW Lib "comdlg32" Alias "GetSaveFileNameW" (ofn As OPENFILENAMEW) As Long
Private Declare Function SU_SHGetFileInfoW Lib "shell32" Alias "SHGetFileInfoW" (ByVal pszPath As Long, ByVal dwFileAttributes As Long, psfi As SHFILEINFOW, ByVal cbFileInfo As Long, ByVal uFlags As Long) As Long

'Windows' folder dialog. Returns the folder, or "" when cancelled.
Public Function BrowseFolder(ByVal hWndOwner As Long, Title As String) As String
  Dim bi As BROWSEINFOW, pidl As Long, s As String, p As Long
  s = String$(MAX_PATH_W, vbNullChar)
  bi.hwndOwner = hWndOwner
  bi.lpszTitle = StrPtr(Title)
  bi.ulFlags = (BIF_RETURNONLYFSDIRS Or BIF_NEWDIALOGSTYLE)
  pidl = SU_SHBrowseForFolderW(bi)
  If pidl = 0 Then Exit Function
  If SU_SHGetPathFromIDListW(pidl, StrPtr(s)) <> 0 Then
    p = InStr(s, vbNullChar)
    If p > 0 Then BrowseFolder = Left$(s, (p - 1))
  End If
  Call SU_CoTaskMemFree(pidl)
End Function

'Windows' file dialog, several files. Returns the number chosen; Files(1 To n) are full paths.
Public Function BrowseFiles(ByVal hWndOwner As Long, Title As String, Files() As String) As Long
  Dim ofn As OPENFILENAMEW, buf As String, filter As String, parts() As String, n As Long, i As Long, dir As String
  buf = String$(MAX_PATH_W, vbNullChar)
  filter = ("All files" & vbNullChar & "*.*" & vbNullChar & vbNullChar)
  With ofn
    .lStructSize = LenB(ofn)
    .hwndOwner = hWndOwner
    .lpstrFilter = StrPtr(filter)
    .nFilterIndex = 1
    .lpstrFile = StrPtr(buf)
    .nMaxFile = MAX_PATH_W
    .lpstrTitle = StrPtr(Title)
    .Flags = (OFN_ALLOWMULTISELECT Or OFN_EXPLORER Or OFN_FILEMUSTEXIST Or OFN_HIDEREADONLY Or OFN_NOCHANGEDIR)
  End With
  If SU_GetOpenFileNameW(ofn) = 0 Then Exit Function
  'One file: its full path. Several: the folder, then each name; all ended by a zero, two at the end.
  i = InStr(buf, (vbNullChar & vbNullChar))
  If i = 0 Then Exit Function
  parts = Split(Left$(buf, (i - 1)), vbNullChar)
  If UBound(parts) = 0 Then
    ReDim Files(1 To 1)
    Files(1) = parts(0)
    BrowseFiles = 1
    Exit Function
  End If
  dir = parts(0)
  If Right$(dir, 1) <> "\" Then dir = (dir & "\")
  n = UBound(parts)
  ReDim Files(1 To n)
  For i = 1 To n
    Files(i) = (dir & parts(i))
  Next
  BrowseFiles = n
End Function

'Windows' "Save as" dialog, for a job's error log (owner, 2026-12-07). Current: the file now, or "" (then
'the dialog suggests DefaultName). An existing file may be chosen without a question: the log is added to
'its end. Returns the full path, or "" when cancelled.
Public Function BrowseSaveFile(ByVal hWndOwner As Long, Title As String, Current As String, DefaultName As String) As String
  Dim ofn As OPENFILENAMEW, buf As String, filter As String, ext As String, i As Long
  If Len(Current) > 0 Then buf = Current Else buf = DefaultName
  buf = (buf & String$((MAX_PATH_W - Len(buf)), vbNullChar))
  filter = ("Log files (*.log)" & vbNullChar & "*.log" & vbNullChar & "Text files (*.txt)" & vbNullChar & "*.txt" & vbNullChar & "All files" & vbNullChar & "*.*" & vbNullChar & vbNullChar)
  ext = "log"
  With ofn
    .lStructSize = LenB(ofn)
    .hwndOwner = hWndOwner
    .lpstrFilter = StrPtr(filter)
    .nFilterIndex = 1
    .lpstrFile = StrPtr(buf)
    .nMaxFile = MAX_PATH_W
    .lpstrTitle = StrPtr(Title)
    .lpstrDefExt = StrPtr(ext)
    .Flags = (OFN_EXPLORER Or OFN_PATHMUSTEXIST Or OFN_HIDEREADONLY Or OFN_NOCHANGEDIR)
  End With
  If SU_GetSaveFileNameW(ofn) = 0 Then Exit Function
  i = InStr(buf, vbNullChar)
  If i > 0 Then BrowseSaveFile = Left$(buf, (i - 1)) Else BrowseSaveFile = buf
End Function

'The shell's image list of small icons (shared by the system: never destroy it).
Public Function SmallIconList() As Long
  Dim fi As SHFILEINFOW
  SmallIconList = SU_SHGetFileInfoW(StrPtr("x"), FILE_ATTRIBUTE_NORMAL, fi, LenB(fi), (SHGFI_SYSICONINDEX Or SHGFI_SMALLICON Or SHGFI_USEFILEATTRIBUTES))
End Function

'A source's icon in that list: a folder's, or the one for the file's type (by its name only).
Public Function SmallIconIndex(Path As String, ByVal IsFolder As Boolean) As Long
  Dim fi As SHFILEINFOW, a As Long
  If IsFolder Then a = FILE_ATTRIBUTE_DIRECTORY Else a = FILE_ATTRIBUTE_NORMAL
  If SU_SHGetFileInfoW(StrPtr(Path), a, fi, LenB(fi), (SHGFI_SYSICONINDEX Or SHGFI_SMALLICON Or SHGFI_USEFILEATTRIBUTES)) <> 0 Then
    SmallIconIndex = fi.iIcon
  Else
    SmallIconIndex = -1
  End If
End Function
