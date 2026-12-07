Attribute VB_Name = "modCount"
Option Explicit

'Counts the size of a folder for the main window's source list ("counting..."), a little at a time so the
'window stays responsive: CountStart, then CountStep from a timer until it returns True. One count at a
'time. Only folder listings are read (FindFirstFileW), never a file; folder links are not followed (as
'the copy, modRun).

Private Const INVALID_HANDLE_VALUE As Long = -1
Private Const FILE_ATTRIBUTE_DIRECTORY As Long = &H10
Private Const FILE_ATTRIBUTE_REPARSE_POINT As Long = &H400

Private Type CN_FILETIME
  Low As Long
  High As Long
End Type

Private Type CN_FINDDATA          'WIN32_FIND_DATAW
  Attributes As Long
  Created As CN_FILETIME
  Accessed As CN_FILETIME
  Written As CN_FILETIME
  SizeHigh As Long
  SizeLow As Long
  Reserved0 As Long
  Reserved1 As Long
  FileName(0 To 519) As Byte
  AltName(0 To 27) As Byte
End Type

Private Declare Function CN_FindFirstFileW Lib "kernel32" Alias "FindFirstFileW" (ByVal lpFileName As Long, lpFindFileData As CN_FINDDATA) As Long
Private Declare Function CN_FindNextFileW Lib "kernel32" Alias "FindNextFileW" (ByVal hFindFile As Long, lpFindFileData As CN_FINDDATA) As Long
Private Declare Function CN_FindClose Lib "kernel32" Alias "FindClose" (ByVal hFindFile As Long) As Long
Private Declare Function CN_GetTickCount Lib "kernel32" Alias "GetTickCount" () As Long

Dim m_Folders As Collection   'folders still to list
Dim m_Subfolders As Boolean
Dim m_Total As Double         'bytes
Dim m_Files As Long
Dim m_hFind As Long           'a folder being listed, or 0
Dim m_Folder As String        'that folder

Public Sub CountStart(Path As String, ByVal Subfolders As Boolean)
  CountStop
  Set m_Folders = New Collection
  m_Folders.Add Path
  m_Subfolders = Subfolders
  m_Total = 0
  m_Files = 0
End Sub

Public Sub CountStop()
  If m_hFind <> 0 Then Call CN_FindClose(m_hFind)
  m_hFind = 0
  Set m_Folders = Nothing
End Sub

'Counts for at most Milliseconds. True when the count is complete (CountBytes, CountFiles).
Public Function CountStep(ByVal Milliseconds As Long) As Boolean
  Dim t As Long, d As CN_FINDDATA, s As String, p As Long, ok As Boolean
  If m_Folders Is Nothing Then
    CountStep = True
    Exit Function
  End If
  t = CN_GetTickCount()
  Do
    If m_hFind = 0 Then
      If m_Folders.Count = 0 Then
        Set m_Folders = Nothing
        CountStep = True
        Exit Function
      End If
      m_Folder = m_Folders(1)
      m_Folders.Remove 1
      s = Folder(m_Folder)
      m_hFind = CN_FindFirstFileW(StrPtr(LongPath(s & "*")), d)
      If m_hFind = INVALID_HANDLE_VALUE Then
        m_hFind = 0
        ok = False
      Else
        ok = True
      End If
    Else
      ok = (CN_FindNextFileW(m_hFind, d) <> 0)
      If ok = False Then
        Call CN_FindClose(m_hFind)
        m_hFind = 0
      End If
    End If
    If ok Then
      s = d.FileName
      p = InStr(s, vbNullChar)
      If p > 0 Then s = Left$(s, (p - 1))
      If (d.Attributes And FILE_ATTRIBUTE_DIRECTORY) <> 0 Then
        If m_Subfolders And (s <> ".") And (s <> "..") And ((d.Attributes And FILE_ATTRIBUTE_REPARSE_POINT) = 0) Then m_Folders.Add (Folder(m_Folder) & s)
      Else
        m_Files = (m_Files + 1)
        m_Total = (m_Total + (CDbl(d.SizeHigh) * 4294967296#) + ULong(d.SizeLow))
      End If
    End If
  Loop While Abs(CN_GetTickCount() - t) < Milliseconds
End Function

Public Function CountBytes() As Double
  CountBytes = m_Total
End Function

Public Function CountFiles() As Long
  CountFiles = m_Files
End Function

Private Function Folder(Path As String) As String
  If Right$(Path, 1) = "\" Then Folder = Path Else Folder = (Path & "\")
End Function

Private Function ULong(ByVal Value As Long) As Double
  If Value < 0 Then ULong = (CDbl(Value) + 4294967296#) Else ULong = Value
End Function
