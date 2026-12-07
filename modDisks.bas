Attribute VB_Name = "modDisks"
Option Explicit

'Which disks a job uses, for the queue (D9): two jobs may run at the same time only if they share no disk or
'device, as source or as target. A job's disks are a mask (a Long), so "shares a disk" is an And:
'  bits 0 to 22   physical disk 0 to 22 (IOCTL_VOLUME_GET_VOLUME_DISK_EXTENTS: a volume spanning several
'                 disks sets all of them)
'  bit 23         every physical disk from 23 up
'  bits 24 to 30  network paths, by server (its name hashed into 7 bits: two servers may share a bit, and
'                 their jobs then queue, which is safe)
'Anything that can't be mapped (a mapped drive the launcher can't see, a CD drive, a missing drive) counts
'as every disk (DISKS_ALL): it queues behind every job and every job queues behind it.

Public Const DISKS_ALL As Long = &H7FFFFFFF

Private Const DRIVE_REMOTE As Long = 4
Private Const OPEN_EXISTING As Long = 3
Private Const FILE_SHARE_READWRITE As Long = &H3
Private Const INVALID_HANDLE_VALUE As Long = -1
Private Const IOCTL_VOLUME_GET_VOLUME_DISK_EXTENTS As Long = &H560000
Private Const EXTENTS_BYTES As Long = 1032   'room for 42 extents of 24 bytes after the 8-byte head

Private Declare Function DK_GetVolumePathNameW Lib "kernel32" Alias "GetVolumePathNameW" (ByVal lpszFileName As Long, ByVal lpszVolumePathName As Long, ByVal cchBufferLength As Long) As Long
Private Declare Function DK_GetVolumeNameForVolumeMountPointW Lib "kernel32" Alias "GetVolumeNameForVolumeMountPointW" (ByVal lpszVolumeMountPoint As Long, ByVal lpszVolumeName As Long, ByVal cchBufferLength As Long) As Long
Private Declare Function DK_GetDriveTypeW Lib "kernel32" Alias "GetDriveTypeW" (ByVal lpRootPathName As Long) As Long
Private Declare Function DK_CreateFileW Lib "kernel32" Alias "CreateFileW" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function DK_DeviceIoControl Lib "kernel32" Alias "DeviceIoControl" (ByVal hDevice As Long, ByVal dwIoControlCode As Long, ByVal lpInBuffer As Long, ByVal nInBufferSize As Long, ByVal lpOutBuffer As Long, ByVal nOutBufferSize As Long, lpBytesReturned As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function DK_CloseHandle Lib "kernel32" Alias "CloseHandle" (ByVal hObject As Long) As Long
Private Declare Function DK_WNetGetConnectionW Lib "mpr" Alias "WNetGetConnectionW" (ByVal lpLocalName As Long, ByVal lpRemoteName As Long, lpnLength As Long) As Long

'The disks of the job in modJob (every source and every target).
Public Function JobDiskMask() As Long
  Dim i As Long, m As Long
  For i = 1 To JobSourceCount
    m = (m Or PathDiskMask(JobSources(i).Path))
    If Len(Trim$(JobSources(i).Target)) > 0 Then m = (m Or PathDiskMask(JobSources(i).Target))
  Next
  JobDiskMask = m
End Function

'The disks of one path (it need not exist yet).
Public Function PathDiskMask(ByVal Path As String) As Long
  Dim b As String, root As String, vol As String, n As Long
  Path = Trim$(Path)
  If Len(Path) = 0 Then Exit Function
  If UCase$(Left$(Path, 8)) = "\\?\UNC\" Then
    PathDiskMask = ServerMask(Mid$(Path, 9))
    Exit Function
  End If
  If (Left$(Path, 2) = "\\") And (Left$(Path, 4) <> "\\?\") And (Left$(Path, 4) <> "\\.\") Then
    PathDiskMask = ServerMask(Mid$(Path, 3))
    Exit Function
  End If
  PathDiskMask = DISKS_ALL
  b = String$(1024, vbNullChar)
  If DK_GetVolumePathNameW(StrPtr(Path), StrPtr(b), 1024) = 0 Then Exit Function
  root = Left$(b, (InStr(b, vbNullChar) - 1))
  If Len(root) = 0 Then Exit Function
  If Right$(root, 1) <> "\" Then root = (root & "\")
  If DK_GetDriveTypeW(StrPtr(root)) = DRIVE_REMOTE Then
    'A mapped drive: its server.
    b = String$(1024, vbNullChar)
    n = 1024
    If DK_WNetGetConnectionW(StrPtr(Left$(root, 2)), StrPtr(b), n) <> 0 Then Exit Function
    b = Left$(b, (InStr(b, vbNullChar) - 1))
    If Left$(b, 2) = "\\" Then PathDiskMask = ServerMask(Mid$(b, 3))
    Exit Function
  End If
  b = String$(100, vbNullChar)
  If DK_GetVolumeNameForVolumeMountPointW(StrPtr(root), StrPtr(b), 100) = 0 Then Exit Function
  vol = Left$(b, (InStr(b, vbNullChar) - 1))
  If Right$(vol, 1) = "\" Then vol = Left$(vol, (Len(vol) - 1))
  n = VolumeDisks(vol)
  If n <> 0 Then PathDiskMask = n
End Function

'The physical disks of a volume ("\\?\Volume{...}"), or 0 when Windows can't say.
Private Function VolumeDisks(Volume As String) As Long
  Dim h As Long, buf() As Byte, r As Long, n As Long, i As Long, d As Long, m As Long
  h = DK_CreateFileW(StrPtr(Volume), 0, FILE_SHARE_READWRITE, 0, OPEN_EXISTING, 0, 0)
  If h = INVALID_HANDLE_VALUE Then Exit Function
  ReDim buf(0 To (EXTENTS_BYTES - 1))
  If DK_DeviceIoControl(h, IOCTL_VOLUME_GET_VOLUME_DISK_EXTENTS, 0, 0, VarPtr(buf(0)), EXTENTS_BYTES, r, 0) <> 0 Then
    n = LongAt(buf, 0)
    If n > ((EXTENTS_BYTES - 8) \ 24) Then n = ((EXTENTS_BYTES - 8) \ 24)
    For i = 0 To (n - 1)
      d = LongAt(buf, (8 + (i * 24)))
      If (d >= 0) And (d < 23) Then m = (m Or (2 ^ d)) Else m = (m Or &H800000)
    Next
  End If
  Call DK_CloseHandle(h)
  VolumeDisks = m
End Function

'A server's bit: "server\share\..." (the part before the first backslash), case ignored.
Private Function ServerMask(ByVal Rest As String) As Long
  Dim p As Long, i As Long, h As Long
  p = InStr(Rest, "\")
  If p > 0 Then Rest = Left$(Rest, (p - 1))
  Rest = LCase$(Rest)
  If Len(Rest) = 0 Then
    ServerMask = DISKS_ALL
    Exit Function
  End If
  For i = 1 To Len(Rest)
    h = (((h * 31) + AscW(Mid$(Rest, i, 1))) And &HFFFF&)
  Next
  ServerMask = (2 ^ (24 + (h Mod 7)))
End Function

Private Function LongAt(Buf() As Byte, ByVal Offset As Long) As Long
  Dim v As Long
  v = (Buf(Offset) Or (CLng(Buf(Offset + 1)) * &H100&) Or (CLng(Buf(Offset + 2)) * &H10000))
  If Buf(Offset + 3) >= &H80 Then
    v = (v Or ((CLng(Buf(Offset + 3)) - 256) * &H1000000))
  Else
    v = (v Or (CLng(Buf(Offset + 3)) * &H1000000))
  End If
  LongAt = v
End Function
