Attribute VB_Name = "modShutdown"
Option Explicit

'"Shut down at end" (T3.2, v2's option): turns the PC off. The worker runs elevated, so it may enable the
'shutdown privilege of its own token. Programs that hang are closed (EWX_FORCEIFHUNG); programs that ask
'to save their work may still stop it, as when the user shuts down. As ShutdownTimer's modShutdown
'(../ShutdownTimer-v2), cut to what EasyCopy needs.
'Rule 9: this ends the Windows session. Test it only in the VM.

Private Const EWX_SHUTDOWN As Long = &H1
Private Const EWX_POWEROFF As Long = &H8
Private Const EWX_FORCEIFHUNG As Long = &H10
Private Const SHTDN_REASON_MAJOR_APPLICATION As Long = &H40000
Private Const SHTDN_REASON_FLAG_PLANNED As Long = &H80000000
Private Const TOKEN_ADJUST_PRIVILEGES As Long = &H20
Private Const TOKEN_QUERY As Long = &H8
Private Const SE_PRIVILEGE_ENABLED As Long = &H2

Private Type SD_LUID
  Low As Long
  High As Long
End Type

Private Type SD_TOKEN_PRIVILEGES
  PrivilegeCount As Long
  Luid As SD_LUID
  Attributes As Long
End Type

Private Declare Function SD_GetCurrentProcess Lib "kernel32" Alias "GetCurrentProcess" () As Long
Private Declare Function SD_OpenProcessToken Lib "advapi32" Alias "OpenProcessToken" (ByVal ProcessHandle As Long, ByVal DesiredAccess As Long, TokenHandle As Long) As Long
Private Declare Function SD_LookupPrivilegeValueW Lib "advapi32" Alias "LookupPrivilegeValueW" (ByVal lpSystemName As Long, ByVal lpName As Long, lpLuid As SD_LUID) As Long
Private Declare Function SD_AdjustTokenPrivileges Lib "advapi32" Alias "AdjustTokenPrivileges" (ByVal TokenHandle As Long, ByVal DisableAllPrivileges As Long, NewState As SD_TOKEN_PRIVILEGES, ByVal BufferLength As Long, ByVal PreviousState As Long, ByVal ReturnLength As Long) As Long
Private Declare Function SD_ExitWindowsEx Lib "user32" Alias "ExitWindowsEx" (ByVal uFlags As Long, ByVal dwReason As Long) As Long
Private Declare Function SD_CloseHandle Lib "kernel32" Alias "CloseHandle" (ByVal hObject As Long) As Long

'Asks Windows to shut down and turn the PC off. Returns 0, or the Windows error if it could not start.
Public Function ShutDownPC() As Long
  Dim h As Long, tp As SD_TOKEN_PRIVILEGES, e As Long
  If SD_OpenProcessToken(SD_GetCurrentProcess(), (TOKEN_ADJUST_PRIVILEGES Or TOKEN_QUERY), h) <> 0 Then
    If SD_LookupPrivilegeValueW(0, StrPtr("SeShutdownPrivilege"), tp.Luid) <> 0 Then
      tp.PrivilegeCount = 1
      tp.Attributes = SE_PRIVILEGE_ENABLED
      Call SD_AdjustTokenPrivileges(h, 0, tp, 0, 0, 0)
    End If
    Call SD_CloseHandle(h)
  End If
  If SD_ExitWindowsEx((EWX_SHUTDOWN Or EWX_POWEROFF Or EWX_FORCEIFHUNG), (SHTDN_REASON_MAJOR_APPLICATION Or SHTDN_REASON_FLAG_PLANNED)) = 0 Then
    e = Err.LastDllError
    If e = 0 Then e = -1
  End If
  ShutDownPC = e
End Function
