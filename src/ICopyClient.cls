VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ICopyClient"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'Interface for whoever runs modCopy.CopyOneFile: the worker (its error dialog and progress, T2.3/T3.2) or a
'test program. Byte counts and offsets are "raw" Currency: the Currency's 64-bit integer is the number of
'bytes (the value is bytes / 10000), as in the shared memory's progress area.

'A failure (Kind: modCopy's COPYERR_*) on Path (the source or the target, as the kind says) at Offset bytes
'into the file, with the Windows error code. Returns the answer (modCopy's COPYANSWER_*); the choices that
'make sense for a kind are given by modCopy.CopyAnswersFor. The engine asks again for every new failure and
'never retries on its own: an answer given automatically ("ignore all errors") must never be Retry.
Public Function CopyError(ByVal Kind As Long, Path As String, ByVal Offset As Currency, ByVal WinError As Long) As Long
End Function

'Progress of the current file: Done bytes of it are copied. Return False to stop the copy (Stop): the file
'is then removed from the target (an older target that was there stays as it was) and CopyOneFile returns
'COPYRESULT_STOPPED.
Public Function CopyProgress(ByVal Done As Currency) As Boolean
End Function

'Progress of the verify after copy (T6.3): Done bytes of the copy are read back and compared (0 when it
'starts); modCopy's CopyMapState has the pieces' results so far. Return False to stop (as CopyProgress: the
'copy is removed).
Public Function VerifyProgress(ByVal Done As Currency) As Boolean
End Function
