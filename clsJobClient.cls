VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsJobClient"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'The worker's client of the copy engine: passes everything to the job runner (modRun).

Implements ICopyClient

Private Function ICopyClient_CopyError(ByVal Kind As Long, Path As String, ByVal Offset As Currency, ByVal WinError As Long) As Long
  ICopyClient_CopyError = RunError(Kind, Path, Offset, WinError)
End Function

Private Function ICopyClient_CopyProgress(ByVal Done As Currency) As Boolean
  ICopyClient_CopyProgress = RunProgress(Done)
End Function

Private Function ICopyClient_VerifyProgress(ByVal Done As Currency) As Boolean
  ICopyClient_VerifyProgress = RunVerifyProgress(Done)
End Function
