VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsSmtis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsSmtis"

Public Function Connect(ByRef mSmtis As SMTISC5.SmarTISc, ByVal connectType As gSmtisConnectType) As Boolean
On Error GoTo ErrHandle
 Dim sMsg As String
 Dim iState As SMARTIS_STATE
   Connect = False
   iState = mSmtis.GetState
   If iState = STATE_DISCONNECT Then
      Select Case connectType
         Case gSmtisConnectType.EQUIP
            mSmtis.Host = gHostSmtis
            mSmtis.Port = gPortSmtis
         Case gSmtisConnectType.Insure
            mSmtis.Host = gHostSmtisInsure
            mSmtis.Port = gPortSmtisInsure
         Case gSmtisConnectType.Notice
            mSmtis.Host = gHostSmtisNotice
            mSmtis.Port = gPortSmtisNotice
         Case gSmtisConnectType.Template
            mSmtis.Host = gHostSmtisImportTemplate
            mSmtis.Port = gPortSmtisImportTemplate
         Case gSmtisConnectType.Register
            mSmtis.Host = gHostSmtisRegister
            mSmtis.Port = gPortSmtisRegister
         Case gSmtisConnectType.Gps
            mSmtis.Host = gHostSmtisGps
            mSmtis.Port = gPortSmtisGps
      End Select
      
      mSmtis.Serial = gConstSerailSmtis
      mSmtis.MaxRetry = 2
      If Not mSmtis.Connect Then
         sMsg = "Connect Smtis Server Fail "
'         Call GetResMsg(0, sMsg, mSmtis.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
         GoTo BEFORE_EXIT
      End If
   End If
   Connect = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Connect")
   Err.Raise gErrhandler.LastErrNo, "Connect", gErrhandler.LastErrMsg
End Function

Public Sub DisConnect(ByRef mSmtis As SMTISC5.SmarTISc)
On Error GoTo ErrHandle

mSmtis.DisConnect

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DisConnect")
   Err.Raise gErrhandler.LastErrNo, "DisConnect", gErrhandler.LastErrMsg
End Sub

Public Function SendFile(ByRef mSmtis As SMTISC5.SmarTISc, ByVal sPathFileName As String, ByVal FileID As Long) As Boolean
On Error GoTo ErrHandle
Dim mfsoFile As FileSystemObject
Dim sMsg As String
SendFile = False

   Set mfsoFile = New FileSystemObject
   If Not mfsoFile.FileExists(sPathFileName) Then
      Call MsgBox("ไม่พบ File ที่จะส่ง" & vbNewLine & sPathFileName, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   If Not mSmtis.SendFile(sPathFileName, FileID) Then
      sMsg = "ไม่สามารถส่งรูปได้"
      Call GetResMsg(0, sMsg, mSmtis.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

SendFile = True

BEFORE_EXIT:
   If Not mfsoFile Is Nothing Then Set mfsoFile = Nothing
   Exit Function
ErrHandle:
   If Not mfsoFile Is Nothing Then Set mfsoFile = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "SendFile")
   Err.Raise gErrhandler.LastErrNo, "SendFile", gErrhandler.LastErrMsg
End Function

Public Function RecvFile(ByRef mSmtis As SMTISC5.SmarTISc, ByVal sPathFile As String, ByVal sFileName As String, ByVal FileID As Long) As Boolean
On Error GoTo ErrHandle
Dim mfsoFile As FileSystemObject
Dim mfsoFolder As Folder
Dim mfGet As file
Dim sMsg As String
Dim tmpFileName As String

RecvFile = False

'   Dim sPostfix As String
'   Dim lPos As Long
   
'   sPostfix = modUtil.PadString(Trim(Hour(Now)), 2, "0") & modUtil.PadString(Trim(Minute(Now)), 2, "0") & modUtil.PadString(Trim(Second(Now)), 2, "0")
'   lPos = InStrRev(sFileName, ".")
'   If lPos > 0 Then
'      sFileName = Mid(sFileName, 1, lPos - 1) & "_" & sPostfix & Mid(sFileName, lPos, Len(sFileName))
'   End If
   
   Set mfsoFile = New FileSystemObject
   If Not mfsoFile.FolderExists(sPathFile) Then
      Set mfsoFolder = mfsoFile.CreateFolder(sPathFile)
   End If
   
   If Trim$(right$(sPathFile, 1)) <> "\" Then
      tmpFileName = sPathFile & "\" & sFileName
   Else
      tmpFileName = sPathFile & sFileName
   End If
   If mfsoFile.FileExists(tmpFileName) Then
      Set mfGet = mfsoFile.GetFile(tmpFileName)
      If mfGet.Attributes And ReadOnly Then
         mfGet.Attributes = mfGet.Attributes - ReadOnly
      End If
      On Error GoTo SHOW_MSG
      Call mfGet.Delete(True)
      GoTo EXIT_IF
SHOW_MSG:
      Call GetResMsg(0, "ไม่สามารถเปิดไฟล์ได้ กรุณาตรวจสอบว่ามีการเปิดไฟล์ไว้หรือไม่", mSmtis.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
EXIT_IF:

   If Not mSmtis.RecvFile(tmpFileName, FileID) Then
      If mfsoFile.FileExists(tmpFileName) Then
         Call mfsoFile.DeleteFile(tmpFileName, True)
      End If
      sMsg = "ไม่สามารถบันทึกไฟล์ลงเครื่องได้"
      'Call GetResMsg(0, sMsg, mSmtis.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
EXIT_FUNCTION:
RecvFile = True

BEFORE_EXIT:
   If Not mfsoFile Is Nothing Then Set mfsoFile = Nothing
   If Not mfsoFolder Is Nothing Then Set mfsoFolder = Nothing
   If Not mfGet Is Nothing Then Set mfGet = Nothing
   Exit Function
ErrHandle:
   If Not mfsoFile Is Nothing Then Set mfsoFile = Nothing
   If Not mfsoFolder Is Nothing Then Set mfsoFolder = Nothing
   If Not mfGet Is Nothing Then Set mfGet = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "RecvFile")
   Err.Raise gErrhandler.LastErrNo, "RecvFile", gErrhandler.LastErrMsg
End Function

Public Function RemoveFile(ByRef mSmtis As SMTISC5.SmarTISc, ByVal FileID As Long) As Boolean
On Error GoTo ErrHandle
Dim sMsg As String

RemoveFile = False
If Not mSmtis.RemoveFile(FileID) Then
   sMsg = "ไม่สามารถลบรูปได้"
   Call GetResMsg(0, sMsg, mSmtis.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   
   GoTo BEFORE_EXIT
End If
RemoveFile = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RemoveFile")
   Err.Raise gErrhandler.LastErrNo, "RemoveFile", gErrhandler.LastErrMsg
End Function
Public Function ReplaceFile(ByRef mSmtis As SMTISC5.SmarTISc, ByVal sPathFileName As String, ByVal NewFileID As Long, ByVal OldFileID As Long) As Boolean
On Error GoTo ErrHandle
ReplaceFile = False

   Call mSmtis.RemoveFile(OldFileID)
   
   If Not SendFile(mSmtis, sPathFileName, NewFileID) Then
      GoTo BEFORE_EXIT
   End If

ReplaceFile = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ReplaceFile")
   Err.Raise gErrhandler.LastErrNo, "ReplaceFile", gErrhandler.LastErrMsg
End Function


