VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsLogFile"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "WriteLog"

Private mLogFile As Collection
Private mCounter As Long

Private fErrNo As Long
Private fErrMsg As String
Private fErrOccur As Boolean
Private fDayKeepLog As Integer
Private fLogDir As String
Private fLogFileName As String
Private fEnable As Boolean
Private fErrorStackTrace As String
Private fMsgStackTrace As String

Private Sub Class_Initialize()
   fErrNo = 0
   fErrMsg = ""
   fDayKeepLog = 10
   If (Right$(App.path, 1) <> "\") Then
      fLogDir = App.path & "\" & "LOG" & "\"
   Else
      fLogDir = App.path & "LOG" & "\"
   End If
   fEnable = True
   Set mLogFile = New Collection
   mCounter = 0
End Sub

' ****************** Properties
Public Property Let LastErrNo(pErrNo As Long)
   fErrNo = pErrNo
End Property

Public Property Get LastErrNo() As Long
   LastErrNo = fErrNo
End Property

Public Property Let LastErrMsg(pErrMsg As String)
   fErrMsg = pErrMsg
End Property

Public Property Get LastErrMsg() As String
   LastErrMsg = fErrMsg
End Property

Public Property Let DayKeepLog(pDayKeepLog As Integer)
   fDayKeepLog = pDayKeepLog
End Property

Public Property Get DayKeepLog() As Integer
   DayKeepLog = fDayKeepLog
End Property

Public Property Let LogDir(pLogDir As String)
   If (pLogDir = "") Then
      Err.Raise -1, , "Error :  " & -1 & " (" & "Null Directory." & ") occurred in module<" & MODULE_NAME & "> property<" & "LogDir" & ">"
   End If
   If (Right$(pLogDir, 1) <> "\") Then
      fLogDir = pLogDir & "\"
   Else
      fLogDir = pLogDir
   End If
End Property

Public Property Get LogDir() As String
   LogDir = fLogDir
End Property

Public Property Get NoOfLogFile() As Integer
   Call loadLogFileName
   NoOfLogFile = mLogFile.count
End Property

Public Property Get LogFileName(ByVal pIndex As Integer) As String
   Call loadLogFileName
   If (pIndex > 0 And pIndex <= mLogFile.count) Then
      LogFileName = mLogFile.Item(pIndex)
   Else
      LogFileName = ""
   End If
End Property

Public Property Let Enable(pFlag As Boolean)
   fEnable = pFlag
End Property

Public Property Get Enable() As Boolean
   Enable = fEnable
End Property

Public Property Let ErrorOccur(pError As Boolean)
   fErrOccur = pError
End Property

Public Property Get ErrorOccur() As Boolean
   ErrorOccur = fErrOccur
End Property

Public Property Get ErrorStack() As String
   ErrorStack = fErrorStackTrace
End Property

Public Property Let ErrorStack(pInitString As String)
   fErrorStackTrace = pInitString
End Property

Public Property Get MsgStack() As String
   MsgStack = fMsgStackTrace
End Property

Public Property Let MsgStack(pInitString As String)
   fMsgStackTrace = pInitString
End Property

Public Sub LogSimpleMessage(ByVal logFolder As String, ByVal Message As String)
   Call WriteSimpleLog(logFolder, Message)
End Sub

' **************** Methods
Public Function ClearLog() As Boolean
   On Error GoTo ErrHandler
   
   ' This program will be delete file those create before keep log day.
   
   Call loadLogFileName
   Do While (mLogFile.count > fDayKeepLog)
      Kill fLogDir & mLogFile.Item(1)
      mLogFile.Remove 1
   Loop
   ClearLog = True
   Exit Function
ErrHandler:
   Resume Next
End Function

Private Sub loadLogFileName()
   Dim s  As String
   Dim i As Integer
   
   Set mLogFile = Nothing
   Set mLogFile = New Collection
   
   s = Dir$(fLogDir & "*.log", vbNormal)
   If (s = "") Then
      Exit Sub
   End If
   If (isLogFormat(s)) Then
      mLogFile.Add s
   End If
   s = ""
   Do While (True)
      s = Dir$
      If (s = "") Then
         Exit Do
      End If
      If (isLogFormat(s)) Then
         For i = 1 To mLogFile.count
            If (s < mLogFile.Item(i)) Then
               mLogFile.Add s, , i
               Exit For
            End If
         Next i
         If (i > mLogFile.count) Then
            mLogFile.Add s
         End If
      End If
   Loop
End Sub

Public Function FormatLogInput_Output(pName As String, pValue As String)
   Dim pSpace As Integer
   pSpace = 30
   pSpace = pSpace - Len(pName)
   If pSpace <= 0 Then
      pSpace = 1
   End If
   FormatLogInput_Output = Space(pSpace) & pName & " : " & pValue
End Function

Private Function WriteSimpleLog(ByVal logFolder As String, ByVal logMessage As String) As Boolean
   Dim FileName As String
   FileName = GetFileName()
   WriteSimpleLog = WriteTextFile(logFolder, FileName, logMessage)
End Function

Private Function GetFileName() As String
   Dim d As Date
   d = DateTime.Now
   GetFileName = DateTime.year(d) & "-" & Format(DateTime.month(d), "00") & "-" & Format(DateTime.day(d), "00") & ".log"
End Function

Private Function WriteTextFile(ByVal fileFolder As String, ByVal FileName As String, ByVal Data As String) As Boolean
On Error GoTo ErrHandle
   Dim hFile As Integer
   Dim s As String
   
   If Len(Dir$(fileFolder, vbDirectory)) = 0 Then
      MkDir fileFolder
   End If
   
   hFile = FreeFile()
   
   Open gSASc.LogDir & FileName For Append As #hFile
   
   Print #hFile, Data
         
   Close #hFile
      
BEFORE_EXIT:
   If hFile > 0 Then
      Close #hFile
      hFile = 0
   End If
   Exit Function
ErrHandle:
End Function

Private Function isLogFormat(pName As String) As Boolean
   Dim n As Integer
   Dim s As String
   'Check Format YYYY-MM-DD.log เท่านั้น
   If (Len(pName) <> 14) Then
      isLogFormat = False
      Exit Function
   End If
   n = CInt(Left$(pName, 4))
   If Not (n >= 1900 And n <= 2100) Then
      isLogFormat = False
      Exit Function
   End If
   s = Mid$(pName, 5, 1)
   If s <> "-" Then
      isLogFormat = False
      Exit Function
   End If
   n = CInt(Mid$(pName, 6, 2))
   If Not (n >= 1 And n <= 12) Then
      isLogFormat = False
      Exit Function
   End If
   s = Mid$(pName, 8, 1)
   If s <> "-" Then
      isLogFormat = False
      Exit Function
   End If
   n = CInt(Mid$(pName, 9, 2))
   If Not (n >= 1 And n <= 31) Then
      isLogFormat = False
      Exit Function
   End If
   isLogFormat = True
End Function
