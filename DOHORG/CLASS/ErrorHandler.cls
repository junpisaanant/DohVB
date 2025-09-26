VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ErrorHandler"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

Private Const MODULE_NAME = "ErrorHandler"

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
   If (Right$(App.Path, 1) <> "\") Then
      fLogDir = App.Path & "\" & "LOG" & "\"
   Else
      fLogDir = App.Path & "LOG" & "\"
   End If
   fEnable = True
   Set mLogFile = New Collection
   mCounter = 0
End Sub

Private Sub Class_Terminate()
   Set mLogFile = Nothing
End Sub

Private Function isLogFormat(pName As String) As Boolean
   Dim n As Integer
   
   If (Len(pName) <> 12) Then
      isLogFormat = False
      Exit Function
   End If
   If (Not IsNumeric(Left$(pName, 8))) Then
      isLogFormat = False
      Exit Function
   End If
   n = CInt(Left$(pName, 4))
   If Not (n >= 1900 And n <= 2100) Then
      isLogFormat = False
      Exit Function
   End If
   n = CInt(Mid$(pName, 5, 2))
   If Not (n >= 1 And n <= 12) Then
      isLogFormat = False
      Exit Function
   End If
   n = CInt(Mid$(pName, 7, 2))
   If Not (n >= 1 And n <= 31) Then
      isLogFormat = False
      Exit Function
   End If
   isLogFormat = True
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

Public Function LogError(pModName As String, pFuncName As String, Optional pExMsg As String) As Boolean
   fErrOccur = True
   fErrNo = Err.Number
   fErrMsg = Err.Description
   On Error GoTo ErrHandler
   
   Debug.Assert False
   Debug.Print "Error : " & fErrNo & " (" & fErrMsg & ") occurred in module<" & _
               pModName & "> function<" & pFuncName & ">" & ":" & pExMsg
               
   fErrorStackTrace = "Error : " & fErrNo & " (" & fErrMsg & ") occurred in module<" & pModName & "> function<" & pFuncName & ">" & " : " & pExMsg & vbNewLine & fErrorStackTrace
   LogError = True
   Exit Function
ErrHandler:
   LogError = False
   Exit Function
End Function

Public Function LogMsg(pModName As String, pFuncName As String, pLogMessage As String) As Boolean
   On Error GoTo ErrHandler
   
   Debug.Print "Log message in module<" & pModName & "> function<" & pFuncName & ">" & ":" & pLogMessage
   
   fMsgStackTrace = "Log message in module<" & pModName & "> function<" & pFuncName & ">" & ":" & pLogMessage & vbNewLine & fMsgStackTrace
   LogMsg = True
   Exit Function
ErrHandler:
   LogMsg = False
   Exit Function
End Function

Public Function WriteLog(pMsg As String) As Boolean
   On Error GoTo ErrHandler
   
   Dim PathName As String
   Dim FileNum As Integer
   Dim LastErr As Integer
   
   LastErr = 0
   If (Not fEnable) Then
      WriteLog = True
      Exit Function
   End If
   
   If (Dir$(fLogDir, vbDirectory) = "") Then
      MkDir fLogDir
      If (LastErr <> 0) Then
         fErrorStackTrace = "(" & "Can not create log directory '" & fLogDir & "'." & ") occurred in module<" & MODULE_NAME & "> sub<" & "Append" & ">" & vbNewLine & fErrorStackTrace
         WriteLog = False
         Exit Function
      End If
   End If
   
   PathName = fLogDir & Format$(Date, "YYYYMMDD") & ".log"
   FileNum = FreeFile
   Open PathName For Append As #FileNum
   If (LastErr <> 0) Then
      fErrorStackTrace = "(" & "Can not open log file '" & PathName & "'." & ") occurred in module<" & MODULE_NAME & "> sub<" & "Append" & ">" & vbNewLine & fErrorStackTrace
      WriteLog = False
      Exit Function
   End If
   mCounter = mCounter + 1

   Print #FileNum, mCounter & " " & Format$(Now, "DD-MM-YYYY HH:MM:SS") & " " & App.EXEName & " Error : " & vbNewLine & pMsg
   If (LastErr <> 0) Then
      Close #FileNum
      fErrorStackTrace = "(" & "Can not write log file '" & PathName & "'." & ") occurred in module<" & MODULE_NAME & "> sub<" & "Append" & ">" & vbNewLine & fErrorStackTrace
      WriteLog = False
      Exit Function
   End If

   Close #FileNum
   WriteLog = True
   Exit Function
ErrHandler:
   LastErr = Err.Number
   Resume Next
End Function

Public Function WriteErrorStackTrace() As Boolean
   On Error GoTo ErrHandler
   
   Dim PathName As String
   Dim FileNum As Integer
   Dim LastErr As Integer
   
   LastErr = 0
   If (Not fEnable) Then
      WriteErrorStackTrace = True
      Exit Function
   End If
   
   If (Dir$(fLogDir, vbDirectory) = "") Then
      MkDir fLogDir
      If (LastErr <> 0) Then
         fErrorStackTrace = "(" & "Can not create log directory '" & fLogDir & "'." & ") occurred in module<" & MODULE_NAME & "> sub<" & "Append" & ">" & vbNewLine & fErrorStackTrace
         WriteErrorStackTrace = False
         Exit Function
      End If
   End If
   
   PathName = fLogDir & Format$(Date, "YYYYMMDD") & ".log"
   FileNum = FreeFile
   Open PathName For Append As #FileNum
   If (LastErr <> 0) Then
      fErrorStackTrace = "(" & "Can not open log file '" & PathName & "'." & ") occurred in module<" & MODULE_NAME & "> sub<" & "Append" & ">" & vbNewLine & fErrorStackTrace
      WriteErrorStackTrace = False
      Exit Function
   End If
   mCounter = mCounter + 1

   Print #FileNum, mCounter & " " & Format$(Now, "DD-MM-YYYY HH:MM:SS") & " " & App.EXEName & " Error : " & vbNewLine & fErrorStackTrace
   If (LastErr <> 0) Then
      Close #FileNum
      fErrorStackTrace = "(" & "Can not write log file '" & PathName & "'." & ") occurred in module<" & MODULE_NAME & "> sub<" & "Append" & ">" & vbNewLine & fErrorStackTrace
      WriteErrorStackTrace = False
      Exit Function
   End If

   Close #FileNum
   fErrorStackTrace = ""
   WriteErrorStackTrace = True
   Exit Function
ErrHandler:
   LastErr = Err.Number
   Resume Next
End Function

Public Function WriteMsgStackTrace() As Boolean
   On Error GoTo ErrHandler
   
   Dim PathName As String
   Dim FileNum As Integer
   Dim LastErr As Integer
   
   If (Not fEnable) Then
      WriteMsgStackTrace = True
      Exit Function
   End If
   
   If (Dir$(fLogDir, vbDirectory) = "") Then
      MkDir fLogDir
      If (LastErr <> 0) Then
         fErrorStackTrace = "(" & "Can not create log directory '" & fLogDir & "'." & ") occurred in module<" & MODULE_NAME & "> sub<" & "Append" & ">" & vbNewLine & fErrorStackTrace
         WriteMsgStackTrace = False
         Exit Function
      End If
   End If
   
   PathName = fLogDir & Format$(Date, "YYYYMMDD") & ".log"
   FileNum = FreeFile
   Open PathName For Append As #FileNum
   If (Err.Number <> 0) Then
         fErrorStackTrace = "(" & "Can not open log file '" & PathName & "'." & ") occurred in module<" & MODULE_NAME & "> sub<" & "Append" & ">" & vbNewLine & fErrorStackTrace
         WriteMsgStackTrace = False
         Exit Function
   End If
   mCounter = mCounter + 1

   Print #FileNum, mCounter & " " & Format$(Now, "DD-MM-YYYY HH:MM:SS") & " " & App.EXEName & " Error : " & vbNewLine & fMsgStackTrace
   If (Err.Number <> 0) Then
      Close #FileNum
      fErrorStackTrace = "(" & "Can not write log file '" & PathName & "'." & ") occurred in module<" & MODULE_NAME & "> sub<" & "Append" & ">" & vbNewLine & fErrorStackTrace
      WriteMsgStackTrace = False
      Exit Function
   End If

   Close #FileNum
   WriteMsgStackTrace = True
   Exit Function
ErrHandler:
   Resume Next
End Function


