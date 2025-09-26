Attribute VB_Name = "modDTMA"
Option Explicit

Private Const MODULE_NAME = "modDTMA"

Public Const DTMA_DEF_CPS As Long = 6000

Public Function DTMA_AppCreate(ByVal sDTMSHost As String, ByVal sDTMSPort As String, ByVal sAppCode As String, ByVal sAppVersion As String, ByVal sDeployDtm As String, ByVal sSetupFile As String, ByRef sErrMsg As String, Optional ByVal ctlProgressBar As ProgressBar) As Boolean
On Error GoTo ErrHandle
Dim pFrmDTMA As frmDTMA
Dim ctlDTMA As DTMA
Dim lngDTMSPort As Long
Dim sStatus As String
Dim sProgress As String
Dim lngState As Long
Dim lngUploaded As Long
Dim lngTotalSize As Long
Dim s As String
Dim k As Long

   sAppVersion = sAppVersion & ".0"

   Set pFrmDTMA = New frmDTMA
   Set ctlDTMA = pFrmDTMA.DTMA1
   lngDTMSPort = val(sDTMSPort)
   
   Call gErrhandler.WriteLog("=====================================================================")
   Call gErrhandler.WriteLog("#DTMA_AppCreate")
   Call gErrhandler.WriteLog("#DTMSHost=[" & sDTMSHost & "]")
   Call gErrhandler.WriteLog("#DTMSPort=[" & lngDTMSPort & "]")
   Call gErrhandler.WriteLog("#AppCode=[" & sAppCode & "]")
   Call gErrhandler.WriteLog("#Version=[" & sAppVersion & "]")
   Call gErrhandler.WriteLog("#DeployDtm=[" & sDeployDtm & "]")
   Call gErrhandler.WriteLog("#SetupFile=[" & sSetupFile & "]")
   Call gErrhandler.WriteLog("--------------------------------------------------------------------")
   
   If Not ctlDTMA.SetHost(sDTMSHost, lngDTMSPort) Then
      sErrMsg = ctlDTMA.GetLastError
      GoTo BEFORE_EXIT
   End If
   If Not ctlDTMA.AppCreate(sAppCode, sAppVersion, sDeployDtm) Then
      sErrMsg = ctlDTMA.GetLastError
      GoTo BEFORE_EXIT
   End If
   If Not ctlDTMA.AppSetEXE(sSetupFile) Then
      sErrMsg = ctlDTMA.GetLastError
      GoTo BEFORE_EXIT
   End If
   If Not ctlDTMA.AppSend Then
      sErrMsg = ctlDTMA.GetLastError
      GoTo BEFORE_EXIT
   End If
   
   lngState = -1
   Do
      DoEvents
      Call Sleep(1000)
      sStatus = ctlDTMA.AppSendStatus
      Call gErrhandler.WriteLog("Status=[" & sStatus & "]")
      If sStatus = "" Then
         Exit Do
      End If
      
      k = InStr(sStatus, ":")
      sProgress = ""
      If k > 0 Then
         s = Mid$(sStatus, 1, k - 1)
         lngState = val(s)
         sProgress = Mid$(sStatus, k + 1)
      Else
         lngState = val(sStatus)
      End If
      If Len(sProgress) > 0 Then
         k = InStr(sProgress, "/")
         If k >= 0 Then
            lngUploaded = val(Mid$(sProgress, 1, k - 1))
            lngTotalSize = val(Mid$(sProgress, k + 1))
            If Not ctlProgressBar Is Nothing Then
               If lngTotalSize > 0 Then
                  If lngTotalSize > ctlProgressBar.max Then
                     ctlProgressBar.max = lngTotalSize
                  ElseIf lngTotalSize < ctlProgressBar.max Then
                     ctlProgressBar.Value = 0
                     ctlProgressBar.max = lngTotalSize
                  End If
                  ctlProgressBar.Value = lngUploaded
               Else
                  ctlProgressBar.Value = 0
                  ctlProgressBar.max = 100
               End If
            End If
         End If
      End If
   Loop
   If lngState <> 2 Then
      sErrMsg = ctlDTMA.GetLastError
      Exit Function
   End If
   
   If Not ctlDTMA.AppEnable(sAppCode, sAppVersion, sDeployDtm) Then
      sErrMsg = ctlDTMA.GetLastError
      Exit Function
   End If
   
   Call gErrhandler.WriteLog("App create successfully")
   
   DTMA_AppCreate = True
BEFORE_EXIT:
   On Error Resume Next
   Set ctlDTMA = Nothing
   If Not pFrmDTMA Is Nothing Then
      Unload pFrmDTMA
      Set pFrmDTMA = Nothing
   End If
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DTMA_AppCreate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Public Function DTMA_GetAppLog(ByVal sDTMSHost As String, ByVal sDTMSPort As String, ByVal sAppCode As String, ByVal sAppVersion As String, ByRef sOutAppLog As String, ByRef sErrMsg As String) As Boolean
On Error GoTo ErrHandle
Dim pFrmDTMA As frmDTMA
Dim ctlDTMA As DTMA
Dim lngDTMSPort As Long

   sAppVersion = sAppVersion & ".0"
   sOutAppLog = ""

   Set pFrmDTMA = New frmDTMA
   Set ctlDTMA = pFrmDTMA.DTMA1
   lngDTMSPort = val(sDTMSPort)
   
   Call gErrhandler.WriteLog("=====================================================================")
   Call gErrhandler.WriteLog("#DTMA_GetAppLog")
   Call gErrhandler.WriteLog("#DTMSHost=[" & sDTMSHost & "]")
   Call gErrhandler.WriteLog("#DTMSPort=[" & lngDTMSPort & "]")
   Call gErrhandler.WriteLog("#AppCode=[" & sAppCode & "]")
   Call gErrhandler.WriteLog("#Version=[" & sAppVersion & "]")
   Call gErrhandler.WriteLog("--------------------------------------------------------------------")
   
   If Not ctlDTMA.SetHost(sDTMSHost, lngDTMSPort) Then
      sErrMsg = ctlDTMA.GetLastError
      GoTo BEFORE_EXIT
   End If
   sOutAppLog = ctlDTMA.GetAppLog(sAppCode, sAppVersion, "")
   Call gErrhandler.WriteLog("#AppLog=[" & sOutAppLog & "]")
   Call gErrhandler.WriteLog("Get App's log successfully")
   
   DTMA_GetAppLog = True
BEFORE_EXIT:
   On Error Resume Next
   Set ctlDTMA = Nothing
   If Not pFrmDTMA Is Nothing Then
      Unload pFrmDTMA
      Set pFrmDTMA = Nothing
   End If
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DTMA_GetAppLog")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Public Function DTMA_ParseAppLog(ByRef sAppLog As String, ByVal sMac As String, ByRef sStartDtm As String, ByRef sFinishDtm As String) As Boolean
Dim i As Integer
Dim j As Long
Dim k As Long
Dim s As String
   sStartDtm = ""
   sFinishDtm = ""
   If Len(sAppLog) > 0 Then
      k = InStr(1, sAppLog, sMac, vbTextCompare)
      If k > 0 Then
         For i = 0 To 2
            j = InStr(k, sAppLog, "|")
            If j > 0 Then
               s = Mid$(sAppLog, k, j - k)
               k = j + 1
            Else
               s = Mid$(sAppLog, k)
               k = Len(sAppLog) + 1
            End If
            Select Case i
               Case 1: sStartDtm = s
               Case 2: sFinishDtm = s
            End Select
         Next
         DTMA_ParseAppLog = True
      End If
   End If
End Function


