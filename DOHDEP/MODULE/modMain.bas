Attribute VB_Name = "modMain"
Option Explicit

Private Const MODULE_NAME = "modMain"

'#################  sasm key , sasq key ##################
Public Const gSasmKey = "e4tiqerogkdnisdkscdf"
Public Const gSasqKey = "834kfjg8kwsoiu4g8d4lkdfj"
'###########################################

Public gCurrentDateTime As String
Public gDatabaseMode As String
Public gRuntime As Boolean

Public Sub Main()
On Error GoTo Error_Handle
   Dim sApp_Msg As String
   Dim sMsgFileId As String
   Dim ErrMsg As String

   gRuntime = True

   'Check previous instance
   If App.PrevInstance Then
      MsgBox "โปรแกรมจัดการ Deploy ใช้งานกำลังทำงานอยู่"
      Exit Sub
   End If
   
   Screen.MousePointer = vbArrowHourglass
   
   'Init public Varibale
   Set gErrhandler = New ErrorHandler
   Set g_lkStatus = New CLookup
   Set g_LkOrg = New CLookup
   Set g_LkApp = New CLookup
   Set g_LkProvince = New CLookup
   Set g_LkRegion = New CLookup
   Set g_LkAdminForApp = New CLookup
   g_sAppVersion = App.Major & "." & App.Minor & "." & App.Revision
   
   If gRuntime Then
      Call modShellHook.Initialize
   End If
   
   'Check Component Version
   If Not VersionStamp_Verify() Then
      End
   End If
   
   'Get Config
   Reg_GetConfig
   
   'Connecting Server
   Load frmSASC5
   Call ShowWait
   Set g_SASC = New CAppServer
   If Not g_SASC.Initialize(frmSASC5, g_UserInfo.HostList, gSasmKey, gSasqKey) Then
      Call HideWait
      ShowMsg "ไม่สามารถติดต่อกับ Server", vbInformation, g_SASC.ErrMsg
      End
   End If
   If Not g_SASC.Connect Then
      Call HideWait
      ShowMsg "ไม่สามารถติดต่อกับ Server", vbInformation, g_SASC.ErrMsg
      End
   End If
   Call HideWait
      
   Load frmMain
      'Show Main Screen
   frmMain.Show
   
   '******** check version and get app message *************
   If Not GetCheckVersion(frmMain, sApp_Msg, sMsgFileId, ErrMsg) Then
      If gRuntime Then
         Call modShellHook.TerminateHook
      End If
   
      Call UnloadAllForm
   End If
   
   Exit Sub
Error_Handle:
   MsgBox Error$, vbInformation
End Sub

Public Sub UnloadAllForm()
On Error Resume Next

Dim i As Long
Dim ctrl As Control


For i = Forms.Count - 1 To 0 Step -1
'   For Each ctrl In Forms(i).control
'      If TypeOf ctrl Is Timer Then
'         ctrl.Enable = False
'      End If
'      ctrl.Clear
'       Unload ctrl
'   Next ctrl
   If Forms.Count > 0 Then
      Unload Forms(i)
   End If
Next

End Sub

Public Function GetCheckVersion(frm As Form, ByRef sApp_Msg As String, ByRef sMsgFileId As String, ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String, sApp_Version_Msg As String
Dim sServiceName As String
Dim sCaption As String
Dim in_APP_VERSION As String

in_APP_VERSION = App.Major & "." & App.Minor & "." & App.Revision
sCaption = "ไม่สามารถ check version ได้"
sServiceName = "SEC_CheckVersion"
GetCheckVersion = False

If Not SASC_AddValue("APP_CODE", APP_CODE, ErrMsg) Then Exit Function
If Not SASC_AddValue("APP_VERSION", in_APP_VERSION, ErrMsg) Then Exit Function
If Not SASC_CallService(sServiceName, ErrMsg, g_lTOSearch) Then Exit Function
   
sData = g_SASC.GetValue("RET_CODE")
sApp_Msg = g_SASC.GetValue("APP_MSG")
sMsgFileId = g_SASC.GetValue("MSG_FILE_ID")
gCurrentDateTime = g_SASC.GetValue("CURRENT_DATETIME")
gDatabaseMode = g_SASC.GetValue("DATABASE_MODE")

If val(sData) = 0 Then '0 - Application is current version
   GetCheckVersion = True
ElseIf val(sData) = 1 Then '1 - Applicaton is older version but allow to use.
   sApp_Version_Msg = g_SASC.GetValue("APP_VERSION_MSG")
   Call ShowMsg(sApp_Version_Msg, vbInformation, g_SASC.fmtDBErrMsg)
   GetCheckVersion = True
ElseIf val(sData) = 2 Then '2 - Application is older version and not allow to use.
  sApp_Version_Msg = g_SASC.GetValue("APP_VERSION_MSG")
  Call ShowMsg(sApp_Version_Msg, vbInformation, g_SASC.fmtDBErrMsg)
  GetCheckVersion = False
Else
   sData = g_SASC.GetValue("APP_MSG")
   Call ShowMsg(sData, vbInformation, g_SASC.fmtDBErrMsg)
   GoTo BEFORE_EXIT
End If
'
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetCheckVersion")
   Err.Raise gErrhandler.LastErrNo, "GetCheckVersion", gErrhandler.LastErrMsg
End Function
