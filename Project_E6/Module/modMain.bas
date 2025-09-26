Attribute VB_Name = "modMain"
Option Explicit
Public Const APP_NAME As String = "ระบบจัดซื้อจัดจ้าง"
'Public Const APP_CODE = "P2EMS6"
Public Const APP_CODE = "P3EMS6"
Private Const MODULE_NAME As String = "modMain"
Public Const gConstFormat_16Digit = "99999999999999.99"
Public Const gConstFormat_14Digit = "999999999999.99"
Public Const gConstFormat_6 = "999999"
Public Const CHECK_PERMISSION As Boolean = True

Public Enum CHK_Checkbox
   CHK_TRUE = 1
   CHK_FALSE = 0
End Enum
Public gCboOfficer As ComboSelect
Public gRuntime As Boolean
Public gSASc As SASc5CLI.SASc_5
Public gBudget_Type As String
Private gLogOut As Boolean
Public glblExpire As String
Public Property Let logOut(value_ As Boolean)
   gLogOut = value_
End Property


Sub Main()
   On Error GoTo ErrHandle
   Dim sApp_Msg As String
   Dim sMsgFileId As String
   Dim lRowcount As Long
   Dim sData As String
   Dim sRet_Msg As String
   Dim sStatus As String
   gRuntime = True
   Dim fVerifyOK As Boolean
   If App.PrevInstance Then
      MsgBox App.EXEName & " is already running.", vbCritical, MSG_TITLE_CRITICAL
      End
   End If
   
   gVersion = App.Major & "." & App.Minor & "." & App.Revision
   Call ChangeBudgetEquipType("F")
   
   
   Load frmMain
   Load frmGhost
   
   Call frmGhost.DTMC1.start(modConstants.CONST_DTM_NODE, APP_CODE, gVersion & ".0", App.path)
      
   frmMain.Hide
   Dim cmdLine As String
   Dim s As String
   cmdLine = Command()
   If Len(Trim$(cmdLine)) > 0 Then
      s = UCase(cmdLine)
      If s = "EXIT" Then
          End
          Exit Sub
      End If
   End If
'===================================================
   
   Screen.MousePointer = vbArrowHourglass

   Call InitializeDateData
   fVerifyOK = True
   
   If Not gLogOut Then
      Load frmVerStamp
      If frmVerStamp.ConflictFilesCount > 0 Then
         frmVerStamp.Show vbModal
         fVerifyOK = frmVerStamp.m_fOK
      End If
      Unload frmVerStamp
      Set frmVerStamp = Nothing
   
      If Not fVerifyOK Then
         End
      End If
      Screen.MousePointer = vbDefault
      '########## Show  Screen Wait ##################
      Call ShowWait
      '########## End ################################
      Call InitVariable
      frmMain.cStatusBar1.User = gUserName
   End If
   
   
   Set gLog = New clsLogFile
   gLog.DayKeepLog = 10
   gLog.ClearLog
   gLog.Enable = True

   Set gErrhandler = New ErrorHandler
   Set gConColl = New Collection
   Set gConHwnd = New Collection
   Set gUser = New clsUser
   'Set gSASc = SASc5CLI.SASc_5
   
   If Not ConnectServer(gSASc) Then
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   If Not Get_DBMode Then
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   
   If Not gLogOut Then
      Call HideWait
   End If

   '********  New Check Version By Taweewat 20/12/2004 *************
   frmMain.lblProcess.Caption = gConstWaitMassage
   frmMain.Show
   hwnd_frmMainmenu = frmMain.hwnd
   frmMain.Enabled = False
   Screen.MousePointer = 11
   
   '******** client register *************
   Dim blnRegister As Boolean
   blnRegister = GetCheckRegister(frmGhost.DTMC1.GetMAC, frmGhost.DTMC1.GetCName)
   
   
   '******** check version and get app message *************
   If Not GetCheckVersion(frmMain, sApp_Msg, sMsgFileId) Then
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   
   frmMain.lblDatabaseMode.Caption = gDatabaseMode
   frmMain.cStatusBar1.CurrentTime = gCurrentDateTime
   
   '******** get smartis host and port *************
   If Get_HostSmartis Then
   End If
   
   '******** get message file (if message file id exist and smartis host&port exist) *************
   If sMsgFileId <> "" And gHostSmtisNotice <> "" And gPortSmtisNotice <> "" Then
      Dim mSmtis As clsSmtis
      Set mSmtis = New clsSmtis
      If mSmtis.Connect(frmGhost.SmarTISc1, gSmtisConnectType.Notice) Then
         If mSmtis.RecvFile(frmGhost.SmarTISc1, gNoticePath, APP_CODE & gNoticeFileType, sMsgFileId) Then
            frmMain.lblDisplay_msg.filename = gNoticePath & APP_CODE & gNoticeFileType
         End If
         Call mSmtis.DisConnect(frmGhost.SmarTISc1)
      End If
   End If
   
   '''แปะตรงนี้
   frmMain.cmdLogin.Enabled = False
   If blnRegister Then
      frmMain.cmdLogin.Enabled = True
   Else
      'AnotherCase
   End If
   
   frmMain.lblDisplay_msg.Left = 900
   frmMain.lblDisplay_msg.Top = 1840
   frmMain.lblDisplay_msg.Width = 10515
   frmMain.lblDisplay_msg.Height = 4380
   
   frmMain.Enabled = True
   Screen.MousePointer = 0
   '*************************************************


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "main")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Public Function GetServerUserDate(Optional IncludeTime As Boolean = False) As String
On Error GoTo ErrHandle

   GetServerUserDate = ThaiDate(frmMain.cStatusBar1.CurrentTime)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDateTime")
   Err.Raise gErrhandler.LastErrNo, "GetDateTime", gErrhandler.LastErrMsg
End Function

'Sub main()
'On Error GoTo ErrHandle
'
'   Dim fVerifyOK As Boolean
'
'   If App.PrevInstance Then
'      MsgBox App.EXEName & " is already running.", vbCritical, MSG_TITLE_CRITICAL
'      End
'   End If
'
'   Screen.MousePointer = vbArrowHourglass
'
'   fVerifyOK = True
'   Load frmVerStamp
'   If frmVerStamp.ConflictFilesCount > 0 Then
'      frmVerStamp.Show vbModal
'      fVerifyOK = frmVerStamp.m_fOK
'   End If
'   Unload frmVerStamp
'   Set frmVerStamp = Nothing
'
'   If Not fVerifyOK Then
'      End
'   End If
'
'   Screen.MousePointer = vbDefault
'
'   Call InitializeDateData
'   gRuntime = False
'   'gUserName = "Admin"
'   '########## Show  Screen Wait ##################
'
'   Call ShowWait
'   '########## End ################################
'   Call InitVariable
'   frmMain.cStatusBar1.User = gUserName
'
'   Set gErrhandler = New ErrorHandler
'   Set gConColl = New Collection
'   Set gConHwnd = New Collection
'
'   Call HideWait
'
'
'   frmMain.Show
'   hwnd_frmMainmenu = frmMain.hwnd
'   'frmLogin.Show vbModeless, frmMain
'
''   Call Openform_Child(frmMainMenu, , True)
''   If frmMainMenu.Login() Then
''
''   Else
''
''   End If
'
'BEFORE_EXIT:
'    Exit Sub
'ErrHandle:
'    Call gErrhandler.LogError(MODULE_NAME, "main")
'    Err.Raise gErrhandler.LastErrNo, "main", gErrhandler.LastErrMsg
'End Sub
Public Sub TerminateMain()
On Error GoTo ErrHandle
  
  Call UnloadAllForm
  
  If Not gErrhandler Is Nothing Then Set gErrhandler = Nothing
  If Not gConColl Is Nothing Then Set gConColl = Nothing
  If Not gConHwnd Is Nothing Then Set gConHwnd = Nothing
  If Not gSASc Is Nothing Then Set gSASc = Nothing
  
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TerminateMain")
   Err.Raise gErrhandler.LastErrNo, "TerminateMain", gErrhandler.LastErrMsg
End Sub

Public Function ChangetoSql(strData As String) As Boolean
On Error GoTo ErrHandle
Dim strNewData As String
   strNewData = Replace(strData, "*", "%")
   If strNewData = strData Then
      ChangetoSql = True
   Else
      ChangetoSql = False
   End If
   strData = strNewData
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChangetoSql")
   Err.Raise gErrhandler.LastErrNo, "ChangetoSql", gErrhandler.LastErrMsg
End Function


Public Function Format_Org(ByVal pData As String, Optional ByVal isIncludeSpace As Boolean = True) As String
On Error GoTo ErrHandle

   If pData <> "" Then
      If isIncludeSpace Then
         Format_Org = Mid(pData, 1, 3) & "-" & Mid(pData, 4, 2)
      Else
         Format_Org = Replace(pData, "-", "")
      End If
   Else
      Format_Org = gConstOrgFormat
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_Machine")
   Err.Raise gErrhandler.LastErrNo, "Format_Machine", gErrhandler.LastErrMsg
End Function

Public Function Validate_Org(ByVal MskEd As MaskEdBox, Optional isRequire As Boolean = True, Optional ByVal pCaption1 = "", Optional ByVal pCaption2 = "") As Boolean
On Error GoTo ErrHandle
 Dim sFormat As String
 Dim intLenght As Integer
 Dim sOrg As String
 Dim sOrg_code As String
 Dim sOrg_subcode As String
 
   Validate_Org = False
   
   sFormat = gConstOrgFormat
   intLenght = 5
   
   If Not isRequire Then
      If MskEd.Text = sFormat Then Validate_Org = True: GoTo BEFORE_EXIT
   Else
      If MskEd.Text = sFormat Then
        Call GetResMsg(0, GetMsg(Missing_Data, pCaption1), , vbExclamation, MSG_TITLE_EXCLAMATION)
        GoTo BEFORE_EXIT
      End If
      sOrg = Replace(MskEd.Text, "-", "")
      sOrg_code = Mid(Replace(sOrg, "_", ""), 1, 3)
      sOrg_subcode = Mid(sOrg, 4, 2)
      If Len(sOrg_code) = 3 And Trim$(sOrg_subcode) = "__" Then
         MskEd.Text = sOrg_code & "-00"
      End If
   End If
   
   If Len(Replace(Replace(MskEd.Text, "-", ""), "_", "")) < intLenght Then
     Call GetResMsg(0, GetMsg(Invalid_Data, pCaption1, pCaption2), , vbExclamation, MSG_TITLE_EXCLAMATION)
     GoTo BEFORE_EXIT
   Else
     Validate_Org = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Org")
   Err.Raise gErrhandler.LastErrNo, "Validate_Org", gErrhandler.LastErrMsg
End Function

Public Function CheckDateFromTo(pUserDateFrom As String, pUserDateTo As String, pStr1 As String, pStr2 As String) As Boolean
On Error GoTo ErrHandle

   CheckDateFromTo = False
      
      If pUserDateTo <> gConstMskDate Then
      
         If pUserDateFrom = gConstMskDate Then
            MsgBox GetMsg(Missing_Data, pStr1), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         End If
         
         If DateCompare(pUserDateFrom, pUserDateTo) < 0 Then
            Call GetResMsg(0, "ข้อมูล" & pStr1 & " มากกว่า " & pStr2 & " โปรดระบุใหม่" _
                     , , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
      End If
   
   CheckDateFromTo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDateFromTo")
   Err.Raise gErrhandler.LastErrNo, "CheckDateFromTo", gErrhandler.LastErrMsg
End Function

Public Function E6_LoadWarningData(ByRef pSin As Long, ByRef pSout As Long, Optional ByVal pBudgetType As String = "") As Boolean
On Error GoTo ErrHandle
   Dim sServiceName As String

   E6_LoadWarningData = False
   
   sServiceName = "E6_LstWarning"

   pSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSin, "BUDGET_TYPE", pBudgetType) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, sServiceName, pSin, pSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, pSout, , , False) Then GoTo BEFORE_EXIT
      
   E6_LoadWarningData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E6_LoadWarningData")
   Err.Raise gErrhandler.LastErrNo, "E6_LoadWarningData", gErrhandler.LastErrMsg
End Function
