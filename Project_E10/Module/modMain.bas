Attribute VB_Name = "modMain"
Option Explicit
Public Const APP_NAME As String = "ระบบจัดซื้อวัสดุสำนักงาน"
'Public Const APP_CODE As String = "P2EMS10"
Public Const APP_CODE As String = "P3EMS10"
Private Const MODULE_NAME As String = "modMain"
Public Const gConstFormat_16Digit = "99999999999999.99"
Public Const gConstFormat_9Digit = "9999999.99"
Public Const gConstFormat_10 = "9999999999"
Public Const gConstFormat_14 = "99999999999999"

Public Const FORM_MENU_TAB0_CODE As String = "EMSSA01-0"
Public Const F128_OBJ_CODE As String = "EMSSA14"
Public Const F122_OBJ_CODE As String = "EMSSA20"
Public Const ADJ_OBJ_CODE As String = "EMSSA19"
Public Const ADJ_SERVICE_CODE_SEARCH_ORG As String = "SEARCH_ORG"

Public Enum CHK_Checkbox
   CHK_TRUE = 1
   CHK_FALSE = 0
End Enum

Public gCboOfficer As ComboSelect
Public gRuntime As Boolean
Public Const CHECK_PERMISSION As Boolean = True
Public gSaSc As SASc5CLI.SASc_5
Private gLogOut As Boolean
Public glblExpire As String

Public Type F122_DOC_INFO_TYPE
   F122_ID As String
   F122_NO As String
   F101_ID As String
   F101_DATE As String
   ORG_ID As String
   BUDGET_TYPE As String
   
   VAT_TYPE As String
   VAT_RATE As String
   DOC_STATUS As String
   FLAG_QUALIFY As String
End Type

Public Property Let logOut(value_ As Boolean)
   gLogOut = value_
End Property


Sub Main()
On Error GoTo ErrHandle
   Dim sApp_Msg As String
   Dim sMsgFileId As String
   Dim fVerifyOK As Boolean
   
   gRuntime = True
   If App.PrevInstance Then
      MsgBox App.EXEName & " is already running.", vbCritical
      End
   End If
   
   gVersion = App.Major & "." & App.Minor & "." & App.Revision
   
   Call ChkUatMode
   Load frmMain
   Load frmGhost
   
   Call frmGhost.DTMC1.start(modConstants.CONST_DTM_NODE, APP_CODE, gVersion & ".0", App.path)
   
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

      Set gLog = New clsLogFile
      gLog.DayKeepLog = 10
      gLog.ClearLog
      gLog.Enable = True

      '########## Show  Screen Wait ##################
      Call ShowWait
      '########## End ################################
      Call InitVariable
      frmMain.cStatusBar1.User = gUserName
   End If
   
   
   Set gErrhandler = New ErrorHandler
   Set gConColl = New Collection
   Set gConHwnd = New Collection
   Set gUser = New clsUser
   If Not ConnectServer(gSaSc) Then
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
   '************* New ***********
   
   frmMain.lblProcess.Caption = gConstWaitMassage
   frmMain.lblDisplay_msg.FileName = ""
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
   If Not Get_HostSmartis Then
      GoTo CHECK_CLIENT_REGISTER
   End If
   gNoticePath = App.path & "\" & APP_CODE & "\"
   '******** get message file (if message file id exist and smartis host&port exist) *************
   If sMsgFileId <> "" And gHostSmtisNotice <> "" And gPortSmtisNotice <> "" Then
      Dim mSmtis As clsSmtis
      Set mSmtis = New clsSmtis
      If mSmtis.Connect(frmGhost.SmarTISc1, gSmtisConnectType.Notice) Then
         If mSmtis.RecvFile(frmGhost.SmarTISc1, gNoticePath, PREFIX_NOTIC & APP_CODE & gNoticeFileType, sMsgFileId) Then
            frmMain.lblDisplay_msg.FileName = gNoticePath & PREFIX_NOTIC & APP_CODE & gNoticeFileType
         End If
         Call mSmtis.DisConnect(frmGhost.SmarTISc1)
      End If
   End If
   
   '******** check client register *************
CHECK_CLIENT_REGISTER:
   frmMain.cmdLogIn.Enabled = False
   If blnRegister Then
      frmMain.cmdLogIn.Enabled = True
   End If

   frmMain.lblDisplay_msg.Left = 900
   frmMain.lblDisplay_msg.Top = 1840
   frmMain.lblDisplay_msg.Width = 10515
   frmMain.lblDisplay_msg.Height = 4380
   
   frmMain.Enabled = True
   frmMain.lblProcess.Caption = ""
   Screen.MousePointer = 0
   
   
   
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "main")
    Err.Raise gErrhandler.LastErrNo, "main", gErrhandler.LastErrMsg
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

Public Sub ShowMainMenu()
On Error GoTo ErrHandle

   frmEMSMA01.Show

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EndForm")
   Err.Raise gErrhandler.LastErrNo, "EndForm", gErrhandler.LastErrMsg
End Sub

Public Sub HideMainMenu()
On Error GoTo ErrHandle

   frmEMSMA01.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HideMainMenu")
   Err.Raise gErrhandler.LastErrNo, "HideMainMenu", gErrhandler.LastErrMsg
End Sub

Public Sub SetButton(p_iActMode As Enum_ScrMode, Form As Form)
Dim obj As control
   
   With Form
   
      .cmdAdd.Top = 6740
      .cmdEdit.Top = 6740
      .cmdDelete.Top = 6740
      .cmdSave.Top = 6740
      .cmdCancel.Top = 6740
      .cmdSearch.Top = 6740
      .cmdSave.Top = 6740
      .cmdExit.Top = 6740
            
      Select Case p_iActMode
      
         Case Initial
         
            .cmdAdd.Enabled = True
            .cmdEdit.Enabled = True
            .cmdDelete.Enabled = True
            .cmdSave.Enabled = True
            .cmdCancel.Enabled = True
            
            .cmdAdd.Visible = True
            .cmdEdit.Visible = True
            .cmdDelete.Visible = True
            .cmdSearch.Visible = True
            .cmdCancel.Visible = False
            .cmdSave.Visible = False
            .cmdExit.Enabled = True
            .cmdExit.Visible = True
            .cmdSave.Left = 8940
            .cmdCancel.Left = 10320
            .cmdExit.Left = 10320
            
                       
         Case Add
         
            .cmdAdd.Enabled = False
            .cmdEdit.Enabled = False
            .cmdDelete.Enabled = False
            .cmdSave.Enabled = True
            .cmdCancel.Enabled = True
            
            .cmdAdd.Visible = True
            .cmdEdit.Visible = False
            .cmdDelete.Visible = False
            .cmdSearch.Visible = False
            .cmdCancel.Visible = True
            .cmdSave.Visible = True
            
            .cmdExit.Enabled = False
            .cmdExit.Visible = False
            .cmdCancel.Left = 10320
            .cmdSave.Left = 8940
            
         
         Case Edit
         
            .cmdAdd.Enabled = False
            .cmdEdit.Enabled = False
            .cmdDelete.Enabled = False
            .cmdSave.Enabled = True
            .cmdCancel.Enabled = True
            
            .cmdAdd.Visible = False
            .cmdEdit.Visible = True
            .cmdDelete.Visible = False
            .cmdSearch.Visible = False
            .cmdCancel.Visible = True
            .cmdSave.Visible = True
            .cmdExit.Visible = False
            .cmdCancel.Left = 10320
            .cmdSave.Left = 8940
            
            
'         Case Locked
'
'            For Each obj In Form
'                obj.Enabled = False
'            Next
'            .cmdExit.Enabled = True
      End Select
   End With
   
End Sub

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

Public Sub TerminateMain()
On Error GoTo ErrHandle
  Call UnloadAllForm
  If Not gErrhandler Is Nothing Then Set gErrhandler = Nothing
  If Not gConColl Is Nothing Then Set gConColl = Nothing
  If Not gConHwnd Is Nothing Then Set gConHwnd = Nothing
  If Not gSaSc Is Nothing Then Set gSaSc = Nothing
  If Not gUser Is Nothing Then Set gUser = Nothing
  
    
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "TerminateMain")
    Err.Raise gErrhandler.LastErrNo, "TerminateMain", gErrhandler.LastErrMsg
End Sub

Public Sub ModDisConnect()
On Error GoTo ErrHandle

  If Not gSaSc Is Nothing Then
      Call DisConnect(gSaSc)
  End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DisConnect")
   Err.Raise gErrhandler.LastErrNo, "DisConnect", gErrhandler.LastErrMsg
End Sub

Public Function GetOfficeMatType(txtOfficeMatTypeCode As control, txtOfficeMatTypeName As control) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

GetOfficeMatType = False

   sServiceName = "E10_GetOfficeMatType"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_CODE", txtOfficeMatTypeCode.Text) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   txtOfficeMatTypeCode.Text = SASDGetValue(gSaSc, lngSout, "OFFICE_MAT_TYPE_CODE")
   txtOfficeMatTypeCode.id = SASDGetValue(gSaSc, lngSout, "OFFICE_MAT_TYPE_ID")
   txtOfficeMatTypeName.Text = SASDGetValue(gSaSc, lngSout, "OFFICE_MAT_TYPE_NAME")

GetOfficeMatType = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetOfficeMatMake")
   Err.Raise gErrhandler.LastErrNo, "GetOfficeMatMake", gErrhandler.LastErrMsg
End Function

Public Function OnClickMatType(txtMatTypeCode As control, txtMatTypeName As control) As Boolean
On Error GoTo ErrHandle
Dim frm As frmEMSSA04
Set frm = New frmEMSSA04

OnClickMatType = False

   frm.Show vbModal
   
   If frm.P_SELECTED Then
   
      txtMatTypeCode.Text = frm.P_MAT_TYPE_CODE
      txtMatTypeCode.id = frm.P_MAT_TYPE_ID
      txtMatTypeName.Text = frm.P_MAT_TYPE_NAME
      
   End If

Set frm = Nothing

OnClickMatType = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnClickMatType")
   Err.Raise gErrhandler.LastErrNo, "OnClickMatType", gErrhandler.LastErrMsg
End Function

Public Function OnClickMatMake(txtMakeCode As control, txtMakeName As control) As Boolean
On Error GoTo ErrHandle
Dim frmFindMake As frmEMSSA06
Set frmFindMake = New frmEMSSA06
OnClickMatMake = False

   frmFindMake.Show vbModal
   
   If frmFindMake.P_SELECTED Then
   
      txtMakeCode.Text = frmFindMake.P_MAT_MAKE_CODE
      txtMakeCode.id = frmFindMake.P_MAT_MAKE_ID
      txtMakeName.Text = frmFindMake.P_MAT_MAKE_NAME
      
   End If

Set frmFindMake = Nothing

OnClickMatMake = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnClickMake")
   Err.Raise gErrhandler.LastErrNo, "OnClickMake", gErrhandler.LastErrMsg
End Function

Public Function ConcatOffMatDetail(Optional ByVal pOffMatCode As String = "", Optional ByVal pOffMatName As String = "", Optional ByVal pMakeName As String = "", Optional ByVal pMadeIn As String = "") As String
On Error GoTo ErrHandle
   Dim retStr As String
   
   retStr = ""
   If pOffMatCode <> "" Then
      retStr = pOffMatCode
   End If
   
   If pOffMatName <> "" Then
      If retStr <> "" Then
         retStr = retStr & " " & pOffMatName
      Else
         retStr = pOffMatName
      End If
   End If
   
   If pMakeName <> "" Then
      If retStr <> "" Then
         retStr = retStr & " " & pMakeName
      Else
         retStr = pMakeName
      End If
   End If
   
   If pMadeIn <> "" Then
      If retStr <> "" Then
         retStr = retStr & Space(5) & pMadeIn
      Else
         retStr = pMadeIn
      End If
   End If
   
   ConcatOffMatDetail = retStr
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ConcatOffMatDetail")
   Err.Raise gErrhandler.LastErrNo, "ConcatOffMatDetail", gErrhandler.LastErrMsg
End Function

Public Function E10_LoadWarningData(ByVal srhGrg As String, ByRef pSin As Long, ByRef pSout As Long) As Boolean
On Error GoTo ErrHandle
Dim sServiceName As String

   E10_LoadWarningData = False
   
   sServiceName = "E10_LstWarning"

   pSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSin, "SRH_ORG", srhGrg) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, pSin, pSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, pSout, , , False) Then GoTo BEFORE_EXIT
      
   E10_LoadWarningData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
