Attribute VB_Name = "modMain"
Option Explicit

Public Const APP_NAME = "ระบบบริหารเครื่องจักรกล"
'Public Const APP_CODE = "P2EMS3"
Public Const APP_CODE = "P3EMS3"
Public gSASc As SASc5CLI.SASc_5
Public gRuntime As Boolean
Private Const MODULE_NAME As String = "modMain"

Public Const PRODUCTION_MODE = True
Public Const CHECK_PERMISSION = True

Public SystemCode As String
Public Const CONST_SYSTEM_CODE_E3 = "L"
Public Const CONST_SYSTEM_CODE_E4 = "R"
Public Const CONST_SYSTEM_CODE_E7 = "S"

'################ E3 #############################
Public Const CONST_EMSF302_DESC = "ใบเบิก - จ่ายอะไหล่"
Public Const CONST_EMSF302_FLAG = "EMSF302"
Public Const CONST_EMSF303_DESC = "ใบสั่งการบริการหล่อลื่น"
Public Const CONST_EMSF303_FLAG = "EMSF303"
Public Const CONST_EMSF305_DESC = "ใบสั่งจ่ายน้ำมัน"
Public Const CONST_EMSF305_FLAG = "EMSF305"
Public Const CONST_EMSF307_DESC = "ตารางการบำรุงรักษาและบริการหล่อลื่น"
Public Const CONST_EMSF307_FLAG = "EMSF307"
Public Const CONST_EMSF401_DESC = "ใบรายงานขอซ่อมเครื่องจักร / ยานพาหนะอุปกรณ์"
Public Const CONST_EMSF401_FLAG = "EMSF401"
Public Const CONST_EMSF402_DESC = "ใบสั่งงานและบันทึกการซ่อม"
Public Const CONST_EMSF402_FLAG = "EMSF402"
Public Const CONST_EMSF403_DESC = "ใบบันทึกงานซ่อม หรือ บริการส่วนเอกชน"
Public Const CONST_EMSF403_FLAG = "EMSF403"

'################ E5 #############################
Public Enum CHK_Checkbox
   CHK_TRUE = 1
   CHK_FALSE = 0
End Enum

Public Const gConst_INDEX_NOT_USED = "-1"  ' ดัชนีที่เราไม่ได้กำหนด
Public Const FLAG_Y = "Y"
Public Const FLAG_N = "N"
Public Const FLAG_A = "A"
Public Const FLAG_Y_NAME = "ประจำปี"
Public Const FLAG_N_NAME = "ระหว่างปี"
Public Const FLAG_A_NAME = "ทั้งหมด"
Public Const gConstFLAG_YEARLY_Y = "ประจำปี"
Public Const gConstFLAG_YEARLY_N = "ระหว่างปี"
Public Const gConstREPAIR_Y = "ซ่อม"
Public Const gConstREPAIR_N = "ไม่ซ่อม"
Public Const gConstFormat_16Digit = "99999999999999.99"
Public Const gConstREPAIR_VALUE = "X"
Public Const gConstFLAG_PLAN = "P"  '/* แผน */
Public Const gConstFLAG_ACTUAL = "A"  '/* ผล */
Public Const gConstFLAG_PLAN_NAME = "แผน"  '/* "P"*/
Public Const gConstFLAG_ACTUAL_NAME = "ผล" '/* "A" */
Public Const gConstEVALUATE_TYPE_MAJOR_REPAIR = "M"  ' /* ตรวจสภาพหลังซ่อมใหญ่ */
Public Const gConstEVALUATE_TYPE_GENERAL = "G" ' /* ตรวจสภาพทั่วไป */

Public Const gConstREPAIR_DOC_STATUS_OTHER_ORG = "O"  '/* ให้หน่วยงานอื่นสามารถซ่อมได้  */
Public Const gConstREPAIR_DOC_STATUS_CLOSE = "C"   '/* ปิดการอนุมัติให้หน่วยงานอื่นสามารถซ่อมได้ */

Public Const gConstEDIT_DOC = "แก้ไขเอกสารได้"
Public Const gConstNotEDIT_DOC = "แก้ไขเอกสารไม่ได้"

'############## Flag เกินเท่า #####################
Public Const gConstFLAG_EXCEED_Y = "เกิน" ' Y: เกิน
Public Const gConstFLAG_EXCEED_N = "ไม่เกิน" ' N : ไม่เกิน
'##################################################

Public Const gConstREPAIR_TYPE_EMERGENCY = "Q" ' ซ่อมฉุกเฉิน

'############# E4 #############
 Public Const gConstSTOCK_E7 = "1"  'เบิกเพื่อเข้าคลัง
 Public Const gConst_STOCK_LUBRICATE = "2"  'เบิกเข้าโรงงาน/หน่วยหล่อลื่น

Public glblExpire As String
Public gCboOfficer As ComboSelect
Public gCboEngineer As ComboSelect
Private gLogOut As Boolean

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
   
   Call ChangeBudgetEquipType("F")
   
   gVersion = App.Major & "." & App.Minor & "." & App.Revision
   
   Load frmMain
   Load frmGhost
   
   Call frmGhost.DTMC1.start(modConstants.CONST_DTM_NODE, APP_CODE, gVersion & ".0", App.path)
      
   frmMain.Hide

'   Load frmMain
'   Load frmGhost
'
'   '#### 15/12/2010
'   Call frmGhost.DTMC1.start(modConstants.CONST_DTM_NODE, APP_CODE, App.Major & "." & App.Minor & "." & App.Revision & ".0", App.path)

'===================================================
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

   Set gErrhandler = New ErrorHandler
   Set gConColl = New Collection
   Set gConHwnd = New Collection
   Set gUser = New clsUser
   

'--- FOR CHECK VERSION STAMP --------------------

   fVerifyOK = True
   Call InitializeDateData
   
   If Not gLogOut Then
      Load frmVerStamp
      If frmVerStamp.ConflictFilesCount > 0 Then
         frmVerStamp.show vbModal
         fVerifyOK = frmVerStamp.m_fOK
      End If
      Unload frmVerStamp
      Set frmVerStamp = Nothing
      
            If Not fVerifyOK Then
               End
               Exit Sub
            End If
      '------------------------------------------------
      gUserName = ""
      gTitle = App.Title
      gVersion = App.Major & "." & App.Minor & "." & App.Revision
      Screen.MousePointer = vbDefault
      Call ShowWait
      frmMain.cStatusBar1.User = gUserName
      frmMain.cStatusBar1.Version = gVersion
      Call InitVariable
   End If
   Set gLog = New clsLogFile
   gLog.DayKeepLog = 1
   gLog.ClearLog
   gLog.Enable = True
   frmMain.Hide
   If Not ConnectServer(gSASc) Then
      Unload frmMain
      Unload frmWait
      End
      GoTo BEFORE_EXIT
   End If
   If Not Get_DBMode Then
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   
   If Not gLogOut Then
      Call HideWait
   End If
   
  
'   frmMain.Label2.Caption = frmMain.Label2.Caption & " - " & "การซ่อมเครื่องจักรกล"
   frmMain.lblProcess.Caption = gConstWaitMassage
   frmMain.show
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
   
   '******** get message file (if message file id exist and smartis host&port exist) *************
   If sMsgFileId <> "" And gHostSmtisNotice <> "" And gPortSmtisNotice <> "" Then
      Dim mSmtis As clsSmtis
      Set mSmtis = New clsSmtis
      If mSmtis.Connect(frmGhost.SmarTISc1, gSmtisConnectType.Notice) Then
         If mSmtis.RecvFile(frmGhost.SmarTISc1, gNoticePath, APP_CODE & gNoticeFileType, sMsgFileId) Then
            frmMain.lblDisplay_msg.FileName = gNoticePath & APP_CODE & gNoticeFileType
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
   frmMain.lblDisplay_msg.width = 10515
   frmMain.lblDisplay_msg.Height = 4380
   
   frmMain.Enabled = True
   Screen.MousePointer = 0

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
   err.Raise gErrhandler.LastErrNo, "GetDateTime", gErrhandler.LastErrMsg
End Function
Public Function SCREENNO(pMODULE_NAME As String) As String
On Error GoTo ErrHandle

   Dim strScreenNo As String
   Dim lngLen As Long

   SCREENNO = ""
   lngLen = Len(pMODULE_NAME)
   strScreenNo = Right$(pMODULE_NAME, lngLen - 3)
   SCREENNO = strScreenNo

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ScreenNo")
   err.Raise gErrhandler.LastErrNo, "ScreenNo", gErrhandler.LastErrMsg
End Function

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
    err.Raise gErrhandler.LastErrNo, "TerminateMain", gErrhandler.LastErrMsg
End Sub

Public Sub ShowMainMenu()
On Error GoTo ErrHandle

frmMainMenu.show

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EndForm")
   err.Raise gErrhandler.LastErrNo, "EndForm", gErrhandler.LastErrMsg
End Sub

Public Sub HideMainMenu()
On Error GoTo ErrHandle

frmMainMenu.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HideMainMenu")
   err.Raise gErrhandler.LastErrNo, "HideMainMenu", gErrhandler.LastErrMsg
End Sub

'Public Function DisConnect(ByRef mSASc As SASc5CLI.SASc_5) As Boolean
'On Error GoTo ErrHandle
'
'   If Not mSASc.DisConnect Then
'      MsgBox "DisConnect Error : " & mSASc.GetLastError
'   End If
'
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "DisConnect")
'   Err.Raise gErrhandler.LastErrNo, "DisConnect", gErrhandler.LastErrMsg
'End Function

'Public Sub CreateLog(ByRef mSASc As SASc5CLI.SASc_5)
'On Error GoTo ErrHandle
'
'mSASc.LogDir = App.Path & "\Log\"
'If Len(Dir$(mSASc.LogDir, vbDirectory)) = 0 Then
'   MkDir mSASc.LogDir
'End If
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "CreateLog")
'   Err.Raise gErrhandler.LastErrNo, "CreateLog", gErrhandler.LastErrMsg
'End Sub

Public Sub SASDGet_Return(ByRef mSASc As SASc5CLI.SASc_5, ByVal pSASD As Long, ByRef pCode As Long, ByRef pMsg As String)
On Error GoTo ErrHandle

   pCode = Val(mSASc.SASDGetValue(pSASD, "RET_CODE"))
   pMsg = mSASc.SASDGetValue(pSASD, "RET_MSG")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SASDGet_Return")
   err.Raise gErrhandler.LastErrNo, "SASDGet_Return", gErrhandler.LastErrMsg
End Sub

Public Function GetDocName(pDocCode As String) As String
On Error GoTo ErrHandle
   
   Dim strDocName As String
   
   Select Case pDocCode
      Case CONST_EMSF302_FLAG
         strDocName = CONST_EMSF302_DESC
      Case CONST_EMSF303_FLAG
         strDocName = CONST_EMSF303_DESC
      Case CONST_EMSF305_FLAG
         strDocName = CONST_EMSF305_DESC
      Case CONST_EMSF307_FLAG
         strDocName = CONST_EMSF307_DESC
      Case CONST_EMSF401_FLAG
         strDocName = CONST_EMSF401_DESC
      Case CONST_EMSF402_FLAG
         strDocName = CONST_EMSF402_DESC
      Case CONST_EMSF403_FLAG
         strDocName = CONST_EMSF403_DESC
      Case Else
         strDocName = ""
   End Select
   GetDocName = strDocName
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDocName")
   err.Raise gErrhandler.LastErrNo, "GetDocName", gErrhandler.LastErrMsg
End Function

Public Function GetSP_DESC(pSP_ID As Long) As String
On Error GoTo ErrHandle

   Dim strSP_ID As String

   GetSP_DESC = ""
   
   If pSP_ID = 1 Then
      strSP_ID = SP_DESC1
   ElseIf pSP_ID = 2 Then
      strSP_ID = SP_DESC2
   ElseIf pSP_ID = 3 Then
      strSP_ID = SP_DESC3
   End If
   
   GetSP_DESC = strSP_ID

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetSP_DESC")
   err.Raise gErrhandler.LastErrNo, "GetSP_DESC", gErrhandler.LastErrMsg
End Function

Public Function GetSP_DESC_SH(pSP_ID As Long) As String
On Error GoTo ErrHandle

   Dim strSP_ID As String

   GetSP_DESC_SH = ""
   
   If pSP_ID = 1 Then
      strSP_ID = SP_DESC_SH1
   ElseIf pSP_ID = 2 Then
      strSP_ID = SP_DESC_SH2
   ElseIf pSP_ID = 3 Then
      strSP_ID = SP_DESC_SH3
   End If
   
   GetSP_DESC_SH = strSP_ID

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetSP_DESC_SH")
   err.Raise gErrhandler.LastErrNo, "GetSP_DESC_SH", gErrhandler.LastErrMsg
End Function

Public Function GetServiceTypeDesc(pServiceTypeID As Long, Optional ByRef pFlag As String) As String
On Error GoTo ErrHandle

   Dim strDesc As String
   
   GetServiceTypeDesc = ""
   
   Select Case pServiceTypeID
      Case 1
         pFlag = SEVICE_TYPE_CENTER_FLAG
         strDesc = SEVICE_TYPE_CENTER_DESC
      Case 2
         pFlag = SEVICE_TYPE_CAR_FLAG
         strDesc = SEVICE_TYPE_CAR_DESC
      Case 3
         pFlag = SEVICE_TYPE_WARRANTY_FLAG
         strDesc = SEVICE_TYPE_WARRANTY_DESC
      Case 4
         pFlag = SEVICE_TYPE_PRIVATE_FLAG
         strDesc = SEVICE_TYPE_PRIVAT_DESC
   End Select

   GetServiceTypeDesc = strDesc

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetServiceTypeDesc")
   err.Raise gErrhandler.LastErrNo, "GetServiceTypeDesc", gErrhandler.LastErrMsg
End Function

Public Function GetServiceTypeDesc2(pFlag As String) As String
On Error GoTo ErrHandle

   Dim strDesc As String

   GetServiceTypeDesc2 = ""

   Select Case pFlag
      Case SEVICE_TYPE_CENTER_FLAG
         strDesc = SEVICE_TYPE_CENTER_DESC
      Case SEVICE_TYPE_CAR_FLAG
         strDesc = SEVICE_TYPE_CAR_DESC
      Case SEVICE_TYPE_WARRANTY_FLAG
         strDesc = SEVICE_TYPE_WARRANTY_DESC
      Case SEVICE_TYPE_PRIVATE_FLAG
         strDesc = SEVICE_TYPE_PRIVAT_DESC
   End Select
   
   GetServiceTypeDesc2 = strDesc
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetServiceTypeDesc2")
   err.Raise gErrhandler.LastErrNo, "GetServiceTypeDesc2", gErrhandler.LastErrMsg
End Function

Public Function GetFlagForJobDesc(pFlag As String)
On Error GoTo ErrHandle

   Dim strDesc As String
   
   GetFlagForJobDesc = ""
   
   Select Case pFlag
      Case FLAG_FOR_JOB_ALL_FLAG
         strDesc = FLAG_FOR_JOB_ALL_DESC
      Case FLAG_FOR_JOB_LUBRICATE_FLAG
         strDesc = FLAG_FOR_JOB_LUBRICATE_DESC
      Case FLAG_FOR_JOB_EMERGENCY_FLAG
         strDesc = FLAG_FOR_JOB_EMERGENCY_DESC
      Case FLAG_FOR_JOB_OTHER_FLAG
         strDesc = FLAG_FOR_JOB_OTHER_DESC
      Case FLAG_FOR_JOB_REPAIR_FLAG
         strDesc = FLAG_FOR_JOB_REPAIR_DESC
   End Select
   
   GetFlagForJobDesc = strDesc

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetFlagForJobDesc")
   err.Raise gErrhandler.LastErrNo, "GetFlagForJobDesc", gErrhandler.LastErrMsg
End Function

Public Sub InitCombo_FlagForJob(pCbo As ComboBox, ByRef pFlag() As String)
On Error GoTo ErrHandle

   ReDim pFlag(3) As String
   pCbo.Clear
   
   pFlag(0) = FLAG_FOR_JOB_LUBRICATE_FLAG
   pCbo.AddItem FLAG_FOR_JOB_LUBRICATE_DESC
   pFlag(1) = FLAG_FOR_JOB_REPAIR_FLAG
   pCbo.AddItem FLAG_FOR_JOB_REPAIR_DESC
   pFlag(2) = FLAG_FOR_JOB_OTHER_FLAG
   pCbo.AddItem FLAG_FOR_JOB_OTHER_DESC
   pFlag(3) = FLAG_FOR_JOB_ALL_FLAG
   pCbo.AddItem FLAG_FOR_JOB_ALL_DESC

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCombo_FlagForJob")
   err.Raise gErrhandler.LastErrNo, "InitCombo_FlagForJob", gErrhandler.LastErrMsg
End Sub



Public Function FloatKey(pKeyAscii As Integer, pText As String) As Long
On Error GoTo ErrHandle

   If (pKeyAscii > 32 And pKeyAscii < 48 And pKeyAscii <> 46) Or (pKeyAscii > 57) Then
      FloatKey = 0
      GoTo BEFORE_EXIT
   End If
   If InStr(pText, ".") > 0 And pKeyAscii = 46 Then
      FloatKey = 0
      GoTo BEFORE_EXIT
   End If
   FloatKey = pKeyAscii

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FloatKey")
   err.Raise gErrhandler.LastErrNo, "FloatKey", gErrhandler.LastErrMsg
End Function

Public Sub ClearMsk_DOH_Code(pMsk As MaskEdBox)
On Error GoTo ErrHandle

   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
      pMsk.Text = gConstMachineFormat8
   Else
      pMsk.Text = gConstMachineFormat9
   End If
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearMsk_DOH_Code")
   err.Raise gErrhandler.LastErrNo, "ClearMsk_DOH_Code", gErrhandler.LastErrMsg
End Sub

Public Function ReplaceMask(pStr As String) As String
On Error GoTo ErrHandle

   ReplaceMask = ""
   
   pStr = Replace(pStr, "_", "")
   pStr = Replace(pStr, "-", "")
   
   ReplaceMask = pStr
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ReplaceMask")
   err.Raise gErrhandler.LastErrNo, "ReplaceMask", gErrhandler.LastErrMsg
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
            MsgBox GetMsg(Invalid_Data, pStr1), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         End If
         
      End If
   
   CheckDateFromTo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDateFromTo")
   err.Raise gErrhandler.LastErrNo, "CheckDateFromTo", gErrhandler.LastErrMsg
End Function

Public Function FindItemComboBox(cbo As ComboBox, strFind As String) As Long
On Error GoTo ErrHandle

   Dim i As Long
   
   FindItemComboBox = -1
   
   For i = 0 To cbo.ListCount - 1
      If cbo.List(i) = strFind Then
         Exit For
      End If
   Next i
   
   If i >= cbo.ListCount Then
      i = -1
      If cbo.Style = 0 Then
         cbo.Text = strFind
      End If
   End If
   
   FindItemComboBox = i

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FindItemComboBox")
   err.Raise gErrhandler.LastErrNo, "FindItemComboBox", gErrhandler.LastErrMsg
End Function

Public Function Validate_Year(txtYear As SmartTextBox, Optional ByVal blnRequire As Boolean = True, Optional ByVal sCaption As String = "") As Boolean
On Error GoTo ErrHandle
Validate_Year = False
If Not blnRequire Then
   If Trim$(txtYear.Text) = "" Then Validate_Year = True: GoTo BEFORE_EXIT
End If

If Trim$(sCaption) = "" Then sCaption = "ประจำปีงบประมาณ"

If Trim$(txtYear.Text) = "" Then
   Call GetResMsg(ERR_CODE_DATA_NOT_NULL, sCaption, , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
Else
   If Not IsNumeric(txtYear.Text) Or Len(txtYear.Text) <> 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, sCaption, " [ตัวเลข 4 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      'Call GetResMsg(0, GetMsg(Invalid_Data, sCaption, " [YYYY ไม่น้อยกว่า " & gConstYearLimit & "]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Val(Trim$(txtYear.Text)) < Val(gConstYearLimit) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, sCaption, " [YYYY ไม่น้อยกว่า " & gConstYearLimit & "]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
End If

Validate_Year = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Year")
   err.Raise gErrhandler.LastErrNo, "Validate_Year", gErrhandler.LastErrMsg
End Function

Public Function Validate_Org(ByVal MskEd As MaskEdBox, Optional isRequire As Boolean = True, Optional ByVal pCaption1 = "", Optional ByVal pCaption2 = "") As Boolean
On Error GoTo ErrHandle
 Dim sFormat As String
 Dim intLenght As Integer
 Dim sOrg As String
 Dim sOrg_Code As String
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
      sOrg_Code = mID(Replace(sOrg, "_", ""), 1, 3)
      sOrg_subcode = mID(sOrg, 4, 2)
      If Len(sOrg_Code) = 3 And Trim$(sOrg_subcode) = "__" Then
         MskEd.Text = sOrg_Code & "-00"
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
   err.Raise gErrhandler.LastErrNo, "Validate_Org", gErrhandler.LastErrMsg
End Function

Public Function YearMonth(pYYYYMM As String, Optional pShortMonth As Boolean = False, Optional ByRef pStrMonth As String, Optional ByRef pStringYear As String) As String
On Error GoTo ErrHandle

   Dim strYear As String
   Dim strMonth As String
   Dim lngMonth As Long

   strYear = Left$(pYYYYMM, 4)
   
   strMonth = Right$(pYYYYMM, 2)
   lngMonth = Val(strMonth)
   
   If Len(LongMonthTH(1)) = 0 Then
      Call InitializeDateData
   End If
   
   If lngMonth > 0 And lngMonth <= 12 Then
      If pShortMonth Then
         strMonth = ShortMonthTH(lngMonth)
         YearMonth = strMonth & " " & strYear
      Else
         strMonth = LongMonthTH(lngMonth)
         YearMonth = strMonth & " พ.ศ. " & strYear
      End If
   End If
   
   pStrMonth = strMonth
   pStringYear = strYear

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "YearMonth")
   err.Raise gErrhandler.LastErrNo, "YearMonth", gErrhandler.LastErrMsg
End Function

Public Function GetMaxDay(pMonth, pEngYear) As Long
On Error GoTo ErrHandle
   
   Dim lngMonth As Long
   Dim lngYear As Long
   
   GetMaxDay = 0
   
   lngMonth = Val(pMonth)
   lngYear = Val(pEngYear)
   If lngMonth <= 0 Or lngMonth > 12 Then
      GoTo BEFORE_EXIT
   End If
   
    Select Case lngMonth
        Case 1, 3, 5, 7, 8, 10, 12
            GetMaxDay = 31
        Case 2
            If ((lngYear Mod 4 = 0) And ((lngYear Mod 100 <> 0) Or (lngYear Mod 400 = 0))) Then
                GetMaxDay = 29
            Else
                GetMaxDay = 28
            End If
        Case 4, 6, 9, 11
            GetMaxDay = 30
    End Select
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetMaxDay")
   err.Raise gErrhandler.LastErrNo, "GetMaxDay", gErrhandler.LastErrMsg
End Function

Public Function FormatMeter(ByVal pMeterT As String, ByVal pMeterD As String, Optional ByVal pSpId As String) As String
On Error GoTo ErrHandle

   Dim strMeterTD As String

   If Len(pMeterD) = 0 Or Len(pMeterT) = 0 Then
      FormatMeter = ""
      GoTo BEFORE_EXIT
   End If

   If pSpId = "2" Then
      strMeterTD = pMeterT
   Else
      If pMeterT <> pMeterD And Val(pMeterD) >= 0 Then
         strMeterTD = "(" & pMeterD & ") " & pMeterT
      Else
         strMeterTD = pMeterT
      End If
   End If

   FormatMeter = strMeterTD

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FormatMeter")
   err.Raise gErrhandler.LastErrNo, "FormatMeter", gErrhandler.LastErrMsg
End Function

Public Function Format_Org(ByVal pData As String, Optional ByVal isIncludeSpace As Boolean = True) As String
On Error GoTo ErrHandle

   If pData <> "" Then
      If isIncludeSpace Then
         Format_Org = mID(pData, 1, 3) & "-" & mID(pData, 4, 2)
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
   err.Raise gErrhandler.LastErrNo, "Format_Machine", gErrhandler.LastErrMsg
End Function

Public Sub InitMaskMachine(pMsk As MaskEdBox)
On Error GoTo ErrHandle

   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
      pMsk.Mask = gConstMachineMask8
   Else
      pMsk.Mask = gConstMachineMask9
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitMaskMachine")
   err.Raise gErrhandler.LastErrNo, "InitMaskMachine", gErrhandler.LastErrMsg
End Sub

Public Sub ShowOverLimit(ByVal pRetCode As Long, ByVal lngRowCount As Long, Optional ByVal pMsg As String, Optional ByVal pMsgThai As String)
On Error GoTo ErrHandle

   If pRetCode = RET_OVER_MAX_LIMIT_ROW Then
      gDetail = pMsg
      If Len(pMsgThai) > 0 Then
         MsgBox pMsgThai, vbExclamation
      Else
         'MsgBox GetMsg(Over_Limit_Data_Return), vbExclamation
         Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & lngRowCount & " Records]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowOverLimit")
   err.Raise gErrhandler.LastErrNo, "ShowOverLimit", gErrhandler.LastErrMsg
End Sub

Public Function Global_Validate_EQ_TypeCode(txtEq_TypeCode As SmartTextBox, txtDesc_EQ_Type_Code As SmartTextBox, ByVal pCation As String, Optional ByVal isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle

Global_Validate_EQ_TypeCode = False

If Not isRequire Then
   If Trim$(txtEq_TypeCode.Text) = "" Then
      Global_Validate_EQ_TypeCode = True
      GoTo BEFORE_EXIT
   End If
End If

If Trim$(txtEq_TypeCode.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
Else
   If Not IsNumeric(txtEq_TypeCode.Text) Then
        Call GetResMsg(0, GetMsg(Invalid_Data, pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
        GoTo BEFORE_EXIT
   End If
End If

If Not Global_Check_Type_machine(txtEq_TypeCode, pCation) Then
   GoTo BEFORE_EXIT
Else
   If Not Global_GetEQ_Type_Code(txtEq_TypeCode, txtDesc_EQ_Type_Code, pCation) Then
      GoTo BEFORE_EXIT
   End If
End If

Global_Validate_EQ_TypeCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Global_Validate_EQ_TypeCode")
   err.Raise gErrhandler.LastErrNo, "Global_Validate_EQ_TypeCode", gErrhandler.LastErrMsg
End Function

Public Function Global_Check_Type_machine(txtEqType As SmartTextBox, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
Global_Check_Type_machine = False
If Len(txtEqType.Text) <> 2 Then
   Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, "[ตัวเลข 2 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If
Global_Check_Type_machine = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Global_Check_Type_machine")
   err.Raise gErrhandler.LastErrNo, "Global_Check_Type_machine", gErrhandler.LastErrMsg
End Function

Private Function Global_GetEQ_Type_Code(txtEqType As SmartTextBox, txtDescEqType As SmartTextBox, ByVal pCation As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sEQ_Type As String
Dim pData(1) As String
Dim mServiceName As String
Global_GetEQ_Type_Code = False

sEQ_Type = Trim$(txtEqType.Text)

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEQ_Type) Then GoTo BEFORE_EXIT

mServiceName = "E1_GetEquipType"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If Val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf Val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME")
pData(1) = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME_EN")
txtDescEqType.Text = pData(0)

Global_GetEQ_Type_Code = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Global_GetEQ_Type_Code")
   err.Raise gErrhandler.LastErrNo, "Global_GetEQ_Type_Code", gErrhandler.LastErrMsg
End Function


Public Function Global_Validate_EQ_Type_Code_FromTo(ByRef txtEQ_Type_CodeFrom As SmartTextBox, ByRef txtEQ_Type_CodeTo As SmartTextBox, ByRef txtDescEQ_Type_CodeFrom As SmartTextBox, ByRef txtDescEQ_Type_CodeTo As SmartTextBox, Optional ByVal isRequireFrom As Boolean = True, Optional ByRef isFocusFrom As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim Index As Long
Dim sMsg As String
   
      Global_Validate_EQ_Type_Code_FromTo = False

      If Not isRequireFrom Then
         If Trim$(txtEQ_Type_CodeFrom.Text) = "" And Trim$(txtEQ_Type_CodeTo.Text) = "" Then
            Global_Validate_EQ_Type_Code_FromTo = True
            GoTo BEFORE_EXIT
         End If
      End If

''############################## รหัสประเภทเครื่องจักรกล ########################################
      
      sMsg = "รหัสประเภทเครื่องจักรกลจาก"
      
      If Not Global_Validate_EQ_TypeCode(txtEQ_Type_CodeFrom, txtDescEQ_Type_CodeFrom, sMsg, True) Then
         isFocusFrom = True
         GoTo BEFORE_EXIT
      End If
      
      sMsg = "รหัสประเภทเครื่องจักรกลถึง"
      
      If Trim$(txtEQ_Type_CodeTo.Text) = "" Then
         txtEQ_Type_CodeTo.Text = txtEQ_Type_CodeFrom.Text    ' set  รหัสประเภทเครื่องจักรกล จาก ให้ ถึง
         txtDescEQ_Type_CodeTo.Text = txtDescEQ_Type_CodeFrom.Text
         GoTo STEP_OUT_EQ_TYPE
      End If
      
      If Not Global_Validate_EQ_TypeCode(txtEQ_Type_CodeTo, txtDescEQ_Type_CodeTo, sMsg, True) Then
         isFocusFrom = False
         GoTo BEFORE_EXIT
      End If
      
STEP_OUT_EQ_TYPE:
      
      If Val(Replace(Replace(txtEQ_Type_CodeFrom.Text, "-", ""), "_", "")) > Val(Replace(Replace(txtEQ_Type_CodeTo.Text, "-", ""), "_", "")) Then
         Call GetResMsg(0, "ข้อมูลไม่ถูกต้องรหัสประเภทเครื่องจักรกล จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
         isFocusFrom = True
         GoTo BEFORE_EXIT
      End If

   Global_Validate_EQ_Type_Code_FromTo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Global_Validate_EQ_Type_Code_FromTo")
   err.Raise gErrhandler.LastErrNo, "Global_Validate_EQ_Type_Code_FromTo", gErrhandler.LastErrMsg
End Function

Public Function Format_PetrolQuantity(ByVal pQuantity, Optional ByVal pNullisZero As Boolean = False) As String
On Error GoTo ErrHandle
   
   Dim lngValue As Long
   Dim strResult As String
   
   Format_PetrolQuantity = ""
   
   If Len(CStr(pQuantity)) = 0 Then
      If pNullisZero Then
         strResult = "0"
      Else
         strResult = ""
      End If
   Else
      lngValue = Val(pQuantity)
      If lngValue <> Val(pQuantity) Then
         strResult = Format$(pQuantity, "0.0")
      Else
         strResult = Format$(pQuantity, "0")
      End If
   End If
   
   Format_PetrolQuantity = strResult
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_PetrolQuantity")
   err.Raise gErrhandler.LastErrNo, "Format_PetrolQuantity", gErrhandler.LastErrMsg
End Function

Public Function CHalf(pValue As String) As String
On Error GoTo ErrHandle

   Dim strResult As String
   Dim strValue As String
   Dim lngInstr As Long
   Dim lngValue As Long
   Dim lngDecade As Long

   CHalf = ""
   
   lngValue = Val(pValue)
   lngInstr = InStr(pValue, ".")
   If lngInstr > 0 Then
      strValue = Format$(pValue, "0.00")
      lngDecade = Val(mID$(strValue, lngInstr + 1))
      If lngDecade = 50 Then
         strResult = pValue
      Else
         strResult = CStr(lngValue)
      End If
   Else
      strResult = pValue
   End If
   
   CHalf = strResult

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FloatKey")
   err.Raise gErrhandler.LastErrNo, "FloatKey", gErrhandler.LastErrMsg
End Function

Public Function LstRepairReqPartStock(ByVal repairReqID As String, ByRef data As Collection) As Boolean
On Error GoTo ErrHandle
   
   Const headerColumn As Integer = 6
   Const detailColumn As Integer = 9
   
   Dim serviceName As String
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   Dim rowCount As Long
   Dim rowCountD As Long
   Dim colCount As Long
   Dim colCountD  As Long
   Dim i As Long
   Dim j As Long
   Dim k As Long
   
   Dim clsData As clsRepairReqPartStock
   
   Dim dCArray As CGrdArray
   
   Dim pData() As String
   Dim tmpData() As String
   Dim start() As Long
   Dim eof() As Boolean
   
   Dim pDataD() As String
   Dim tmpDataD() As String
   Dim startD() As Long
   Dim eofD() As Boolean

   LstRepairReqPartStock = False
   
   serviceName = "E4_LstRepairReqPartStock"
   
   sIn = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, sIn) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, sIn, "REPAIR_REQ_ID", repairReqID) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, serviceName, sIn, sOut) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSASc, sOut, retCode, retMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   rowCount = Val(gSASc.SASDGetValue(sOut, "ROW_COUNT"))
   colCount = Val(gSASc.SASDGetValue(sOut, "COL_COUNT"))
   
   ReDim pData(headerColumn) As String
   ReDim tmpData(headerColumn) As String
   ReDim start(headerColumn) As Long
   ReDim eof(headerColumn) As Boolean
   
   ReDim pDataD(detailColumn) As String
   ReDim tmpDataD(detailColumn) As String
   ReDim startD(detailColumn) As Long
   ReDim eofD(detailColumn) As Boolean
   
   Set data = New Collection
   
   For i = 0 To headerColumn - 1
        start(i) = 1
   Next
   
   tmpData(0) = SASDGetValue(gSASc, sOut, "PART_REQ_ID")
   tmpData(1) = SASDGetValue(gSASc, sOut, "DOC_DATE")
   tmpData(2) = SASDGetValue(gSASc, sOut, "DOC_NO")
   tmpData(3) = SASDGetValue(gSASc, sOut, "SUM_EXPENSE")
   tmpData(4) = SASDGetValue(gSASc, sOut, "REMAIN_EXPENSE")
   tmpData(5) = SASDGetValue(gSASc, sOut, "USE_EXPENSE")
   
   For i = 0 To rowCount - 1
        
        For j = 0 To headerColumn - 1
            pData(j) = GetParam(tmpData(j), start(j), eof(j))
        Next
        
        Set dCArray = New CGrdArray
        Call dCArray.init(detailColumn)
        dCArray.Clear
        Set clsData = New clsRepairReqPartStock
        clsData.PartReqId = pData(0)
        clsData.DocDate = pData(1)
        clsData.DocNo = pData(2)
        clsData.SumExpense = pData(3)
        clsData.RemainExpense = pData(4)
        clsData.UseExpense = pData(5)
        
        For j = 0 To detailColumn - 1
             startD(j) = 1
        Next
        
        rowCountD = Val(gSASc.SASDGetValue(sOut, "ROW_DTL_COUNT" & "[" & i & "]"))
        colCountD = Val(gSASc.SASDGetValue(sOut, "COL_DTL_COUNT" & "[" & i & "]"))
        
        tmpDataD(0) = SASDGetValue(gSASc, sOut, "PART_ID" & "[" & i & "]")
        tmpDataD(1) = SASDGetValue(gSASc, sOut, "PART_CODE" & "[" & i & "]")
        tmpDataD(2) = SASDGetValue(gSASc, sOut, "PART_NAME" & "[" & i & "]")
        tmpDataD(3) = SASDGetValue(gSASc, sOut, "UNIT_ID" & "[" & i & "]")
        tmpDataD(4) = SASDGetValue(gSASc, sOut, "UNIT_CODE" & "[" & i & "]")
        tmpDataD(5) = SASDGetValue(gSASc, sOut, "UNIT_SHORT_NAME" & "[" & i & "]")
        tmpDataD(6) = SASDGetValue(gSASc, sOut, "QUANTITY" & "[" & i & "]")
        tmpDataD(7) = SASDGetValue(gSASc, sOut, "UNIT_PRICE" & "[" & i & "]")
        tmpDataD(8) = SASDGetValue(gSASc, sOut, "PRICE" & "[" & i & "]")
        
        For j = 0 To rowCountD - 1
            For k = 0 To detailColumn - 1
                pDataD(k) = GetParam(tmpDataD(k), startD(k), eofD(k))
            Next
            
            If Not dCArray.Add(pDataD) Then
                GoTo BEFORE_EXIT
            End If
        Next
        
        clsData.DetailCArray = dCArray
        
        Call data.Add(clsData)
   Next
   
   LstRepairReqPartStock = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "LstRepairReqPartStock")
   err.Raise gErrhandler.LastErrNo, "LstRepairReqPartStock", gErrhandler.LastErrMsg
End Function

Public Function E4_LstWarning(pSASD As Long, rcode As Long, budgetEquipType As String) As Boolean
On Error GoTo ErrHandle

   pSASD = gSASc.SASDAlloc
   
   If budgetEquipType = "" Then budgetEquipType = "F"
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", budgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSASc, "E4_LstWarning", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, rcode, , , False) Then GoTo BEFORE_EXIT
   E4_LstWarning = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

