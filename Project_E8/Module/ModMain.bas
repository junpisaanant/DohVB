Attribute VB_Name = "modMain"
Option Explicit
Private Const MODULE_NAME As String = "modMain"

Public Const APP_NAME = "ระบบจำหน่ายเครื่องจักรกล"
'Public Const APP_CODE = "P2EMS8"
Public Const APP_CODE = "P3EMS8"
Public Const gConstCaseJN1 = "JN1"
Public Const gConstCaseJN2 = "JN2"
Public Const gConstCaseJN1_FROM_JN2 = "JN1-JN2"
Public Const gConstCaseJN5 = "JN5"
Public Const gConstCaseJN5_FROM_DIS = "DIS"
Public Const gConstCasePART = "PART"
Public Const gconstCaseQUERY = "QUERY"

Public Const gConst_INDEX_NOT_USED = "-1"  ' ดัชนีที่เราไม่ได้กำหนด
Public Const gConst_FUND = "F"
Public Const gConst_IN_BUDGET = "B"
Public Const gConst_LIKE = "Y"  '  Like
Public Const gConst_NOT_LIKE = "N"  ' Not Like

' ##################### Check PerMission #####################
Public CHECK_PERMISSION  As Boolean

' ##################### Check Type Show Frame #####################
Public Const gE8_TYPE_EQUIP = "EQUIP-"
Public Const gE8_TYPE_PART = "PART-"
Public Const gE13_TYPE_OFF_EQ = "OFFEQ-"
Public Const gE8_TYPE_QUERY = "QUERY-"
Public Const gE8_TYPE_REPORT = "REPORT-"
Public Const gE8_CMD_ADD = "ADD"
Public Const gE8_CMD_EDIT = "EDIT"
Public Const gE8_CMD_DELETE = "DELETE"
Public Const gE8_CMD_SERACH = "SEARCH"
Public Const gE8_CMD_PRINT = "PRINT"
Public Const gE8_CMD_APPROVE = "APPROVE"
Public Const gE8_CMD_WAIT_APPROVE = "WAIT-FOR-APPROVE"
Public Const gE8_CMD_CONFIRM = "CONFIRM"
Public Const gE8_CMD_CANCEL_CONFIRM = "CANCEL-CONFIRM"

Public Enum CHK_Checkbox
   CHK_TRUE = 1
   CHK_FALSE = 0
End Enum

Public Const FLAG_Y = "Y"
Public Const FLAG_N = "N"
Public glblExpire As String
' ############### ประเภทการพิจารณา ###########################
'/* E8 */
Public Const DISPOSAL_TYPE_NO_EXCEED = "1" '/* เครื่องจักรอนุมัติจำหน่าย ไม่เกินอายุมาตรฐาน */
Public Const DISPOSAL_TYPE_EXCEED = "2" '/* เครื่องจักรอนุมัติจำหน่าย เกินอายุมาตรฐาน */
Public Const DISPOSAL_TYPE_HOLD = "3" '/* เครื่องจักรอนุมัติระงับ */
Public Const DISPOSAL_TYPE_NO_EXCEED_NAME = "เครื่องจักรอนุมัติจำหน่าย ไม่เกินอายุมาตรฐาน" ' "1"
Public Const DISPOSAL_TYPE_EXCEED_NAME = "เครื่องจักรอนุมัติจำหน่าย เกินอายุมาตรฐาน" ' "2"
Public Const DISPOSAL_TYPE_HOLD_NAME = "เครื่องจักรอนุมัติระงับ"  ' "3"
 
Public Const APPROVE_STATUS = "A" '/* อนุมัติแล้ว */
Public Const CONFIRM_STATUS = "C" '/* ปรับปรุงทะเบียน */

'############## ขายทอดตลาดพัสดุ #####################
Public Const PART_DISPOSAL_STATUS_OPEN = "O" '/* สถานะเปิดขายทอดตลาดพัสดุ */
Public Const PART_DISPOSAL_STATUS_CLOSE = "C" '/* สถานะปิดขายทอดตลาดพัสดุ */

'############## ขายทอดตลาดเครื่องจักร #####################
Public Const EQ_DISPOSAL_STATUS_OPEN = "O" '/* สถานะเปิดขายทอดตลาดเครื่องจักร */
Public Const EQ_DISPOSAL_STATUS_CLOSE = "N" '/* สถานะปิดขายทอดตลาดเครื่องจักร */
Public Const EQ_DISPOSAL_STATUS_COMFIRM = "Y" '/* ปรับปรุงทะเบียนแล้ว */

Public Const PART_DISPOSAL_STATUS_COMFIRM = "C" '/* ยืนยันขายพัสดุ */

'############## Flag เกินเท่า #####################
Public Const gConstFLAG_EXCEED_Y = "เกิน" ' Y: เกิน X เท่า
Public Const gConstFLAG_EXCEED_N = "ไม่เกิน" ' N : ไม่เกิน X เท่า

'############## Flag ความเห็น #####################
Public Const gConstFLAG_OFFICER_DISPOSAL_Y = "ควรจำหน่าย" ' Y:  จำหน่าย
Public Const gConstFLAG_OFFICER_DISPOSAL_N = "ควรระงับ" ' N:  ระงับ

'############## Flag เกินเท่า #####################
Public Const gConstFLAG_APPROVE_Y = "อนุมัติ"
Public Const gConstFLAG_APPROVE_N = "ไม่อนุมัติ"

Public Const gConstFLAG_CONFIRM_DISPOSAL_NAME_Y = "จำหน่าย"
Public Const gConstFLAG_CONFIRM_DISPOSAL_NAME_N = "ยังไม่จำหน่าย"

Public Const gConstFormat_16Digit = "99999999999999.99"
Public Const gConstDISPOSAL_METHOD_ID_1 = "1"

'############## อนุกรรมการพิจารณา #####################
Public Const gConstOPINOIN_BEFORCE = "BEFORCE" ' ก่อนพิจารณา
Public Const gConstOPINOIN_AFTER = "AFTER" ' หลังพิจารณา


'############## ประเภทการจำหน่าย ###################
Public Const gConst_D06 As String = "E"
Public Const gConst_D09 As String = "X"

Public Const gConst_EXACTLY_METHOD_ID As String = "E"
Public Const gConst_EXCLUDE_METHOD_ID As String = "X"

'------------------------------------------------------
'------------ Janus Grid Checkbox Value  --------------
'------------------------------------------------------
Public Const CHECK_TRUE = "-1"
Public Const CHECK_FALSE = "0"

'------------------------------------------------------
'-------------- Enum of Grid's columns ----------------
'------------------------------------------------------
Public Enum D06i_GCOL
   C_CHECKBOX = 0
   
   C_BUDGET_YEAR
   C_DOC_NO
   C_DOC_DATE_DISP
   
   C_OFF_EQ_MAKE_CODE
   C_OFF_EQ_MAKE_NAME
   
   C_ASSET_OFF_EQ_CODE
   C_ASSET_OFF_EQ_NAME
   
   C_QUANTITY
   C_CURRENT_PRICE
   C_LAST_SALES_PRICE
   
   '#-------- Hidden Data ---1
   C_JN5_ID
   C_JN5_D_ID
   C_FLAG_DISPOSAL
   
   C_DOC_DATE

   C_OFF_EQ_ID
   C_OFF_EQ_NO

   C_OFF_EQ_TYPE_CODE
   C_OFF_EQ_TYPE_NAME
      
   '#-------- Hidden Data ---2
   C_ORG_ID
   C_ORG_CODE
   C_ORG_SUBCODE
   C_ORG_NAME
   C_BUDGET_TYPE
   
   C_FLAG_YEARLY
   C_JN6_DOC_DATE
   C_FLAG_APPROVE
   C_APPROVE_DATE
   
   C_OFF_EQ_TYPE_ID
   C_ASSET_OFF_EQ_ID

   C_OFF_EQ_PROPERTY
   C_OFF_EQ_MODEL
   C_OFF_EQ_SERIAL_NO
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_SHORT_NAME
   C_OFF_EQ_MAKE_ID
   
   C_UNIT_PRICE
   C_OPINION_REMARK
   C_FLAG_APPROVE_D
   C_FLAG_CONFIRM_DISPOSAL
   
   C_DISPOSAL_METHOD_ID
   C_DISPOSAL_METHOD_CODE
   C_DISPOSAL_METHOD_NAME
   
   C_COUNT
End Enum

Public Enum D07i_GCOL
   C_CHECK_BOX = 0
   
   C_ORDER_NO
   
   C_JN5_DOC_NO
   
   C_OFF_EQ_TYPE_NAME
   C_OFF_EQ_MAKE_NAME
   C_ASSET_OFF_EQ_NAME
   
   C_OFF_EQ_NO
   
   C_QUANTITY_DISP
   C_PRICE_MIN_DISP
   C_CURRENT_PRICE_DISP
   C_LAST_SALES_PRICE_DISP
   C_PRICE_SALES_DISP
   
   C_CANCEL_ANN_FLAG_DISP
   C_CANCEL_ANN_REASON_D

   '-----------------
   C_CANCEL_ANN_FLAG_D
   
   'Hidden Data
   C_JN5_D_ID
   C_OFF_DISPOSAL_D_ID
   C_JN5_ID
   C_JN5_ORG_ID
   C_JN5_ORG_CODE
   C_JN5_ORG_SUBCODE
   C_JN5_ORG_NAME
   C_JN5_BUDGET_TYPE
   C_JN5_DOC_DATE
   C_JN5_BUDGET_YEAR
   C_JN5_FLAG_YEARLY
   C_OFF_P126_ID
   
   C_OFF_EQ_TYPE_ID
   C_OFF_EQ_TYPE_CODE
   
   C_ASSET_OFF_EQ_ID
   C_ASSET_OFF_EQ_CODE
   
   C_OFF_EQ_ID
   C_OFF_EQ_PROPERTY
   C_OFF_EQ_MODEL
   C_OFF_EQ_SERIAL_NO
   
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_SHORT_NAME
   
   C_OFF_EQ_MAKE_ID
   C_OFF_EQ_MAKE_CODE
   
   C_QUANTITY
   C_PRICE_MIN
   C_CURRENT_PRICE
   C_LAST_SALES_PRICE
   C_PRICE_SALES
   
   C_UNIT_PRICE

   C_REMARK
   C_FIX_PRICE_FLAG
   C_DENY_FLAG

   C_COUNT
End Enum

Public Enum D14i_GCOL
   C_CHECK_BOX = 0
   
   C_ORDER_NO
   
   C_JN5_DOC_NO
   
   C_SURVEY_TYPE_NAME
   C_MAKE_NAME
   C_ASSET_SURVEY_NAME
   
   C_SURVEY_NO
   
   C_QUANTITY_DISP
   C_PRICE_MIN_DISP
   C_CURRENT_PRICE_DISP
   C_LAST_SALES_PRICE_DISP
   C_PRICE_SALES_DISP
   
   C_CANCEL_ANN_FLAG_DISP
   C_CANCEL_ANN_REASON_D

   '-----------------
   C_CANCEL_ANN_FLAG_D
   
   'Hidden Data
   C_JN5_D_ID
   C_SURVEY_DIS_D_ID
   C_JN5_ID
   C_JN5_ORG_ID
   C_JN5_ORG_CODE
   C_JN5_ORG_SUBCODE
   C_JN5_ORG_NAME
   C_JN5_BUDGET_TYPE
   C_JN5_DOC_DATE
   C_JN5_BUDGET_YEAR
   C_JN5_FLAG_YEARLY
   C_SURVEY_P126_ID
   
   C_SURVEY_TYPE_ID
   C_SURVEY_TYPE_CODE
   
   C_ASSET_SURVEY_ID
   C_ASSET_SURVEY_CODE
   
   C_SURVEY_ID
   C_PROPERTY
   C_MODEL
   C_SERIAL_NO
   
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_SHORT_NAME
   
   C_MAKE_ID
   C_MAKE_CODE
   
   C_QUANTITY
   C_PRICE_MIN
   C_CURRENT_PRICE
   C_LAST_SALES_PRICE
   C_PRICE_SALES
   
   C_UNIT_PRICE

   C_REMARK
   C_FIX_PRICE_FLAG
   C_DENY_FLAG

   C_COUNT
End Enum

Public gRuntime As Boolean
Public gSaSc As SASc5CLI.SASc_5
Public gCboOfficer As ComboSelect
Private gLogOut As Boolean

Public Property Let logOut(value_ As Boolean)
   gLogOut = value_
End Property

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
   Err.Raise gErrhandler.LastErrNo, "CheckDateFromTo", gErrhandler.LastErrMsg
End Function

Sub Main()
On Error GoTo ErrHandle
   Dim sApp_Msg As String
   Dim sMsgFileId As String
   Dim lRowcount As Long
   Dim sData As String
   Dim sRet_Msg As String
   Dim sStatus As String
   Dim fVerifyOK As Boolean
   
   Set gErrhandler = New ErrorHandler
   
   gRuntime = True
   
   
   If App.PrevInstance Then
      MsgBox App.EXEName & " is already running.", vbCritical
      End
   End If
   
   
   gVersion = App.Major & "." & App.Minor & "." & App.Revision
   Call ChangeBudgetEquipType("F")
   
   Load frmMain
   Load frmGhost
   
   Call frmGhost.DTMC1.start(modConstants.CONST_DTM_NODE, APP_CODE, gVersion & ".0", App.path)
   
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
      End If
   
      Screen.MousePointer = vbDefault
      
      Set gLog = New clsLogFile
      gLog.DayKeepLog = 1
      gLog.ClearLog
      gLog.Enable = True
     
      CHECK_PERMISSION = True
   
      'gUserName = "Admin"
      '########## Show  Screen Wait ##################
      
      Call ShowWait
      '########## End ################################
      Call InitVariable
      frmMain.cStatusBar1.User = gUserName
   End If
   
'   Set gErrhandler = New ErrorHandler 'Move to top
   Set gConColl = New Collection
   Set gConHwnd = New Collection
   Set gUser = New clsUser
   frmMain.Hide
   If Not ConnectServer(gSaSc) Then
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
   
'   frmMain.Label2.Caption = frmMain.Label2.Caption & " - " & "จำหน่ายเครื่องจักรกล"
   frmMain.lblProcess.Caption = gConstWaitMassage
   frmMain.show
   hwnd_frmMainmenu = frmMain.hwnd
   frmMain.enabled = False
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
            frmMain.lblDisplay_msg.FileName = gNoticePath & APP_CODE & gNoticeFileType
         End If
         Call mSmtis.DisConnect(frmGhost.SmarTISc1)
      End If
   End If
   
   '''แปะตรงนี้
   frmMain.cmdLogIn.enabled = False
   If blnRegister Then
      frmMain.cmdLogIn.enabled = True
   End If
   
   frmMain.lblDisplay_msg.left = 900
   frmMain.lblDisplay_msg.Top = 1840
   frmMain.lblDisplay_msg.Width = 10515
   frmMain.lblDisplay_msg.Height = 4380
   
   frmMain.enabled = True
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

Public Sub ShowMainMenu(Optional ByVal blnMenu80 As Boolean = False)
On Error GoTo ErrHandle
Dim UI As control
If blnMenu80 Then
   If Not frmMainMenu80 Is Nothing Then
      frmMainMenu80.show
   End If
Else
  If Not frmMainMenu Is Nothing Then
      frmMainMenu.show
  End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowMainMenu")
   Err.Raise gErrhandler.LastErrNo, "ShowMainMenu", gErrhandler.LastErrMsg
End Sub

Public Sub HideMainMenu(Optional ByVal blnMenu80 As Boolean = False)
On Error GoTo ErrHandle

If blnMenu80 Then
   If Not frmMainMenu80 Is Nothing Then
      frmMainMenu80.Hide
   End If
Else
   If Not frmMainMenu Is Nothing Then
      frmMainMenu.Hide
   End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HideMainMenu")
   Err.Raise gErrhandler.LastErrNo, "HideMainMenu", gErrhandler.LastErrMsg
End Sub

Public Sub CHECK_ENABLED_UI(ByVal frm As Form, ByVal pBlnEnabled As Boolean, Optional ByVal pNameNotEnabled As String)
On Error GoTo ErrHandle
Dim UI As control

If frm Is Nothing Then GoTo BEFORE_EXIT

For Each UI In frm.Controls
   If TypeOf UI Is SmartTextBox Then
      UI.enabled = pBlnEnabled
      'UI.Locked = pBlnEnabled
      UI.TabStop = False
   ElseIf TypeOf UI Is CommandButton Then
      If Trim$(pNameNotEnabled) = UI.name Then
         UI.enabled = Not pBlnEnabled
      Else
         UI.enabled = pBlnEnabled
      End If
   ElseIf TypeOf UI Is CheckBox Then
      UI.enabled = pBlnEnabled
   ElseIf TypeOf UI Is OptionButton Then
      UI.enabled = pBlnEnabled
   ElseIf TypeOf UI Is gridEx Then
      UI.enabled = pBlnEnabled
   ElseIf TypeOf UI Is MaskEdBox Then
      UI.enabled = pBlnEnabled
   End If
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_ENABLE_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_ENABLE_UI", gErrhandler.LastErrMsg
End Sub

Public Sub CheckScroll(grd As gridEx, lngMaxResize As Long)
On Error GoTo ErrHandle

If grd.ItemCount > lngMaxResize Then
   grd.ColumnAutoResize = True
Else
   grd.ColumnAutoResize = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckScroll")
   Err.Raise gErrhandler.LastErrNo, "CheckScroll", gErrhandler.LastErrMsg
End Sub

Public Function CheckKeyLeftRight(grd As gridEx, KeyCode As Integer) As Integer
On Error GoTo ErrHandle

If KeyCode = vbKeyRight Or KeyCode = vbKeyLeft Or KeyCode = vbKeyTab Then

   If grd.AllowAddNew = True Or grd.AllowEdit = True Then
      CheckKeyLeftRight = KeyCode
   Else
      If grd.ColumnAutoResize = True Then
         CheckKeyLeftRight = 0
      Else
         CheckKeyLeftRight = KeyCode
      End If
   End If
   
Else

   CheckKeyLeftRight = KeyCode
   
End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckScroll")
   Err.Raise gErrhandler.LastErrNo, "CheckScroll", gErrhandler.LastErrMsg
End Function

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

Public Function Validate_Year(txtYear As SmartTextBox, Optional ByVal blnRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle

Validate_Year = False
If Not blnRequire Then
   If Trim$(txtYear.Text) = "" Then Validate_Year = True: GoTo BEFORE_EXIT
End If

If Trim$(txtYear.Text) = "" Then
   Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ประจำปีงบประมาณ", , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
Else
   If Not IsNumeric(txtYear.Text) Or Len(txtYear.Text) <> 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ประจำปีงบประมาณ", " [ตัวเลข 4 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If val(Trim$(txtYear.Text)) < val(gConstYearLimit) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ประจำปีงบประมาณ", " [YYYY ไม่น้อยกว่า " & gConstYearLimit & "]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
End If

Validate_Year = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Year")
   Err.Raise gErrhandler.LastErrNo, "Validate_Year", gErrhandler.LastErrMsg
End Function

'Public Function SASDShow_Return_Get(ByRef mSASc As SASc5CLI.SASc_5, _
'                                    ByVal pSASD As Long, _
'                                    Optional ByRef pCode As Long, _
'                                    Optional ByRef pMsg As String, _
'                                    Optional ShowDataNotFound As Boolean = True, _
'                                    Optional pMsgDetail As String, _
'                                    Optional ByRef pMsgThai As String) As Boolean
'On Error GoTo ErrHandle
'
'   SASDShow_Return_Get = False
'
'   pCode = val(mSASc.SASDGetValue(pSASD, "RET_CODE"))
'   pMsg = mSASc.SASDGetValue(pSASD, "RET_MSG")
'   pMsgThai = mSASc.SASDGetValue(pSASD, "RET_MSG_TH")
'
'   If pCode <> 0 Then
'      If pCode = RET_DATA_NOT_FOUND Then
'         If ShowDataNotFound Then
'            gDetail = pMsg
'            If Len(pMsgThai) > 0 Then
'               MsgBox GetMsg(No_Data_Found, pMsgThai), vbExclamation
'            Else
'               MsgBox GetMsg(No_Data_Found, pMsgDetail), vbExclamation
'            End If
'         End If
'
'      ElseIf pCode = RET_OVER_MAX_LIMIT_ROW Then
'         gDetail = pMsg
'         If Len(pMsgThai) > 0 Then
'            MsgBox pMsgThai, vbExclamation
'         Else
'            MsgBox GetMsg(Over_Limit_Data_Return), vbExclamation
'         End If
'
'      Else
'         gDetail = pMsg
'         If Len(pMsgThai) > 0 Then
'            MsgBox pMsgThai, vbExclamation
'         Else
'            MsgBox GetMsg(Load_Data_Fail), vbExclamation
'         End If
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   SASDShow_Return_Get = True
'
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "SASDShow_Return_Get")
'   Err.Raise gErrhandler.LastErrNo, "SASDShow_Return_Get", gErrhandler.LastErrMsg
'End Function

'Public Function SASDShow_Return_Get(ByRef mSASc As SASc5CLI.SASc_5, ByVal pSASD As Long, Optional ByRef pCode As Long, Optional ByRef pMsg As String, Optional ShowDataNotFound As Boolean = True, Optional sDetailtxt As String) As Boolean
'   On Error GoTo ErrHandle
'   Dim pMsgDetail  As String
'   Dim lngRowCount As Long
'   Dim i As Long
'   SASDShow_Return_Get = False
'
'   pCode = val(mSASc.SASDGetValue(pSASD, "RET_CODE"))
'   pMsg = mSASc.SASDGetValue(pSASD, "RET_MSG")
'   pMsgDetail = mSASc.SASDGetValue(pSASD, RET_MSG_TH)
'   If pCode <> 0 Then
'      If pCode = RET_DATA_NOT_FOUND Then
'         If ShowDataNotFound Then
'            gDetail = pMsg
'            If sDetailtxt = "" Then
'               Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbExclamation, MSG_TITLE_EXCLAMATION)
'            Else
'               Call MsgBox(GetMsg(No_Data_Found) + sDetailtxt, vbExclamation, MSG_TITLE_EXCLAMATION)
'            End If
'         End If
'      ElseIf val(pCode) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้
'         i = InStr(1, pMsg, "Maximum Limit Rows ")
'         lngRowCount = val(Mid$(pMsg, i + Len("Maximum Limit Rows ")))
'         Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & lngRowCount & " Records]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
'         SASDShow_Return_Get = True
'GoTo BEFORE_EXIT
'      Else
'         gDetail = pMsg
'         Call MsgBox(GetMsg(Load_Data_Fail, pMsgDetail), vbExclamation, MSG_TITLE_EXCLAMATION)
'      End If
'GoTo BEFORE_EXIT
'   End If
'
'   SASDShow_Return_Get = True
'
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "SASDShow_Return_Get")
'   Err.Raise gErrhandler.LastErrNo, "SASDShow_Return_Get", gErrhandler.LastErrMsg
'End Function

'Public Function SASDShow_Return_List(ByRef mSaSc As SASc5CLI.SASc_5, _
'                                     ByVal pSASD As Long, _
'                                     Optional ByRef pCode As Long, _
'                                     Optional ByRef pMsg As String, _
'                                     Optional ShowDataNotFound As Boolean = False, _
'                                     Optional pMsgDetail As String, _
'                                     Optional ByRef pMsgThai As String) As Boolean
'On Error GoTo ErrHandle
'
'   SASDShow_Return_List = False
'
'   pCode = val(mSaSc.SASDGetValue(pSASD, "RET_CODE"))
'   pMsg = mSaSc.SASDGetValue(pSASD, "RET_MSG")
'   pMsgThai = mSaSc.SASDGetValue(pSASD, "RET_MSG_TH")
'
'   If pCode <> 0 Then
'      If pCode = RET_DATA_NOT_FOUND Then
'         If ShowDataNotFound Then
'            gDetail = pMsg
'            If Len(pMsgThai) > 0 Then
'               MsgBox GetMsg(No_Data_Found, pMsgThai), vbInformation, MSG_TITLE_INFORMATION
'            Else
'               MsgBox GetMsg(No_Data_Found), vbInformation, MSG_TITLE_INFORMATION
'            End If
'         End If
'      ElseIf pCode = RET_OVER_MAX_LIMIT_ROW Then
'         'gDetail = pMsg
'         'If Len(pMsgThai) > 0 Then
'         '   MsgBox pMsgThai, vbExclamation, MSG_TITLE_EXCLAMATION
'         'Else
'         '   MsgBox GetMsg(Over_Limit_Data_Return), vbExclamation, MSG_TITLE_EXCLAMATION
'         'End If
'      Else
'         gDetail = pMsg
'         If Len(pMsgThai) > 0 Then
'            MsgBox pMsgThai, vbExclamation, MSG_TITLE_EXCLAMATION
'         Else
'            MsgBox GetMsg(Load_Data_Fail), vbExclamation, MSG_TITLE_EXCLAMATION
'         End If
'         GoTo BEFORE_EXIT
'      End If
'   End If
'
'   SASDShow_Return_List = True
'
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "SASDShow_Return_List")
'   Err.Raise gErrhandler.LastErrNo, "SASDShow_Return_List", gErrhandler.LastErrMsg
'End Function

'Public Function SASDShow_Return_Insert(ByRef mSaSc As SASc5CLI.SASc_5, ByVal pSASD As Long, Optional ByRef pCode As Long, Optional ByRef pMsg As String, Optional ShowDataNotFound As Boolean = True) As Boolean
'   On Error GoTo ErrHandle
'   Dim pMsgDetail  As String
'
'   SASDShow_Return_Insert = False
'
'   pCode = val(mSaSc.SASDGetValue(pSASD, "RET_CODE"))
'   pMsg = mSaSc.SASDGetValue(pSASD, "RET_MSG")
'   pMsgDetail = mSaSc.SASDGetValue(pSASD, RET_MSG_TH)
'
'   If pCode <> 0 Then
'      Select Case val(pCode)
'         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
'            gDetail = pMsg
'            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
'            GoTo BEFORE_EXIT
'         Case RET_DUPLICATE_DATA ' 1003
'            gDetail = pMsg
'            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_INFORMATION)
'            GoTo BEFORE_EXIT
'         Case RET_DATA_NOT_FOUND ' 1004
'            gDetail = pMsg
'            MsgBox GetMsg(No_Data_Found, pMsgDetail), vbExclamation, MSG_TITLE_EXCLAMATION
'            GoTo BEFORE_EXIT
'         Case Else
'            gDetail = pMsg
'            MsgBox GetMsg(Add_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL
'            GoTo BEFORE_EXIT
'      End Select
'   End If
'
'   SASDShow_Return_Insert = True
'
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "SASDShow_Return_Insert")
'   Err.Raise gErrhandler.LastErrNo, "SASDShow_Return_Insert", gErrhandler.LastErrMsg
'End Function

'Public Function SASDShow_Return_Update(ByRef mSaSc As SASc5CLI.SASc_5, ByVal pSASD As Long, Optional ByRef pCode As Long, Optional ByRef pMsg As String, Optional ShowDataNotFound As Boolean = True) As Boolean
'On Error GoTo ErrHandle
'Dim pMsgDetail  As String
'
'   SASDShow_Return_Update = False
'
'   pCode = val(mSaSc.SASDGetValue(pSASD, "RET_CODE"))
'   pMsg = mSaSc.SASDGetValue(pSASD, "RET_MSG")
'   pMsgDetail = mSaSc.SASDGetValue(pSASD, RET_MSG_TH)
'
'
'   If pCode <> 0 Then
'      Select Case val(pCode)
'         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
'            gDetail = pMsg
'            Call MsgBox(GetMsg(Invalid_Data), vbCritical, MSG_TITLE_CRITICAL)
'         Case RET_DUPLICATE_DATA ' 1003
'            gDetail = pMsg
'            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_INFORMATION)
'         Case RET_DATA_NOT_FOUND ' 1004
'            gDetail = pMsg
'            MsgBox GetMsg(No_Data_Found, pMsgDetail), vbExclamation, MSG_TITLE_EXCLAMATION
'         Case Else
'            gDetail = pMsg
'            MsgBox GetMsg(edit_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL
'      End Select
'      GoTo BEFORE_EXIT
'   End If
'
'   SASDShow_Return_Update = True
'
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "SASDShow_Return_Update")
'   Err.Raise gErrhandler.LastErrNo, "SASDShow_Return_Update", gErrhandler.LastErrMsg
'End Function

'Public Function SASDShow_Return_Delete(ByRef mSaSc As SASc5CLI.SASc_5, ByVal pSASD As Long, Optional ByRef pCode As Long, Optional ByRef pMsg As String, Optional ShowDataNotFound As Boolean = True) As Boolean
'On Error GoTo ErrHandle
'   Dim pMsgDetail  As String
'
'   SASDShow_Return_Delete = False
'
'   pCode = val(mSaSc.SASDGetValue(pSASD, "RET_CODE"))
'   pMsg = mSaSc.SASDGetValue(pSASD, "RET_MSG")
'   pMsgDetail = mSaSc.SASDGetValue(pSASD, RET_MSG_TH)
'   If pCode <> 0 Then
'      Select Case val(pCode)
'         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
'            gDetail = pMsg
'            Call MsgBox(GetMsg(Invalid_Data), vbCritical, MSG_TITLE_CRITICAL)
'            GoTo BEFORE_EXIT
'         Case RET_DUPLICATE_DATA ' 1003
'            gDetail = pMsg
'            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_INFORMATION)
'            GoTo BEFORE_EXIT
'         Case Else
'            gDetail = pMsg
'            MsgBox GetMsg(Delete_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL
'            GoTo BEFORE_EXIT
'      End Select
'   End If
'
'   SASDShow_Return_Delete = True
'
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "SASDShow_Return_Delete")
'   Err.Raise gErrhandler.LastErrNo, "SASDShow_Return_Delete", gErrhandler.LastErrMsg
'End Function


Public Sub ShowMsgbox_NoPermission(Optional ByVal pData As String)
On Error GoTo ErrHandle

Call GetResMsg(0, GetMsg(No_Permission, ""), , vbExclamation, MSG_TITLE_EXCLAMATION)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowMsgbox_NoPermission")
   Err.Raise gErrhandler.LastErrNo, "ShowMsgbox_NoPermission", gErrhandler.LastErrMsg
End Sub

Public Function CheckFlagOrgCenter() As Boolean
On Error GoTo ErrHandle


If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน

   If gUser.Org_Center = FLAG_Y Then
      If gUser.Org_Level = gOrgLevel.Region And gUser.ORG_TASK = gOrgTask.Support Then       'R  And S
         CheckFlagOrgCenter = True
      Else
         CheckFlagOrgCenter = False
      End If
   Else
      CheckFlagOrgCenter = False
   End If
Else
   CheckFlagOrgCenter = True
End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckFlagOrgCenter")
   Err.Raise gErrhandler.LastErrNo, "CheckFlagOrgCenter", gErrhandler.LastErrMsg
End Function

