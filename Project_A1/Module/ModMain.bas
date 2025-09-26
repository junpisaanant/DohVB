Attribute VB_Name = "ModMain"
Option Explicit
Public Const APP_NAME As String = "ระบบงบประมาณ"
'Public Const APP_CODE As String = "P2ACC1"
Public Const APP_CODE As String = "P3ACC1"
Private Const MODULE_NAME As String = "modMain"
Public Const gConstFormat_16Digit = "99999999999999.99"
Public Const gConstFormat_9Digit = "9999999.99"
Public Const gConstFormat_percent = "100.00"
Public Const gConstFormat_10 = "9999999999"
Public Const gConstFormat_14 = "99999999999999"

Public Enum BudgetYearOption
   B_YEARLY_BUDGET = 0
   B_CENTER_BUDGET
   B_BRANCH_BUDGET
   B_EXPENSE
End Enum

Public Enum CHK_Checkbox
   CHK_TRUE = 1
   CHK_FALSE = 0
End Enum

Public Enum IDX
   I_FR = 0
   I_TO
End Enum

Public Const gA1_FORM_MENU_TAB0_CODE As String = "ACCM101-0"
Public Const gA1_FORM_MENU_TAB1_CODE As String = "ACCM101-1"
Public Const gA1_FORM_MENU_TAB2_CODE As String = "ACCM101-2"
Public Const gA1_FORM_RESERVE_MONEY_CODE As String = "ACCS104"
Public Const gA1_FORM_DEBIT_MONEY_CODE As String = "ACCS107"
Public Const gA1_FORM_RECV_BRANCH_BUDGET_CODE As String = "ACCS101"
Public Const gA1_FORM_RECV_RETURN_BUDGET_CODE As String = "ACCS137"
Public Const gA1_FORM_F101_CODE As String = "ACCS103"
Public Const gA1_FORM_F128_CODE As String = "ACCS106"
Public Const gA1_FORM_PV_CODE As String = "ACCS109"
Public Const gA1_FORM_SEARCH_COST_PLAN_CODE As String = "ACCS132"
Public Const gA1_FORM_BRANCH_BUDGET_CODE As String = "ACCS133"
Public Const gA1_FORM_TRANSFER_MONEY As String = "ACCS108"

Public Const gREF_DOC_TYPE_PV = "1"
Public Const gREF_DOC_TYPE_F128 = "2"

Public Const gREF_DOC_TYPE_TEXT_PV = "ใบสำคัญจ่าย"
Public Const gREF_DOC_TYPE_TEXT_F128 = "ใบ พ.1-28"
Public Const gREF_DOC_TYPE_TEXT_F101 = "ใบ พ.1-01"

Public Const gSRH_ALL = "0"
Public Const gSRH_PV = "1"
Public Const gSRH_F128 = "2"

'M  DOC_REQ_TYPE   ประเภทเอกสาร
   'A = มาจาก E6
   'B = มาจาก E10
   'C = มาจาก A1
   'D = ใบสำคัญจ่าย
   'E = มาจาก E11

Public Const gDOC_REQ_TYPE_E6 = "A"
Public Const gDOC_REQ_TYPE_E10 = "B"
Public Const gDOC_REQ_TYPE_A1 = "C"
Public Const gDOC_REQ_TYPE_PV = "D"
Public Const gDOC_REQ_TYPE_E11 = "E"

Public gCboOfficer As ComboSelect
Public gRuntime As Boolean
Public Const CHECK_PERMISSION As Boolean = True
Public gSaSc As SASc5CLI.SASc_5
Private gLogOut As Boolean
Public glblExpire As String
'Public frmMain As frmMain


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
      gLog.ENABLE = True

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
   hwnd_frmMainmenu = frmMain.hWnd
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

'Public Function CheckNumberFloating(ByVal sTxt As String, ByVal DigitFormat As String) As Boolean
'On Error GoTo ErrHandle
'Dim i As Long
'Dim lngDigitNumber As Long
'Dim lngDigitFloating As Long
'
'CheckNumberFloating = False
'
'   If Not IsNumeric(sTxt) Then GoTo BEFORE_EXIT
'
'   i = InStr(1, DigitFormat, ".")
'   If i <= 0 Then
'      lngDigitNumber = Len(DigitFormat)
'      lngDigitFloating = 0
'   Else
'      lngDigitFloating = Len(Mid(DigitFormat, i + 1))
'      lngDigitNumber = Len(Mid(DigitFormat, 1, i - 1))
'   End If
'
'   i = InStr(1, sTxt, ".")
'   If i <= 0 Then
'      If lngDigitNumber < Len(sTxt) Then
'         GoTo BEFORE_EXIT
'      End If
'
'   Else
'
'      If lngDigitNumber < Len(Mid(sTxt, 1, i - 1)) Then
'         GoTo BEFORE_EXIT
'      End If
'
'      If Len(Mid(sTxt, i + 1)) = 0 Then
'         GoTo BEFORE_EXIT  ' เช่น  250.
'      Else
'
'         If lngDigitFloating < Len(Mid(sTxt, i + 1)) Then
'            GoTo BEFORE_EXIT
'         End If
'
'      End If
'
'   End If
'
'CheckNumberFloating = True
'
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "CheckNumberFloating")
'   Err.Raise gErrhandler.LastErrNo, "CheckNumberFloating", gErrhandler.LastErrMsg
'End Function

Public Sub ShowMainMenu()
On Error GoTo ErrHandle

   frmACCM101.Show

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EndForm")
   Err.Raise gErrhandler.LastErrNo, "EndForm", gErrhandler.LastErrMsg
End Sub

Public Sub HideMainMenu()
On Error GoTo ErrHandle

   frmACCM101.Hide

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
            
         
         Case edit
         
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

Public Sub AddTaxDate(sForm As Form)
Dim i As Integer

   Call InitializeDateData ' เรียกเดือนออกมาแสดง
   With sForm.cboTax_Date
      .Clear
      For i = 1 To 12
         .AddItem LongMonthTH(i)
      Next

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
      If MskEd.text = sFormat Then Validate_Org = True: GoTo BEFORE_EXIT
   Else
      If MskEd.text = sFormat Then
        Call GetResMsg(0, GetMsg(Missing_Data, pCaption1), , vbExclamation, MSG_TITLE_EXCLAMATION)
        GoTo BEFORE_EXIT
      End If
      sOrg = Replace(MskEd.text, "-", "")
      sOrg_Code = Mid(Replace(sOrg, "_", ""), 1, 3)
      sOrg_subcode = Mid(sOrg, 4, 2)
      If Len(sOrg_Code) = 3 And Trim$(sOrg_subcode) = "__" Then
         MskEd.text = sOrg_Code & "-00"
      End If
   End If
   
   If Len(Replace(Replace(MskEd.text, "-", ""), "_", "")) < intLenght Then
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

Public Function CheckStatusCode(ByVal pData As String, Optional ByVal EndofRent As String = "") As String
On Error GoTo ErrHandle

      Select Case pData
      
         Case gEqStatus.Idle '"C ว่าง"
            If EndofRent <> "" Then
               CheckStatusCode = gEqStatus.Rent
            Else
               CheckStatusCode = gEqStatus.Idle
            End If
            
         Case Else
            CheckStatusCode = pData
      End Select


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckStatus")
   Err.Raise gErrhandler.LastErrNo, "CheckStatus", gErrhandler.LastErrMsg
End Function

Public Function CheckStatusName(ByVal pData As String, Optional ByVal isIncludeName As Boolean = True, Optional ByVal EndofRent As String = "") As String
On Error GoTo ErrHandle

   If isIncludeName Then
   
      Select Case pData
      
         Case gEqStatus.Rent '"A อยู่ระหว่างเช่า"
            CheckStatusName = gEqStatus.rentName
            
         Case gEqStatus.Repair '"B อยู่ระหว่างซ่อม"
            If EndofRent <> "" Then
               CheckStatusName = gEqStatus.RepairName & " (" & gEqStatus.rentName & ")"
            Else
               CheckStatusName = gEqStatus.RepairName
            End If
            
         Case gEqStatus.Idle '"C ว่าง"
            If EndofRent <> "" Then
               CheckStatusName = gEqStatus.rentName
            Else
               CheckStatusName = gEqStatus.IdleName
            End If
            
         Case gEqStatus.Wait_Disposal '"D เสนออนุมัติแทงจำหน่าย"
            If EndofRent <> "" Then
               CheckStatusName = gEqStatus.Wait_DisposalName & " (" & gEqStatus.rentName & ")"
            Else
               CheckStatusName = gEqStatus.Wait_DisposalName
            End If
            
         Case gEqStatus.Wait_Approve '"E อนุมัติจำหน่าย"
            If EndofRent <> "" Then
               CheckStatusName = gEqStatus.Wait_ApproveName & " (" & gEqStatus.rentName & ")"
            Else
               CheckStatusName = gEqStatus.Wait_ApproveName
            End If
         
         Case gEqStatus.Lock '"F Lock เครื่องจักรกล"
            CheckStatusName = gEqStatus.LockName
            
         Case gEqStatus.Lost '"G สูญหาย"
            CheckStatusName = gEqStatus.LostName
            
         Case gEqStatus.Transfer '"H โอนย้ายเข้างานเงินทุนหมุนเวียน"
            CheckStatusName = gEqStatus.TransferName
     
         Case gEqStatus.Disposal '"I จำหน่ายแล้ว"
            CheckStatusName = gEqStatus.DisposalName
            
      End Select
   End If


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckStatus")
   Err.Raise gErrhandler.LastErrNo, "CheckStatus", gErrhandler.LastErrMsg
End Function

Public Function CheckFlagForTrans(ByVal pData As String, Optional ByVal isIncludeFlagName As Boolean = True) As String
On Error GoTo ErrHandle

   If isIncludeFlagName Then
   
      Select Case pData
      
         Case gFlagForTrans.Trans ' "T"
            CheckFlagForTrans = gFlagForTrans.TransName ' "โอนย้ายออก"
            
         Case gFlagForTrans.FromTrans ' "Y"
            CheckFlagForTrans = gFlagForTrans.FromTransName ' "มาจากการโอนย้าย"
            
         Case gFlagForTrans.Normal ' "N"
            CheckFlagForTrans = gFlagForTrans.NormalName ' "ไม่มีการโอนย้าย"
            
      End Select
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckFlagForTrans")
   Err.Raise gErrhandler.LastErrNo, "CheckFlagForTrans", gErrhandler.LastErrMsg
End Function

Public Function CheckEQ_IND_NAME(ByVal pData As String, Optional ByVal isIncludeFlagName As Boolean = True) As String
On Error GoTo ErrHandle

   If isIncludeFlagName Then
      Select Case pData
         Case gEqind.Notuse ' "0"
            CheckEQ_IND_NAME = gEqind.Notuse_name ' "ใช้งานไม่ได้"
         Case gEqind.VaryDecay ' "1"
            CheckEQ_IND_NAME = gEqind.VaryDecay_name ' "ชำรุดมาก"
         Case gEqind.Decay ' "2"
            CheckEQ_IND_NAME = gEqind.Decay_name ' "ชำรุด"
         Case gEqind.Enough ' "3"
            CheckEQ_IND_NAME = gEqind.Enough_name ' "พอใช้"
         Case gEqind.Good ' "4"
            CheckEQ_IND_NAME = gEqind.Good_name ' "ดี"
         Case gEqind.VeryGood ' "5"
            CheckEQ_IND_NAME = gEqind.VeryGood_name ' "ดีมาก"
      End Select
   Else
      Select Case pData
         Case gEqind.Notuse_name ' "ใช้งานไม่ได้"
            CheckEQ_IND_NAME = gEqind.Notuse  ' "0"
         Case gEqind.VaryDecay_name  ' "ชำรุดมาก"
            CheckEQ_IND_NAME = gEqind.VaryDecay ' "1"
         Case gEqind.Decay_name ' "ชำรุด"
            CheckEQ_IND_NAME = gEqind.Decay  ' "2"
         Case gEqind.Enough_name ' "พอใช้"
            CheckEQ_IND_NAME = gEqind.Enough  ' "3"
         Case gEqind.Good_name ' "ดี"
            CheckEQ_IND_NAME = gEqind.Good  ' "4"
         Case gEqind.VeryGood_name ' "ดีมาก"
            CheckEQ_IND_NAME = gEqind.VeryGood ' "5"
      End Select
      
      
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckEQ_IND_NAME")
   Err.Raise gErrhandler.LastErrNo, "CheckEQ_IND_NAME", gErrhandler.LastErrMsg
End Function

Public Function CheckDateFromTo(pUserDateFrom As String, pUserDateTo As String, pStr1 As String, pStr2 As String) As Boolean
On Error GoTo ErrHandle

   CheckDateFromTo = False
      
      If pUserDateTo <> gConstMskDate Then
         If Not Validate_Date(pUserDateTo) Then GoTo BEFORE_EXIT
         
         If pUserDateFrom = gConstMskDate Then
            MsgBox GetMsg(Missing_Data, pStr1), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         End If
         
         If Not Validate_Date(pUserDateFrom) Then GoTo BEFORE_EXIT
         
         If DateCompare(pUserDateFrom, pUserDateTo) < 0 Then
            Call GetResMsg(0, "ข้อมูล" & pStr1 & "มากกว่า" & pStr2 & "โปรดระบุใหม่" _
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

Public Function LoadDataCbo_RentJob(ByRef cboName As ComboBox, ByRef pData() As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngRowCount As Long, lngColCount As Long
Dim sData As String
Dim i As Long

   LoadDataCbo_RentJob = False

   pSASD = gSaSc.SASDAlloc
   
   cboName.Clear

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   rcode = gSaSc.CallService("E2_LstRentJob", pSASD, CALL_SERVICE_TIMEOUT)
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E2_LstRentJob" & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT

   lngRowCount = SASDGetValue(gSaSc, rcode, row_count)
   lngColCount = SASDGetValue(gSaSc, rcode, COL_COUNT)
   ReDim pDataReturn(lngColCount - 1) As String

   ReDim pData(lngRowCount, 1) As String
   For i = 0 To lngRowCount - 1
      Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
      pData(i, 0) = pDataReturn(0)
      pData(i, 1) = pDataReturn(1)
      Call cboName.AddItem(pData(i, 1), i)
   Next i

   LoadDataCbo_RentJob = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCbo_RentJob")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCbo_RentJob", gErrhandler.LastErrMsg
End Function

Public Function LoadDataCbo_RentType(ByRef cboName As ComboBox, ByRef pData() As String) As Boolean
On Error GoTo ErrHandle

   cboName.Clear
   ReDim pData(3, 1) As String
   
   With cboName
      .Clear
      .AddItem gRentType.Annaul_Rate_name
      .AddItem gRentType.Daily_Rate_name
      .AddItem gRentType.Hourly_Rate_name
      .AddItem gRentType.Fund_Support_Vehicle_name
   End With
   pData(0, 0) = gRentType.Annaul_Rate
   pData(0, 1) = gRentType.Annaul_Rate_name
   pData(1, 0) = gRentType.Daily_Rate
   pData(1, 1) = gRentType.Daily_Rate_name
   pData(2, 0) = gRentType.Hourly_Rate
   pData(2, 1) = gRentType.Hourly_Rate_name
   pData(3, 0) = gRentType.Fund_Support_Vehicle
   pData(3, 1) = gRentType.Fund_Support_Vehicle_name

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCbo_RentType")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCbo_RentType", gErrhandler.LastErrMsg
End Function

Public Function LoadDataCBO_BudgetYear(ByRef cboBudgetYear As ComboBox, _
                                       ByVal CBO_Option As BudgetYearOption, _
                                       Optional ByVal sOrgID As String, _
                                       Optional ByVal ShowError As Boolean, _
                                       Optional ByVal SetOldValue As Boolean = False, _
                                       Optional ByVal NoneOldDefaultFirst As Boolean = True) As Boolean

On Error GoTo ErrHandle
Dim rcode As Long
Dim Rowcount As Long
Dim pSASD As Long
Dim blnEOF As Boolean
Dim sServiceName As String
Dim sOldValue As String
Dim i As Integer

Dim lngBudgetYear As Long
Dim outBudgetYear As String

LoadDataCBO_BudgetYear = False

   sServiceName = "A1_LstBudgetYear"
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", CBO_Option) Then GoTo BEFORE_EXIT
   If CBO_Option = B_CENTER_BUDGET Or B_BRANCH_BUDGET Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode, , , ShowError) Then GoTo BEFORE_EXIT
   
   sOldValue = cboBudgetYear.text
   cboBudgetYear.Clear
      
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   If Rowcount = 0 Then GoTo BEFORE_EXIT
   
   lngBudgetYear = 1
   outBudgetYear = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")

   For i = 0 To Rowcount - 1
      cboBudgetYear.AddItem (GetParam(outBudgetYear, lngBudgetYear, blnEOF))
   Next i
   
   If cboBudgetYear.ListCount > 0 Then
      If SetOldValue Then
         i = FindComboIndexByValue(cboBudgetYear, sOldValue)
         If i < 0 And NoneOldDefaultFirst Then
            cboBudgetYear.listindex = 0
         Else
            cboBudgetYear.listindex = i
         End If
      Else
         cboBudgetYear.listindex = 0
      End If
   Else
      cboBudgetYear.listindex = -1
   End If
   
LoadDataCBO_BudgetYear = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadBudgetYear")
   Err.Raise gErrhandler.LastErrNo, "LoadBudgetYear", gErrhandler.LastErrMsg
End Function

Public Function A1_LoadWarningData(ByRef pSout As Long) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim sServiceName As String

   A1_LoadWarningData = False
   
   sServiceName = "A1_LstWarning"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, pSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, pSout, , , False) Then GoTo BEFORE_EXIT
      
   A1_LoadWarningData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Public Function GetBudgetTypeName(sBudgetType As String) As String
On Error GoTo ErrHandle
   
   Select Case sBudgetType
      Case CONST_BUDGET_TYPE_P
         GetBudgetTypeName = CONST_TEXT_BUDGET_TYPE_P
         
      Case CONST_BUDGET_TYPE_O
         GetBudgetTypeName = CONST_TEXT_BUDGET_TYPE_O
         
      Case CONST_BUDGET_TYPE_I
         GetBudgetTypeName = CONST_TEXT_BUDGET_TYPE_I
         
      Case Else
         GetBudgetTypeName = ""
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetBudgetTypeName")
   Err.Raise gErrhandler.LastErrNo, "GetBudgetTypeName", gErrhandler.LastErrMsg
End Function

Public Function SetFormHeaderReport(ByRef pRpt As clsReport) As Boolean
On Error GoTo ErrHandle
   SetFormHeaderReport = False
   
   Dim frm As frmACCS135p
   Set frm = New frmACCS135p

   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      Call AddRptParamHeaderType3(pRpt, frm)
      SetFormHeaderReport = True
   End If
   
   Unload frm
BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowFormHeaderReport")
   Err.Raise gErrhandler.LastErrNo, "ShowFormHeaderReport", gErrhandler.LastErrMsg
End Function

Private Sub AddRptParamHeaderType3(ByRef pRpt As clsReport, ByRef pFrm As frmACCS135p)
On Error GoTo ErrHandle
   If Not pRpt Is Nothing Then
      Call pRpt.AddParam(pFrm.OwnerName, FC_REPORT_OWNER_NAME)
      Call pRpt.AddParam(DateDMY2YMD(pFrm.ReportDate), FC_REPORT_DATE)
      Call pRpt.AddParam(pFrm.ReporterName, FC_REPORTER_NAME)
      Call pRpt.AddParam(pFrm.ReporterPosition, FC_REPORTER_POS)
      Call pRpt.AddParam(pFrm.ReporterOrg, FC_REPORTER_ORG)
      Call pRpt.AddParam(pFrm.ReporterDiv, FC_REPORTER_DIV)
      Call pRpt.AddParam(pFrm.ReporterTel, FC_REPORTER_TEL)
      Call pRpt.AddParam(pFrm.ReporterFax, FC_REPORTER_FAX)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddRptParamHeaderType3")
   Err.Raise gErrhandler.LastErrNo, "AddRptParamHeaderType3", gErrhandler.LastErrMsg
End Sub

Public Function FindComboIndexByValue(ByRef pCbo As ComboBox, ByVal pValue As String, Optional ByVal pDefaultIndex As Integer = -1) As Integer
On Error GoTo ErrHandle
   Dim i As Integer
   Dim ret As Integer
   
   If Not pCbo Is Nothing Then
      If pCbo.ListCount > 0 Then
         For i = 0 To pCbo.ListCount - 1
            If pCbo.List(i) = pValue Then
               Exit For
            End If
         Next i
         
         If i < pCbo.ListCount Then
            ret = i
         Else
            If pDefaultIndex < 0 Then
               ret = -1
            ElseIf pDefaultIndex > pCbo.ListCount - 1 Then
               ret = -1
            Else
               ret = pDefaultIndex
            End If
         End If
      Else
         ret = -1
      End If
   Else
      ret = -1
   End If
   
   FindComboIndexByValue = ret
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FindComboIndexByValue")
   Err.Raise gErrhandler.LastErrNo, "FindComboIndexByValue", gErrhandler.LastErrMsg
End Function

