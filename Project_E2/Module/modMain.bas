Attribute VB_Name = "modMain"
Option Explicit
Public Type tWorkType
   sWorkTypeCode As String
   sWorkTypeName As String
   sREMARK As String
   sStatus As String
End Type

Public Type tEquipInfo
   'tEquipInfo_DohNo
   sDohId As String
   sDohNo As String
   sEqDohNo As String
   sEqTypeCode As String
   sRentGroupCode As String
   sRentGroupName As String
   sOwnOrgId As String
   sOwnOrgCode As String
   sOwnOrgName As String
   
   'tEquipInfo_RentRate
   sDriveRate As String
   sRateBookType As String
   sRateBookName As String
   sRentRate As String
   sRateStepNo As String
   sRateDocNo As String
   sMonthRateStep As String
   
   'tEquipInfo_RentTime
   sConEffDate As String
   sConEndDate As String
   sRentTime As String
   dRentTime As Double
   nMonths As Long
   nWeeks As Long
   nDays As Long
   nHours As Long
   
   'tEquipInfo_RentAmt
   sRentAmt As String
   bDriveFlag As Boolean
   sDriveAmt As String
   sSumRent As String
   
   'tEquipInfo_OT
   bEquipOTFlag As Boolean
   sOTRate As String
   
   sRentTypeCode As String
   sWorkTypeCode As String
   sWorkOrgId As String
   sWorkOrgCode As String
   sWorkOrgName As String
   sWorkPlace As String
   sTransport As String
   sUseTypeCode As String
   sUseTypeName As String
   sDisposalFlag As String
End Type

Private Const MODULE_NAME As String = "modMain"
'Public Const APP_CODE = "P2EMS2"
Public Const APP_CODE = "P3EMS2"
'Public Const CHECK_PERMISSION As Boolean = False
Public Const CHECK_PERMISSION As Boolean = True
Public Const gConstFormat_9Digit = "9999999.99"
Public Const FOLDER_NAME = "\RTF_File\"
Public Const FILE_NAME = "Document.rtf"
Public Const mConstMachineFormat13 = "__-_____-____-__"
Public Const mConstMachineFormat14 = "__-_____-____-__-_"
Public Const mConstMachineMask13 = "##-#####-####-##"
Public Const mConstMachineMask14 = "##-#####-####-##-#"
Public Const APP_NAME = "บริหารการเช่าเครื่องจักรกล"
Public gCboOfficer As ComboSelect
Public gRuntime As Boolean
Public gSASc As SASc5CLI.SASc_5
Private gLogOut As Boolean
Public glblExpire As String
Public Property Let logOut(value_ As Boolean)
   gLogOut = value_
End Property


Sub Main()
   On Error GoTo ErrHandle
   Dim fVerifyOK As Boolean
   Dim sApp_Msg As String
   Dim sMsgFileId As String
   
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
         frmVerStamp.show vbModal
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
   gLog.DayKeepLog = 30
   gLog.ClearLog
   gLog.Enable = True
   
   Set gErrhandler = New ErrorHandler
   Set gConColl = New Collection
   Set gConHwnd = New Collection
   Set gUser = New clsUser
   
   frmMain.Hide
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
      
   'Clear Application No Active (DTM Node)
   Call DeleteKeyAppNode(HKEY_LOCAL_MACHINE, REG_NODE_PATH, APP_CODE)
   
   frmMain.lblDatabaseMode.Caption = gDatabaseMode
   frmMain.cStatusBar1.CurrentTime = gCurrentDateTime
   
   '******** get smartis host and port *************
   If Not Get_HostSmartis Then
      GoTo CHECK_CLIENT_REGISTER
   End If
   
   If Not GetCommonProperty Then
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   
   '******** get message file (if message file id exist and smartis host&port exist) *************
   If sMsgFileId <> "" And gHostSmtisNotice <> "" And gPortSmtisNotice <> "" Then
      Dim mSmtis As clsSmtis
      Set mSmtis = New clsSmtis
      '#### 15/12/2010
      If mSmtis.Connect(frmGhost.SmarTISc1, gSmtisConnectType.Notice) Then
         If mSmtis.RecvFile(frmGhost.SmarTISc1, gNoticePath, APP_CODE & gNoticeFileType, sMsgFileId) Then
            frmMain.lblDisplay_msg.filename = gNoticePath & APP_CODE & gNoticeFileType
         End If
         Call mSmtis.DisConnect(frmGhost.SmarTISc1)
      End If
   End If

   '******** check client register *************
CHECK_CLIENT_REGISTER:
   frmMain.cmdLogin.Enabled = False
   '#### 15/12/2010
   If blnRegister Then
      frmMain.cmdLogin.Enabled = True
   End If

   frmMain.lblDisplay_msg.Left = 900
   frmMain.lblDisplay_msg.top = 1840
   frmMain.lblDisplay_msg.Width = 10515
   frmMain.lblDisplay_msg.Height = 4380
   
   frmMain.Enabled = True
   Screen.MousePointer = 0
   '*************************************************
   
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


Public Sub TerminateMain()
On Error GoTo ErrHandle

  Call UnloadAllForm
  If Not gErrhandler Is Nothing Then Set gErrhandler = Nothing
  If Not gConColl Is Nothing Then Set gConColl = Nothing
  If Not gConHwnd Is Nothing Then Set gConHwnd = Nothing
  If Not gSASc Is Nothing Then Set gSASc = Nothing
  If Not gUser Is Nothing Then Set gUser = Nothing
  
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "TerminateMain")
    Err.Raise gErrhandler.LastErrNo, "TerminateMain", gErrhandler.LastErrMsg
End Sub
Public Sub ShowMainMenu()
On Error GoTo ErrHandle

   frmEMSM201.show

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EndForm")
   Err.Raise gErrhandler.LastErrNo, "EndForm", gErrhandler.LastErrMsg
End Sub

Public Sub HideMainMenu()
On Error GoTo ErrHandle

   frmEMSM201.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HideMainMenu")
   Err.Raise gErrhandler.LastErrNo, "HideMainMenu", gErrhandler.LastErrMsg
End Sub
Public Sub SetButton(p_iActMode As Enum_ScrMode, Form As Form)
Dim obj As control
   
   With Form
   
      .cmdAdd.top = 6740
      .cmdEdit.top = 6740
      .cmdDelete.top = 6740
      .cmdSave.top = 6740
      .cmdCancel.top = 6740
      .cmdSearch.top = 6740
      .cmdSave.top = 6740
      .cmdExit.top = 6740
      
    
      Select Case .Name
         Case "frmEMSS201"
            .cmdPrint.top = 6740
      End Select
            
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
            
            Select Case .Name
               Case "frmEMSS201"
                  .cmdPrint.Visible = True
            End Select
                       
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
            
            Select Case .Name
               Case "frmEMSS201"
                  .cmdPrint.Visible = False
            End Select
         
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
            
            Select Case .Name
               Case "frmEMSS201"
                  .cmdPrint.Visible = False
            End Select
            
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
Public Sub ModDisConnect()
On Error GoTo ErrHandle

  If Not gSASc Is Nothing Then
      Call DisConnect(gSASc)
  End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DisConnect")
   Err.Raise gErrhandler.LastErrNo, "DisConnect", gErrhandler.LastErrMsg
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
      If MskEd.Text = sFormat Then Validate_Org = True: GoTo BEFORE_EXIT
   Else
      If MskEd.Text = sFormat Then
        Call GetResMsg(0, GetMsg(Missing_Data, pCaption1), , vbExclamation, MSG_TITLE_EXCLAMATION)
        GoTo BEFORE_EXIT
      End If
      sOrg = Replace(MskEd.Text, "-", "")
      sOrg_Code = Mid(Replace(sOrg, "_", ""), 1, 3)
      sOrg_subcode = Mid(sOrg, 4, 2)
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
Public Function LoadData_Engid(ByRef ENG_ID As String, ByRef Eng_name As String, ByRef sDetail As String, _
                              Optional isIncludeStatus As Boolean = False) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sType As String

LoadData_Engid = False

   Eng_name = ""
      
   sID = Trim$(ENG_ID)

   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   
  If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_M", RowCount) Then
      GoTo BEFORE_EXIT
   End If
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipType", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetEquipType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , sDetail) Then GoTo BEFORE_EXIT
   
   'Output Data
   If isIncludeStatus Then
      If gSASc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
         Call GetResMsg(0, "ข้อมูลรหัสเครื่องจักรกลไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูลรหัสเครื่องจักรกลเป็นสถานะยกเลิกใช้งาน" _
                         , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If

   Eng_name = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")

   LoadData_Engid = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_Engid")
   Err.Raise gErrhandler.LastErrNo, "LoadData_Engid", gErrhandler.LastErrMsg
End Function
Public Function Validate_Engid(ByRef ENG_ID As String, ByRef sDetail As String) As Boolean
On Error GoTo ErrHandle

   Validate_Engid = False

   
   If Trim$(ENG_ID) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, sDetail, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(ENG_ID) Or Len(Trim$(ENG_ID)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, sDetail, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   Validate_Engid = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Engid")
   Err.Raise gErrhandler.LastErrNo, "Validate_Engid", gErrhandler.LastErrMsg
End Function
Public Function Validate_RentGroup(ByRef Rent_code As String, ByRef sDetail As String) As Boolean
On Error GoTo ErrHandle

   Validate_RentGroup = False
      
   If Trim$(Rent_code) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, sDetail, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(Rent_code) Or Len(Trim$(Rent_code)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, sDetail, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   Validate_RentGroup = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_RentGroup")
   Err.Raise gErrhandler.LastErrNo, "Validate_RentGroup", gErrhandler.LastErrMsg
End Function
Public Function Validate_PR_EQUIP_TYPE(ByRef PR_type_code As String, ByRef sDetail As String) As Boolean
On Error GoTo ErrHandle

   Validate_PR_EQUIP_TYPE = False
   
   If Trim$(PR_type_code) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, sDetail, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(PR_type_code) Or Len(Trim$(PR_type_code)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, sDetail, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   Validate_PR_EQUIP_TYPE = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_RentGroup")
   Err.Raise gErrhandler.LastErrNo, "Validate_RentGroup", gErrhandler.LastErrMsg
End Function
Public Function LoadDataRent_id(ByRef ENG_ID As String, ByRef Rent_group As String, _
                                 ByRef sDatail As String, ByRef Rent_name As String, _
                                 Optional isIncludeStatus_Yes As Boolean = False) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sEng_id As String
Dim sRent_group As String
Dim sStatus As String
Dim sOk As String

   LoadDataRent_id = False

   Rent_name = ""
   
   sEng_id = Trim$(ENG_ID)
   sRent_group = Trim$(Rent_group)

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEng_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE", sRent_group) Then GoTo BEFORE_EXIT
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E2_GetRentGroup", pSASD, 360)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_GetRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , sDatail) Then GoTo BEFORE_EXIT

   'Output Data
   If isIncludeStatus_Yes Then
      If gSASc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
         Call GetResMsg(0, "ข้อมูลกลุ่มค่าเช่าไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูลกลุ่มค่าเช่าเป็นสถานะยกเลิกใช้งาน" _
                         , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   Rent_name = gSASc.SASDGetValue(rcode, "RENT_GROUP_NAME") 'รายละเอียด

   LoadDataRent_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRent_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataRent_id", gErrhandler.LastErrMsg
End Function
Public Function LoadDataOrg(ByRef mskOrg As MaskEdBox, ByRef sDetail As String, Optional ORG_NAME As String _
                              , Optional ORG_ID As String, Optional sORG_INT_TYPE As String = "I", Optional OrgCenterFlag As String = "") As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sDataOrg As String
Dim aData(1) As String
LoadDataOrg = False

   ORG_ID = ""
   ORG_NAME = ""
   
   If Trim$(mskOrg.Text) = "" Then GoTo BEFORE_EXIT
   
   sDataOrg = Format_Org(mskOrg.Text, False)
   aData(0) = Mid(sDataOrg, 1, 3)
   aData(1) = Mid(sDataOrg, 4, 2)
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", Trim$(sORG_INT_TYPE)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode, , , , sDetail) Then GoTo BEFORE_EXIT

   'Output Data
   
   ORG_ID = gSASc.SASDGetValue(rcode, "ORG_ID")
   ORG_NAME = gSASc.SASDGetValue(rcode, "ORG_NAME")
   OrgCenterFlag = gSASc.SASDGetValue(rcode, "ORG_CENTER")

   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrg")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
End Function
Public Function LoadDataMskDoh_id(ByRef mskDoh_no As MaskEdBox, ByRef sDetail As String, Optional DOH_ID As String, _
                                    Optional RENT_GROUP_CODE As String, Optional RENT_GROUP_NAME As String, _
                                    Optional ENG_ID As String, Optional RENT_TYPE_CODE As String, _
                                    Optional RENT_TYPE_NAME As String, Optional SP_ID As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sDoh_no As String
Dim sMonth As String
Dim i As Long
   LoadDataMskDoh_id = False
   
   DOH_ID = ""

   sDoh_no = Trim$(Format_Machine(Trim$(mskDoh_no), False))

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "DOH_NO", sDoh_no) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'   If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

'   rcode = gSASc.CallService("E1_GetEquip", pSASD, 360)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   ' *** Call Service ***
   If Not CallService(gSASc, "E1_GetEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , sDetail) Then GoTo BEFORE_EXIT

   'Output Data
   
   DOH_ID = SASDGetValue(gSASc, rcode, "DOH_ID")
   ENG_ID = SASDGetValue(gSASc, rcode, "EQ_TYPE_CODE")
   RENT_GROUP_CODE = SASDGetValue(gSASc, rcode, "RENT_GROUP_CODE")
   RENT_GROUP_NAME = SASDGetValue(gSASc, rcode, "RENT_GROUP_NAME")
   RENT_TYPE_CODE = SASDGetValue(gSASc, rcode, "RENT_TYPE_CODE")
   RENT_TYPE_NAME = SASDGetValue(gSASc, rcode, "RENT_TYPE_NAME")
   SP_ID = SASDGetValue(gSASc, rcode, "SP_ID")
   LoadDataMskDoh_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataMskDoh_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataMskDoh_id", gErrhandler.LastErrMsg
End Function
Public Function LoadDataE2_MskDoh_id(ByRef mskDoh_no As MaskEdBox, ByRef SERVICE_OPTION As String, ByRef sDetail As String, Optional DOH_ID As String, _
                                    Optional RENT_GROUP_CODE As String, Optional RENT_GROUP_NAME As String, _
                                    Optional ENG_ID As String, Optional RENT_TYPE_CODE As String, _
                                    Optional RENT_TYPE_NAME As String, Optional EQ_TYPE_NAME As String, Optional SP_ID As String, Optional EN_TYPE_CODE As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sDoh_no As String
Dim sMonth As String
Dim i As Long
   LoadDataE2_MskDoh_id = False
   
   DOH_ID = ""

   sDoh_no = Trim$(Format_Machine(Trim$(mskDoh_no), False))
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "DOH_NO", sDoh_no) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", SERVICE_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If gUser.Org_Center <> gOrgCenter.Org_Center_Y_Code Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   End If
   
   
   
   If Not CallService(gSASc, "E2_GetEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT


   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , sDetail) Then GoTo BEFORE_EXIT

   'Output Data
   If SASDGetValue(gSASc, rcode, "EQ_STATUS") = gEqStatus.Lock And SERVICE_OPTION <> "3" Then
      Call GetResMsg(0, "ข้อมูลรหัสเครื่องจักรกลอยู่ในสถานะ " & gEqStatus.LockName & "ไม่สามารถใช้งานได้ โปรดระบุใหม่", _
                     , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   DOH_ID = SASDGetValue(gSASc, rcode, "DOH_ID")
   ENG_ID = SASDGetValue(gSASc, rcode, "EQ_TYPE_CODE")
   RENT_GROUP_CODE = SASDGetValue(gSASc, rcode, "RENT_GROUP_CODE")
   RENT_GROUP_NAME = SASDGetValue(gSASc, rcode, "RENT_GROUP_NAME")
   RENT_TYPE_CODE = SASDGetValue(gSASc, rcode, "RENT_TYPE_CODE")
   RENT_TYPE_NAME = SASDGetValue(gSASc, rcode, "RENT_TYPE_NAME")
   EQ_TYPE_NAME = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME")
   SP_ID = SASDGetValue(gSASc, rcode, "SP_ID")
   EN_TYPE_CODE = SASDGetValue(gSASc, rcode, "EN_TYPE_CODE")
   LoadDataE2_MskDoh_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataE2_MskDoh_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataE2_MskDoh_id", gErrhandler.LastErrMsg
End Function
Public Function LoadDataCbo_RentJob(ByRef cboName As ComboBox, ByRef pData() As String, _
                                    Optional isRequireStatus_Y As Boolean = False) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngRowCount As Long, lngColCount As Long
Dim sData As String
Dim i As Long
Dim sCode As String: Dim sName As String
Dim sStatus As String: Dim lcnt As Long

   LoadDataCbo_RentJob = False

   pSASD = gSASc.SASDAlloc
   
   cboName.Clear

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   rcode = gSASc.CallService("E2_LstRentJob", pSASD, CALL_SERVICE_TIMEOUT)
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E2_LstRentJob" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, rcode, , , False) Then GoTo BEFORE_EXIT

   lngRowCount = SASDGetValue(gSASc, rcode, row_count)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   If lngRowCount = 0 Then GoTo BEFORE_EXIT
   ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(lngRowCount, 1) As String
   
   lcnt = 0
   For i = 0 To lngRowCount - 1
      Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
      sCode = pDataReturn(0) 'code
      sName = pDataReturn(1) 'name
      If isRequireStatus_Y Then
         If Trim$(pDataReturn(3)) = gSTATUS_OK Then
            pData(lcnt, 0) = pDataReturn(0) 'code
            pData(lcnt, 1) = pDataReturn(1) 'name
            Call cboName.AddItem(pData(lcnt, 1), lcnt)
            lcnt = lcnt + 1
         End If
      End If
      If Not isRequireStatus_Y Then
         pData(i, 0) = pDataReturn(0) 'code
         pData(i, 1) = pDataReturn(1) 'name
         Call cboName.AddItem(pData(i, 1), i)
      End If
   Next i

   LoadDataCbo_RentJob = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCbo_RentJob")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCbo_RentJob", gErrhandler.LastErrMsg
End Function


Public Function LoadDataCbo_RentType(ByRef cboName As ComboBox, ByRef pData() As String, _
                                    Optional isRequireStatus_Y As Boolean = False, _
                                    Optional isEmptyFirstRow As Boolean = False) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngRowCount As Long, lngColCount As Long
Dim sData As String
Dim i As Long
Dim sCode As String: Dim sName As String
Dim sStatus As String: Dim lcnt As Long

   LoadDataCbo_RentType = False

   pSASD = gSASc.SASDAlloc
   
   cboName.Clear

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_LstRentType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT


   If Not SASDShow_Return_Get(gSASc, rcode, , , False) Then GoTo BEFORE_EXIT

   lngRowCount = SASDGetValue(gSASc, rcode, row_count)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   If lngRowCount = 0 Then GoTo BEFORE_EXIT
   ReDim pDataReturn(lngColCount - 1) As String
   If isEmptyFirstRow Then
      ReDim pData(lngRowCount + 1, 1) As String
   Else
      ReDim pData(lngRowCount, 1) As String
   End If
   
   lcnt = 0
   For i = 0 To lngRowCount - 1
      Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
      
      If isEmptyFirstRow And i = 0 Then
         If isRequireStatus_Y Then
            pData(lcnt, 0) = ""
            pData(lcnt, 1) = "ทั้งหมด"
            Call cboName.AddItem(pData(lcnt, 1), lcnt)
            lcnt = lcnt + 1
         End If
         If Not isRequireStatus_Y Then
            pData(i, 0) = ""
            pData(i, 1) = ""
            Call cboName.AddItem(pData(i, 1), i)
         End If
      End If
      sCode = pDataReturn(0) 'code
      sName = pDataReturn(1) 'name
      If isRequireStatus_Y Then
         If Trim$(pDataReturn(3)) = gSTATUS_OK Then
            pData(lcnt, 0) = pDataReturn(0) 'code
            pData(lcnt, 1) = pDataReturn(1) 'name
            Call cboName.AddItem(pData(lcnt, 1), lcnt)
            lcnt = lcnt + 1
         End If
      End If
      If Not isRequireStatus_Y Then
         pData(i, 0) = pDataReturn(0) 'code
         pData(i, 1) = pDataReturn(1) 'name
         Call cboName.AddItem(pData(i, 1), i)
      End If
      
     
   Next i

   LoadDataCbo_RentType = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCbo_RentType")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCbo_RentType", gErrhandler.LastErrMsg
End Function







'Public Function LoadDataCbo_RentType(ByRef cboName As ComboBox, ByRef pData() As String) As Boolean
'On Error GoTo ErrHandle
'Dim pSASD As Long
'Dim rcode As Long
'Dim sData As String
'Dim i As Long

'   LoadDataCbo_RentType = False
'
'   cboName.Clear
'   ReDim pData(4, 1) As String
'
'   With cboName
'      .Clear
'      .AddItem gRentType.Annaul_Rate_name
'      .AddItem gRentType.Monthly_Rate_name
'      .AddItem gRentType.Daily_Rate_name
'      .AddItem gRentType.Hourly_Rate_name
'      .AddItem gRentType.Fund_Support_Vehicle_name
'   End With
'   pData(0, 0) = gRentType.Annaul_Rate
'   pData(0, 1) = gRentType.Annaul_Rate_name
'   pData(1, 0) = gRentType.Monthly_Rate
'   pData(1, 1) = gRentType.Monthly_Rate_name
'   pData(2, 0) = gRentType.Daily_Rate
'   pData(2, 1) = gRentType.Daily_Rate_name
'   pData(3, 0) = gRentType.Hourly_Rate
'   pData(3, 1) = gRentType.Hourly_Rate_name
'   pData(4, 0) = gRentType.Fund_Support_Vehicle
'   pData(4, 1) = gRentType.Fund_Support_Vehicle_name
'
'   LoadDataCbo_RentType = True

'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCbo_RentType")
'   Err.Raise gErrhandler.LastErrNo, "LoadDataCbo_RentType", gErrhandler.LastErrMsg
'End Function

Public Function LoadDataCbo_Work_Type(ByRef cboName As ComboBox, ByRef pData() As String, _
                                    Optional isRequireStatus_Y As Boolean = False) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngRowCount As Long, lngColCount As Long
Dim sData As String
Dim i As Long
Dim sCode As String: Dim sName As String
Dim sStatus As String: Dim lcnt As Long

   LoadDataCbo_Work_Type = False

   pSASD = gSASc.SASDAlloc
   
   cboName.Clear

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORDER_BY", "C") Then GoTo BEFORE_EXIT
   If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   rcode = gSASc.CallService("E2_LstWorkType", pSASD, CALL_SERVICE_TIMEOUT)
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E2_LstWorkType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, rcode, , , False) Then GoTo BEFORE_EXIT

   lngRowCount = SASDGetValue(gSASc, rcode, row_count)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   If lngRowCount = 0 Then GoTo BEFORE_EXIT
   ReDim pDataReturn(lngColCount - 1) As String

   ReDim pData(lngRowCount, 1) As String
   
   lcnt = 0
   For i = 0 To lngRowCount - 1
      Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
      sCode = pDataReturn(0) 'code
      sName = pDataReturn(1) 'name
      If isRequireStatus_Y Then
         If Trim$(pDataReturn(3)) = gSTATUS_OK Then
            pData(lcnt, 0) = pDataReturn(0) 'code
            pData(lcnt, 1) = pDataReturn(1) 'name
            Call cboName.AddItem(pData(lcnt, 0), lcnt)
            lcnt = lcnt + 1
         End If
      End If
      If Not isRequireStatus_Y Then
         pData(i, 0) = pDataReturn(0) 'code
         pData(i, 1) = pDataReturn(1) 'name
         Call cboName.AddItem(pData(i, 0), i)
      End If
   Next i

   LoadDataCbo_Work_Type = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCbo_Work_Type")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCbo_Work_Type", gErrhandler.LastErrMsg
End Function

Public Function GetRentTime(rentTypeCode As String, rentTime As String, pConEffDate As String, pConEndDate As String) As String
On Error GoTo ErrHandle
   Dim months As Long
   Dim weeks As Long
   Dim days As Long
   Dim hours As Long
   Dim dConEffDate As Date
   Dim dConEndDate As Date
   Dim tmp As String
            
   If rentTypeCode = "H" Then
      hours = val(rentTime)
      rentTime = hours
   Else
      If Len(pConEffDate) > 0 And Len(pConEndDate) > 0 Then
         dConEffDate = Str2Date(pConEffDate)
         dConEndDate = Str2Date(pConEndDate)
         Select Case rentTypeCode
            Case "M", "A"
               'rentTime = GetMonthsInBetween(dConEffDate, dConEndDate + 1, months, days)
               rentTime = GetMonthsInBetweenFromCalRent(pConEffDate, pConEndDate, months, days)
            Case "W"
               rentTime = GetWeeksInBetween(dConEffDate, dConEndDate + 1, weeks, days)
            Case "D"
               days = GetDaysInBetween(dConEffDate, dConEndDate + 1)
               rentTime = days
         End Select
      End If
   End If
   tmp = ""
   If rentTypeCode <> "H" Then
      If months > 0 Then tmp = tmp & months & " เดือน "
      If weeks > 0 Then tmp = tmp & weeks & " สัปดาห์ "
      If days > 0 Then tmp = tmp & days & " วัน "
   Else
      If hours > 0 Then tmp = tmp & hours & " ชั่วโมง "
   End If
   GetRentTime = tmp
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRentTime")
   Err.Raise gErrhandler.LastErrNo, "GetRentTime", gErrhandler.LastErrMsg
End Function

Public Sub SASDGet_Return(ByRef mSaSc As SASc5CLI.SASc_5, ByVal pSASD As Long, ByRef pCode As Long, ByRef pMsg As String)
On Error GoTo ErrHandle

   pCode = val(mSaSc.SASDGetValue(pSASD, "RET_CODE"))
   pMsg = mSaSc.SASDGetValue(pSASD, "RET_MSG")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SASDGet_Return")
   Err.Raise gErrhandler.LastErrNo, "SASDGet_Return", gErrhandler.LastErrMsg
End Sub

Public Function Validate_Lengh(ByVal pData As String, ByVal pCaption As String, pMinLengh As Long, pMaxLengh As Long, Optional ByVal isRequire As Boolean = False, Optional ByVal isTrim As Boolean = True) As Boolean
On Error GoTo ErrHandle
   
   Validate_Lengh = False
   
   If isTrim Then
      pData = Trim$(pData)
   End If
   
   If Len(pData) = 0 And Not isRequire Then
      Validate_Lengh = True
      GoTo BEFORE_EXIT
   End If
   
   If pData = "" Then
      MsgBox GetMsg(Missing_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If pMinLengh = pMaxLengh Then
      If Len(pData) <> pMinLengh Then
         MsgBox GetMsg(Invalid_Data, pCaption, " [ต้องเท่ากับ " & pMinLengh & " ตัวอักษร]"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   Else
      If Len(pData) < pMinLengh Then
         MsgBox GetMsg(Invalid_Data, pCaption, " [ต้องไม่น้อยกว่า " & pMinLengh & " ตัวอักษร]"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
      
      If Len(pData) > pMaxLengh Then
         MsgBox GetMsg(Invalid_Data, pCaption, " [ต้องไม่เกิน " & pMaxLengh & " ตัวอักษร]"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   End If
   
   Validate_Lengh = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Lengh")
   Err.Raise gErrhandler.LastErrNo, "Validate_Lengh", gErrhandler.LastErrMsg
End Function

Public Function E2_LstWorkType(ByRef aWorkType() As tWorkType, ByRef nWorkType As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long
Dim pPipeData As clsPipeData
Dim nRowCount As Long
Dim nColCount As Long
Dim i As Long

   Erase aWorkType
   nWorkType = 0

   pSASD_In = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD_In) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_LstWorkType", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   nRowCount = val(SASDGetValue(gSASc, pSASD_Out, "ROW_COUNT"))
   nColCount = val(SASDGetValue(gSASc, pSASD_Out, "COL_COUNT"))
   If nRowCount > 0 Then
      Set pPipeData = New clsPipeData
      If Not pPipeData.init(gSASc, RowPipe, nRowCount, nColCount, pSASD_Out) Then GoTo BEFORE_EXIT
      For i = 0 To nRowCount - 1
         Call pPipeData.SetValue(i, "RECORD")
         ReDim Preserve aWorkType(nWorkType)
         aWorkType(nWorkType).sWorkTypeCode = pPipeData.GetValue(i)
         aWorkType(nWorkType).sWorkTypeName = pPipeData.GetValue(i)
         aWorkType(nWorkType).sREMARK = pPipeData.GetValue(i)
         aWorkType(nWorkType).sStatus = pPipeData.GetValue(i)
         nWorkType = nWorkType + 1
      Next
   End If
   
   E2_LstWorkType = True
   
BEFORE_EXIT:
   On Error Resume Next
   Call CallSASDFree(gSASc, pSASD_In, pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_LstWorkType")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Public Function CloneMarray(frArray As CgrdArray, toArray As CgrdArray) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
Dim pData() As String
CloneMarray = False
   toArray.Clear
   For i = 1 To frArray.ItemCount
      ReDim pData(frArray.ColumnCount) As String
      For j = 0 To frArray.ColumnCount - 1
         pData(j) = frArray(i, j)
      Next j
      toArray.Add pData
   Next i
CloneMarray = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CloneMarray")
   Err.Raise gErrhandler.LastErrNo, "CloneMarray", gErrhandler.LastErrMsg
End Function

Public Function Format_Work_Report(sData As String) As String
On Error GoTo ErrHandle
   Format_Work_Report = FormatNumberEx(sData, 0, False, "-")
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_Work_Report")
   Err.Raise gErrhandler.LastErrNo, "Format_Work_Report", gErrhandler.LastErrMsg
End Function

Public Function GetCommonProperty() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long, i As Long
   Dim rcode As Long, RowCount As Long
   Dim sData As String
   Dim pData(2) As String

   Dim sMsgThai As String
   Dim mServiceName As String
   
   GetCommonProperty = False

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "COMMON_NAME", "RENT_OT_IMPLEMENT_FLAG", 0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "COMMON_NAME", "RENT_OT_IMPLEMENT_DATE", 1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", 2) Then GoTo BEFORE_EXIT
   
   mServiceName = "EMS_LstCommonProperty"
   If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If

   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, GetMsg(No_Data_Found), sData, vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_INVALID_PRECONDITION Or val(sData) = RET_DUPLICATE_DATA Then
      sMsgThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
      Call GetResMsg(0, GetMsg(Invalid_Data, , sMsgThai), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = val(sData)

   For i = 0 To RowCount - 1
      pData(0) = SASDGetValue_Array(gSASc, rcode, "COMMON_NAME", i)
      pData(1) = SASDGetValue_Array(gSASc, rcode, "COMMON_VALUE", i)
   
      If Trim$(pData(0)) = "RENT_OT_IMPLEMENT_FLAG" Then
         gRentOTImplementFlag = Trim$(pData(1))
      End If
      If Trim$(pData(0)) = "RENT_OT_IMPLEMENT_DATE" Then
         gRentOTImplementDate = Trim$(pData(1))
      End If
   Next
   
   GetCommonProperty = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetCommonProperty")
   Err.Raise gErrhandler.LastErrNo, "GetCommonProperty", gErrhandler.LastErrMsg
End Function
