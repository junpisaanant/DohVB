Attribute VB_Name = "modMain"
Option Explicit
Private Const MODULE_NAME As String = "modMain"
Public Const APP_NAME = "ควบคุมพัสดุ"
'Public Const APP_CODE = "P2EMS7"
Public Const APP_CODE = "P3EMS7"
Public gRuntime As Boolean

Public Const CHECK_PERMISSION As Boolean = True

Public Const gConstSTOCK_E7 = "1"  'เบิกเพื่อเข้าคลัง
Public Const gConst_STOCK_LUBRICATE = "2"  'เบิกเข้าโรงงาน/หน่วยหล่อลื่น

Public Const FLAG_Y = "Y"
Public Const FLAG_N = "N"

Public SystemCode As String

Public Const CONST_SYSTEM_CODE_E3 = "L"
Public Const CONST_SYSTEM_CODE_E4 = "R"
Public Const CONST_SYSTEM_CODE_E7 = "S"

Public Enum CHK_Checkbox
   CHK_TRUE = 1
   CHK_FALSE = 0
End Enum

Public Const PRODUCTION_MODE = True

Public gSASc As SASc5CLI.SASc_5
Public gCboOfficer As ComboSelect
Private gLogOut As Boolean
Public glblExpire As String
Public Property Let logOut(value_ As Boolean)
   gLogOut = value_
End Property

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


Public Function EnableByPerm(pCmd As CommandButton) As Boolean
On Error GoTo ErrHandle
   If Left$(pCmd.tag, 1) = gPERMISSION_DISABLED Then
      EnableByPerm = False
   Else
      EnableByPerm = True
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DisableByPerm")
   Err.Raise gErrhandler.LastErrNo, "DisableByPerm", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "Validate_Org", gErrhandler.LastErrMsg
End Function
Public Function LoadDataOrg(ByRef mskOrg As MaskEdBox, ByRef sDetail As String, Optional ByRef Org_Name As String _
                              , Optional ByRef Org_ID As String, Optional sORG_INT_TYPE As String = "I") As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sDataOrg As String
Dim aData(1) As String
LoadDataOrg = False

   Org_ID = ""
   Org_Name = ""
   
   If Trim$(mskOrg.Text) = "" Then GoTo BEFORE_EXIT
   
   sDataOrg = Format_Org(mskOrg.Text, False)
   aData(0) = mID(sDataOrg, 1, 3)
   aData(1) = mID(sDataOrg, 4, 2)
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", Trim$(sORG_INT_TYPE)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then
      GoTo BEFORE_EXIT
   End If

   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetOrg" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode, , , , sDetail) Then GoTo BEFORE_EXIT

   'Output Data
   
   Org_ID = gSASc.SASDGetValue(rcode, "ORG_ID")
   Org_Name = gSASc.SASDGetValue(rcode, "ORG_NAME")

   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrg")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
End Function
Sub Main()
On Error GoTo ErrHandle
   'gRuntime = True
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
      
      'gUserName = "Admin"
      '########## Show  Screen Wait ##################
      
      Call ShowWait
      '########## End ################################
      Call InitVariable
      
      Set gLog = New clsLogFile
      gLog.DayKeepLog = 1
      gLog.ClearLog
      gLog.Enable = True
      
      frmMain.cStatusBar1.User = gUserName
   End If
   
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
   frmMain.lblDisplay_msg.FileName = ""
   frmMain.show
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


'Sub main()
'On Error GoTo ErrHandle
'
'   Dim fVerifyOK As Boolean
'
'   If App.PrevInstance Then
'      MsgBox App.EXEName & " is already running.", vbCritical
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
   
   Set gFObjColl = Nothing
   Set gFObjHwnd = Nothing
   
   Set gConColl = Nothing
   Set gConHwnd = Nothing
   
   Set gCmdColl = Nothing
   Set gCmdHwnd = Nothing
   
   Set gFCmdColl = Nothing
   Set gFCmdHwnd = Nothing
   
   Set gF2CmdColl = Nothing
   Set gF2CmdHwnd = Nothing
   
   Set gFormColl = Nothing
   Set gFormHwnd = Nothing
      
   gTerminate = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TerminateMain")
   Err.Raise gErrhandler.LastErrNo, "TerminateMain", gErrhandler.LastErrMsg
End Sub

Public Function CheckNumberFloating(ByVal sTxt As String, ByVal DigitFormat As String) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim lngDigitNumber As Long
Dim lngDigitFloating As Long

CheckNumberFloating = False

   If Not IsNumeric(sTxt) Then GoTo BEFORE_EXIT

   i = InStr(1, DigitFormat, ".")
   If i <= 0 Then
      lngDigitNumber = Len(DigitFormat)
      lngDigitFloating = 0
   Else
      lngDigitFloating = Len(mID(DigitFormat, i + 1))
      lngDigitNumber = Len(mID(DigitFormat, 1, i - 1))
   End If

   i = InStr(1, sTxt, ".")
   If i <= 0 Then
      If lngDigitNumber < Len(sTxt) Then
         GoTo BEFORE_EXIT
      End If
      
   Else
      
      If lngDigitNumber < Len(mID(sTxt, 1, i - 1)) Then
         GoTo BEFORE_EXIT
      End If
      
      If Len(mID(sTxt, i + 1)) = 0 Then
         GoTo BEFORE_EXIT  ' เช่น  250.
      Else
      
         If lngDigitFloating < Len(mID(sTxt, i + 1)) Then
            GoTo BEFORE_EXIT
         End If
      
      End If
      
   End If
   
CheckNumberFloating = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckNumberFloating")
   Err.Raise gErrhandler.LastErrNo, "CheckNumberFloating", gErrhandler.LastErrMsg
End Function

Public Sub ShowMainMenu()
On Error GoTo ErrHandle

   frmMain.show

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EndForm")
   Err.Raise gErrhandler.LastErrNo, "EndForm", gErrhandler.LastErrMsg
End Sub

Public Sub HideMainMenu()
On Error GoTo ErrHandle

   frmMain.Hide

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
      
    
      Select Case .name
         Case "frmEMSS102", "frmEMSS106"
            .cmdPrint.Top = 6740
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
            
            Select Case .name
               Case "frmEMSS102", "frmEMSS106"
                  .cmdPrint.Top = 6740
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
            
            Select Case .name
               Case "frmEMSS102", "frmEMSS106"
                  .cmdPrint.Top = 6740
                  .cmdPrint.Visible = False
            End Select
         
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
            
            Select Case .name
               Case "frmEMSS102", "frmEMSS106"
                  .cmdPrint.Top = 6740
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
   Err.Raise gErrhandler.LastErrNo, "ScreenNo", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "InitMaskMachine", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "ReplaceMask", gErrhandler.LastErrMsg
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
      If pMeterT <> pMeterD And val(pMeterD) >= 0 Then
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
   Err.Raise gErrhandler.LastErrNo, "FormatMeter", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "ClearMsk_DOH_Code", gErrhandler.LastErrMsg
End Sub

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
   Err.Raise gErrhandler.LastErrNo, "FindItemComboBox", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "GetServiceTypeDesc2", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "GetServiceTypeDesc", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "CheckDateFromTo", gErrhandler.LastErrMsg
End Function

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
   Err.Raise gErrhandler.LastErrNo, "ShowOverLimit", gErrhandler.LastErrMsg
End Sub
