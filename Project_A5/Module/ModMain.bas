Attribute VB_Name = "ModMain"
Option Explicit
Public Const APP_NAME As String = "ระบบบัญชีแยกประเภท"
'Public Const APP_CODE As String = "P2ACC5"
Public Const APP_CODE As String = "P3ACC5"
Private Const MODULE_NAME As String = "modMain"
Public Const gConstFormat_16Digit = "99999999999999.99"
Public Const gConstFormat_9Digit = "9999999.99"
Public Const gConstFormat_10 = "9999999999"
Public Const gConstFormat_14 = "99999999999999"

Public Enum CHK_Checkbox
   CHK_TRUE = 1
   CHK_FALSE = 0
End Enum

Public Enum COL_CPY
   FNC_BUDGET_CODE
   FNC_BUDGET_NAME
   FNC_BUDGET_ID
   ACC_CATEGORY_ID
   Status
   FNC_TYPE
   FNC_TAB
   Remark
   UNDERLINE_FLAG
   BOLD_FLAG
   count
End Enum

Public gCboOfficer As ComboSelect
Public gRuntime As Boolean
Public Const CHECK_PERMISSION As Boolean = True
Public gSaSc As SASc5CLI.SASc_5
Private gLogOut As Boolean
Public glblExpire As String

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
   frmMain.lblDisplay_msg.height = 4380
   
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

   frmACCM501.Show

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EndForm")
   Err.Raise gErrhandler.LastErrNo, "EndForm", gErrhandler.LastErrMsg
End Sub

Public Sub HideMainMenu()
On Error GoTo ErrHandle

   frmACCM501.Hide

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

Public Function PrintReportSignName(mvsp As SVSP, Optional ByRef signName1 As String = "", Optional ByRef signPos1 As String = "", Optional ByRef signName2 As String = "", Optional ByRef signPos2 As String = "", Optional ByVal isCalHeight As Boolean = False, Optional ByRef height As Double = 0) As Boolean
On Error GoTo ErrHandle

Dim blnFBold As Boolean
Dim intFSize As Integer
Dim tblBorder As TableBorderSettings
Dim pcol() As Long
Dim strPrint As String
Dim strFormat As String
   
   With mvsp
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      strFormat = "^5|^44|^2|^44|^5;"
      
      If isCalHeight Then
         Call CalTable(mvsp, pcol, "<100|0;", "|", height)
         Call CalTable(mvsp, pcol, "<100|0;", "|", height)
         Call CalTable(mvsp, pcol, "<100|0;", "|", height)
      Else
         .FreeLine
         .FreeLine
         .FreeLine
      End If
      
      'ชื่อผู้ลงนาม
      If signName1 <> "" Then
         strPrint = "|( " & signName1 & " )|"
      Else
         strPrint = "||"
      End If
      
      If signName2 <> "" Then
         strPrint = strPrint & "|( " & signName2 & " )|"
      Else
         strPrint = strPrint & "||"
      End If
      
      If isCalHeight Then
         Call CalTable(mvsp, pcol, strFormat, strPrint, height)
      Else
         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
      End If

      'ตำแหน่งผู้ลงนาม
      If signPos1 <> "" Then
         strPrint = "|" & signPos1 & "|"
      Else
         strPrint = "||"
      End If
      
      If signPos2 <> "" Then
         strPrint = strPrint & "|" & signPos2 & "|"
      Else
         strPrint = strPrint & "||"
      End If
      
      If isCalHeight Then
         Call CalTable(mvsp, pcol, strFormat, strPrint, height)
      Else
         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
      End If
         
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
      
   End With
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReportSignName")
   Err.Raise gErrhandler.LastErrNo, "PrintReportSignName", gErrhandler.LastErrMsg
End Function

Public Function PrintReportRemark(mvsp As SVSP, Optional ByVal isCal As Boolean = False, Optional ByRef height As Double = 0) As Boolean
On Error GoTo ErrHandle

Dim blnFBold As Boolean
Dim intFSize As Integer
Dim tblBorder As TableBorderSettings
Dim pcol() As Long
   
   With mvsp
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If isCal Then
         Call CalTable(mvsp, pcol, "<100|0;", "|", height)
         Call CalTable(mvsp, pcol, "<1|;", ACCR_REMARK & "|;", height)
      Else
         .FreeLine
         Call .AddTable_MAdj("<1|;", ACCR_REMARK & "|;", pcol, "")
      End If
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
      
   End With
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReportRemark")
   Err.Raise gErrhandler.LastErrNo, "PrintReportRemark", gErrhandler.LastErrMsg
End Function

Public Function Format_Money_Report(fncAMT As String, fncType As String) As String
On Error GoTo ErrHandle
   
   If fncType = "M" Then
      Format_Money_Report = FormatNumberEx(fncAMT)
   Else
      Format_Money_Report = Format_Money(fncAMT)
   End If
   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_Money_Report")
   Err.Raise gErrhandler.LastErrNo, "Format_Money_Report", gErrhandler.LastErrMsg
End Function

Public Function LoadDataReport(txtReportCode As SmartTextBox, txtReportName As SmartTextBox, Optional ByRef sPrintFormat As String = "") As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim pData() As String
Dim cls As clsPipeData
LoadDataReport = False
   
   If Len(txtReportCode.Text) <> 7 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสรายงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "REPORT_CODE", Trim$(txtReportCode.Text)) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A5_LstFinancialReport", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "ประเภทรายงาน") Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   If RowCount <> 1 Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   
   
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, 3, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(0, "REPORT_CODE")
   Call cls.SetValue(1, "REPORT_NAME")
   Call cls.SetValue(2, "PRINT_FORMAT")


   txtReportCode.Text = cls.GetValue(0)
   txtReportName.Text = cls.GetValue(1)
   sPrintFormat = cls.GetValue(2)

   
   LoadDataReport = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataReport")
   Err.Raise gErrhandler.LastErrNo, "LoadDataReport", gErrhandler.LastErrMsg
End Function


Public Function OnCmdReportClick(txtReportCode As SmartTextBox, txtReportName As SmartTextBox, Optional ByRef sPrintFormat As String = "") As Boolean
On Error GoTo ErrHandle

   Dim frm As frmACCS507r
   Set frm = New frmACCS507r
   
   Load frm
   frm.Show vbModal
   
   If frm.Cancel Then GoTo BEFORE_EXIT
   
   txtReportCode.Text = frm.REP_CODE
   sPrintFormat = frm.PRINT_FORMAT
   txtReportName.Text = frm.REP_NAME
   
   OnCmdReportClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCmdReportClick")
   Err.Raise gErrhandler.LastErrNo, "OnCmdReportClick", gErrhandler.LastErrMsg
End Function
