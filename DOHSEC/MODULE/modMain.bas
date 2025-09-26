Attribute VB_Name = "modMain"
Option Explicit
Public Const MAIN_SCREEN_CAPTION = "ระบบจัดการสิทธิ์การใช้งาน"
Private Const MODULE_NAME = "modMain"

Public Const gConstYearLimit = 2500   '  ปีพ.ศ. ที่ระบุ ต้องไม่น้อยกว่า 2500
Public Const gConstYearMax = 2642   '  ปี พ.ศ. ที่ระบุ ต้องไม่เกิน 2642   (ค.ศ. 2099)
Public gDetail As String
Public gCurrentDateTime As String
Public gRuntime As Boolean
'**************  Error From UI  *********
Global Const ERR_CODE_DATA_NOT_NULL = 201

Private Const MSG_TITLE_CRITICAL = "ข้อผิดพลาด"
Private Const MSG_TITLE_INFORMATION = "ข้อความแจ้งให้ทราบ"
Private Const MSG_TITLE_EXCLAMATION = "ข้อควรระวัง"
Private Const MSG_TITLE_QUESTION = "ยืนยัน"

Public Const TITLE_BAR = "TITLE_BAR"
Public Const TITLE_BAR_UAT = "TITLE_BAR_UAT"

Public Const CONST_DTM_NODE = "DOHEMS2"
'Public Const CONST_DTM_NODE = "DOHEMS3"

'#################  sasm key , sasq key ##################
Public Const gSasmKey = "e4tiqerogkdnisdkscdf"
Public Const gSasqKey = "834kfjg8kwsoiu4g8d4lkdfj"
'###########################################

'#################  smtis ##################
Public gHostSmtisNotice As String
Public gPortSmtisNotice As String
Public Const gConstSerailSmtis = "afshfhafhdgfadsgjgdsjsa"
Public gAppPathSmtis As String
Public Const gConstOrgAddressFormat = "___-__"
Public Const gConstMskDate = "__/__/____"
Private Type RECT
   Left As Long
   Top As Long
   Right As Long
   Bottom As Long
End Type
Public Enum Enum_MsgType
   Invalid_UserOrPassWord = 1
   
   Missing_Data = 2
   Invalid_Data = 3
   Duplicate_Data = 4
   No_Data_Match = 5
   
   No_Data_Found = 6
   
   Add_Data_Confirm = 7
   Add_Data_Ready = 8
   Add_Data_Fail = 9
   
   Edit_Data_Confirm = 10
   Edit_Data_Ready = 11
   edit_Data_Fail = 12
   
   Delete_Data_Confirm = 13
   Delete_Data_Ready = 14
   Delete_Data_Fail = 15
   
   Run_Data_Confirm = 16
   Run_Data_Ready = 17
   Run_Data_Fail = 18
   
   Load_Data_Fail = 19
   
   Require_Condition = 20
   Reguire_OptionButton = 21
   Require_Data_InGrid = 22
   Require_Check_InGrid = 23
   
   Over_Limit_Data_Return = 24
   Calculate_Data_Fail = 25
   
   Require_Data_Combo = 26
   state_Data_Confirm = 27
   
   Require_Condition_Report = 28
   
   No_Permission = 29
   
   Invalid_OldPassWord = 30
   Invalid_Equal_PassWord = 31 'New password is equal to old password
   Invalid_Cal_Hour24 = 32 'ชั่วโมงทั้งหมดในการทำงานต่อวัน มากกว่า 24 ชั่วโมง
   Invalid_Cal_Hour7 = 33 'ชั่วโมงทั้งหมดในการทำงานน้อยกว่า 7 ชั่วโมง
   Information_Used_Next = 34 'Procure_Method & Doc_Status to Change
   No_Data_for_Rent = 35
   
   Confirmation = 36
   
End Enum
Public Enum eRetValue
   ev_RET_CANCEL = 0
   ev_RET_OK = 1
End Enum

Public Enum eShowInfoType
   ifAddNew = 1
   ifEdit
   ifResetPassword
   ifReadOnly
End Enum

Public Enum FormScreenState
   ssReadOnly = 0
   ssAddnew = 1
   ssEdit = 2
   ssDelete = 3
End Enum
Private Type USERREC
   UserID As String
   UserName As String
   AppID As String
   AppCode As String
   
   'Config Data
   HostList As String
   
End Type

Public Type PS_USER
   USER_ID As String
   ORG_ID As String
   user_name As String
   USER_PASSWORD As String
   FirstName As String
   LastName As String
   Remark As String
   Status As String
   CREATE_USER As String
   CREATE_DATETIME As String
   UPDATE_USER As String
   UPDATE_DATETIME As String
   'Additional data
   ORG_DESC As String
End Type

Private Declare Function GetWindowRect Lib "user32" (ByVal hWnd As Long, lpRect As RECT) As Long
Private Declare Function SetParent Lib "user32" (ByVal hWndChild As Long, ByVal hWndNewParent As Long) As Long

'const
'Public Const APP_CODE = "P2SEC"
Public Const APP_CODE = "P3SEC"
'Public Const APP_BUILD = 39

Public Const SERVICE_TIMEOUT = "60"
Public Const CODE_STATUS_E = "Y"
Public Const CODE_STATUS_D = "N"
'PS_USER
'Public Const HOST_REG_PATH = "Software\Program Thai\DOHEMS2"
'Global Const HOST_REG_PATH_UAT = "Software\Program Thai\DOHEMS2_UAT"
Public Const HOST_REG_PATH = "Software\Program Thai\DOHEMS3"
Global Const HOST_REG_PATH_UAT = "Software\Program Thai\DOHEMS3_UAT"
'Public Const APP_REG_PATH = "Software\Program Thai\DOHEMS2\SEC1"
Public Const CODE_USR_E = "Y"
Public Const CODE_USR_D = "N"
Public Const DESC_USR_E = "ใช้"
Public Const DESC_USR_D = "ยกเลิก"

'DOH_ORG
Public Const CODE_ORG_STATUS_E = "Y"
Public Const CODE_ORG_STATUS_D = "N"

Public Const CODE_ORG_CENTER_Y = "Y"
Public Const CODE_ORG_CENTER_N = "N"
Public Const MSG_ORG_CENTER_Y = "ส่วนกลาง"
Public Const MSG_ORG_CENTER_N = "ภูมิภาค"
Public Const CODE_LAST_ORG_LEVEL = "A"
'Default Group
Public Const DEFAULT_GROUP_ADMIN = "APPLICATION ADMIN"
Public Const DEFAULT_GROUP_USER = "APPLICATION USER"
'Color
Public Const COLOR_FORM_BACKCOLOR = &HFFF8F1
Public Const COLOR_INPUT_TEXT = &H0&
Public Const COLOR_INPUT_BACKCOLOR_ENABLE = &HFFFFFF
Public Const COLOR_INPUT_BACKCOLOR_DISABLE = &HFEF8EB
Public Const BT_ACTIVE_COLOR = vbBlack
Public Const BT_INACTIVE_COLOR = &H808080
'Permission
Public Const SERVICE_ENABLE = "1"
Public Const SERVICE_DISABLE = "0"

'Data size
Public Const SIZE_APP_VERSION = 20
Public Const SIZE_ORG_CODE = 5
Public Const SIZE_APP_CODE = 20
Public Const SIZE_MAC_ADDRESS = 100
Public Const SIZE_REMARK = 250
Public Const SIZE_MSG = 250
Public Const SIZE_USER_NAME = 32

'Public Variable
Public gErrhandler As ErrorHandler
Public g_UserInfo As USERREC
Public g_SASC As CAppServer
'Lookup
Public g_lkStatus As CLookup
Public g_LkOrg As CLookup
Public g_LkApp As CLookup
Public g_LkAdminForApp As CLookup
Public g_LkProvince As CLookup
Public g_LkRegion As CLookup
Public m_bSecAdmin As Boolean

Public g_lTOReport As Long
Public g_lTOSearch As Long
Public g_lTOTrans As Long
Public g_sAppVersion As String
Public gDatabaseMode As String
Private gShowWait As Boolean

Public Function Format_MSG(ByVal MSG As String, ParamArray Value())
On Error GoTo ErrHandle
   Dim i As Long
   For i = 0 To UBound(Value)
      MSG = Replace(MSG, "$" & i, Value(i))
   Next i
   Format_MSG = MSG
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_MSG")
   Err.Raise gErrhandler.LastErrNo, "Format_MSG", gErrhandler.LastErrMsg
End Function


Public Function ERR_FormatMsg(ByVal Src As String, ParamArray param()) As String
On Error GoTo ErrHandle
   Dim i As Long
   Src = Replace(Src, "\n", vbCrLf)
   For i = 0 To UBound(param)
      Src = Replace(Src, "$" & i, param(i))
   Next i
   
   ERR_FormatMsg = Src
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ERR_FormatMsg")
   Err.Raise gErrhandler.LastErrNo, "ERR_FormatMsg", gErrhandler.LastErrMsg
End Function

'frmDOHSEC006XXXX





Public Function Get_Common_Property(ByVal Name As String, ByRef RetVal As String, ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Get_Common_Property = False
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("COMMON_NAME", Name, ErrMsg) Then Exit Function
   
   If Not SASC_CallService("ORG_LstCommonProp", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   RetVal = g_SASC.GetValue("COMMON_VALUE", 0)
   Get_Common_Property = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_Common_Property")
   Err.Raise gErrhandler.LastErrNo, "Get_Common_Property", gErrhandler.LastErrMsg
End Function


Public Property Get Get_OrgLowerLevel(ByVal Level As String)
On Error GoTo ErrHandle
   Select Case Level
      Case "D"
         Get_OrgLowerLevel = "R"
      Case "R"
         Get_OrgLowerLevel = "P"
      Case "P"
         Get_OrgLowerLevel = "A"
   End Select
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_Get_OrgLowerLevel")
   Err.Raise gErrhandler.LastErrNo, "PropGet_Get_OrgLowerLevel", gErrhandler.LastErrMsg
End Property


Public Property Get Get_OrgUpperLevel(ByVal Level As String)
On Error GoTo ErrHandle
   Select Case Level
      Case "R"
         Get_OrgUpperLevel = "D"
      Case "P"
         Get_OrgUpperLevel = "R"
      Case "A"
         Get_OrgUpperLevel = "P"
   End Select
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_Get_OrgUpperLevel")
   Err.Raise gErrhandler.LastErrNo, "PropGet_Get_OrgUpperLevel", gErrhandler.LastErrMsg
End Property
Public Function Get_Status(ByVal code As String)
   Select Case code
      Case "Y"
         Get_Status = "ใช้"
      Case "N"
         Get_Status = "ยกเลิก"
   End Select
End Function


Public Sub Main()
On Error GoTo Error_Handle
   Dim s As String
   Dim ErrMsg As String
   Dim sApp_Msg As String
   Dim sMsgFileId As String

   gRuntime = True

   'Check previous instance
   If App.PrevInstance Then
      MsgBox "โปรแกรมจัดการสิทธิ์การใช้งานกำลังทำงานอยู่"
      Exit Sub
   End If
   
   'Init public Varibale
   Set gErrhandler = New ErrorHandler
   Set g_lkStatus = New CLookup
   Set g_LkOrg = New CLookup
   Set g_LkApp = New CLookup
   Set g_LkAdminForApp = New CLookup
   Set g_LkProvince = New CLookup
   Set g_LkRegion = New CLookup
   g_sAppVersion = App.Major & "." & App.Minor & "." & App.Revision
   
   If gRuntime Then
      Call modShellHook.Initialize
   End If
   
   'Check Component Version
   If Not VersionStamp_Verify() Then
      End
      Exit Sub
   End If
   
   'Get Config
   Reg_GetConfig
   
   'Init AppServer Class
   Load frmSASC5
   Call ShowWait
   Set g_SASC = New CAppServer
   'If Not g_SASC.Initialize(frmSASC5, Reg_GetHost, "sasm key", "sasq key") Then
   'g_UserInfo.HostList = "192.2.200.37:10031"
   If Not g_SASC.Initialize(frmSASC5, g_UserInfo.HostList, gSasmKey, gSasqKey) Then
      Call HideWait
      MsgBox s, vbInformation
      Unload frmSASC5
      Exit Sub
   End If
   If Not g_SASC.Connect Then
      Call HideWait
      ShowMsg "ไม่สามารถติดต่อกับ Server", vbInformation, g_SASC.ErrMsg
      End
   End If
   

   
   Call HideWait
   'Start DTMC
   Load frmMain
   Call frmMain.DTMC1.Start(CONST_DTM_NODE, APP_CODE, g_sAppVersion & ".0", App.path)
   'Show Main Screen
   frmMain.Show
   
   '******** check version and get app message *************
   If Not GetCheckVersion(frmMain, sApp_Msg, sMsgFileId, ErrMsg) Then
      Call EndProgram
   End If
   
   Exit Sub
Error_Handle:
   MsgBox Error$, vbInformation
End Sub

Public Sub EndProgram()
On Error GoTo ErrHandle
'######### ใช้ออกจากโปรแกรมเฉพาะ service ตายเท่านั้นน่ะคร้าบ ########
'DebugPrint ("-----------------------------------------------------------")
'DebugPrint ("At = " & Now)
'DebugPrint ("gRunTime = " & gRuntime)

'  If Not g_SASC Is Nothing Then
'      g_SASC.DisConnect
'      Set g_SASC = Nothing
'  End If
  
'DebugPrint ("2")
'DebugPrint ("FORMS = " & Forms.Count)

   If gRuntime Then
      Call modShellHook.TerminateHook
   End If
   
  Call UnloadAllForm
'DebugPrint ("3")
'DebugPrint ("FORMS = " & Forms.Count)
  If Not gErrhandler Is Nothing Then Set gErrhandler = Nothing
'  If Not gConColl Is Nothing Then Set gConColl = Nothing
'  If Not gConHwnd Is Nothing Then Set gConHwnd = Nothing
'  If Not gUser Is Nothing Then Set gUser = Nothing
'DebugPrint ("4")
'DebugPrint ("FORMS = " & Forms.Count)
'DebugPrint ("Before End")
  End
'DebugPrint ("After End")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EndProgram")
   Err.Raise gErrhandler.LastErrNo, "EndProgram", gErrhandler.LastErrMsg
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



Public Function SASC_AddValue(ByVal Name As String, Value As String, ByRef ErrMsg As String, Optional ByVal Index As Long = -1) As Boolean
On Error Resume Next
   If Not g_SASC.AddValue(Name, Value, Index) Then
      ErrMsg = g_SASC.ErrMsg
      Exit Function
   End If
   SASC_AddValue = True
End Function

Public Function SASC_CallService(ByVal ServiceName As String, ByRef ErrMsg As String, Optional ByVal TimeOut = 60) As Boolean
On Error Resume Next
   SASC_CallService = False
   
   If Not g_SASC.CallService(ServiceName, TimeOut) Then
      ErrMsg = g_SASC.ErrMsg
      Exit Function
   End If
   
   SASC_CallService = True
End Function



Public Function SASC_RetOK(ByRef ErrMsg As String) As Boolean
On Error Resume Next
   SASC_RetOK = False
   If g_SASC.ReturnCode <> rcOK And g_SASC.ReturnCode <> 2009 Then
'      If g_SASC.ReturnCode = rcDB_unique_constraint Then
'         ErrMsg = MSG_SEC_ERR_0029
'      ElseIf g_SASC.ReturnCode = rcDB_integrity_constraint Then
'         ErrMsg = MSG_SEC_ERR_0030
'      Else
         ErrMsg = g_SASC.fmtErrMsg
'      End If
      Exit Function
   End If
   SASC_RetOK = True
End Function

Public Sub Show_MainMenu()
On Error GoTo ErrHandle
Dim frm As Form
   For Each frm In Forms
      If frm.Name <> frmMain.Name And frm.Name <> frmSASC5.Name Then
         Unload frm
      End If
   Next frm
   
   frmMain.ZOrder
   Screen.MousePointer = vbDefault
   DoEvents
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Show_MainMenu")
   Err.Raise gErrhandler.LastErrNo, "Show_MainMenu", gErrhandler.LastErrMsg
End Sub

Public Function ShowMsg(ByVal Prompt As String _
                  , Optional ByVal Button As VbMsgBoxStyle = vbOK _
                  , Optional ByVal DbMsg As String = "") As VbMsgBoxResult
On Error GoTo ErrHandle

   Dim frm As frmMsgbox
'BEGIN แก้ไขเฉพาะหน้า
   Prompt = Replace(Prompt, "$0", "")
   Prompt = Replace(Prompt, "$1", "")
'END
   Set frm = New frmMsgbox
   frm.m_eStyle = Button
   frm.m_sNMsg = Prompt
   frm.m_sDBMsg = DbMsg
   frm.Show vbModal
   ShowMsg = frm.m_eRetVal
   Unload frm

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowMsg")
   If Not (frm Is Nothing) Then
      Unload frm
   End If
   Err.Raise gErrhandler.LastErrNo, "ShowMsg", gErrhandler.LastErrMsg
End Function

Public Sub VSP_Init_Default(vsp As VSPrinter, Optional ByVal Orientation As OrientationSettings = orPortrait)
On Error GoTo ErrHandle

   With vsp
      .Zoom = 100
      .Orientation = Orientation
      .PaperSize = pprA4
      .PenWidth = 20
      .FontName = "CordiaUPC"
      .FontSize = 12
      .HdrFontName = "CordiaUPC"
      .HdrFontSize = 12
      .MarginTop = 1200
      .MarginBottom = 1000
      .MarginLeft = 800
      .MarginRight = 800
      .Header = "||หน้าที่ %d"
   End With
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "VSP_Init_Default")
   Err.Raise gErrhandler.LastErrNo, "VSP_Init_Default", gErrhandler.LastErrMsg
End Sub


   

Public Function VSP_CalTable(ByVal pRaw As String, ByVal pWidth As Long, ByRef pPer() As Long) As String
On Error GoTo ErrHandle
Dim strTemp As String
Dim i As Long
Dim Count As Long
Dim iPer As Long
Dim tPer As Long
Dim total As Long
Dim Prefix() As String
Dim Value() As Long
Dim iTemp As Long
   
   pRaw = Trim$(pRaw)
   If Len(pRaw) <= 0 Then
      VSP_CalTable = ""
      Exit Function
   End If
   Count = 0
   iPer = 1
   total = 0
   strTemp = ""
   While iPer <= Len(pRaw)
      If val(Mid$(pRaw, iPer, 1)) <= 0 Then
         strTemp = strTemp & Mid$(pRaw, iPer, 1)
      Else
         Count = Count + 1
         ReDim Preserve Prefix(Count)
         ReDim Preserve Value(Count)
         Prefix(Count) = strTemp
         tPer = InStr(iPer, pRaw, "|")
         If tPer <= 0 Then tPer = InStr(iPer, pRaw, ";")

         Value(Count) = val(Mid$(pRaw, iPer, tPer - iPer))
         total = total + Value(Count)
         iPer = tPer
         strTemp = ""
      End If
      iPer = iPer + 1
   Wend
   strTemp = ""
   ReDim pPer(Count)
   For i = 1 To Count - 1
      iTemp = CLng(Value(i) * pWidth) / total
      strTemp = strTemp & Trim$(Prefix(i)) & Trim$(str$(iTemp)) & "|"
      If i = 1 Then
         pPer(i - 1) = iTemp
      Else
         pPer(i - 1) = pPer(i - 2) + iTemp
      End If
   Next i
   strTemp = strTemp & Trim$(Prefix(i)) & CLng(((Value(i) * pWidth) / total)) & ";"
   If i > 1 Then
      iTemp = CLng((Value(i) * pWidth) / total)
      pPer(i - 1) = pPer(i - 2) + iTemp
   End If
   VSP_CalTable = strTemp

   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "VSP_CalTable")
   Err.Raise gErrhandler.LastErrNo, "VSP_CalTable", gErrhandler.LastErrMsg
End Function




Public Sub Theme_SetForm(frm As Form)
On Error GoTo ErrHandle
Dim ctrl As Control
Dim color_bk_main  As Long
Dim color_edit_none As Long
Dim color_edit_ok  As Long
Dim color_text  As Long

   color_bk_main = COLOR_FORM_BACKCOLOR
   color_edit_none = COLOR_INPUT_BACKCOLOR_DISABLE
   color_edit_ok = COLOR_INPUT_BACKCOLOR_ENABLE
   color_text = COLOR_INPUT_TEXT
   
   frm.BackColor = color_bk_main
   For Each ctrl In frm.Controls
      If TypeName(ctrl) = "Frame" Then
         ctrl.BackColor = color_bk_main
      ElseIf TypeOf ctrl Is CheckBox Then
         ctrl.BackColor = color_bk_main
      ElseIf TypeOf ctrl Is Label Then
         If ctrl.Name = "lblStatusbar" Then
            ctrl.font.Bold = False
         Else
            ctrl.font.Bold = True
         End If
         ctrl.BackColor = color_bk_main
         
      ElseIf TypeOf ctrl Is ucrLookupOrg Then
         ctrl.BackColor = color_bk_main
      ElseIf TypeOf ctrl Is usrLookupOrg2 Then
         ctrl.BackColor = color_bk_main
      ElseIf TypeOf ctrl Is ucrLookupApp Then
         ctrl.BackColor = color_bk_main
      ElseIf TypeOf ctrl Is usrLookupApp2 Then
         ctrl.BackColor = color_bk_main
         
      ElseIf TypeName(ctrl) = "SUITextCtrl" Then
         ctrl.Appearance = 0
         ctrl.BackColor = color_bk_main
         ctrl.TextBackColor = color_edit_ok
         ctrl.TextDisableBkColor = color_edit_none
         ctrl.TextDisableColor = color_text
         ctrl.TextLockedColor = color_edit_none
         ctrl.CaptionFont.Bold = True
         ctrl.CaptionColor = color_text

      ElseIf TypeName(ctrl) = "SUIFrame" Then
         ctrl.BorderColor1 = RGB(0, &H5A, &H13)
         ctrl.BorderColor2 = RGB(0, &H95, &H18)
         ctrl.BorderColor3 = RGB(0, &HF0, &H29)
         ctrl.BackColor = color_bk_main
         ctrl.Caption = IIf(Len(Trim(ctrl.Caption)) > 0, " " & Trim(ctrl.Caption) & " ", "")
         ctrl.CaptionColor = RGB(10, 71, 107)
         
      ElseIf TypeName(ctrl) = "GridEX" Then
         ctrl.AllowColumnDrag = False
      End If
   Next ctrl
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Theme_SetForm")
   Err.Raise gErrhandler.LastErrNo, "Theme_SetForm", gErrhandler.LastErrMsg
End Sub

Private Function Reg_GetConfig() As Boolean
On Error GoTo ErrHandle
   Dim reg As CRegistry
   Dim s1 As String, s2 As String
   Dim i As Long
   
   Reg_GetConfig = False
   
   
   
   Set reg = New CRegistry
   reg.RootKey = HKeyLocalMachine
   reg.SubKey = GetHostRegPath
   g_UserInfo.HostList = ""
   i = 1
   
   If Not reg.OpenKey Then
      If Not reg.CreateKey Then GoTo BEFORE_EXIT
   End If
   
   'Get HostList
   Do While True
      s1 = reg.QueryValue("Host" & i, "")
      s2 = reg.QueryValue("Port" & i, "")
      If Len(s1) = 0 Or Len(s2) = 0 Then Exit Do
      g_UserInfo.HostList = g_UserInfo.HostList & s1 & ":" & s2 & ","
      i = i + 1
   Loop
   If Len(g_UserInfo.HostList) > 0 Then
      g_UserInfo.HostList = Mid(g_UserInfo.HostList, 1, Len(g_UserInfo.HostList) - 1)
   End If
   
   'GetTimeOut
   g_lTOReport = val(reg.QueryValue("Timeout_Report", SERVICE_TIMEOUT))
   g_lTOSearch = val(reg.QueryValue("Timeout_Search", SERVICE_TIMEOUT))
   g_lTOTrans = val(reg.QueryValue("Timeout_Transaction", SERVICE_TIMEOUT))
   reg.CloseKey
   'Get UserName
   reg.RootKey = HKeyLocalMachine
   'reg.SubKey = HOST_REG_PATH & "\SEC"
   reg.SubKey = GetHostRegPath & "\" & APP_CODE
   If Not reg.OpenKey Then GoTo BEFORE_EXIT
   g_UserInfo.UserName = reg.QueryValue("UserName", "")
   
   Reg_GetConfig = True
BEFORE_EXIT:
   reg.CloseKey
   Set reg = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Reg_GetConfig")
   If Not (reg Is Nothing) Then
      reg.CloseKey
      Set reg = Nothing
   End If
   Err.Raise gErrhandler.LastErrNo, "Reg_GetConfig", gErrhandler.LastErrMsg
End Function



Public Function Reg_SaveConfig() As Boolean
On Error GoTo ErrHandle
   Dim reg As CRegistry
   Dim s1 As String, s2 As String
   
   Reg_SaveConfig = False
   Set reg = New CRegistry
   
   'Save User in HOST_REG_PATH & "\SEC"
   reg.RootKey = HKeyLocalMachine
   'reg.SubKey = HOST_REG_PATH & "\SEC"
   reg.SubKey = GetHostRegPath & "\" & APP_CODE
   
   
   If Not reg.OpenKey Then
      If Not reg.CreateKey Then GoTo BEFORE_EXIT
   End If
      
   
   reg.SetValue "UserName", g_UserInfo.UserName
   
   
   Reg_SaveConfig = True
BEFORE_EXIT:
   reg.CloseKey
   Set reg = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Reg_SaveConfig")
   If Not (reg Is Nothing) Then
      reg.CloseKey
      Set reg = Nothing
   End If
   Err.Raise gErrhandler.LastErrNo, "Reg_SaveConfig", gErrhandler.LastErrMsg
End Function
Public Function GetMsg(pMsgType As Enum_MsgType, Optional ByVal pData1 As String, Optional ByVal pData2 As String = "", Optional pData3 As String = "") As String
On Error GoTo ErrHandle

   Dim strReturn As String

   GetMsg = ""
   
   Select Case pMsgType
   
      Case Add_Data_Confirm
         strReturn = "ต้องการเพิ่มข้อมูล" & pData1 & "หรือไม่"
      Case Add_Data_Fail
         strReturn = "ไม่สามารถเพิ่มข้อมูลได้"
         If Len(pData1) > 0 Then
            strReturn = strReturn & " เนื่องจาก" & pData1
         End If
      Case Add_Data_Ready
         strReturn = "เพิ่มข้อมูลเรียบร้อยแล้ว"
         
      Case Delete_Data_Confirm
         strReturn = "ต้องการลบข้อมูล" & pData1 & "หรือไม่"
         
      Case Delete_Data_Fail
         strReturn = "ไม่สามารถลบข้อมูลได้"
         If Len(pData1) > 0 Then
            strReturn = strReturn & " เนื่องจาก" & pData1
         End If
      Case Delete_Data_Ready
         strReturn = "ลบข้อมูลเรียบร้อยแล้ว"
         
      Case Duplicate_Data
         strReturn = "ข้อมูล" & pData1 & "ซ้ำ"
         
      Case Edit_Data_Confirm
         strReturn = "ต้องการแก้ไขข้อมูล" & pData1 & "หรือไม่"
      Case edit_Data_Fail
         strReturn = "ไม่สามารถแก้ไขข้อมูลได้" & ""
         If Len(pData1) > 0 Then
            strReturn = strReturn & " เนื่องจาก" & pData1
         End If
      Case Edit_Data_Ready
         strReturn = "แก้ไขข้อมูลเรียบร้อยแล้ว"
         
      Case Invalid_Data
         strReturn = "ข้อมูล" & pData1 & "ไม่ถูกต้อง" & pData2
         
      Case Invalid_UserOrPassWord
         strReturn = "ชื่อผู้ใช้/รหัสผ่านไม่ถูกต้อง"
      Case Invalid_OldPassWord
         strReturn = "รหัสผ่านเดิมไม่ถูกต้อง"
      Case Invalid_Equal_PassWord
         strReturn = "รหัสผ่านใหม่เหมือนรหัสผ่านเดิม"
         
      Case Missing_Data
         strReturn = "กรุณากรอกข้อมูล" & pData1
         
      Case No_Data_Found
         strReturn = "ไม่พบข้อมูล" & pData1
         
      Case No_Data_Match
         strReturn = "ข้อมูล" & pData1 & "ไม่ถูกต้อง"
         If Len(pData2) > 0 Then
            strReturn = strReturn & " เนื่องจาก" & pData2 & " โปรดระบุใหม่"
         End If
         
      Case Run_Data_Confirm
         strReturn = "ต้องการประมวลผลข้อมูล" & pData1 & "หรือไม่"
      Case Run_Data_Fail
         strReturn = "พบข้อผิดพลาดในการ" & pData1
      Case Run_Data_Ready
         strReturn = "การ" & pData1 & "เสร็จสมบูรณ์"
         
      Case Load_Data_Fail
         strReturn = "ไม่สามารถแสดงข้อมูลได้"
         If Len(pData1) > 0 Then
            strReturn = strReturn & " เนื่องจาก" & pData1
         End If
         
      Case Require_Condition
         strReturn = "กรุณาระบุข้อมูลสำหรับค้นหา"
         
      Case Reguire_OptionButton
         strReturn = "กรุณาเลือกข้อมูล" & pData1
         
      Case Require_Data_InGrid
         strReturn = "กรุณาระบุข้อมูล" & pData1 & "อย่างน้อย 1 รายการ"
         
      Case Require_Check_InGrid
         strReturn = "กรุณาเลือกข้อมูล" & pData1 & "อย่างน้อย 1 รายการ"
         
      Case Require_Data_Combo
         strReturn = "กรุณาระบุข้อมูล" & pData1
         
      Case Require_Condition_Report
         strReturn = "กรุณาระบุเงื่อนไขสำหรับออกรายงาน " & pData1
         
      Case Over_Limit_Data_Return
         strReturn = "พบข้อมูลมากกว่าที่จำกัดไว้ " & pData1 & " กรุณาระบุเงื่อนไขมากขึ้น"
         
      Case Calculate_Data_Fail
         strReturn = "ไม่สามารถคำนวณ" & pData1 & "ได้"
         If Len(pData2) > 0 Then
            strReturn = strReturn & " เนื่องจาก" & pData2
         End If
         
      Case state_Data_Confirm
         strReturn = "ต้องการ" & pData1 & "ข้อมูล" & pData2 & "หรือไม่"
         
      Case No_Permission
         If Len(pData1) = 0 Then
            pData1 = "ใช้งาน"
         End If
         strReturn = "ไม่สามารถ" & pData1 & "ข้อมูลได้ " & "เนื่องจากไม่มีสิทธิ์"
      Case Invalid_Cal_Hour24
         strReturn = "บันทึกการทำงาน" & pData1 & "ต่อวันมากกว่า 24 ชั่วโมงไม่ได้"
      Case Invalid_Cal_Hour7
         strReturn = "บันทึกการทำงาน" & pData1 & "ไม่ครบ 7 ชั่วโมง"
      Case Information_Used_Next
         strReturn = "เอกสารใบเบิกเลขที่" & pData1 & " ได้ถูกดำเนินการในขั้นตอนต่อไปแล้ว ไม่สารมารถแก้ไขวิธีได้ "
      Case No_Data_for_Rent
         strReturn = "ข้อมูลไม่อยู่ในช่วงการเช่า กรุณาจัดทำสัญญาเช่าเพิ่ม"
      Case Confirmation
         strReturn = "ต้องการ" & pData1 & "หรือไม่"
   End Select

   GetMsg = strReturn
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetMsg")
   Err.Raise gErrhandler.LastErrNo, "GetMsg", gErrhandler.LastErrMsg
End Function

Public Function GetResMsg(ByRef Errcode As Long, Optional pMsgHeader As String = "", Optional pMsgDetail As String = "", Optional Buttons As VbMsgBoxStyle = vbInformation, Optional pTitle As String = "ข้อมูลแจ้งให้ทราบ", Optional haveNewLine As Boolean = False)
On Error GoTo ErrHandle
   Dim sHeaderMsg As String
   Dim sDetailMsg As String

   If Errcode < 0 Or Errcode > 65535 Then ' resorce editor id must between 1 to 65535
      Exit Function
   End If
   
   If Errcode <> 0 Then  ' ไม่ต้อง  Get Resstring
      sHeaderMsg = LoadResString(Errcode)
   End If
   
   If Len(Trim$(pMsgHeader)) > 0 Then sHeaderMsg = sHeaderMsg & pMsgHeader
   If Len(Trim$(pMsgDetail)) > 0 Then gDetail = pMsgDetail
      ShowMsg sHeaderMsg, vbInformation
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ErrMsg")
   Err.Raise gErrhandler.LastErrNo, "ErrMsg", gErrhandler.LastErrMsg
End Function
Public Sub Theme_SetGrid(grd As CGridEX)
   grd.EmptyDataColor = &HFEF8EB
End Sub

Public Function Validate_DateEX(ByVal pData As String, Optional ByVal isRequire As Boolean, Optional pReturnDate As Date, Optional ByVal pCaption As String, Optional ByVal showErrMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle

'#### Old Validate_Date ### 27/01/2011
'   Dim lYear As Long, lMonth As Long, lDay As Long

'   If InStr(pData, "_") <> 0 Then
'      GoTo BEFORE_EXIT
'   End If
'   lYear = val(Right$(pData, 4))
'   lMonth = val(mID(pData, 4, 2))
'   lDay = val(Left$(pData, 2))
'   If lYear >= val(gConstYearLimit) Then lYear = lYear - 543
'   pReturnDate = DateSerial(lYear, lMonth, lDay)
'   If lYear <> year(pReturnDate) Or lMonth <> month(pReturnDate) Or lDay <> day(pReturnDate) Then
'      Exit Function
'   End If
'#####################

   Dim lYear As Long, lMonth As Long, lDay As Long

   Validate_DateEX = False

   If Not isRequire Then
      If Trim$(pData) = gConstMskDate Then Validate_DateEX = True: GoTo BEFORE_EXIT
   Else
      If Trim$(pData) = gConstMskDate Then
         If showErrMsg Then Call GetResMsg(0, GetMsg(Missing_Data, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   pData = Trim$(pData)
   If InStr(pData, "_") <> 0 Then
      If showErrMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY พ.ศ.]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   lYear = val(Right$(pData, 4))
   lMonth = val(Mid(pData, 4, 2))
   lDay = val(Left$(pData, 2))
   
   If val(lYear) < val(gConstYearLimit) Then
      If showErrMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY พ.ศ. ไม่น้อยกว่า " & gConstYearLimit & "]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(lYear) > val(gConstYearMax) Then
      If showErrMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY พ.ศ. ไม่มากกว่า " & gConstYearMax & "]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(lMonth) < 1 Or val(lMonth) > 12 Then
      If showErrMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY เดือน ต้องอยู่ระหว่าง 1 - 12]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      Select Case val(lMonth)
         Case 1, 3, 5, 7, 8, 10, 12    'เดือนที่มี 31 วัน
            If val(lDay) < 1 Or val(lDay) > 31 Then
               If showErrMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY วัน ต้องอยู่ระหว่าง 1 - 31]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               GoTo BEFORE_EXIT
            End If
         Case 4, 6, 9, 11                   'เดือนที่มี 30 วัน
            If val(lDay) < 1 Or val(lDay) > 30 Then
               If showErrMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY วัน ต้องอยู่ระหว่าง 1 - 30]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               GoTo BEFORE_EXIT
            End If
         Case 2                                  'เดือนกุมภาพันธ์
            If val(lYear) Mod 4 = 2 Then
               If val(lDay) < 1 Or val(lDay) > 28 Then
                  If showErrMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY วัน ต้องอยู่ระหว่าง 1 - 28]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  GoTo BEFORE_EXIT
               End If
            Else
               If val(lDay) < 1 Or val(lDay) > 29 Then
                  If showErrMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY วัน ต้องอยู่ระหว่าง 1 - 29]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  GoTo BEFORE_EXIT
               End If
            End If
      End Select
   End If
   
   pReturnDate = DateSerial(lYear, lMonth, lDay)
   If lYear <> year(pReturnDate) Or lMonth <> month(pReturnDate) Or lDay <> day(pReturnDate) Then
      GoTo BEFORE_EXIT
   End If

   Validate_DateEX = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Date")
   Err.Raise gErrhandler.LastErrNo, "Validate_Date", gErrhandler.LastErrMsg
End Function

Public Function Validate_Date(ByVal DateInput As String, ByVal FieldName As String, ByRef DateOut As String, ByRef ErrMsg As String, Optional ByVal require As Boolean = True) As Boolean
Dim B As Boolean
   DateInput = Replace(DateInput, " ", "")
   DateInput = Replace(DateInput, "_", "")

   If Len(DateInput) = 2 Then
      If Not require Then
         Validate_Date = True
         Exit Function
      End If
      ErrMsg = Format_MSG(MSG_SEC_ERR_0031, FieldName)
      Exit Function
   End If

   DateOut = DateFormat(DateInput, dfVarStrDMYYYY_THA, dfVarStrYYYYMMDD_ENG, False, B)


   If Not B Then
      ErrMsg = Format_MSG(MSG_SEC_ERR_0035, FieldName)
      Exit Function
   End If
   Validate_Date = True
End Function

Public Function Validate_Range(ByVal data As String, ByVal Min As Long, ByVal max As Long, ByVal FieldName As String, ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
Dim n As Long
   Validate_Range = False
   n = Len(data)
   If n = 0 And Min <> 0 Then
      ErrMsg = Format_MSG(MSG_SEC_ERR_0031, FieldName)
      Exit Function
   End If
   If Min = max Then
      If n <> Min Then
         ErrMsg = Format_MSG(MSG_SEC_ERR_0007, FieldName, Min)
      Else
         Validate_Range = True
      End If
      Exit Function
   End If
   
   If n < Min Then
      ErrMsg = Format_MSG(MSG_SEC_ERR_0008, FieldName, Min)
      Exit Function
   End If
   
   If n > max Then
      ErrMsg = Format_MSG(MSG_SEC_ERR_0009, FieldName, max)
      Exit Function
   End If
   Validate_Range = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Range")
   Err.Raise gErrhandler.LastErrNo, "Validate_Range", gErrhandler.LastErrMsg
End Function

Public Function Validate_User(ByVal data As String, ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim n As Long, i As Long
   Validate_User = False
   n = Len(data)
   If n = 0 Then
      ErrMsg = MSG_SEC_ERR_0010
      Exit Function
   End If
   
   Select Case Mid(data, 1, 1)
      Case "A" To "Z"
      Case "a" To "z"
      Case Else
         ErrMsg = MSG_SEC_ERR_0011
         Exit Function
   End Select
   
   For i = 2 To n
      Select Case Mid(data, i, 1)
         Case "A" To "Z"
         Case "a" To "z"
         Case "0" To "9"
         Case "_"
         Case Else
            ErrMsg = MSG_SEC_ERR_0012
            Exit Function
      End Select
   Next i
   
   If n < 5 Then
      ErrMsg = MSG_SEC_ERR_0013
      Exit Function
   End If
   
   If n > 16 Then
      ErrMsg = MSG_SEC_ERR_0014
      Exit Function
   End If
   
   
   Validate_User = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_User")
   Err.Raise gErrhandler.LastErrNo, "Validate_User", gErrhandler.LastErrMsg
End Function


Public Function Validate_Password(ByVal data As String, ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim n As Long, i As Long
   Validate_Password = False
   n = Len(data)
   If n = 0 Then
      ErrMsg = MSG_SEC_ERR_0015
      Exit Function
   End If
   
   
   If n < 5 Then
      ErrMsg = MSG_SEC_ERR_0016
      Exit Function
   End If
   
   If n > 16 Then
      ErrMsg = MSG_SEC_ERR_0017
      Exit Function
   End If
   
   
   Validate_Password = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Password")
   Err.Raise gErrhandler.LastErrNo, "Validate_Password", gErrhandler.LastErrMsg
End Function



Public Function VersionStamp_Verify() As Boolean
   Dim fVerifyOK As Boolean
   
   fVerifyOK = True
   Load frmVerStamp
   If frmVerStamp.ConflictFilesCount > 0 Then
      frmVerStamp.Show vbModal
      fVerifyOK = frmVerStamp.m_fOK
   End If
   Unload frmVerStamp
   Set frmVerStamp = Nothing
   
   VersionStamp_Verify = fVerifyOK
End Function


Public Function DateDMY2YMD(ByVal pDMY As String _
                           , Optional ByVal isThai As Boolean = False _
                           , Optional ByVal DayDelimeter1 As String = "-" _
                           , Optional ByVal isClearOnInvlid As Boolean = True) As String
On Error GoTo 0
Dim s As String
Dim data() As String

   pDMY = Trim$(pDMY)
   
   DateDMY2YMD = IIf(isClearOnInvlid, "", pDMY)
   
   data = Split(Left(pDMY, 10), "-")
   If UBound(data) < 2 Then
      data = Split(Left(pDMY, 10), "/")
   End If
   If UBound(data) < 2 Then Exit Function
   If isThai Then
      data(2) = CStr(val(data(2)) - 543)
   End If
   If Not Date_Validate(val(data(2)), val(data(1)), val(data(0))) Then Exit Function
   
   s = Format(data(2), "0000") & DayDelimeter1 & Format(data(1), "00") & DayDelimeter1 & Format(data(0), "00")
   
   s = s & Mid(pDMY, 11)
   DateDMY2YMD = s
End Function

Public Function DateDMY2YMDP(ByVal pDate As String) As String
On Error GoTo ErrHandle
Dim pData As String
Dim lYear As Long, lMonth As Long, lDay As Long

'Convert DD/MM/YYYY ==> YYYY-MM-DD  As 01/02/2547 ==> 2004-02-01

pData = BC2EngDate(pDate)

lYear = val(Right$(pData, 4))
lMonth = val(Mid(pData, 4, 2))
lDay = val(Left$(pData, 2))

DateDMY2YMDP = Format$(lYear, "0000") & "-" & Format$(lMonth, "00") & "-" & Format$(lDay, "00")

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DateDMY2YMD")
   Err.Raise gErrhandler.LastErrNo, "DateDMY2YMD", gErrhandler.LastErrMsg
End Function

Public Sub RestoreStatus()
On Error GoTo ErrHandle
   frmMain.lblFormCaption = MAIN_SCREEN_CAPTION & "-" & "เมนูหลัก"
   frmMain.lblStatusbar(2).Caption = "หน้าจอ : " & frmMain.ObjCode
   frmMain.ZOrder
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RestoreStatus")
   Err.Raise gErrhandler.LastErrNo, "RestoreStatus", gErrhandler.LastErrMsg
End Sub


Public Function DateYMD2DMY(ByVal pYMD As String _
                           , Optional ByVal isThai As Boolean = False _
                           , Optional ByVal DayDelimeter1 As String = "/" _
                           , Optional ByVal isClearOnInvlid As Boolean = True) As String
On Error GoTo 0
Dim s As String
Dim data() As String

   pYMD = Trim$(pYMD)
   
   DateYMD2DMY = IIf(isClearOnInvlid, "", pYMD)
      
   data = Split(Left(pYMD, 10), "-")
  If UBound(data) < 2 Then
      data = Split(Left(pYMD, 10), "/")
   End If
   If UBound(data) < 2 Then Exit Function
   If Not Date_Validate(val(data(0)), val(data(1)), val(data(2))) Then Exit Function
   If isThai Then
      s = Format(data(2), "00") & DayDelimeter1 & Format(data(1), "00") & DayDelimeter1 & Format(val(data(0)) + 543, "0000")
   Else
      s = Format(data(2), "00") & DayDelimeter1 & Format(data(1), "00") & DayDelimeter1 & Format(data(0), "0000")
   End If
   s = s & Mid(pYMD, 11)
   DateYMD2DMY = s
End Function

Public Function Date_Validate(ByVal pYear As Long, ByVal pMonth As Long, ByVal pDay) As Boolean
Dim d As Date
   Date_Validate = False
   d = DateSerial(pYear, pMonth, pDay)
   If year(d) <> pYear Or month(d) <> pMonth Or day(d) <> pDay Then Exit Function
   Date_Validate = True
End Function


Public Function OpenFormChild(sForm As Form) As Long
On Error GoTo 0
Dim r As RECT
 
   GetWindowRect frmMain.hWnd, r
   
   'sForm.Move 2300, 420, 9625, 8170
   sForm.Left = 80
   sForm.Top = 400
   sForm.Width = 11860
   sForm.Height = 8170
   
   SetParent sForm.hWnd, frmMain.hWnd
   frmMain.lblFormCaption.Caption = MAIN_SCREEN_CAPTION & "-" & sForm.Caption
   frmMain.lblStatusbar(2).Caption = "หน้าจอ : " & sForm.ObjCode
   sForm.Show vbModeless, frmMain
   
End Function

Public Function BC2EngDate(ByVal sDate As String) As String
On Error GoTo ErrHandle
   Dim OutDAte As String
   Dim y As Integer
   Dim i As Integer

   If Len(sDate) = 0 Then Exit Function
   sDate = Replace(sDate, "-", "/")
   i = InStr(sDate, "/")
   OutDAte = Format$(Left$(sDate, i - 1), "00") & "/"
   sDate = Mid$(sDate, i + 1)
   i = InStr(sDate, "/")
   OutDAte = OutDAte & Format$(Left$(sDate, i - 1), "00") & "/"
   sDate = Mid$(sDate, i + 1)
   i = InStr(sDate, " ")
   If i > 0 Then
      y = Left$(sDate, i - 1)
      sDate = Mid$(sDate, i)
   Else
      y = sDate
      sDate = ""
   End If
   If y < 543 Then
      y = 0
   Else
      y = y - 543
   End If
   BC2EngDate = OutDAte & y & sDate

   Exit Function
ErrHandle:
   BC2EngDate = ""
   Call gErrhandler.LogError("modDate", "BC2EngDate")
End Function

Public Sub ShowWait()
On Error GoTo ErrHandle
   If gShowWait Then
      Exit Sub
   End If
   gShowWait = True
   Screen.MousePointer = vbHourglass
   Load frmWait
   frmWait.ShowWait
   frmWait.Show
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowWait")
   Err.Raise gErrhandler.LastErrNo, "ShowWait", gErrhandler.LastErrMsg
End Sub

Public Sub HideWait()
On Error Resume Next
   If Not gShowWait Then
      Exit Sub
   End If
   gShowWait = False
   frmWait.HideWait
   Unload frmWait
   Screen.MousePointer = vbDefault
End Sub

Public Function Format_OrgAddress(ByVal pData As String, Optional ByVal isIncludeSpace As Boolean = True) As String
On Error GoTo ErrHandle

   If Trim$(pData) <> "" Then
      If isIncludeSpace Then
         Format_OrgAddress = Mid(pData, 1, 3) & "-" & Mid(pData, 4, 2)
      Else
         Format_OrgAddress = Replace(pData, "-", "")
      End If
   Else
      Format_OrgAddress = gConstOrgAddressFormat
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_OrgAddress")
   Err.Raise gErrhandler.LastErrNo, "Format_OrgAddress", gErrhandler.LastErrMsg
End Function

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

Public Function SelectFileDialog(cmdDialog As CommonDialog, txt As String) As Boolean
On Error GoTo ErrHandle

   SelectFileDialog = False


   On Error GoTo CANCEL_DIALOG
   cmdDialog.CancelError = True
   cmdDialog.FileName = ExtractFileName(txt)
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = App.path & "\report\"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = "CSV(*.csv)|*.csv|Text (*.txt)|*.txt"
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave


   On Error GoTo ErrHandle

   If Trim$(cmdDialog.FileName) <> "" Then
      txt = GetFileName(cmdDialog)
      SelectFileDialog = True
      GoTo BEFORE_EXIT
   End If

CANCEL_DIALOG:
   SelectFileDialog = False
   Exit Function

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFileDialog")
   Err.Raise gErrhandler.LastErrNo, "SelectFileDialog", gErrhandler.LastErrMsg
End Function


Public Function ExtractFileName(Value As String) As String
On Error GoTo ErrHandle

   Dim lngDelimeter As Long
   Dim lngDot As Long

   If InStrRev(Value, "\") > InStrRev(Value, "/") Then
      lngDelimeter = InStrRev(Value, "\")
   Else
      lngDelimeter = InStrRev(Value, "/")
   End If

   lngDot = InStrRev(Value, ".")

   ExtractFileName = Mid$(Value, lngDelimeter + 1)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExtractFileName")
   Err.Raise gErrhandler.LastErrNo, "ExtractFileName", gErrhandler.LastErrMsg
End Function

Public Function GetFileName(cmdDialog As CommonDialog) As String
On Error GoTo ErrHandle

   Dim strFileName As String
   Dim strFileNameFilter As String
   Dim strFilter As String
   Dim strSplitFileName() As String
   Dim strSplitFilter() As String
   Dim lngDelimeterPos As Long
   Dim i As Long

   strFileName = cmdDialog.FileName
   strFilter = cmdDialog.Filter

   strSplitFilter = Split(strFilter, "|")

   If (cmdDialog.FilterIndex * 2) - 1 > UBound(strSplitFilter) Then
      MsgBox GetMsg(Invalid_Data), vbExclamation
      GoTo BEFORE_EXIT
   End If

   strFilter = strSplitFilter((cmdDialog.FilterIndex * 2) - 1)
   strSplitFilter = Split(strFilter, ".")
   strFilter = IIf(UBound(strSplitFilter) > 0, strSplitFilter(1), "")

   If InStrRev(strFileName, "\") > InStrRev(strFileName, "/") Then
      lngDelimeterPos = InStrRev(strFileName, "\")
   Else
      lngDelimeterPos = InStrRev(strFileName, "/")
   End If

   strFileName = Mid$(strFileName, lngDelimeterPos + 1)
   strSplitFileName = Split(strFileName, ".")
   strFileNameFilter = IIf(UBound(strSplitFileName) > 0, strSplitFileName(UBound(strSplitFileName)), "")

   If strFilter = strFileNameFilter Then
      GetFileName = cmdDialog.FileName
   Else
      strFileName = ""
      For i = 0 To UBound(strSplitFileName)
         If i > 0 Then
            strFileName = strFileName & "."
         End If
         strFileName = strFileName & strSplitFileName(i)
      Next i
      GetFileName = Left$(cmdDialog.FileName, lngDelimeterPos) & strFileName & "." & strFilter
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetFileName")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Public Function GetHostRegPath() As String
On Error GoTo ErrHandle

   #If UAT_MODE = 1 Then
      GetHostRegPath = HOST_REG_PATH_UAT
   #Else
      GetHostRegPath = HOST_REG_PATH
   #End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetHostRegPath")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
