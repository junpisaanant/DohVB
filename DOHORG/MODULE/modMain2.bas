Attribute VB_Name = "modMain"
Option Explicit
Public Const MAIN_SCREEN_CAPTION = "ระบบจัดการหน่วยงานและผู้ใช้"
Private Const MODULE_NAME = "modMain"
Public Const CONST_DTM_NODE = "DOHEMS2"
'Public Const CONST_DTM_NODE = "DOHEMS3"

Public Const TITLE_BAR = "TITLE_BAR"
Public Const TITLE_BAR_UAT = "TITLE_BAR_UAT"

'#################  sasm key , sasq key ##################
Public Const gSasmKey = "e4tiqerogkdnisdkscdf"
Public Const gSasqKey = "834kfjg8kwsoiu4g8d4lkdfj"
'###########################################

Public gCurrentDateTime As String
Public gDatabaseMode As String
Public gRuntime As Boolean

'Color
Public Const COLOR_FORM_BACKCOLOR = &HFFF8F1
Public Const COLOR_INPUT_TEXT = &H0&
Public Const COLOR_INPUT_BACKCOLOR_ENABLE = &HFFFFFF
Public Const COLOR_INPUT_BACKCOLOR_DISABLE = &HFEF8EB
Public Const BT_ACTIVE_COLOR = vbBlack
Public Const BT_INACTIVE_COLOR = &H808080



Private Type RECT
   Left As Long
   Top As Long
   Right As Long
   Bottom As Long
End Type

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
Public Const SERVICE_TIMEOUT = "60"
Public Const MAX_USER_LENGTH = 16
'PS_USER
'Public Const HOST_REG_PATH = "Software\Program Thai\DOHEMS2"
'Global Const HOST_REG_PATH_UAT = "Software\Program Thai\DOHEMS2_UAT"
Public Const HOST_REG_PATH = "Software\Program Thai\DOHEMS3"
Global Const HOST_REG_PATH_UAT = "Software\Program Thai\DOHEMS3_UAT"
'Public Const APP_REG_PATH = "Software\Program Thai\DOHEMS2\SEC2"
'Public Const APP_BUILD = 39
'Public Const APP_CODE = "P2ORG"
Public Const APP_CODE = "P3ORG"
Public Const CODE_STATUS_E = "Y"
Public Const CODE_STATUS_D = "N"
Public Const DESC_STATUS_E = "ใช้"
Public Const DESC_STATUS_D = "ยกเลิก"

'DOH_ORG
Public Const CODE_ORG_STATUS_E = "Y"
Public Const CODE_ORG_STATUS_D = "N"

Public Const CODE_ORG_CENTER_Y = "Y"
Public Const CODE_ORG_CENTER_N = "N"
Public Const MSG_ORG_CENTER_Y = "ส่วนกลาง"
Public Const MSG_ORG_CENTER_N = "ภูมิภาค"
Public Const CODE_LAST_ORG_LEVEL = "A"
'Public Variable
Public gErrhandler As ErrorHandler
Public g_UserInfo As USERREC
Public g_SASC As CAppServer
'Lookup
Public g_lkStatus As CLookup
Public g_LkOrg As CLookup
Public g_LkOrgLevel As CLookup
Public g_LkOrgTask As CLookup
Public g_LkOrgType As CLookup
Public g_LkOrgCenter As CLookup
Public g_LkProvince As CLookup
Public g_LkRegion As CLookup

Public g_lTOReport As Long
Public g_lTOSearch As Long
Public g_lTOTrans As Long
Public g_sAppVersion As String

Public gShowWait As Boolean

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
      strTemp = strTemp & Trim$(Prefix(i)) & Trim$(Str$(iTemp)) & "|"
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



Public Function Format_MSG(ByVal Msg As String, ParamArray Value())
On Error GoTo ErrHandle
   Dim i As Long
   For i = 0 To UBound(Value)
      Msg = Replace(Msg, "$" & i, Value(i))
   Next i
   Format_MSG = Msg
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_MSG")
   Err.Raise gErrhandler.LastErrNo, "Format_MSG", gErrhandler.LastErrMsg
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
      s1 = reg.QueryValue("host" & i, "")
      s2 = reg.QueryValue("port" & i, "")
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
   'reg.SubKey = HOST_REG_PATH & "\ORG"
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
   'reg.SubKey = HOST_REG_PATH & "\ORG"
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
   Dim sApp_Msg As String
   Dim sMsgFileId As String
   Dim ErrMsg As String
   
   gRuntime = True
   
   If App.PrevInstance Then
      ShowMsg MSG_ORG_ERR_0000, vbInformation
      Exit Sub
   End If
   
   'Init public Varibale
   Set gErrhandler = New ErrorHandler
   Set g_lkStatus = New CLookup
   Set g_LkOrg = New CLookup
   Set g_LkOrgLevel = New CLookup
   Set g_LkOrgTask = New CLookup
   Set g_LkOrgType = New CLookup
   Set g_LkOrgCenter = New CLookup
   Set g_LkProvince = New CLookup
   Set g_LkRegion = New CLookup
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
   
   'Start DTMC
   Load frmMain2
   Call frmMain2.DTMC1.Start(CONST_DTM_NODE, APP_CODE, g_sAppVersion & ".0", App.path)
   
   'Show Main Screen
   frmMain2.Show
      '******** check version and get app message *************
   If Not GetCheckVersion(frmMain2, sApp_Msg, sMsgFileId, ErrMsg) Then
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

Public Sub RestoreStatus()
On Error GoTo ErrHandle

   If frmMain2.Caption <> "" Then
      frmMain2.lblFormCaption = MAIN_SCREEN_CAPTION & "[" & frmMain2.Caption & "]"
   Else
      frmMain2.lblFormCaption = MAIN_SCREEN_CAPTION
   End If
   frmMain2.lblStatusbar(2).Caption = "หน้าจอ : " & frmMain2.ObjCode
   frmMain2.ZOrder
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RestoreStatus")
   Err.Raise gErrhandler.LastErrNo, "RestoreStatus", gErrhandler.LastErrMsg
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
'         ErrMsg = MSG_ORG_ERR_0045
'
'      ElseIf g_SASC.ReturnCode = rcDB_integrity_constraint Then
'         ErrMsg = MSG_ORG_ERR_0047
'      ElseIf g_SASC.ReturnCode = rcApp_upd_constraint Then
'         ErrMsg = MSG_ORG_ERR_0055
'      ElseIf g_SASC.ReturnCode = rcApp_del_constraint Then
'         ErrMsg = MSG_ORG_ERR_0056
'      Else
         ErrMsg = g_SASC.fmtErrMsg
'      End If
      Exit Function
   End If
   SASC_RetOK = True
End Function




'Public Sub Show_Login()
'On Error GoTo ErrHandle
'Dim frm As Form
'   For Each frm In Forms
'      If frm.Name <> frmMain2.Name And frm.Name <> frmSASC5.Name Then
'         Unload frm
'      End If
'   Next frm
'
'   frmMain2.fraMain.Visible = False
'   frmMain2.fraLogin.Visible = True
'   frmMain2.ZOrder
'   Screen.MousePointer = vbDefault
'   frmMain2.txtUser.SetFocus
'   DoEvents
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "Show_Login")
'   Err.Raise gErrhandler.LastErrNo, "Show_Login", gErrhandler.LastErrMsg
'End Sub
'
Public Function ShowMsg(ByVal Prompt As String _
                  , Optional ByVal Button As VbMsgBoxStyle = vbOK _
                  , Optional ByVal DbMsg As String = "") As VbMsgBoxResult
On Error GoTo ErrHandle

   Dim frm As frmMsgbox
   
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
         
      ElseIf TypeOf ctrl Is Label Then
         If ctrl.Name = "lblStatusbar" Then
            ctrl.Font.Bold = False
         Else
            ctrl.Font.Bold = True
         End If
         ctrl.BackColor = color_bk_main
         
      ElseIf TypeOf ctrl Is ucrLookupOrg Then
         ctrl.BackColor = color_bk_main
'      ElseIf TypeOf ctrl Is usrLookupOrg2 Then
'         ctrl.BackColor = color_bk_main
'      ElseIf TypeOf ctrl Is ucrLookupApp Then
'         ctrl.BackColor = color_bk_main
'      ElseIf TypeOf ctrl Is usrLookupApp2 Then
'         ctrl.BackColor = color_bk_main
         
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
Public Sub Theme_SetGrid(grd As CGridEX)
   grd.EmptyDataColor = &HFEF8EB
   
End Sub

Public Function Validate_Range(ByVal Data As String, ByVal Min As Long, ByVal max As Long, ByVal FieldName As String, ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
Dim n As Long
   Validate_Range = False
   n = Len(Data)
   If n = 0 And Min > 0 Then
      ErrMsg = Format_MSG(MSG_ORG_ERR_0053, FieldName)
      Exit Function
   End If
   
   If Min = max Then
      If n <> Min Then
         ErrMsg = Format_MSG(MSG_ORG_ERR_0028, FieldName, Min)
      Else
         Validate_Range = True
      End If
      Exit Function
   End If
   
   If n < Min Then
      ErrMsg = Format_MSG(MSG_ORG_ERR_0029, FieldName, Min)
      Exit Function
   End If
   
   If n > max Then
      ErrMsg = Format_MSG(MSG_ORG_ERR_0030, FieldName, max)
      Exit Function
   End If
   Validate_Range = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Range")
   Err.Raise gErrhandler.LastErrNo, "Validate_Range", gErrhandler.LastErrMsg
End Function

Public Function Validate_User(ByVal Data As String, ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim n As Long, i As Long
   Validate_User = False
   n = Len(Data)
   If n = 0 Then
      ErrMsg = ERR_FormatMsg(MSG_ORG_ERR_0053, "ชื่อผู้ใช้")
      Exit Function
   End If
   
   Select Case Mid(Data, 1, 1)
      Case "A" To "Z"
      Case "a" To "z"
      Case Else
         ErrMsg = MSG_ORG_ERR_0032
         Exit Function
   End Select
   
   For i = 2 To n
      Select Case Mid(Data, i, 1)
         Case "A" To "Z"
         Case "a" To "z"
         Case "0" To "9"
         Case "_"
         Case Else
            ErrMsg = MSG_ORG_ERR_0033
            Exit Function
      End Select
   Next i
   
   If n < 5 Then
      ErrMsg = MSG_ORG_ERR_0034
      Exit Function
   End If
   
   If n > MAX_USER_LENGTH Then
      ErrMsg = ERR_FormatMsg(MSG_ORG_ERR_0035, CStr(MAX_USER_LENGTH))
      Exit Function
   End If
   
   
   Validate_User = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_User")
   Err.Raise gErrhandler.LastErrNo, "Validate_User", gErrhandler.LastErrMsg
End Function

Public Function Validate_Password(ByVal Data As String, ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim n As Long, i As Long
   Validate_Password = False
   n = Len(Data)
   If n = 0 Then
      ErrMsg = MSG_ORG_ERR_0036
      Exit Function
   End If
   
   
'   If n < 5 Then
'      ErrMsg = MSG_ORG_ERR_0037
'      Exit Function
'   End If
   
   If n > 16 Then
      ErrMsg = MSG_ORG_ERR_0038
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
Dim Data() As String

   pDMY = Trim$(pDMY)
   
   DateDMY2YMD = IIf(isClearOnInvlid, "", pDMY)
   
   Data = Split(Left(pDMY, 10), "-")
   If UBound(Data) < 2 Then
      Data = Split(Left(pDMY, 10), "/")
   End If
   If UBound(Data) < 2 Then Exit Function
   If isThai Then
      Data(2) = CStr(val(Data(2)) - 543)
   End If
   If Not Date_Validate(val(Data(2)), val(Data(1)), val(Data(0))) Then Exit Function
   
   s = Format(Data(2), "0000") & DayDelimeter1 & Format(Data(1), "00") & DayDelimeter1 & Format(Data(0), "00")
   
   s = s & Mid(pDMY, 11)
   DateDMY2YMD = s
End Function

Public Function DateYMD2DMY(ByVal pYMD As String _
                           , Optional ByVal isThai As Boolean = False _
                           , Optional ByVal DayDelimeter1 As String = "/" _
                           , Optional ByVal isClearOnInvlid As Boolean = True) As String
On Error GoTo 0
Dim s As String
Dim Data() As String

   pYMD = Trim$(pYMD)
   
   DateYMD2DMY = IIf(isClearOnInvlid, "", pYMD)
      
   Data = Split(Left(pYMD, 10), "-")
  If UBound(Data) < 2 Then
      Data = Split(Left(pYMD, 10), "/")
   End If
   If UBound(Data) < 2 Then Exit Function
   If Not Date_Validate(val(Data(0)), val(Data(1)), val(Data(2))) Then Exit Function
   If isThai Then
      s = Format(Data(2), "00") & DayDelimeter1 & Format(Data(1), "00") & DayDelimeter1 & Format(val(Data(0)) + 543, "0000")
   Else
      s = Format(Data(2), "00") & DayDelimeter1 & Format(Data(1), "00") & DayDelimeter1 & Format(Data(0), "0000")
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
 
   GetWindowRect frmMain2.hWnd, r
   
   'sForm.Move 2300, 420, 9625, 8170
   sForm.Left = 80
   sForm.Top = 430
   sForm.Width = 11860
   sForm.Height = 8170
   
   SetParent sForm.hWnd, frmMain2.hWnd
   frmMain2.lblFormCaption = MAIN_SCREEN_CAPTION & "[" & sForm.Caption & "]"
   frmMain2.lblStatusbar(2).Caption = "หน้าจอ : " & sForm.ObjCode
   
   sForm.Show vbModeless, frmMain2
   
End Function

Public Sub ShowWait()
On Error GoTo ErrHandle
   If gShowWait Then
      Exit Sub
   End If
   gShowWait = True
   Screen.MousePointer = vbHourglass
   Load frmWait
   Set frmWait.mForm = frmMain2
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
      MsgBox "ข้อมูลไม่ถูกต้อง", vbExclamation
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
