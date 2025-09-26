Attribute VB_Name = "modUtil"
Option Explicit

Private Const MODULE_NAME = "modUtil"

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
            ctrl.font.Bold = False
         Else
            ctrl.font.Bold = True
         End If
         ctrl.BackColor = color_bk_main
         
      ElseIf TypeOf ctrl Is CheckBox Then
         ctrl.BackColor = color_bk_main
         
      ElseIf TypeOf ctrl Is ucrLookupOrg Then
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

Public Function Reg_GetConfig() As Boolean
On Error GoTo ErrHandle
   Dim reg As CRegistry
   Dim s1 As String, s2 As String
   Dim i As Long
   
   'Open Registry
   Set reg = New CRegistry
   reg.RootKey = HKeyLocalMachine
   reg.SubKey = REGISTRY_PATH
   If Not reg.OpenKey Then
      If Not reg.CreateKey Then GoTo BEFORE_EXIT
   End If
   
   'Get HostList
   g_UserInfo.HostList = ""
   i = 1
   Do While True
      s1 = reg.QueryValue(REG_DB_SERVER & i, "")
      s2 = reg.QueryValue(REG_DB_PORT & i, "")
      If Len(s1) = 0 Or Len(s2) = 0 Then Exit Do
      g_UserInfo.HostList = g_UserInfo.HostList & s1 & ":" & s2 & ","
      i = i + 1
   Loop
   If Len(g_UserInfo.HostList) > 0 Then
      g_UserInfo.HostList = Mid(g_UserInfo.HostList, 1, Len(g_UserInfo.HostList) - 1)
   End If
   
   'GetTimeOut
   g_lTOReport = val(reg.QueryValue(REG_DB_TIMEOUT_REPORT, DEF_SERVICE_TIMEOUT))
   g_lTOSearch = val(reg.QueryValue(REG_DB_TIMEOUT_SEARCH, DEF_SERVICE_TIMEOUT))
   g_lTOTrans = val(reg.QueryValue(REG_DB_TIMEOUT_TRANSACTION, DEF_SERVICE_TIMEOUT))
   
   'Get UserName
   reg.CloseKey
   reg.RootKey = HKeyLocalMachine
   reg.SubKey = APP_REGISTRY_PATH
   If Not reg.OpenKey Then
      If Not reg.CreateKey Then GoTo BEFORE_EXIT
   End If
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
   
   Set reg = New CRegistry
   reg.RootKey = HKeyLocalMachine
   reg.SubKey = REGISTRY_PATH
   If Not reg.OpenKey Then
      If Not reg.CreateKey Then GoTo BEFORE_EXIT
   End If
   
   reg.CloseKey
   reg.RootKey = HKeyLocalMachine
   reg.SubKey = APP_REGISTRY_PATH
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






Public Sub Theme_SetGrid(grd As CGridEX)
   grd.EmptyDataColor = &HFEF8EB
End Sub

Public Function Validate_Version(ByVal sVersion As String, ByVal FieldName As String, ByRef ErrMsg As String, Optional ByVal bRequired As Boolean = True, Optional ByRef lngMajor As Long, Optional ByRef lngMinor As Long, Optional ByRef lngRevision As Long) As Boolean
Dim s As String
Dim k As Long
Dim n As Long
   If Len(sVersion) = 0 Then
      If bRequired Then
         ErrMsg = Format_MSG(MSG_SEC_ERR_0031, FieldName)
         Exit Function
      End If
   Else
      n = 0
      Do While Len(sVersion) > 0
         s = GetToken(sVersion, ".")
         If Len(s) = 0 Or Not IsDigit(s) Then
            ErrMsg = Format_MSG(MSG_SEC_ERR_0035, FieldName)
            Exit Function
         End If
         Select Case n
            Case 0: lngMajor = val(s)
            Case 1: lngMinor = val(s)
            Case 2: lngRevision = val(s)
         End Select
         n = n + 1
      Loop
      If n <> 3 Then
         ErrMsg = Format_MSG(MSG_SEC_ERR_0035, FieldName)
         Exit Function
      End If
   End If
   Validate_Version = True
End Function

Public Function Validate_Date(ByVal DateInput As String, ByVal FieldName As String, ByRef DateOut As String, ByRef ErrMsg As String, Optional ByVal bRequired As Boolean = True) As Boolean
Dim bValid As Boolean
   DateOut = ""
   DateInput = Replace(DateInput, " ", "")
   DateInput = Replace(DateInput, "_", "")
   If Len(DateInput) = 2 Then
      If bRequired Then
         ErrMsg = Format_MSG(MSG_SEC_ERR_0031, FieldName)
         Exit Function
      End If
      Validate_Date = True
      Exit Function
   End If
   DateOut = DateFormat(DateInput, dfVarStrDMYYYY_THA, dfVarStrYYYYMMDD_ENG, False, bValid)
   If Not bValid Then
      ErrMsg = Format_MSG(MSG_SEC_ERR_0035, FieldName)
      Exit Function
   End If
   Validate_Date = True
End Function

Public Function Validate_Time(ByVal TimeInput As String, ByVal FieldName As String, ByRef DataOut As String, ByRef ErrMsg As String, Optional ByVal bRequired As Boolean = True) As Boolean
Dim lngHour As Long
Dim lngMinute As Long
   DataOut = ""
   If Len(TimeInput) = 0 Or TimeInput = "__:__" Then
      If bRequired Then
         ErrMsg = Format_MSG(MSG_SEC_ERR_0031, FieldName)
         Exit Function
      End If
      TimeInput = "00:00"
   End If
   If Not TimeInput Like "##:##" Then
      ErrMsg = Format_MSG(MSG_SEC_ERR_0035, FieldName)
      Exit Function
   End If
   lngHour = val(Left$(TimeInput, 2))
   lngMinute = val(Right$(TimeInput, 2))
   If (lngHour >= 0 And lngHour <= 23) And (lngMinute >= 0 And lngMinute < 59) Then
      DataOut = TimeInput
      Validate_Time = True
   Else
      ErrMsg = Format_MSG(MSG_SEC_ERR_0035, FieldName)
      Exit Function
   End If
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

Public Sub RestoreStatus()
On Error GoTo ErrHandle
   frmMain.lblFormCaption = MAIN_SCREEN_CAPTION & " - " & "เมนูหลัก"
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
   frmMain.lblFormCaption.Caption = MAIN_SCREEN_CAPTION & " - " & sForm.Caption
   frmMain.lblStatusbar(2).Caption = "หน้าจอ : " & sForm.ObjCode
   sForm.Show vbModeless, frmMain
End Function

Public Sub SetEnabled(ctl As Control, Optional ByVal ctl2 As Control = Nothing)
   If TypeOf ctl Is MaskEdBox Then
      ctl.Enabled = True
      ctl.BackColor = COLOR_INPUT_BACKCOLOR_ENABLE
      If Not ctl2 Is Nothing Then
         ctl2.Enabled = True
      End If
   ElseIf TypeOf ctl Is ComboBox Then
      ctl.Enabled = True
      ctl.BackColor = COLOR_INPUT_BACKCOLOR_ENABLE
   Else
      ctl.Enabled = True
   End If
End Sub

Public Sub SetDisabled(ctl As Control, Optional ByVal ctl2 As Control = Nothing)
   If TypeOf ctl Is MaskEdBox Then
      ctl.Enabled = False
      ctl.BackColor = COLOR_INPUT_BACKCOLOR_DISABLE
      If Not ctl2 Is Nothing Then
         ctl2.Enabled = False
      End If
   ElseIf TypeOf ctl Is ComboBox Then
      ctl.Enabled = False
      ctl.BackColor = COLOR_INPUT_BACKCOLOR_DISABLE
   Else
      ctl.Enabled = False
   End If
End Sub

Public Function ShowCalendar(ByVal AllowClear As Boolean, ByVal Parent As Form, ByRef MskEdBox As MaskEdBox) As Boolean
On Error GoTo ErrHandle
Dim frm As frmCalendar
Dim ret As Boolean
Dim dRet As Boolean
Dim s As String
   s = DateFormat(MskEdBox.Text, dfVarStrDDMMYYYY_THA, dfVarStrYYYYMMDD_ENG, False, dRet)
   Set frm = New frmCalendar
   If dRet Then
      frm.OldDate = s
   End If
   frm.Show vbModal, Parent
   If frm.Calendar1.selectDate = "CR" Then
      If AllowClear Then MskEdBox.Text = "__/__/____"
      ret = IIf(AllowClear, True, False)
   ElseIf Len(frm.Calendar1.selectDate) > 0 Then
      MskEdBox.Text = DateFormat(frm.Calendar1.selectDate, dfVarStrYYYYMMDD_ENG, dfVarStrDDMMYYYY_THA)
      ret = True
   Else
      ret = False
   End If
   Unload frm
   ShowCalendar = ret

BEFORE_EXIT:
   Exit Function
ErrHandle:
   If Not frm Is Nothing Then
      Unload frm
   End If
   Call gErrhandler.LogError(MODULE_NAME, "ShowCalendar")
   Err.Raise gErrhandler.LastErrNo, "ShowCalendar", gErrhandler.LastErrMsg
End Function

Function GetToken(s As String, d As String) As String
Dim i As Integer
   i = InStr(s, d)
   If i > 0 Then
      GetToken = Left$(s, i - 1)
      s = Mid$(s, i + Len(d))
   Else
      GetToken = s
      s = ""
   End If
End Function

Function IsDigit(s As String) As Boolean
Dim c As Byte
Dim i As Long
Dim n As Long
   n = Len(s)
   For i = 1 To n
      c = Asc(Mid$(s, i, 1))
      If c >= 48 And c <= 57 Then
         'Do Nothing
      Else
         IsDigit = False
         Exit Function
      End If
   Next
   IsDigit = True
End Function

Function GetComboItemData(ByVal cbo As ComboBox) As Integer
   If cbo.ListIndex >= 0 Then
      GetComboItemData = cbo.ItemData(cbo.ListIndex)
   Else
      GetComboItemData = -1
   End If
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

