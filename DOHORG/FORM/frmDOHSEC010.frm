VERSION 5.00
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Begin VB.Form frmDOHSEC010 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "กำหนดความยาวรหัสผ่าน"
   ClientHeight    =   10140
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14640
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   10140
   ScaleWidth      =   14640
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "จัดเก็บ"
      Height          =   360
      Index           =   0
      Left            =   930
      MaskColor       =   &H80000012&
      TabIndex        =   2
      Top             =   7700
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "หน้าหลัก"
      Height          =   360
      Index           =   3
      Left            =   9735
      MaskColor       =   &H80000012&
      TabIndex        =   3
      Top             =   7700
      WhatsThisHelpID =   1
      Width           =   1170
   End
   Begin SmartUI.SUITextCtrl txtRangeText 
      Height          =   345
      Left            =   3645
      TabIndex        =   0
      Top             =   3600
      Width           =   3300
      _ExtentX        =   5821
      _ExtentY        =   609
      enabled         =   "True"
      maxlength       =   "2"
      inputstyle      =   "1"
      passwordchar    =   ""
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captionwidth    =   "2500"
      caption         =   "ความยาวขั้นต่ำของรหัสผ่าน :"
      captioncolor    =   -2147483640
      backcolor       =   16777215
      BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      text            =   ""
      textcolor       =   0
      textbackcolor   =   -2147483643
      textdisablefgcolor=   0
      textdisablebkcolor=   12648447
      textlockedcolor =   -2147483643
      textalignment   =   1
      bordercolor     =   -2147483642
      hinttext        =   ""
      tabonenter      =   -1  'True
      locked          =   0   'False
      appearance      =   0
   End
   Begin SmartUI.SUITextCtrl txtDateChangePass 
      Height          =   345
      Left            =   3645
      TabIndex        =   1
      Top             =   3945
      Width           =   3300
      _ExtentX        =   5821
      _ExtentY        =   609
      enabled         =   "True"
      maxlength       =   "3"
      inputstyle      =   "1"
      passwordchar    =   ""
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captionwidth    =   "2500"
      caption         =   "ผู้ใช้งานต้องเปลี่ยนรหัสผ่านทุก :"
      captioncolor    =   -2147483640
      backcolor       =   16777215
      BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      text            =   ""
      textcolor       =   0
      textbackcolor   =   -2147483643
      textdisablefgcolor=   0
      textdisablebkcolor=   12648447
      textlockedcolor =   -2147483643
      textalignment   =   1
      bordercolor     =   -2147483642
      hinttext        =   ""
      tabonenter      =   -1  'True
      locked          =   0   'False
      appearance      =   0
   End
   Begin SmartUI.SUITextCtrl txtPropertyCode01 
      Height          =   345
      Left            =   12540
      TabIndex        =   6
      Top             =   10380
      Visible         =   0   'False
      Width           =   2100
      _ExtentX        =   3704
      _ExtentY        =   609
      enabled         =   "False"
      maxlength       =   "0"
      inputstyle      =   "1"
      passwordchar    =   ""
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captionwidth    =   "1600"
      caption         =   "ID "
      captioncolor    =   -2147483640
      backcolor       =   16777215
      BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      text            =   ""
      textcolor       =   -2147483640
      textbackcolor   =   -2147483643
      textdisablefgcolor=   -2147483645
      textdisablebkcolor=   14737632
      textlockedcolor =   -2147483643
      textalignment   =   2
      bordercolor     =   -2147483640
      hinttext        =   ""
      tabonenter      =   -1  'True
      locked          =   -1  'True
      appearance      =   0
   End
   Begin SmartUI.SUITextCtrl txtPropertyCode02 
      Height          =   345
      Left            =   12540
      TabIndex        =   7
      Top             =   10725
      Visible         =   0   'False
      Width           =   2100
      _ExtentX        =   3704
      _ExtentY        =   609
      enabled         =   "False"
      maxlength       =   "0"
      inputstyle      =   "1"
      passwordchar    =   ""
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captionwidth    =   "1600"
      caption         =   "ID "
      captioncolor    =   -2147483640
      backcolor       =   16777215
      BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      text            =   ""
      textcolor       =   -2147483640
      textbackcolor   =   -2147483643
      textdisablefgcolor=   -2147483645
      textdisablebkcolor=   14737632
      textlockedcolor =   -2147483643
      textalignment   =   2
      bordercolor     =   -2147483640
      hinttext        =   ""
      tabonenter      =   -1  'True
      locked          =   -1  'True
      appearance      =   0
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "อักษร"
      Height          =   255
      Left            =   7005
      TabIndex        =   5
      Top             =   3630
      Width           =   1395
   End
   Begin VB.Label Label2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "วัน"
      Height          =   255
      Left            =   7005
      TabIndex        =   4
      Top             =   3990
      Width           =   1395
   End
End
Attribute VB_Name = "frmDOHSEC010"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmDOHSEC010"
Private Const OBJECT_CODE = "ORGS006"

Private mLock As clsLockUI
Private Const CN_RANGE_PASS = "01"
Private Const CN_DATE_CHANGE_PASS = "02"

Public Property Get ObjCode()
On Error GoTo ErrHandle
   ObjCode = OBJECT_CODE
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_ObjCode")
   Err.Raise gErrhandler.LastErrNo, "PropGet_ObjCode", gErrhandler.LastErrMsg
End Property

Private Sub cmdTaskbar_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim s As String
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0
         Call ORG_UpdUserProperty
      Case 3
         Unload Me
         Exit Sub
   End Select
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTaskbar_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Dim s As String
   Dim ErrMsg As String
   Set mLock = New clsLockUI
   mLock.Init Me
   Call Theme_SetForm(Me)
   If Not ORG_LoadData(ErrMsg) Then
      ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   RestoreStatus
   Set frmDOHSEC010 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ORG_LoadData(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim n As Long, i As Long
   
   ORG_LoadData = False
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_CallService("ORG_LstUserProperty", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   For i = 0 To n - 1
   
      If g_SASC.GetValue("PROPERTY_CODE", i) = CN_RANGE_PASS Then
         txtRangeText.Text = g_SASC.GetValue("VALUE", i)
         txtPropertyCode01.Text = g_SASC.GetValue("PROPERTY_CODE", i)
      ElseIf g_SASC.GetValue("PROPERTY_CODE", i) = CN_DATE_CHANGE_PASS Then
         txtDateChangePass.Text = g_SASC.GetValue("VALUE", i)
         txtPropertyCode02.Text = g_SASC.GetValue("PROPERTY_CODE", i)
      Else
         'Another Case
      End If
   Next i
   ORG_LoadData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ORG_LstCommonProp")
   Err.Raise gErrhandler.LastErrNo, "ORG_LstCommonProp", gErrhandler.LastErrMsg
End Function

Private Sub ORG_UpdUserProperty()
On Error GoTo ErrHandle
   Dim ErrMsg As String
   Dim s As String
   Dim Row As Long, col As Long
   
   'Validate Data
   If Not Validate_Data(ErrMsg) Then
      ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
      mLock.UnlockUI
      Exit Sub
   End If
   
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then GoTo DISPLAY_ERR
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then GoTo DISPLAY_ERR
   If Not SASC_AddValue("RECORD_COUNT", "2", ErrMsg) Then GoTo DISPLAY_ERR
   
   If Not SASC_AddValue("PROPERTY_CODE", txtPropertyCode01.Text, ErrMsg, 0) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("VALUE", txtRangeText.Text, ErrMsg, 0) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("PROPERTY_CODE", txtPropertyCode02.Text, ErrMsg, 1) Then GoTo BEFORE_EXIT
   If Not SASC_AddValue("VALUE", txtDateChangePass.Text, ErrMsg, 1) Then GoTo BEFORE_EXIT

   If Not SASC_CallService("ORG_UpdUserProperty", ErrMsg, g_lTOTrans) Then GoTo DISPLAY_ERR
   If Not SASC_RetOK(ErrMsg) Then GoTo DISPLAY_ERR
   
   If Not ORG_LoadData(ErrMsg) Then
      ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   ShowMsg MSG_ORG_ERR_0060, vbInformation, g_SASC.fmtDBErrMsg
BEFORE_EXIT:
   Exit Sub
   
DISPLAY_ERR:
   ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ORG_UpdCommonProp")
   Err.Raise gErrhandler.LastErrNo, "ORG_UpdCommonProp", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Data(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Validate_Data = False
   
   If Not Validate_Value(txtRangeText.Text, 5, 16, "ความยาวขั้นต่ำของรหัสผ่าน", ErrMsg) Then
      mLock.UnlockUI
      txtRangeText.SetFocus
      Exit Function
   End If
   
   If Not Validate_Range(txtDateChangePass.Text, 1, 999, "ผู้ใช้งานต้องเปลี่ยนรหัสผ่านทุก", ErrMsg) Then
      mLock.UnlockUI
     txtDateChangePass.SetFocus
      Exit Function
   End If
   
   Validate_Data = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Function Validate_Value(ByVal Data As String, ByVal Min As Long, ByVal max As Long, ByVal FieldName As String, ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
Dim n As Long

   Validate_Value = False
   If Not IsNumeric(Data) Then
      ErrMsg = Format_MSG(MSG_ORG_ERR_0053, FieldName)
      Exit Function
   End If
   
   n = val(Data)
   
   If Min = max Then
      If n <> Min Then
         ErrMsg = Format_MSG(MSG_ORG_ERR_0028, FieldName, Min)
      Else
         Validate_Value = True
      End If
      Exit Function
   End If
   
   If n < Min Then
      ErrMsg = Format_MSG(MSG_ORG_ERR_0037, FieldName, Min)
      Exit Function
   End If
   
   If n > max Then
      ErrMsg = Format_MSG(MSG_ORG_ERR_0038, FieldName, max)
      Exit Function
   End If
   Validate_Value = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Range")
   Err.Raise gErrhandler.LastErrNo, "Validate_Range", gErrhandler.LastErrMsg
End Function
