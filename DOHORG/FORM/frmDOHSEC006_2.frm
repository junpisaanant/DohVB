VERSION 5.00
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Begin VB.Form frmDOHSEC006_2 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "รายละเอียดผู้ใช้"
   ClientHeight    =   3300
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7755
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3300
   ScaleWidth      =   7755
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Caption         =   "ตกลง"
      Height          =   360
      Index           =   0
      Left            =   2693
      MaskColor       =   &H80000012&
      TabIndex        =   8
      Top             =   2775
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      Caption         =   "ยกเลิก"
      Height          =   360
      Index           =   1
      Left            =   4058
      MaskColor       =   &H80000012&
      TabIndex        =   9
      Top             =   2775
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin SmartUI.SUIFrame frmUser 
      Height          =   2415
      Left            =   195
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   150
      Width           =   7350
      _ExtentX        =   12965
      _ExtentY        =   4260
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   ""
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captioncolor    =   8421504
      bordercolor1    =   0
      bordercolor2    =   16777215
      bordercolor3    =   16777215
      backcolor       =   16777215
      backstyle       =   1
      Begin VB.ComboBox cboPass 
         Height          =   315
         ItemData        =   "frmDOHSEC006_2.frx":0000
         Left            =   4050
         List            =   "frmDOHSEC006_2.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   750
         Width           =   1350
      End
      Begin VB.ComboBox cboStatus 
         Height          =   315
         ItemData        =   "frmDOHSEC006_2.frx":0004
         Left            =   1395
         List            =   "frmDOHSEC006_2.frx":0006
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   1110
         Width           =   990
      End
      Begin SmartUI.SUITextCtrl txtUser 
         Height          =   345
         Index           =   0
         Left            =   360
         TabIndex        =   1
         Top             =   765
         Width           =   2880
         _ExtentX        =   5080
         _ExtentY        =   609
         enabled         =   "False"
         maxlength       =   "0"
         inputstyle      =   "7"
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
         captionwidth    =   "1000"
         caption         =   "ชื่อผู้ใช้ :"
         captioncolor    =   16711680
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
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtUser 
         Height          =   345
         Index           =   1
         Left            =   5400
         TabIndex        =   3
         Top             =   735
         Width           =   1560
         _ExtentX        =   2752
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "0"
         inputstyle      =   "1"
         passwordchar    =   "*"
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "0"
         caption         =   ""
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
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtUser 
         Height          =   345
         Index           =   2
         Left            =   360
         TabIndex        =   5
         Top             =   1410
         Width           =   2880
         _ExtentX        =   5080
         _ExtentY        =   609
         enabled         =   "True"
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
         captionwidth    =   "1000"
         caption         =   "ชื่อ :"
         captioncolor    =   16711680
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
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtUser 
         Height          =   345
         Index           =   3
         Left            =   3225
         TabIndex        =   6
         Top             =   1395
         Width           =   3735
         _ExtentX        =   6588
         _ExtentY        =   609
         enabled         =   "True"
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
         captionwidth    =   "600"
         caption         =   "สกุล :"
         captioncolor    =   16711680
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
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtUser 
         Height          =   345
         Index           =   4
         Left            =   360
         TabIndex        =   7
         Top             =   1740
         Width           =   6600
         _ExtentX        =   11642
         _ExtentY        =   609
         enabled         =   "True"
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
         captionwidth    =   "1000"
         caption         =   "หมายเหตุ :"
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
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
      Begin DOHORG.ucrLookupOrg usrOrg 
         Height          =   375
         Left            =   45
         TabIndex        =   0
         Top             =   405
         Width           =   6900
         _ExtentX        =   12171
         _ExtentY        =   661
         clr_bk          =   16777215
         clr_cap         =   16711680
         caption         =   "หน่วยงาน :"
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสผ่าน :"
         ForeColor       =   &H00FF0000&
         Height          =   240
         Left            =   3240
         TabIndex        =   12
         Top             =   765
         Width           =   735
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ :"
         ForeColor       =   &H00FF0000&
         Height          =   240
         Left            =   615
         TabIndex        =   11
         Top             =   1125
         Width           =   765
      End
   End
End
Attribute VB_Name = "frmDOHSEC006_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "frmDOHSEC006_2"

Private mLock As clsLockUI
Private m_OldMP As Long

Public Mode As eShowInfoType


Public RetVal As eRetValue

Public UserName As String
Public FirstName As String
Public LastName As String
Public Remark As String
Public Status As String
Public OrgID As String






Private Function Validate_Data(ByRef ErrMsg As String, ctrl As Control) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim s As String
   Validate_Data = False
   For i = txtUser.LBound To txtUser.UBound
      txtUser(i).Text = Trim(txtUser(i).Text)
   Next i
   'UserName
   If Not Validate_User(txtUser(0).Text, ErrMsg) Then
      Set ctrl = txtUser(0)
      Exit Function
   End If
   'Password
   If Mode = ifAddNew Or Mode = ifResetPassword Or Mode = ifEdit Then
      If cboPass.ListIndex = 0 Then
         If Not Validate_Password(txtUser(1).Text, ErrMsg) Then
            Set ctrl = txtUser(1)
            Exit Function
         End If
      ElseIf cboPass.ListIndex = 1 Then
         txtUser(1).Text = txtUser(0).Text
      ElseIf cboPass.ListIndex = 2 Then
         If Not Get_Common_Property("DEFAULT_PASSWORD", s, ErrMsg) Then
            Set ctrl = cboPass
            Exit Function
         End If
         txtUser(1).Text = s
      End If
   End If
   'FirstName
   If Not Validate_Range(txtUser(2).Text, 3, 100, "ชื่อ ", ErrMsg) Then
      Set ctrl = txtUser(2)
      Exit Function
   End If
   'LastName
   If Not Validate_Range(txtUser(3).Text, 3, 100, "สกุล", ErrMsg) Then
      Set ctrl = txtUser(3)
      Exit Function
   End If
   'Remark
   If Not Validate_Range(txtUser(4).Text, 0, 250, "หมายเหตุ", ErrMsg) Then
      Set ctrl = txtUser(4)
      Exit Function
   End If
   Validate_Data = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Sub cboPass_Click()
On Error GoTo ErrHandle
Static flag As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If cboPass.ListIndex = 0 Then
      txtUser(1).Enabled = True
      mLock.UnlockUI
      If flag <> 0 Then txtUser(1).SetFocus
   Else
      txtUser(1).Enabled = False
      txtUser(1).Text = ""
   End If
   flag = 1
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboPass_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAct_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim s As String
   Dim ctrl As Control
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0
         If Not Validate_Data(s, ctrl) Then
            Call ShowMsg(s, vbInformation)
            mLock.UnlockUI
            ctrl.SetFocus
            Exit Sub
         End If
         RetVal = ev_RET_OK
      Case 1
         RetVal = ev_RET_CANCEL
   End Select
   Me.Hide
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAct_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdOrg_Click()
'On Error GoTo ErrHandle
'Dim frm As frmOrgList
'Dim code As String, s As String
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   Set frm = New frmOrgList
'   frm.Show vbModal
'   If frm.RetVal = ev_RET_OK Then
'      OrgID = frm.RetID
'      'OrgCode = frm.RetCode
'      txtOrg.Text = frm.RetName
'   End If
'   Unload frm
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not (frm Is Nothing) Then
'      Unload frm
'   End If
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
End Sub

Private Sub Registry_Load()
On Error GoTo ErrHandle

Dim reg As CRegistry
Dim s As String
Dim Data As Variant
Dim i As Long

   Set reg = New CRegistry
   reg.RootKey = HKeyCurrentUser
   reg.SubKey = GetHostRegPath & "\" & APP_CODE
   If Not reg.OpenKey Then
      If Not reg.CreateKey Then
         Call MsgBox("Can't create registry path " & vbCrLf & GetHostRegPath & "\" & APP_CODE, vbInformation)
         Set reg = Nothing
         Exit Sub
      End If
      reg.OpenKey
   End If
   
   cboPass.ListIndex = val(reg.QueryValue("Assign Password Method", "0"))
   reg.CloseKey
   Set reg = Nothing
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Registry_Load")
   Err.Raise gErrhandler.LastErrNo, "Registry_Load", gErrhandler.LastErrMsg
End Sub

Private Sub Registry_Save()
On Error GoTo ErrHandle

Dim reg As CRegistry
Dim s As String
   Set reg = New CRegistry
   reg.RootKey = HKeyCurrentUser
   reg.SubKey = GetHostRegPath & "\" & APP_CODE
   If Not reg.OpenKey Then
      If Not reg.CreateKey Then
         Call MsgBox("Can't create registry path " & vbCrLf & GetHostRegPath & "\" & APP_CODE, vbInformation)
         Set reg = Nothing
         Exit Sub
      End If
      reg.OpenKey
   End If
  
   Call reg.SetValue("Assign Password Method", CStr(cboPass.ListIndex))
  reg.CloseKey
   Set reg = Nothing
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Registry_Save")
   Err.Raise gErrhandler.LastErrNo, "Registry_Save", gErrhandler.LastErrMsg
End Sub



Private Sub Form_Activate()
Static f As Long
   If f > 0 Then Exit Sub
   f = 1
   If Mode = ifAddNew Then
      txtUser(0).Enabled = True
      txtUser(0).SetFocus
   ElseIf Mode = ifEdit Then
      txtUser(0).Enabled = False
      usrOrg.SetFocus
   ElseIf Mode = ifResetPassword Then
      cboPass.SetFocus
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Dim s As String
   
   m_OldMP = Screen.MousePointer
   Set mLock = New clsLockUI
   mLock.Init Me
   Theme_SetForm Me
   txtUser(0).MaxLength = MAX_USER_LENGTH
   cboStatus.Clear
   cboStatus.AddItem DESC_STATUS_E
   cboStatus.AddItem DESC_STATUS_D
   
   cboPass.Clear
   cboPass.AddItem "กำหนดเอง"
   cboPass.AddItem "ตามชื่อ login"
   cboPass.AddItem "ใช้ค่ามาตรฐาน"
   cboPass.ListIndex = 0
   
   
   If Not usrOrg.GetOrg(s, OrgID) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   If Mode = ifAddNew Then
      usrOrg.Enabled = False
      cboStatus.BackColor = txtUser(0).TextDisableBkColor
      cboStatus.ListIndex = 0
   ElseIf Mode = ifEdit Then
      usrOrg.Enabled = True
      txtUser(0).Text = UserName
      cboPass.Visible = True
      txtUser(1).Visible = True
      cboStatus.Locked = False
      cboStatus.BackColor = txtUser(0).BackColor
      cboStatus.ListIndex = IIf(Status = CODE_STATUS_E, 0, 1)
      txtUser(2).Text = FirstName
      txtUser(3).Text = LastName
      txtUser(4).Text = Remark
   ElseIf Mode = ifResetPassword Then
      usrOrg.Enabled = False
      cboStatus.Enabled = True
      cboStatus.BackColor = txtUser(0).BackColor
      txtUser(0).Text = UserName
      txtUser(0).Enabled = False
      cboStatus.Locked = True
      cboStatus.BackColor = txtUser(0).TextDisableBkColor
      cboStatus.ListIndex = IIf(Status = CODE_STATUS_E, 0, 1)
      txtUser(2).Text = FirstName
      txtUser(2).Enabled = False
      txtUser(3).Text = LastName
      txtUser(3).Enabled = False
      txtUser(4).Text = Remark
      txtUser(4).Enabled = False
   End If
      
   Call Registry_Load
   Screen.MousePointer = vbDefault
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
On Error GoTo ErrHandle
   If UnloadMode = vbFormControlMenu Then
      RetVal = ev_RET_CANCEL
      Cancel = True
      Me.Hide
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_QueryUnload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Call Registry_Save
   Screen.MousePointer = m_OldMP
   Set frmDOHSEC006_2 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub usrOrg_CodeChange()
   If usrOrg.isValidCode Then
      OrgID = usrOrg.ORG_ID
   Else
      OrgID = ""
   End If
End Sub


