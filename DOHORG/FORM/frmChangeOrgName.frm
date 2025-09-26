VERSION 5.00
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmChangeOrgName 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "เปลี่ยนชื่อ/รหัส"
   ClientHeight    =   4395
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5805
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4395
   ScaleWidth      =   5805
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Caption         =   "ตกลง"
      Height          =   360
      Index           =   0
      Left            =   1635
      MaskColor       =   &H80000012&
      TabIndex        =   8
      Top             =   3750
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      Caption         =   "ยกเลิก"
      Height          =   360
      Index           =   1
      Left            =   3000
      MaskColor       =   &H80000012&
      TabIndex        =   9
      Top             =   3750
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin SmartUI.SUIFrame SUIFrame1 
      Height          =   1230
      Left            =   90
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   270
      Width           =   5565
      _ExtentX        =   9816
      _ExtentY        =   2170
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
      bordercolor1    =   8421504
      bordercolor2    =   14737632
      bordercolor3    =   8421504
      backcolor       =   -2147483633
      backstyle       =   1
      Begin SmartUI.SUITextCtrl txtInfo 
         Height          =   345
         Index           =   0
         Left            =   195
         TabIndex        =   0
         Top             =   300
         Width           =   2475
         _ExtentX        =   4366
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "3"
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
         captionwidth    =   "1800"
         caption         =   "รหัสศูนย์เครื่องจักรกล :"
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
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtInfo 
         Height          =   345
         Index           =   1
         Left            =   2490
         TabIndex        =   1
         Top             =   300
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "2"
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
         captionwidth    =   "1200"
         caption         =   "รหัสย่อย :"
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
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtInfo 
         Height          =   345
         Index           =   2
         Left            =   195
         TabIndex        =   2
         Top             =   645
         Width           =   5160
         _ExtentX        =   9102
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "250"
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
         captionwidth    =   "1800"
         caption         =   "ชื่อศูนย์เครื่องจักรกล :"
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
         locked          =   -1  'True
         appearance      =   0
      End
   End
   Begin SmartUI.SUIFrame SUIFrame3 
      Height          =   1935
      Left            =   90
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   1650
      Width           =   5565
      _ExtentX        =   9816
      _ExtentY        =   3413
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
      bordercolor1    =   8421504
      bordercolor2    =   14737632
      bordercolor3    =   8421504
      backcolor       =   -2147483633
      backstyle       =   1
      Begin MSMask.MaskEdBox txtStartDate 
         Height          =   300
         Left            =   2070
         TabIndex        =   3
         Top             =   270
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin SmartUI.SUITextCtrl txtInfo 
         Height          =   345
         Index           =   3
         Left            =   225
         TabIndex        =   4
         Top             =   600
         Width           =   2475
         _ExtentX        =   4366
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "3"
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
         captionwidth    =   "1800"
         caption         =   "รหัสศูนย์เครื่องจักรกล :"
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
      Begin SmartUI.SUITextCtrl txtInfo 
         Height          =   345
         Index           =   4
         Left            =   2490
         TabIndex        =   5
         Top             =   600
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "2"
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
         captionwidth    =   "1200"
         caption         =   "รหัสย่อย :"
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
      Begin SmartUI.SUITextCtrl txtInfo 
         Height          =   345
         Index           =   5
         Left            =   225
         TabIndex        =   6
         Top             =   945
         Width           =   5115
         _ExtentX        =   9022
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "250"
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
         captionwidth    =   "1800"
         caption         =   "ชื่อศูนย์เครื่องจักรกล :"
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
      Begin SmartUI.SUITextCtrl txtInfo 
         Height          =   345
         Index           =   6
         Left            =   225
         TabIndex        =   7
         Top             =   1290
         Width           =   5115
         _ExtentX        =   9022
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "250"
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
         captionwidth    =   "1800"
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่เริ่มใช้ :"
         ForeColor       =   &H00FF0000&
         Height          =   345
         Left            =   225
         TabIndex        =   12
         Top             =   300
         Width           =   1800
      End
   End
End
Attribute VB_Name = "frmChangeOrgName"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "frmChangeOrgName"
Private mLock As clsLockUI
Private m_OldMP As Long
Public RetVal As eRetValue

Public OrgID As String
Public OrgCode As String
Public OrgSubCode As String
Public OrgName As String
Public Remark As String
Public StartDate As String


Private Function ORG_GetNewOrgUseDate(ByRef NewDate As String, ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   ORG_GetNewOrgUseDate = False
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("ORG_ID", OrgID, ErrMsg) Then Exit Function
   If Not SASC_CallService("ORG_GetNewOrgUseDate", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   NewDate = g_SASC.GetValue("START_DATE")
      
   ORG_GetNewOrgUseDate = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ORG_GetNewOrgUseDate")
   Err.Raise gErrhandler.LastErrNo, "ORG_GetNewOrgUseDate", gErrhandler.LastErrMsg
End Function

Private Function Validate_Data(ByRef ErrMsg As String, Obj As Object) As Boolean
On Error GoTo ErrHandle
   Validate_Data = False
   StartDate = DateDMY2YMD(Trim(txtStartDate.Text), True)
   OrgCode = Trim(txtInfo(3).Text)
   OrgSubCode = Trim(txtInfo(4).Text)
   OrgName = Trim(txtInfo(5).Text)
   Remark = Trim(txtInfo(6).Text)
   
   'StartDate
   If Len(StartDate) = 0 Then
      ErrMsg = MSG_ORG_ERR_0027
      Set Obj = txtStartDate
      Exit Function
   End If
   'ORG_CODE
   If Not Validate_Range(OrgCode, 3, 3, "รหัสศูนย์เครื่องจักรกล", ErrMsg) Then
      Set Obj = txtInfo(3)
      Exit Function
   End If
   'ORG_SUBCODE
   If Not Validate_Range(OrgSubCode, 2, 2, "รหัสย่อยศูนย์เครื่องจักรกล", ErrMsg) Then
      Set Obj = txtInfo(4)
      Exit Function
   End If
   
   'ORG_NAME
   If Not Validate_Range(OrgName, 1, 250, "ชื่อศูนย์เครื่องจักรกล", ErrMsg) Then
      Set Obj = txtInfo(5)
      Exit Function
   End If
   'REMARK
   If Not Validate_Range(Remark, 0, 250, "หมายเหตุ", ErrMsg) Then
      Set Obj = txtInfo(6)
      Exit Function
   End If
   Validate_Data = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Sub cmdAct_Click(Index As Integer)
On Error GoTo ErrHandle
Dim s As String
Dim Obj As Object
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0 'Ok
         If Not Validate_Data(s, Obj) Then
            ShowMsg s, vbInformation
            mLock.UnlockUI
            Obj.SetFocus
            Exit Sub
         End If
         RetVal = ev_RET_OK
      Case 1 'Cancel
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

Private Sub Form_Activate()
On Error GoTo ErrHandle
   txtStartDate.SetFocus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Dim ND As String, ErrMsg As String
   m_OldMP = Screen.MousePointer
   Set mLock = New clsLockUI
   mLock.Init Me
   Theme_SetForm Me
   
   txtInfo(0).Text = OrgCode
   txtInfo(1).Text = OrgSubCode
   txtInfo(2).Text = OrgName
   
   txtInfo(3).Text = OrgCode
   txtInfo(4).Text = OrgSubCode
   txtInfo(5).Text = OrgName
   txtInfo(6).Text = Remark
   
   If ORG_GetNewOrgUseDate(ND, ErrMsg) Then
      txtStartDate.Text = DateYMD2DMY(ND, True)
   Else
      ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
      txtStartDate.Text = Format(day(Now), "00") & "/" & Format(month(Now), "00") & "/" & (year(Now) + 543)
   End If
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Screen.MousePointer = m_OldMP
   Set frmChangeOrgName = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


