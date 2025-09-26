VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMask32.ocx"
Begin VB.Form frmEMSS471 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS471.frx":0000
   ClientHeight    =   6855
   ClientLeft      =   1710
   ClientTop       =   2805
   ClientWidth     =   11640
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6855
   ScaleWidth      =   11640
   ShowInTaskbar   =   0   'False
   Begin VB.Frame framain 
      BackColor       =   &H00FFFFFF&
      Caption         =   "รายละเอียด"
      Height          =   3075
      Left            =   90
      TabIndex        =   21
      Top             =   1020
      Width           =   11475
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Left            =   11010
         Picture         =   "frmEMSS471.frx":0005
         Style           =   1  'Graphical
         TabIndex        =   37
         TabStop         =   0   'False
         Top             =   750
         Width           =   375
      End
      Begin VB.CommandButton cmdMachineID 
         Caption         =   "..."
         Height          =   300
         Left            =   3000
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   1200
         Width           =   375
      End
      Begin VB.CommandButton CmdFindDocNo 
         Caption         =   "..."
         Height          =   300
         Left            =   11010
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   330
         Width           =   375
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Left            =   2580
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   1620
         Width           =   375
      End
      Begin VB.CheckBox ChkStatus 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปิดการอนุมัติ ให้ศูนย์เครื่องจักรกลอื่นซ่อมชั่วคราว"
         Height          =   255
         Left            =   1710
         TabIndex        =   5
         Top             =   2580
         Width           =   4215
      End
      Begin EMS.SmartTextBox txtName 
         Height          =   315
         Left            =   3420
         TabIndex        =   25
         Top             =   1200
         Width           =   3675
         _ExtentX        =   6482
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtMakeName 
         Height          =   315
         Left            =   7620
         TabIndex        =   26
         Top             =   1200
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtModelName 
         Height          =   315
         Left            =   9690
         TabIndex        =   27
         Top             =   1200
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSMask.MaskEdBox MskMachine 
         Height          =   300
         Left            =   1770
         TabIndex        =   2
         Top             =   1200
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Left            =   9570
         TabIndex        =   1
         Top             =   750
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDoc_No 
         Height          =   315
         Left            =   9570
         TabIndex        =   0
         Top             =   330
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   3
         MaxLength       =   40
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtDescOrg 
         Height          =   315
         Left            =   3000
         TabIndex        =   28
         Top             =   1620
         Width           =   2715
         _ExtentX        =   4789
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   795
         Left            =   6510
         TabIndex        =   4
         Top             =   1620
         Width           =   4875
         _ExtentX        =   8599
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   250
         MultiLine       =   -1  'True
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSMask.MaskEdBox MskAddress 
         Height          =   285
         Left            =   1770
         TabIndex        =   3
         Top             =   1620
         Width           =   780
         _ExtentX        =   1376
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.ComboSelect cboApproveName 
         Height          =   315
         Left            =   1770
         TabIndex        =   38
         Top             =   2070
         Width           =   3960
         _ExtentX        =   6985
         _ExtentY        =   556
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รุ่น"
         Height          =   315
         Left            =   9390
         TabIndex        =   36
         Top             =   1230
         Width           =   255
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ยี่ห้อ"
         Height          =   255
         Left            =   7200
         TabIndex        =   35
         Top             =   1230
         Width           =   375
      End
      Begin VB.Label lblMachineID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   150
         TabIndex        =   34
         Top             =   1200
         Width           =   1575
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   8730
         TabIndex        =   33
         Top             =   780
         Width           =   765
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่บันทึก"
         ForeColor       =   &H000000FF&
         Height          =   315
         Left            =   8640
         TabIndex        =   32
         Top             =   360
         Width           =   855
      End
      Begin VB.Label lblNote 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   375
         Left            =   5610
         TabIndex        =   31
         Top             =   1590
         Width           =   855
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกลที่ซ่อม"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   60
         TabIndex        =   30
         Top             =   1620
         Width           =   1665
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้อนุมัติ"
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   90
         TabIndex        =   29
         Top             =   2130
         Width           =   1605
      End
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   330
      Left            =   3540
      TabIndex        =   9
      Top             =   6480
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   330
      Left            =   10440
      TabIndex        =   11
      Top             =   6480
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   330
      Left            =   9300
      TabIndex        =   10
      Top             =   6480
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   330
      Left            =   2400
      TabIndex        =   8
      Top             =   6480
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   330
      Left            =   1260
      TabIndex        =   7
      Top             =   6480
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   330
      Left            =   120
      TabIndex        =   6
      Top             =   6480
      Width           =   1100
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   330
      Left            =   10440
      TabIndex        =   12
      Top             =   6480
      Width           =   1100
   End
   Begin EMS.SmartTextBox txtUpdateDate 
      Height          =   315
      Left            =   9480
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   6000
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   556
      BorderWidth     =   0
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
      DisableForeColor=   0
      Enabled         =   0   'False
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   "01/10/2546 08:30:00"
      ForeColor       =   -2147483630
      FixLength       =   0
      BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin EMS.SmartTextBox txtUpdater 
      Height          =   315
      Left            =   6600
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   6000
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   556
      BorderWidth     =   0
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
      DisableForeColor=   0
      Enabled         =   0   'False
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   "LOGIN_NAME"
      ForeColor       =   -2147483630
      FixLength       =   0
      BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin EMS.SmartTextBox txtCreateDate 
      Height          =   315
      Left            =   3480
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   6000
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   556
      BorderWidth     =   0
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
      DisableForeColor=   0
      Enabled         =   0   'False
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   "01/10/2546 08:30:00"
      ForeColor       =   -2147483630
      FixLength       =   0
      BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin EMS.SmartTextBox txtCreater 
      Height          =   315
      Left            =   840
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   6000
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   556
      BorderWidth     =   0
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
      DisableForeColor=   0
      Enabled         =   0   'False
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   "LOGIN_NAME"
      ForeColor       =   -2147483630
      FixLength       =   0
      BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label lblCreater 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้สร้าง"
      Height          =   255
      Left            =   240
      TabIndex        =   20
      Top             =   6000
      Width           =   495
   End
   Begin VB.Label lblCreateDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่สร้าง"
      Height          =   375
      Left            =   2640
      TabIndex        =   19
      Top             =   6000
      Width           =   735
   End
   Begin VB.Label lblUpdateDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่ปรับปรุง"
      Height          =   375
      Left            =   8400
      TabIndex        =   18
      Top             =   6000
      Width           =   975
   End
   Begin VB.Label lblUpdater 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้ปรับปรุง"
      Height          =   375
      Left            =   5760
      TabIndex        =   17
      Top             =   6000
      Width           =   735
   End
End
Attribute VB_Name = "frmEMSS471"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS471"
Private mLock As New clsLockUI
Private Const FORM_TITLE = "กำหนดให้ศูนย์เครื่องจักรกลอื่นซ่อมเครื่องจักรกลชั่วคราว"
Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private mScreenMode As TypeMode
Private mEDocNo As String

Private Sub cmdDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClickCalendar(mskDate)
If mskDate.Text <> gConstMskDate Then
   mLock.UnlockUI
   mskDate.SetFocus
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If MsgBox(GetMsg(Delete_Data_Confirm, FORM_TITLE), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
If Not Delete_ToDB Then GoTo BEFORE_EXIT
mScreenMode.Mode = Initial
Call bSetUI(mScreenMode.Mode)
txtDoc_No.Text = ""
mLock.UnlockUI
If txtDoc_No.Enabled Then txtDoc_No.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CmdFindDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpDocNo

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdFindDocNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMachineID_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ShowPopUpMachine
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpMachine()
On Error GoTo ErrHandle
   Dim sMachine As String
   
   'frmEMSS_301.gCase = gConstCaseE5
   frmEMSS_301.OwnerOrg = True
   frmEMSS_301.show vbModal
   
   If frmEMSS_301.gConfirm Then
               
      sMachine = frmEMSS_301.gDOH_NO
      MskMachine.Text = sMachine
      Unload frmEMSS_301
      mLock.UnlockUI
      If MskMachine.Enabled Then MskMachine.SetFocus
      SendKeys "{ENTER}"
   End If
   

BEFORE_EXIT:
   Unload frmEMSS_301
   Exit Sub
ErrHandle:
   Unload frmEMSS_301
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachine")
   err.Raise gErrhandler.LastErrNo, "SelectDOH", gErrhandler.LastErrMsg
End Sub


Private Sub cmdORG_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(MskAddress)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox)
On Error GoTo ErrHandle
Dim Frm As frmEMSS815
Dim sOrgCode As String
Set Frm = New frmEMSS815

If mskAd.name = MskAddress.name Then  ' ที่อยู่
   Frm.gAMPHUR_LEVEL = "Y"
Else ' ซ่อมที่
   Frm.gAMPHUR_LEVEL = "N"
End If
Frm.gService_Type = gUser.Org_Level
Frm.gService_Option = gOrgIntType.Internal
Frm.gWITH_IN_ORG_LOGIN = FLAG_N
Frm.gINCLUDE_SUB_ORG = FLAG_Y
Frm.gCase = gConstCaseE8_EMSS803
Frm.gStatus = FLAG_Y
Frm.gSCREEN_ID = "EMSS815"
Frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
Frm.show vbModal
If Not Frm.SelectCancel Then
   sOrgCode = Frm.gOrg_Code
   sOrgCode = sOrgCode & "-" & Frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.tag = Frm.gOrg_ID
   txtDescOrg.Text = Frm.gOrg_Name
   mLock.UnlockUI
   If mskAd.Enabled Then mskAd.SetFocus
End If

Unload Frm

BEFORE_EXIT:
   If Not Frm Is Nothing Then Set Frm = Nothing
   Exit Sub
ErrHandle:
   If Not Frm Is Nothing Then Set Frm = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpDocNo
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpDocNo()
On Error GoTo ErrHandle

Dim sDOC_NO As String
Dim Errcode As Long
Dim FrmPopUp As frmEMSS471s

Set FrmPopUp = New frmEMSS471s
 ' เลขที่
Load FrmPopUp

FrmPopUp.show vbModal
If FrmPopUp.gConfirm Then
   sDOC_NO = FrmPopUp.gDOC_NO
   Unload FrmPopUp
   Call bSetUI(mScreenMode.Mode)
   txtDoc_No.Text = sDOC_NO
   Me.MousePointer = 11
   Screen.MousePointer = 11
   If Not LoadData(Errcode, "S", sDOC_NO) Then GoTo BEFORE_EXIT
   Call Enable_Master(Errcode)
   mLock.UnlockUI
   If txtDoc_No.Enabled Then txtDoc_No.SetFocus
Else
   Unload FrmPopUp
End If



BEFORE_EXIT:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   Exit Sub
ErrHandle:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpDocNo")
   err.Raise gErrhandler.LastErrNo, "ShowPopUpDocNo", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = FORM_TITLE
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
Dim UI As control
   Select Case enScrMode
      Case Enum_ScrMode.Initial
               
         cmdAdd.Visible = True
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSearch.Visible = True
         '         cmdPrint.Visible = True
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False

         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name = txtDoc_No.name Then
                  UI.Locked = False
                  UI.TabStop = True
               Else
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
               End If
            ElseIf TypeOf UI Is CheckBox Then
               UI.Enabled = False
               UI.TabStop = False
               UI.value = 0
            ElseIf TypeOf UI Is MaskEdBox Then
               If UI.name = MskMachine.name Then
                  UI.Enabled = False
                  UI.TabStop = False
                  If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                     UI.Text = gConstMachineFormat9
                  Else ' นอกเงินทุน
                     UI.Text = gConstMachineFormat8
                  End If
                  UI.tag = ""
               ElseIf UI.name = mskDate.name Then
                  UI.Enabled = False
                  UI.TabStop = False
                  UI.Text = gConstMskDate
               ElseIf UI.name = MskAddress.name Then
                  UI.Enabled = False
                  UI.TabStop = False
                  UI.Text = gConstOrgAddressFormat
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdAdd.name Or UI.name = cmdExit.name Or UI.name = cmdSearch.name Then
                  UI.Enabled = cBoolTag(UI.tag)
               ElseIf UI.name = CmdFindDocNo.name Then
                  UI.Enabled = cBoolTag(UI.tag)
               Else
                  UI.Enabled = False
               End If
            ElseIf TypeOf UI Is ComboSelect Then
               UI.Enabled = False
               UI.Text = ""
            End If
         Next
         
      Case Enum_ScrMode.Add
      
         cmdAdd.Enabled = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
'         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name = txtCreater.name Or UI.name = txtCreateDate.name Or _
                  UI.name = txtUpdater.name Or UI.name = txtUpdateDate.name Or _
                  UI.name = txtName.name Or UI.name = txtDescOrg.name Or _
                  UI.name = txtMakeName.name Or UI.name = txtModelName.name Then
                  
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
               Else
                  UI.Locked = False
                  UI.TabStop = True
                  UI.Text = ""
                  UI.tag = ""
               End If
               
            ElseIf TypeOf UI Is CheckBox Then
               UI.Enabled = True
               UI.TabStop = True
               UI.value = 0
            ElseIf TypeOf UI Is MaskEdBox Then
               If UI.name = MskMachine.name Then
                  UI.Enabled = True
                  UI.TabStop = True
                  If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                     UI.Text = gConstMachineFormat9
                  Else ' นอกเงินทุน
                     UI.Text = gConstMachineFormat8
                  End If
                  UI.tag = ""
               ElseIf UI.name = mskDate.name Then
                  UI.Enabled = True
                  UI.TabStop = True
                  UI.Text = gConstMskDate
               ElseIf UI.name = MskAddress.name Then
                  UI.Enabled = True
                  UI.TabStop = True
                  UI.Text = gConstOrgAddressFormat
               End If
               
             ElseIf TypeOf UI Is CommandButton Then
               
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or _
                  UI.name = cmdMachineID.name Or UI.name = cmdDate.name Or UI.name = cmdOrg.name Then
                  
                  UI.Enabled = True
               Else
                  UI.Enabled = False
               End If
            ElseIf TypeOf UI Is ComboSelect Then
               UI.Enabled = True
               UI.Text = ""
            End If
         Next
         
         
      Case Enum_ScrMode.Edit
      
         cmdAdd.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
'         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then

               If UI.name = txtCreater.name Or UI.name = txtCreateDate.name Or _
                  UI.name = txtUpdater.name Or UI.name = txtUpdateDate.name Or _
                  UI.name = txtName.name Or UI.name = txtDescOrg.name Or _
                  UI.name = txtMakeName.name Or UI.name = txtModelName.name Then
                  
                  UI.Locked = True
                  UI.TabStop = False
               Else
                  UI.Locked = False
                  UI.TabStop = True
               End If

            ElseIf TypeOf UI Is CheckBox Then
               UI.Enabled = True
               UI.TabStop = True
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.Enabled = True
               UI.TabStop = True
               
            ElseIf TypeOf UI Is CommandButton Then
               
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or _
                  UI.name = cmdMachineID.name Or UI.name = cmdDate.name Or UI.name = cmdOrg.name Then
                  
                  UI.Enabled = True
               Else
                  UI.Enabled = False
               End If
            ElseIf TypeOf UI Is ComboSelect Then
               UI.Enabled = True
            End If
         Next
         
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function
Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mScreenMode.Mode = Add
   Call bSetUI(mScreenMode.Mode)
   mLock.UnlockUI
   If txtDoc_No.Enabled Then txtDoc_No.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

  Dim blnEdit As Boolean
  Dim Errcode As Long
   
   If mScreenMode.Mode = Edit Then blnEdit = True Else blnEdit = False
      mScreenMode.Mode = Initial
      Call bSetUI(mScreenMode.Mode)
   If blnEdit Then
      txtDoc_No.Text = mEDocNo
      If Not LoadData(Errcode, "E", mEDocNo) Then GoTo BEFORE_EXIT
      Call Enable_Master(Errcode)
   Else
      txtDoc_No.Text = ""
   End If
   mLock.UnlockUI
   If txtDoc_No.Enabled Then txtDoc_No.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mScreenMode.Mode = Edit
   Call bSetUI(mScreenMode.Mode)
   mEDocNo = txtDoc_No.Text
   mLock.UnlockUI
   If txtDoc_No.Enabled Then txtDoc_No.SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim sDocNo As String
Dim Errcode As Long

If Not Validate_Data Then GoTo BEFORE_EXIT
sDocNo = Trim$(txtDoc_No.Text)
If mScreenMode.Mode = Add Then
   If Not Insert_ToDB Then GoTo BEFORE_EXIT
Else
   If Not Update_ToDB Then GoTo BEFORE_EXIT
End If

mScreenMode.Mode = Initial
Call bSetUI(mScreenMode.Mode)

txtDoc_No.Text = sDocNo
If Not LoadData(Errcode, "E", sDocNo) Then GoTo BEFORE_EXIT
Call Enable_Master(Errcode)
mLock.UnlockUI
If txtDoc_No.Enabled Then txtDoc_No.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
Validate_Data = False
Dim sOrgCode As String, sOrgSubCode As String

If Trim$(txtDoc_No.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่บันทึก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If txtDoc_No.Enabled Then txtDoc_No.SetFocus
   GoTo BEFORE_EXIT
End If

If mskDate.Text = gConstMskDate Then
   Call GetResMsg(0, GetMsg(Missing_Data, "วันที่จัดทำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If mskDate.Enabled Then mskDate.SetFocus
   GoTo BEFORE_EXIT
Else
   If Not Validate_Date_MaskEd(mskDate, "วันที่จัดทำ", True) Then
      mLock.UnlockUI
      If mskDate.Enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If Not Validate_MskMachine(MskMachine, True, "หมายเลขเครื่องจักรกล") Then
   mLock.UnlockUI
   If MskMachine.Enabled Then MskMachine.SetFocus
   GoTo BEFORE_EXIT
Else
   If Not GetMachine_No Then
      mLock.UnlockUI
      If MskMachine.Enabled Then MskMachine.SetFocus
      GoTo BEFORE_EXIT
   End If
End If
 
If MskAddress.Text <> gConstOrgAddressFormat Then
   Call SplitOrg_Code(MskAddress.Text, sOrgCode, sOrgSubCode)
   MskAddress.Text = sOrgCode & "-" & sOrgSubCode
End If
If Not Validate_MskOrgAddress(MskAddress, True, "หน่วยงานที่ซ่อม") Then
   mLock.UnlockUI
   If MskAddress.Enabled Then MskAddress.SetFocus
   GoTo BEFORE_EXIT
Else
   If Not GetOrg_ID(MskAddress, "หน่วยงานที่ซ่อม") Then
      mLock.UnlockUI
      If MskAddress.Enabled Then MskAddress.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If Trim$(cboApproveName.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "ผู้อนุมัติ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If cboApproveName.Visible And cboApproveName.Enabled Then cboApproveName.SetFocus
   GoTo BEFORE_EXIT
End If


Validate_Data = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle
Dim i As Integer

sOrgCode = mID$(pData, 1, 3)
sOrgSubCode = mID$(pData, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_Code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_Code, sOrgSubCode)
pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDescOrg.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSASc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSASc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSASc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSASc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSASc, rcode, "PRV_ID")
'แก้ไขเกี่ยวกับ ADDRESS ตัด ADDR1, ADDR/ แต่ไม่ต้องการให้ index เลื่อน
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSASc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSASc, rcode, "STATUS")
pData(10) = SASDGetValue(gSASc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_Code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
txtDescOrg.Text = pData(1)
'If mskAd.Name = MskAddress.Name Then
'   If Trim$(pData(4)) <> "P" And Trim$(pData(4)) <> "R" Then
'      Call GetResMsg(0, "หน่วยงานที่เลือกไม่สามารถซ่อมได้", , vbCritical, MSG_TITLE_CRITICAL)
'   End If
'End If

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function



Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   CmdFindDocNo.tag = "SEARCH"
   
   Call InitForm_Style(Me)
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      MskMachine.Mask = gConstMachineMask9
   Else ' นอกเงินทุน
      MskMachine.Mask = gConstMachineMask8
   End If
   
   mScreenMode.Mode = Initial
   Call InitForm_Style(Me, True, True, True)
   Call bSetUI(mScreenMode.Mode)
   cboApproveName.Clone = gCboOfficer
   cboApproveName.LockLevel = cbsOffice
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

If Not mLock Is Nothing Then Set mLock = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub MskAddress_Change()
On Error GoTo ErrHandle

txtDescOrg.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub MskAddress_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskAddress)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
If KeyCode = vbKeyReturn Then
   If MskAddress.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddress, "หน่วยงานที่ซ่อม") Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskMachine_Change()
On Error GoTo ErrHandle

txtName.Text = "": txtMakeName.Text = "": txtModelName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskMachine_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskMachine_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskMachine)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskMachine_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskMachine_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
 Dim sFormat As String
 If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
    sFormat = gConstMachineFormat9
 Else 'นอกเงินทุน
    sFormat = gConstMachineFormat8
 End If
   
   
If KeyCode = vbKeyReturn Then
   If MskMachine.Text <> sFormat Then
      If Not Validate_MskMachine(MskMachine, True, "หมายเลขเครื่องจักรกล") Then
         GoTo BEFORE_EXIT
      Else
         If Not GetMachine_No Then GoTo BEFORE_EXIT
      End If
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskMachine_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetMachine_No() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(7) As String
Dim sDoh_No As String
Dim sYear As String
Dim sMsgThai As String
Dim mServiceName As String
GetMachine_No = False
sMsgThai = "ไม่สามารถเลือกเครื่องจักรกลนี้ได้ เนื่องจาก"

sDoh_No = Trim$(Replace(MskMachine.Text, "-", ""))

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "3") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DOH_NO", sDoh_No) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT

mServiceName = "E4_GetRepairReqEquip"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   txtName.Text = "": txtMakeName.Text = "": txtModelName.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & " หมายเลขเครื่องจักรกลในหน่วยงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_INVALID_PRECONDITION Or val(sData) = RET_DUPLICATE_DATA Then
   sMsgThai = sMsgThai & vbNewLine & gSASc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, sMsgThai, , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "DOH_ID")
pData(1) = SASDGetValue(gSASc, rcode, "DOH_NAME")
pData(2) = SASDGetValue(gSASc, rcode, "EQ_MAKE_NAME")
pData(3) = SASDGetValue(gSASc, rcode, "EQ_MODEL_NAME")
pData(4) = SASDGetValue(gSASc, rcode, "ENGINE_NUM")
pData(5) = SASDGetValue(gSASc, rcode, "CHASSIS_NUM")
pData(6) = SASDGetValue(gSASc, rcode, "ORG_CODE_OWNER") & "-" & SASDGetValue(gSASc, rcode, "ORG_SUBCODE_OWNER")
pData(7) = SASDGetValue(gSASc, rcode, "OWNER_ORG_ID")

MskMachine.tag = Trim$(pData(0))
txtName.Text = pData(1)
txtMakeName.Text = pData(2)
txtModelName.Text = pData(3)

GetMachine_No = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetMachine_No")
   err.Raise gErrhandler.LastErrNo, "GetMachine_No", gErrhandler.LastErrMsg
End Function

Private Sub txtDoc_No_Change()
On Error GoTo ErrHandle

If mScreenMode.Mode = Initial Then
   Call bSetUI(mScreenMode.Mode)
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_No_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtDoc_No)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_No_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_No_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim sCode As String
Dim Errcode As Long

If KeyCode = vbKeyReturn Then

   If Not CheckKeyDown_Permission(CmdFindDocNo.tag, KeyCode) Then
      GoTo BEFORE_EXIT
   End If

   If mScreenMode.Mode = Initial Then
      If Trim$(txtDoc_No.Text) = "" Then
         'SendKeys "{TAB}"
      Else
         Call bSetUI(mScreenMode.Mode)
         sCode = Trim$(txtDoc_No.Text)
         If Not LoadData(Errcode, "E", sCode) Then GoTo BEFORE_EXIT
            Call Enable_Master(Errcode)
            mLock.UnlockUI
            If txtDoc_No.Enabled Then txtDoc_No.SetFocus
      End If
   Else
      'SendKeys "{TAB}"
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_No_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Enable_Master(ByVal Errcode As Long)
On Error GoTo ErrHandle

If Errcode = ERR_CODE_NO_DATA Or Errcode = RET_DATA_NOT_FOUND Then
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
      cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
      cmdEdit.Visible = False
      cmdDelete.Visible = False
      cmdSearch.Visible = True
      cmdAdd.Visible = True
Else
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdAdd.Visible = True
      cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
      cmdEdit.Visible = True
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
      cmdDelete.Visible = True
      cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
      cmdSearch.Visible = True
      
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Enable_Master")
   err.Raise gErrhandler.LastErrNo, "Enable_Master", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(ByRef Errcode As Long, ByVal sServiceType As String, sCode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim mServiceName As String
Dim i As Long
LoadData = False

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", sServiceType) Then GoTo BEFORE_EXIT
'If sServiceType = "S" Then
'   If Not SASDAddVar(gSASc, pSASD, "REPAIR_PERM_ID", sCode) Then GoTo BEFORE_EXIT
'Else
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
'End If

mServiceName = "E4_GetRepairPerm"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   LoadData = True
   Errcode = ERR_CODE_NO_DATA
   Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่บันทึก"), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If


txtDoc_No.tag = SASDGetValue(gSASc, rcode, "REPAIR_PERM_ID")
mskDate.Text = ThaiDate(SASDGetValue(gSASc, rcode, "DOC_DATE"), True)
MskMachine.Text = Format_Machine(SASDGetValue(gSASc, rcode, "DOH_NO"), True)
MskMachine.tag = SASDGetValue(gSASc, rcode, "DOH_ID")
txtName.Text = SASDGetValue(gSASc, rcode, "DOH_NAME")
txtMakeName.Text = SASDGetValue(gSASc, rcode, "EQ_MAKE_NAME")
txtModelName.Text = SASDGetValue(gSASc, rcode, "EQ_MODEL_NAME")
MskAddress.Text = Format_OrgAddress(SASDGetValue(gSASc, rcode, "REPAIR_ORG_CODE_SCODE"), True)
MskAddress.tag = SASDGetValue(gSASc, rcode, "ORG_ID_REPAIR")
txtDescOrg.Text = SASDGetValue(gSASc, rcode, "REPAIR_ORG_NAME")
cboApproveName.Text = SASDGetValue(gSASc, rcode, "APPROVE_NAME")
txtRemark.Text = SASDGetValue(gSASc, rcode, "REMARK")

If Trim$(SASDGetValue(gSASc, rcode, "DOC_STATUS")) = gConstREPAIR_DOC_STATUS_CLOSE Then
   ChkStatus.value = CHK_TRUE
Else
   ChkStatus.value = CHK_FALSE
End If

txtCreater.Text = SASDGetValue(gSASc, rcode, "CREATE_USER")
txtCreateDate.Text = ThaiDate(SASDGetValue(gSASc, rcode, "CREATE_DATETIME"))
txtUpdater.Text = SASDGetValue(gSASc, rcode, "UPDATE_USER")
txtUpdateDate.Text = ThaiDate(SASDGetValue(gSASc, rcode, "UPDATE_DATETIME"))

LoadData = True


BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Function Insert_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String, sDataThai As String
Dim in_ORG_ID As String, in_DOC_NO As String
Dim in_DOC_DATE As String, in_DOH_ID As String
Dim in_ORG_ID_REPAIR As String, in_APPROVE_NAME As String
Dim in_REMARK As String, in_DOC_STATUS As String
Dim mServiceName As String
Insert_ToDB = False


in_ORG_ID = gUser.ORG_ID
in_DOC_NO = Trim$(txtDoc_No.Text)
in_DOC_DATE = DateDMY2YMD(Trim$(mskDate.Text))
in_DOH_ID = Trim$(MskMachine.tag)
in_ORG_ID_REPAIR = Trim$(MskAddress.tag)
in_APPROVE_NAME = Trim$(cboApproveName.Text)
in_REMARK = Trim$(txtRemark.Text)
If ChkStatus.value = CHK_TRUE Then in_DOC_STATUS = gConstREPAIR_DOC_STATUS_CLOSE Else in_DOC_STATUS = gConstREPAIR_DOC_STATUS_OTHER_ORG
pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", in_ORG_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", in_DOC_DATE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DOH_ID", in_DOH_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID_REPAIR", in_ORG_ID_REPAIR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "APPROVE_NAME", in_APPROVE_NAME) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DOC_STATUS", in_DOC_STATUS) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "REMARK", in_REMARK) Then GoTo BEFORE_EXIT

mServiceName = "E4_InsRepairPerm"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Add_Data_Fail), mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_INVALID_PRECONDITION Or val(sData) = RET_DUPLICATE_DATA Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   sDataThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Add_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Insert_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Update_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String, sDataThai As String
Dim in_ORG_ID As String, in_DOC_NO As String
Dim in_DOC_DATE As String, in_DOH_ID As String
Dim in_ORG_ID_REPAIR As String, in_APPROVE_NAME As String
Dim in_REMARK As String, in_DOC_STATUS As String
Dim in_REPAIR_PERM_ID As String
Dim mServiceName As String
Update_ToDB = False


in_REPAIR_PERM_ID = Trim$(txtDoc_No.tag)
in_ORG_ID = gUser.ORG_ID
in_DOC_NO = Trim$(txtDoc_No.Text)
in_DOC_DATE = DateDMY2YMD(Trim$(mskDate.Text))
in_DOH_ID = Trim$(MskMachine.tag)
in_ORG_ID_REPAIR = Trim$(MskAddress.tag)
in_APPROVE_NAME = Trim$(cboApproveName.Text)
in_REMARK = Trim$(txtRemark.Text)
If ChkStatus.value = CHK_TRUE Then in_DOC_STATUS = gConstREPAIR_DOC_STATUS_CLOSE Else in_DOC_STATUS = gConstREPAIR_DOC_STATUS_OTHER_ORG

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "REPAIR_PERM_ID", in_REPAIR_PERM_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", in_ORG_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", in_DOC_DATE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DOH_ID", in_DOH_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID_REPAIR", in_ORG_ID_REPAIR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "APPROVE_NAME", in_APPROVE_NAME) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DOC_STATUS", in_DOC_STATUS) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "REMARK", in_REMARK) Then GoTo BEFORE_EXIT

mServiceName = "E4_UpdRepairPerm"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(edit_Data_Fail), mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_INVALID_PRECONDITION Or val(sData) = RET_DUPLICATE_DATA Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   sDataThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(edit_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(edit_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Update_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Update_ToDB")
   err.Raise gErrhandler.LastErrNo, "Update_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Delete_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sREPAIR_PERM_ID As String
Dim sMsgThai As String
Dim sDataThai As String

Dim mServiceName As String
Delete_ToDB = False

sREPAIR_PERM_ID = Trim$(txtDoc_No.tag)

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "REPAIR_PERM_ID", sREPAIR_PERM_ID) Then GoTo BEFORE_EXIT

mServiceName = "E4_DelRepairPerm"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Delete_Data_Fail), mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DUPLICATE_DATA Or val(sData) = RET_INVALID_PRECONDITION Then
   sData = gSASc.SASDGetValue(rcode, RET_MSG)
   sMsgThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(Delete_Data_Fail, vbNewLine & sMsgThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Delete_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function
