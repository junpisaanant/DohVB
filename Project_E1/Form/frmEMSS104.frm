VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS104 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   -180
   ClientTop       =   2100
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   Begin VB.Frame frmOptionLock 
      BackColor       =   &H00E8EFE0&
      BorderStyle     =   0  'None
      Height          =   900
      Left            =   7560
      TabIndex        =   41
      Top             =   120
      Width           =   3120
      Begin VB.OptionButton optUnlock 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ยกเลิกการ Lock เครื่องจักรกล"
         Height          =   360
         Left            =   120
         TabIndex        =   42
         Top             =   480
         Width           =   3450
      End
      Begin VB.OptionButton optLock 
         BackColor       =   &H00E8EFE0&
         Caption         =   "Lock เครื่องจักรกล"
         Height          =   360
         Left            =   120
         TabIndex        =   43
         Top             =   120
         Value           =   -1  'True
         Width           =   2610
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   11
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   7
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   8
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   4680
      TabIndex        =   31
      Top             =   7260
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   10
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   12
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   2760
      TabIndex        =   9
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   13
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   435
         Left            =   60
         TabIndex        =   32
         Top             =   6300
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6420
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9600
            TabIndex        =   36
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   40
            Top             =   60
            Width           =   555
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   39
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label35 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   38
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   37
            Top             =   60
            Width           =   735
         End
      End
      Begin VB.Frame Frame 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "เอกสาร"
         Height          =   1560
         Left            =   780
         TabIndex        =   19
         Top             =   135
         Width           =   10320
         Begin VB.ComboBox cboReason 
            Height          =   315
            Left            =   1725
            TabIndex        =   45
            Top             =   900
            Width           =   2415
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   6270
            Style           =   1  'Graphical
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   180
            Width           =   315
         End
         Begin VB.CommandButton cmdDoh_no 
            Caption         =   "..."
            Height          =   300
            Left            =   3825
            Style           =   1  'Graphical
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   540
            Width           =   315
         End
         Begin VB.CommandButton cmdDoc_no 
            Caption         =   "..."
            Height          =   300
            Left            =   3825
            Style           =   1  'Graphical
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   180
            Width           =   315
         End
         Begin EMS.SmartTextBox txtDoc_no 
            Height          =   315
            Left            =   1725
            TabIndex        =   0
            Top             =   180
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Left            =   5070
            TabIndex        =   2
            Top             =   180
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDoh_id 
            Height          =   300
            Left            =   1725
            TabIndex        =   4
            Top             =   540
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1725
            TabIndex        =   6
            Top             =   1245
            Width           =   7815
            _ExtentX        =   13785
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            FixLength       =   -1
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
         Begin VB.Label lblReason 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สาเหตุ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1185
            TabIndex        =   44
            Top             =   900
            Width           =   450
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   990
            TabIndex        =   23
            Top             =   1260
            Width           =   675
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   4470
            TabIndex        =   22
            Top             =   180
            Width           =   555
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่หนังสืออนุมัติ"
            ForeColor       =   &H000000FF&
            Height          =   255
            Left            =   360
            TabIndex        =   21
            Top             =   180
            Width           =   1275
         End
         Begin VB.Label Label41 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   15
            TabIndex        =   20
            Top             =   540
            Width           =   1620
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดเครื่องจักร"
         Height          =   2145
         Left            =   780
         TabIndex        =   14
         Top             =   2250
         Width           =   9960
         Begin EMS.SmartTextBox txtType_id 
            Height          =   315
            Left            =   1800
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   390
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtType_name 
            Height          =   315
            Left            =   2550
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   390
            Width           =   7140
            _ExtentX        =   12594
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtMake_id 
            Height          =   315
            Left            =   1800
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   750
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtMake_name 
            Height          =   315
            Left            =   2550
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   750
            Width           =   7140
            _ExtentX        =   12594
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtCap_id 
            Height          =   315
            Left            =   1800
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   1110
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtCap_name 
            Height          =   315
            Left            =   2550
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   1110
            Width           =   7140
            _ExtentX        =   12594
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtReg 
            Height          =   315
            Left            =   1800
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   1485
            Width           =   2310
            _ExtentX        =   4075
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "สมรรถนะเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   90
            TabIndex        =   18
            Top             =   1110
            Width           =   1650
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเลขทะเบียน"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   345
            TabIndex        =   17
            Top             =   1470
            Width           =   1395
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยี่ห้อเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   510
            TabIndex        =   16
            Top             =   750
            Width           =   1230
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   555
            TabIndex        =   15
            Top             =   390
            Width           =   1185
         End
      End
   End
End
Attribute VB_Name = "frmEMSS104"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS104"
Private Const SCREEN_ID = "EMSS104"
Private Const TITLE_NAME = "การ Lock/ ยกเลิกการ Lock เครื่องจักรกล"
Private mSCREEN_NO As String

Private msForm As String
Private msDoh_id As String
Private iMode As Enum_ScrMode
Private Lock_id As String
Private BUDGET_EQUIP_TYPE As String
Private mCheckDoc_id As String
Private Org_ID As String
Private Org_Center As String
Private Org_Level As String
Private Org_Task As String
Private mCArray As CgrdArray

Private Const CONST_COL_COUNT = 2

Private Enum COL
   Lock_Reason_Code = 0
   Lock_Reason_Name
   Lock_Reason_status
End Enum

Private Sub cmdDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdDate_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDOH_NO_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS128
   If Not mLock.LockUI Then
      Exit Sub
   End If

   msForm = SCREEN_ID
   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS128
   frm.lSERVICE_OPTION = "R"
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      If Trim$(frm.doh_no) = "" Then
         Unload frm
         GoTo BEFORE_EXIT
      End If
      mskDoh_id.Text = frm.doh_no
      If Not LoadDataDoh Then
         Call ClearAllData2
      End If
   End If
   mLock.UnlockUI
   If mskDoh_id.enabled Then mskDoh_id.SetFocus
   Unload frm
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoh_no_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDoc_NO_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not MyCmdDoc_noClick Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoc_no_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function MyCmdDoc_noClick() As Boolean
On Error GoTo ErrHandle
Dim frm As frmEMSS133

   Set frm = New frmEMSS133
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      If Trim$(frm.gDoc_id) = "" Then
         Unload frm
         GoTo BEFORE_EXIT
      End If
      txtDoc_no.Text = frm.gDoc_id
      If Not LoadData Then
         iMode = Initial
         Call ClearAllData
      Else
         iMode = Ready
      End If
   End If
   mLock.UnlockUI
   If txtDoc_no.enabled Then txtDoc_no.SetFocus
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Unload frm
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyCmdDoc_noClick")
   Err.Raise gErrhandler.LastErrNo, "MyCmdDoc_noClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not cmdSaveClick Then GoTo BEFORE_EXIT
   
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
Private Function cmdSaveClick() As Boolean
On Error GoTo ErrHandle

   cmdSaveClick = False

   If Not ValidateData Then GoTo BEFORE_EXIT
   If iMode = Add Then
      If Not InsertData Then mLock.UnlockUI: If cmdSave.enabled Then cmdSave.SetFocus: GoTo BEFORE_EXIT
      iMode = Ready
   End If
   If iMode = edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
      iMode = Ready
      mCheckDoc_id = ""
   End If

   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   If Not LoadData Then iMode = Initial: GoTo BEFORE_EXIT
   mLock.UnlockUI
   If txtDoc_no.enabled Then txtDoc_no.SetFocus
   
   cmdSaveClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveClick")
   Err.Raise gErrhandler.LastErrNo, "cmdSaveClick", gErrhandler.LastErrMsg
End Function
Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not MyCmdDoc_noClick Then GoTo BEFORE_EXIT
   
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

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   
   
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

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Set mCArray = New CgrdArray
   
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdSearch.tag = "SEARCH"
   cmdDoc_no.tag = "SEARCH"
   
   Call InitForm_Style(Me, True, True, True)
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      mskDoh_id.Mask = gConstMachineMask9
   Else ' นอกเงินทุน
      mskDoh_id.Mask = gConstMachineMask8
   End If
   'BUDGET_EQUIP_TYPE = gBudgetEquipType.NonGov_Code
   BUDGET_EQUIP_TYPE = gSelectBudget
   Org_ID = gUser.Org_ID
   Org_Center = gUser.Org_Center
   Org_Level = gUser.Org_Level
   Org_Task = gUser.Org_Task
   cmdDate.Picture = LoadResPicture("CALENDAR", 0) 'ใส่รูปให้ปฏิทิน
   
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   cmdDelete.Visible = False
   
   Call LoadDataReason
   
   optLock.Font.Bold = True
   optUnlock.Font.Bold = False
   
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
Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub
Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = Add
   Call ClearField
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   mCheckDoc_id = ""
    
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

   If iMode = Add Then
      Call ClearField
      iMode = Initial
   ElseIf iMode = edit Then
      txtDoc_no.Text = mCheckDoc_id
      mCheckDoc_id = ""
      If Not LoadData Then iMode = Initial: GoTo BEFORE_EXIT
      iMode = Ready
   Else
      iMode = Ready
   End If
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   mLock.UnlockUI
   If txtDoc_no.enabled Then txtDoc_no.SetFocus
   cmdDelete.Visible = False
   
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

   mCheckDoc_id = Trim$(txtDoc_no.Text)
   iMode = edit
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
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
Public Sub Show_dataLock()
On Error GoTo ErrHandle

   msForm = ""
   msDoh_id = frmEMSS128.sDOH_ID
   mskDoh_id.Mask = ""
   mskDoh_id.Text = ""
   If Len(msDoh_id) > 16 Then
       mskDoh_id.Mask = Format(mskDoh_id.Text, "##-#####-####-##-#")
   Else
      mskDoh_id.Mask = Format(mskDoh_id.Text, "##-#####-####-##")
   End If
   mskDoh_id.Text = msDoh_id
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Show_dataLock")
   Err.Raise gErrhandler.LastErrNo, "Show_dataLock", gErrhandler.LastErrMsg
End Sub
Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control

   Select Case p_iActMode
      Case Initial
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               'If obj.Name <> txtRemark.Name Then
                  'obj.Enabled = True
               'End If
               'txtRemark.Locked = True
            End If
            If TypeOf obj Is OptionButton Then
               'obj.Enabled = False
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = False
               If obj.Name = mskDate.Name Then
                  obj.Text = gConstMskDate
               ElseIf obj.Name = mskDoh_id.Name Then
                  If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                     obj.Text = gConstMachineFormat9
                  Else ' นอกเงินทุน
                     obj.Text = gConstMachineFormat8
                  End If
                  obj.tag = ""
               End If
            End If
         Next obj
         txtRemark.Locked = True
         txtDoc_no.enabled = True
         cmdDoc_no.enabled = cBoolTag(cmdDoc_no.tag)
         cmdDoh_no.enabled = False
         cmdDate.enabled = False
         optLock.value = True
         frmOptionLock.enabled = False
         cboReason.enabled = False
      Case Add
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = True
            End If
            If TypeOf obj Is OptionButton Then
               'obj.Enabled = True
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = True
               If obj.Name = mskDate.Name Then
                  obj.Text = gConstMskDate
               ElseIf obj.Name = mskDoh_id.Name Then
                  If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                     obj.Text = gConstMachineFormat9
                  Else ' นอกเงินทุน
                     obj.Text = gConstMachineFormat8
                  End If
                  obj.tag = ""
               End If
            End If
         Next obj
         txtRemark.Locked = False
         cmdDoh_no.enabled = True
         cmdDate.enabled = True
         cmdDoc_no.enabled = False
         optLock.value = True
         frmOptionLock.enabled = True
         If txtDoc_no.enabled And txtDoc_no.Visible Then
            mLock.UnlockUI
            If txtDoc_no.enabled Then txtDoc_no.SetFocus
         End If
         cboReason.enabled = True
      Case edit
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = True
            End If
            If TypeOf obj Is OptionButton Then
               'obj.Enabled = True
            End If
            If TypeOf obj Is MaskEdBox Then
               If obj.Name = mskDate.Name Then
                  obj.enabled = True
               Else
                  obj.enabled = False
               End If
            End If
         Next obj
         txtRemark.Locked = False
         txtDoc_no.enabled = True
         cmdDoc_no.enabled = False
         cmdDoh_no.enabled = False
         cmdDate.enabled = True
         frmOptionLock.enabled = False
         cboReason.enabled = True
      Case Ready
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.Name <> txtRemark.Name Then
                  obj.enabled = True
               End If
            End If
            If TypeOf obj Is OptionButton Then
               'obj.Enabled = False
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = False
            End If
         Next obj
         txtRemark.Locked = True
         txtDoc_no.enabled = True
         cmdDoc_no.enabled = cBoolTag(cmdDoc_no.tag)
         cmdDoh_no.enabled = False
         cmdDate.enabled = False
         frmOptionLock.enabled = False
         cboReason.enabled = False
   End Select
   Frame2.enabled = False
   Frame6.enabled = False
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub
   
Property Get sForm() As String
   sForm = msForm
End Property

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set frmEMSS104 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDate)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "mskDate_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub MskDoh_id_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearAllData2
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskDoh_id_GotFocus()
On Error GoTo ErrHandle

   
   Call SetHighLightMaskEdBox(mskDoh_id)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_id_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "mskDoh_id_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub MskDoh_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode <> Add Then
      GoTo BEFORE_EXIT
   End If
   If KeyCode = 13 Then
      If Not GetDataintoMskDoh_id Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function GetDataintoMskDoh_id() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String

   GetDataintoMskDoh_id = False
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
   End If
   
   If mskDoh_id.Text = sFormat Then
      Call ClearAllData2
      mLock.UnlockUI
      If mskDoh_id.enabled Then mskDoh_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateData_Doh Then GoTo BEFORE_EXIT
   If Not LoadDataDoh Then
      Call ClearAllData2
      mLock.UnlockUI
      If mskDoh_id.enabled Then mskDoh_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   GetDataintoMskDoh_id = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataintoMskDoh_id")
   Err.Raise gErrhandler.LastErrNo, "GetDataintoMskDoh_id", gErrhandler.LastErrMsg
End Function

Private Sub optLock_Click()
On Error GoTo ErrHandle
    
    optLock.Font.Bold = True
    optUnlock.Font.Bold = False
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optLock_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optUnlock_Click()
On Error GoTo ErrHandle
       
    optLock.Font.Bold = False
    optUnlock.Font.Bold = True
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optUnlock_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_NO_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Or iMode = edit Then
      GoTo BEFORE_EXIT
   End If
   
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call ClearAllData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_NO_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Then
      GoTo BEFORE_EXIT
   End If
   If KeyCode = 13 Then
      If Trim$(txtDoc_no.Text) = "" Then
         iMode = Initial
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
         Call ClearAllData
         GoTo BEFORE_EXIT
      End If
      If Not CheckKeyDown_Permission(cmdDoc_no.tag, KeyCode) Then GoTo BEFORE_EXIT
      If Not LoadData Then
         iMode = Initial
         Call ClearAllData
      Else
         iMode = Ready
      End If
      mLock.UnlockUI
      If txtDoc_no.enabled Then txtDoc_no.SetFocus
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRemark_Click()
On Error GoTo ErrHandle
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_Click")
   Err.Raise gErrhandler.LastErrNo, "txtRemark_Click", gErrhandler.LastErrMsg
End Sub

Private Sub txtDoc_no_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtDoc_no)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtDoc_no_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Function LoadDataReason() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT) As String
   Dim i As Long
   
   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_LockReasonCode As String
   Dim out_LockReasonName As String
   Dim out_LockReasonStatus As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_LockReasonCode As Long
   Dim lng_LockReasonName As Long
   Dim lng_LockReasonStatus As Long
   Dim blnEOF As Boolean
   
   LoadDataReason = False

   Call mCArray.init(CONST_COL_COUNT)
   mCArray.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "E1_LstLockReason", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   out_LockReasonCode = SASDGetValue(gSaSc, rcode, "LOCK_REASON_CODE")
   out_LockReasonName = SASDGetValue(gSaSc, rcode, "LOCK_REASON_NAME")
   out_LockReasonStatus = SASDGetValue(gSaSc, rcode, "STATUS")
   RowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   lng_LockReasonCode = 1
   lng_LockReasonName = 1
   lng_LockReasonStatus = 1
   For i = 0 To RowCount - 1
      pData(COL.Lock_Reason_Code) = Trim$(GetParam(out_LockReasonCode, lng_LockReasonCode, blnEOF))
      pData(COL.Lock_Reason_Name) = Trim$(GetParam(out_LockReasonName, lng_LockReasonName, blnEOF))
      pData(COL.Lock_Reason_status) = Trim$(GetParam(out_LockReasonStatus, lng_LockReasonStatus, blnEOF))
      mCArray.Add pData
      If pData(COL.Lock_Reason_status) = "Y" Then Call cboReason.AddItem(pData(COL.Lock_Reason_Name), i)
   Next i

   LoadDataReason = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sType As String
Dim aData(1) As String
LoadData = False
   
   sID = Trim$(txtDoc_no.Text)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_GetLock", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSaSc, rcode, , , , Label1.Caption) Then GoTo BEFORE_EXIT

   'Output Data

   Lock_id = ""
   Lock_id = gSaSc.SASDGetValue(rcode, "LOCK_ID")
   mskDoh_id.Text = Format_Machine(gSaSc.SASDGetValue(rcode, "DOH_NO"))
   mskDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "DOC_DATE"))
   If gSaSc.SASDGetValue(rcode, "LOCK_STATUS") = "L" Then
      optLock.value = True
      Call optLock_Click
   ElseIf gSaSc.SASDGetValue(rcode, "LOCK_STATUS") = "U" Then
      optUnlock.value = True
      Call optUnlock_Click
   End If
   Call ConvertCodeToName(gSaSc.SASDGetValue(rcode, "LOCK_REASON_CODE"))
   'cboReason.Text =
   txtRemark.Text = gSaSc.SASDGetValue(rcode, "REMARK")
   txtType_id.Text = gSaSc.SASDGetValue(rcode, "EQ_TYPE_CODE")
   txtType_name.Text = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   txtMake_id.Text = gSaSc.SASDGetValue(rcode, "EQ_MAKE_CODE")
   txtMake_name.Text = gSaSc.SASDGetValue(rcode, "EQ_MAKE_NAME")
   txtCap_id.Text = gSaSc.SASDGetValue(rcode, "EQ_CAP_CODE")
   txtCap_name.Text = gSaSc.SASDGetValue(rcode, "EQ_CAP_NAME")
   txtReg.Text = gSaSc.SASDGetValue(rcode, "LICENSE_NUM")
   txtCreateUser.Text = gSaSc.SASDGetValue(rcode, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(gSaSc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = gSaSc.SASDGetValue(rcode, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(gSaSc.SASDGetValue(rcode, "UPDATE_DATETIME"))

   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Sub ConvertCodeToName(Code As String)
On Error GoTo ErrHandle
   Dim i As Long
   
   For i = 0 To mCArray.ItemCount - 1
      If Code = mCArray(i + 1, COL.Lock_Reason_Code) Then
         cboReason.Text = mCArray(i + 1, COL.Lock_Reason_Name)
      End If
   Next
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ConvertCodeToName")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub ClearAllData()
On Error GoTo ErrHandle
Dim obj As control
   
      For Each obj In Me
         If (TypeOf obj Is SmartTextBox) Then
            If obj.Name <> txtDoc_no.Name Then
               obj.Text = ""
            End If
         End If
         If (TypeOf obj Is ComboBox) Then
            obj.Text = ""
         End If
         If TypeOf obj Is MaskEdBox Then
            If obj.Name = mskDate.Name Then
               obj.Text = "__/__/____"
            ElseIf obj.Name = mskDoh_id.Name Then
               If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                  obj.Text = gConstMachineFormat9
               Else ' นอกเงินทุน
                  obj.Text = gConstMachineFormat8
               End If
            End If
         End If
      Next obj
      Lock_id = ""
      mLock.UnlockUI
      If txtDoc_no.enabled Then txtDoc_no.SetFocus
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAllData")
   Err.Raise gErrhandler.LastErrNo, "ClearAllData", gErrhandler.LastErrMsg
End Sub
Private Sub ClearAllData2()
On Error GoTo ErrHandle
Dim obj As control
   
      For Each obj In Me
         If (TypeOf obj Is SmartTextBox) Then
            If obj.Name <> txtDoc_no.Name Then
               obj.Text = ""
            End If
         End If
      Next obj
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAllData2")
   Err.Raise gErrhandler.LastErrNo, "ClearAllData2", gErrhandler.LastErrMsg
End Sub
Private Function LoadDataDoh() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sDOH_ID As String
Dim aData(1) As String
LoadDataDoh = False

   sDOH_ID = Format_Machine(mskDoh_id, False)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", sDOH_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "R") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT

'   rcode = gSASc.CallService("E1_GetEquipNum", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetEquipNum" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetEquipNum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSaSc, rcode, , , , Label41.Caption) Then GoTo BEFORE_EXIT

   'Output Data
   
   If optLock.value = True And iMode = Add Then
      If gSaSc.SASDGetValue(rcode, "EQ_STATUS") <> gEqStatus.Idle Then
         Call GetResMsg(0, "ข้อมูลเครื่องจักรกล ไม่อยู่ในสถานะ" & gEqStatus.IdleName & " โปรดระบุใหม่", , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   If optUnlock.value = True And iMode = Add Then
      If gSaSc.SASDGetValue(rcode, "EQ_STATUS") <> gEqStatus.Lock Then
         Call GetResMsg(0, "ข้อมูลเครื่องจักรกล ไม่อยู่ในสถานะ " & gEqStatus.LockName & " โปรดระบุใหม่" _
                        , "เครื่องจักรกลไม่ได้อยู่ในสถานะ " & gEqStatus.LockName & " จึงจะทำการ" & optUnlock.Caption & "ไม่ได้" _
                        , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   txtType_id.Text = gSaSc.SASDGetValue(rcode, "EQ_TYPE_CODE")
   txtType_name.Text = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   txtMake_id.Text = gSaSc.SASDGetValue(rcode, "EQ_MAKE_CODE")
   txtMake_name.Text = gSaSc.SASDGetValue(rcode, "EQ_MAKE_NAME")
   txtCap_id.Text = gSaSc.SASDGetValue(rcode, "EQ_CAP_CODE")
   txtCap_name.Text = gSaSc.SASDGetValue(rcode, "EQ_CAP_NAME")
   txtReg.Text = gSaSc.SASDGetValue(rcode, "LICENSE_NUM")
   txtCreateUser.Text = gSaSc.SASDGetValue(rcode, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(gSaSc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = gSaSc.SASDGetValue(rcode, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(gSaSc.SASDGetValue(rcode, "UPDATE_DATETIME"))

   LoadDataDoh = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataDoh")
   Err.Raise gErrhandler.LastErrNo, "LoadDataDoh", gErrhandler.LastErrMsg
End Function
Private Function ValidateData_Doh() As Boolean
On Error GoTo ErrHandle

   ValidateData_Doh = False
   
   If Not Validate_MskMachine(mskDoh_id, True, Label41.Caption) Then
      mLock.UnlockUI
      If mskDoh_id.enabled Then mskDoh_id.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   ValidateData_Doh = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Doh")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_Doh", gErrhandler.LastErrMsg
End Function
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If optLock = True Then
      Call optLock_Click
   ElseIf optUnlock = False Then
      Call optUnlock_Click
   End If
   
   
   If Trim$(txtDoc_no.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label1.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDoc_no.enabled Then txtDoc_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   

   If Not Validate_Date(mskDate.Text, True, , Label2.Caption) Then
      mLock.UnlockUI
      If mskDate.enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_MskMachine(mskDoh_id, True, Label41.Caption) Then
      mLock.UnlockUI
      If mskDoh_id.enabled Then mskDoh_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If iMode <> edit Then
      If Not LoadDataDoh Then mLock.UnlockUI: If mskDoh_id.enabled Then mskDoh_id.SetFocus:   GoTo BEFORE_EXIT
   End If
      
   If cboReason.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblReason.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboReason.enabled Then cboReason.SetFocus
      GoTo BEFORE_EXIT
   End If

   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
          obj.Text = ""
      End If
      
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = mskDate.Name Then
            obj.Text = "__/__/____"
         ElseIf obj.Name = mskDoh_id.Name Then
            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
               obj.Text = gConstMachineFormat9
            Else ' นอกเงินทุน
               obj.Text = gConstMachineFormat8
            End If
            obj.tag = ""
         End If
      End If
      
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
   Next obj
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sDOC_NO As String
Dim sDOC_DATE As String
Dim sDoh_No As String
Dim sRemark As String
Dim sStatus As String
Dim sReasonCode As String
Dim pMsgDetail  As String
Dim pMsg As String
Dim pCode As String

   InsertData = False
      
   sDOC_NO = Trim$(txtDoc_no.Text)
   sDOC_DATE = DateDMY2YMD(mskDate.Text)
   sDoh_No = Format_Machine(Trim$(mskDoh_id.Text), False)
   If optLock.value = True Then
      sStatus = "L"
   ElseIf optUnlock.value = True Then
      sStatus = "U"
   End If
   
   sReasonCode = mCArray(GetListIndexByText(cboReason) + 1, COL.Lock_Reason_Code)

   
   sRemark = Trim$(txtRemark.Text)
   
   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", sDOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", sDoh_No) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LOCK_STATUS", sStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LOCK_REASON_CODE", sReasonCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_InsLock", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   pCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSaSc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   
   If pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "DOC_NO") > 0 Then
         If txtDoc_no.enabled Then txtDoc_no.SetFocus
      End If
      If InStr(pMsg, "DOC_DATE") > 0 Then
         If mskDate.enabled Then mskDate.SetFocus
      End If
      If InStr(pMsg, "DOH_NO") > 0 Then
         If mskDoh_id.enabled Then mskDoh_id.SetFocus
      End If
      If InStr(pMsg, "LOCK_REASON") > 0 Then
         If txtRemark.enabled Then txtRemark.SetFocus
      End If
   End If
   
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
'   If pCode <> 0 Then
'      Select Case val(pCode)
'         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
'            gDetail = pMsg
'            Call MsgBox(GetMsg(Invalid_Data), vbCritical, MSG_TITLE_CRITICAL)
'            GoTo BEFORE_EXIT
'         Case RET_DUPLICATE_DATA ' 1003
'            gDetail = pMsg
'            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_INFORMATION)
'            GoTo BEFORE_EXIT
'         Case RET_DATA_NOT_FOUND ' 1004
'            gDetail = pMsg
'            MsgBox GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION
'            GoTo BEFORE_EXIT
'         Case RET_INVALID_PRECONDITION ' 1005
'            gDetail = pMsg
'            MsgBox GetMsg(Add_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL
'            GoTo BEFORE_EXIT
'         Case RET_INVALID_DATABASE ' 1006
'            gDetail = pMsg
'            Call MsgBox(GetMsg(edit_Data_Fail), vbCritical, MSG_TITLE_CRITICAL)
'            GoTo BEFORE_EXIT
'         Case RET_OVER_MAX_LIMIT_ROW ' 1007
'      End Select
'   End If
   
InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sDOC_NO As String
Dim sDOC_DATE As String
Dim sDoh_No As String
Dim sRemark As String
Dim sReasonCode As String
Dim sStatus As String
Dim pMsgDetail  As String
Dim pMsg As String
Dim pCode As String

   UpdateData = False

      
   sDOC_NO = Trim$(txtDoc_no.Text)
   sDOC_DATE = DateDMY2YMD(mskDate.Text)
   sDoh_No = Format_Machine(Trim$(mskDoh_id.Text), False)
   If optLock.value = True Then
      sStatus = "L"
   ElseIf optUnlock.value = True Then
      sStatus = "U"
   End If
   
   sReasonCode = mCArray(GetListIndexByText(cboReason) + 1, COL.Lock_Reason_Code)
   sRemark = Trim$(txtRemark.Text)
   
   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "LOCK_ID", Lock_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", sDOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", sDoh_No) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LOCK_STATUS", sStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LOCK_REASON_CODE", sReasonCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_UpdLock", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   'If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
   pCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSaSc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   
   If pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "DOC_NO") > 0 Then
         If txtDoc_no.enabled Then txtDoc_no.SetFocus
      End If
      If InStr(pMsg, "DOC_DATE") > 0 Then
         If mskDate.enabled Then mskDate.SetFocus
      End If
      If InStr(pMsg, "DOH_NO") > 0 Then
         If mskDoh_id.enabled Then mskDoh_id.SetFocus
      End If
      If InStr(pMsg, "LOCK_REASON") > 0 Then
         If txtRemark.enabled Then txtRemark.SetFocus
      End If
   End If
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_INFORMATION)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            MsgBox GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            MsgBox GetMsg(edit_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(edit_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If

UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtRemark)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
