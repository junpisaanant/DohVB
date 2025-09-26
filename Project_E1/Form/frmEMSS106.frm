VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS106 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   8040
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12735
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8040
   ScaleWidth      =   12735
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdFlag 
      Caption         =   "ปรับสภาพ"
      Height          =   375
      Left            =   6900
      TabIndex        =   21
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4120
      TabIndex        =   5
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2750
      TabIndex        =   4
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   3
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "จัดทำบัญชี"
      Height          =   375
      Left            =   0
      TabIndex        =   2
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5500
      TabIndex        =   6
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   7
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   9
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Height          =   1470
         Left            =   120
         TabIndex        =   23
         Top             =   4635
         Width           =   11475
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   2895
            Style           =   1  'Graphical
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   240
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   5370
            Style           =   1  'Graphical
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   240
            Width           =   315
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   1665
            TabIndex        =   26
            Top             =   240
            Width           =   1185
            _ExtentX        =   2090
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   4110
            TabIndex        =   27
            Top             =   240
            Width           =   1185
            _ExtentX        =   2090
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtComm1Pos 
            Height          =   315
            Left            =   1650
            TabIndex        =   28
            Top             =   1020
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin EMS.SmartTextBox txtComm2Pos 
            Height          =   315
            Left            =   4980
            TabIndex        =   29
            Top             =   1020
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin EMS.SmartTextBox txtComm3Pos 
            Height          =   315
            Left            =   8580
            TabIndex        =   30
            Top             =   1020
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin EMS.ComboSelect cboComm1Name 
            Height          =   315
            Left            =   1650
            TabIndex        =   40
            Top             =   660
            Width           =   2415
            _ExtentX        =   4260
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
            RoleName        =   "เจ้าหน้าที่พัสดุ"
         End
         Begin EMS.ComboSelect cboComm2Name 
            Height          =   315
            Left            =   4980
            TabIndex        =   42
            Top             =   660
            Width           =   2415
            _ExtentX        =   4260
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
            RoleName        =   "เจ้าหน้าที่พัสดุ"
         End
         Begin EMS.ComboSelect cboComm3Name 
            Height          =   315
            Left            =   8580
            TabIndex        =   41
            Top             =   660
            Width           =   2415
            _ExtentX        =   4260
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
            RoleName        =   "เจ้าหน้าที่พัสดุ"
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ทำการตรวจสอบวันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   150
            TabIndex        =   38
            Top             =   270
            Width           =   1425
         End
         Begin VB.Label Label3 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เสร็จวันที่"
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   3360
            TabIndex        =   37
            Top             =   270
            Width           =   690
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประธานกรรมการ"
            Height          =   195
            Left            =   345
            TabIndex        =   36
            Top             =   660
            Width           =   1215
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "กรรมการ"
            Height          =   195
            Left            =   4230
            TabIndex        =   35
            Top             =   660
            Width           =   660
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "กรรมการ"
            Height          =   195
            Left            =   7830
            TabIndex        =   34
            Top             =   660
            Width           =   660
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่ง"
            Height          =   165
            Index           =   2
            Left            =   960
            TabIndex        =   33
            Top             =   1020
            Width           =   600
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่ง"
            Height          =   165
            Index           =   0
            Left            =   4290
            TabIndex        =   32
            Top             =   1020
            Width           =   600
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่ง"
            Height          =   165
            Index           =   1
            Left            =   7890
            TabIndex        =   31
            Top             =   1020
            Width           =   600
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   435
         Left            =   120
         TabIndex        =   12
         Top             =   6120
         Width           =   11355
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   60
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   60
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
            Left            =   6540
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   60
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
            TabIndex        =   16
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
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin VB.Label Label54 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5820
            TabIndex        =   20
            Top             =   60
            Width           =   735
         End
         Begin VB.Label Label55 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   19
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label56 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   18
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label57 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   17
            Top             =   60
            Width           =   555
         End
      End
      Begin GridEX20.GridEX GridData 
         Height          =   3795
         Left            =   120
         TabIndex        =   1
         Top             =   585
         Width           =   11505
         _ExtentX        =   20294
         _ExtentY        =   6694
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS106.frx":0000
         FormatStyle(2)  =   "frmEMSS106.frx":015C
         FormatStyle(3)  =   "frmEMSS106.frx":020C
         FormatStyle(4)  =   "frmEMSS106.frx":02C0
         FormatStyle(5)  =   "frmEMSS106.frx":0398
         FormatStyle(6)  =   "frmEMSS106.frx":0450
         FormatStyle(7)  =   "frmEMSS106.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS106.frx":0550
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   4605
         TabIndex        =   0
         Top             =   210
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   9999
         MaxLength       =   4
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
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
      Begin VB.Label lblRemark 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ในช่องหมายเหตุ กรณีได้รับเครื่องจักรใหม่ในปีงบประมาณที่ผ่านมาให้ระบุวันที่ได้รับด้วย"
         Height          =   195
         Left            =   120
         TabIndex        =   43
         Top             =   4440
         Width           =   6075
      End
      Begin VB.Label lbStatus 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สามารถบันทึกข้อมูล ตั้งแต่วันที่ 1 ต.ค. 2553 - 31 ต.ค. 2553"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   5970
         TabIndex        =   39
         Top             =   210
         Width           =   5625
      End
      Begin VB.Label Label41 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   3525
         TabIndex        =   11
         Top             =   210
         Width           =   990
      End
   End
   Begin VB.CommandButton cmdNoFlag 
      Caption         =   "ยกเลิกปรับสภาพ"
      Height          =   375
      Left            =   6900
      TabIndex        =   22
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   8
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS106"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS106"
Private Const SCREEN_ID = "EMSS106"
Private Const TITLE_NAME = "การตรวจสอบครุภัณฑ์ประจำปี"
Private mSCREEN_NO As String

Private iMode As Enum_ScrMode
Private BUDGET_EQUIP_TYPE As String
Private mlRowCount As Long
Private msData() As String
Private mGridEX As CGridEX
Private mArray As CgrdArray

Private Const CD_START_DATE = 0
Private Const CD_END_DATE = 1

Private Enum COL
   C_ORDER_NO = 0
   C_DOH_NO
   C_LICENSE_NUM
   C_CHASSIS_NUM
   C_ENGINE_CUR_NUM
   C_EQ_STATUS_NAME
   C_EQ_STATUS_LOST
   C_RENT_LASTEST_DATE
   C_EQ_IND_ID
   C_EQ_IND_DATE
   C_METER
   C_FLAG_EQ_STATUS
   C_FLAG_OPINION_KEEP
   C_FLAG_OPINION_SALE
   C_FLAG_OPINION_TRANSFER
   C_REMARK
   C_EQ_STATUS
   C_OLD_EQ_IND_ID
   C_ENGINE_NUM
   C_OLD_EQ_IND_DATE
   C_AUDIT_ID
   C_FLAG_OPTION
   C_DOH_ID
   C_DISPOSAL_DATE
   C_SYSDATE
   C_RECEIPT_DATE
   C_JN2_DOC_DATE
   C_AUDIT_YEAR_REMARK
   
   C_COUNT
End Enum

Private mFLAG_EQ_IND As String
Private mAUDIT_ID As String
Private Org_ID As String
Private auditType As String
Private auditPeriodId As String
Private auditDateFrom As String
Private auditDateTo As String
Private createDateTime As String

Private Org_Center As String
Private mComm1Id As String
Private mComm2Id As String
Private mComm3Id As String
Private Const Check_True As String = -1
Private Const Check_False As String = 0

Private bHavePeriodTime As Boolean

Private Sub cboComm2Name_Change()
   txtComm2Pos.Text = cboComm2Name.Position
End Sub

Private Sub cboComm2Name_Click()
   txtComm2Pos.Text = cboComm2Name.Position
End Sub

Private Sub cboComm3Name_Change()
   txtComm3Pos.Text = cboComm3Name.Position
End Sub

Private Sub cboComm3Name_Click()
   txtComm3Pos.Text = cboComm3Name.Position
End Sub

Private Sub cboComm1Name_Change()
   txtComm1Pos.Text = cboComm1Name.Position
End Sub

Private Sub cboComm1Name_Click()
   txtComm1Pos.Text = cboComm1Name.Position
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))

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

   Call MycmdDelete_Click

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

Private Sub MycmdDelete_Click()
On Error GoTo ErrHandle

   Dim sDetail As String

   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   iMode = Initial
   Call ClearField
   Call SetButton(iMode)
   Call SetModeButton(Me, iMode)
   mLock.UnlockUI
   txtYear.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdDelete_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdDelete_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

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

Private Sub cmdNum_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmEMSS134.Show 1
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdNum_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFlag_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdFlag_Click

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdNoFlag_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdNoFlag_Click

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdNoFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MycmdFlag_Click()
On Error GoTo ErrHandle

   Dim sDetail As String
   Dim cls As clsValidateCboOfficer
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")

   If MsgBox(GetMsg(state_Data_Confirm, "ปรับสภาพ", sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   
   If Not Validate_Date(mskDate(CD_START_DATE).Text, True, , "ทำการตรวจสอบวันที่", , False) Then
      mLock.UnlockUI
      If mskDate(CD_START_DATE).enabled Then mskDate(CD_START_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CD_END_DATE).Text, True, , "เสร็จวันที่", , False) Then
      mLock.UnlockUI
      If mskDate(CD_END_DATE).enabled Then mskDate(CD_END_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(CD_START_DATE).Text, mskDate(CD_END_DATE), Label1.Caption, Label3.Caption, False) Then
      mLock.UnlockUI
      If mskDate(CD_START_DATE).enabled Then
         mskDate(CD_START_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Set cls = New clsValidateCboOfficer
   If gCurrBudgetEquipType = "B" Then
      
      If Trim$(cboComm1Name.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, " ประธานกรรมการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         GoTo BEFORE_EXIT
      End If
      If Trim$(txtComm1Pos.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, " ตำแหน่ง(ประธานกรรมการ)"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         GoTo BEFORE_EXIT
      End If
      
      If Trim$(cboComm2Name.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, " กรรมการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         GoTo BEFORE_EXIT
      End If
      If Trim$(txtComm2Pos.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, " ตำแหน่ง(กรรมการ)"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         GoTo BEFORE_EXIT
      End If
      
      If Trim$(cboComm3Name.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, " กรรมการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         GoTo BEFORE_EXIT
      End If
      If Trim$(txtComm3Pos.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, " ตำแหน่ง(กรรมการ)"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         GoTo BEFORE_EXIT
      End If
      
      If Not cls.AddCombo(cboComm1Name, True) Then
         mLock.UnlockUI
         cboComm1Name.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not cls.AddCombo(cboComm2Name, True) Then
         mLock.UnlockUI
         cboComm2Name.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not cls.AddCombo(cboComm3Name, True) Then
         mLock.UnlockUI
         cboComm3Name.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not cls.Validate Then
         mLock.UnlockUI
         cboComm1Name.SetFocus
         GoTo BEFORE_EXIT
      End If
      
   End If
   
   If Not E1_ApprEquipAudit Then GoTo BEFORE_EXIT
   Call GetBUDGET_YEAR
   iMode = Ready
   Call SetModeButton(Me, iMode)
   Call SetButton(iMode)
   Call SetButton_HaveData
   mLock.UnlockUI
   txtYear.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdFlag_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdFlag_Click", gErrhandler.LastErrMsg
End Sub

Private Sub MycmdNoFlag_Click()
On Error GoTo ErrHandle

   Dim sDetail As String

   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")

   If MsgBox(GetMsg(state_Data_Confirm, "ยกเลิกปรับสภาพ", sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   
   If Not E1_CancelApprEquipAudit Then GoTo BEFORE_EXIT
   Call GetBUDGET_YEAR
   iMode = Ready
   Call SetModeButton(Me, iMode)
   Call SetButton(iMode)
   Call SetButton_HaveData
   mLock.UnlockUI
   txtYear.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdNoFlag_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdFlag_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   Dim mErrCode As Long
   Dim rpt As clsReport
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Load frmPreview
   
   Set rpt = New clsRptEMSF104
   Set rpt.VSPrinter = frmPreview.mSVSP
   Call rpt.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
   Call rpt.AddParam(txtYear.Text, "BUDGET_YEAR")
      
   Call rpt.AddParam(Trim$(gUser.Org_Code) & Trim$(gUser.Org_SubCode), "ORG_CODE_FROM")
   Call rpt.AddParam("", "ORG_CODE_TO")
      
   If Not rpt.Previews(mErrCode) Then
      GoTo BEFORE_EXIT
   End If
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
      
   Set frmPreview = Nothing
   Set rpt = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Set rpt = Nothing
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Set rpt = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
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
   
   Call MyCmdSave_Click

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

Private Sub MyCmdSave_Click()
On Error GoTo ErrHandle

   If Not Validate_GridData Then GoTo BEFORE_EXIT
   If Not ValidateData2 Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
      Call GetBUDGET_YEAR
   End If
   
   If iMode = Edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
      Call GetBUDGET_YEAR
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyCmdSave_Click")
   Err.Raise gErrhandler.LastErrNo, "MyCmdSave_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

   Dim frm As frmEMSS134
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set frm = New frmEMSS134
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtYear.Text = frm.BUDGET_YEAR
         Call GetBUDGET_YEAR
      Else
         mLock.UnlockUI
         txtYear.SetFocus
      End If
   Else
      mLock.UnlockUI
      txtYear.SetFocus
   End If
   Unload frm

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
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdFlag.tag = "APPROVE"
   cmdNoFlag.tag = "CANCEL"
   
   Call InitForm_Style(Me, True, True, True)
   Call initGrid
   
   BUDGET_EQUIP_TYPE = gSelectBudget
   Org_ID = gUser.Org_ID
   Org_Center = gUser.Org_Center
   iMode = Initial
   
   Call loadGOfficer
   Call SetModeButton(Me, iMode)
   Call SetButton(iMode)
   Call SetButton_HaveData
   
   cmdDate(CD_END_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CD_START_DATE).Picture = LoadResPicture("CALENDAR", 0)
   lbStatus.Caption = ""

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

Private Sub loadGOfficer()
On Error GoTo ErrHandle

   Dim bVal As Boolean
   Dim ctrl As control

   If gCurrBudgetEquipType = "F" Then
      bVal = False
   Else
      bVal = True
   End If
      
   If gCboOfficer Is Nothing Then GoTo BEFORE_EXIT
 
   For Each ctrl In Me.Controls
      If TypeOf ctrl Is ComboSelect Then
         ctrl.Clone = gCboOfficer
         ctrl.LockLevel = cbsOffice
         ctrl.enabled = bVal
      End If
   Next ctrl
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "loadGOfficer")
   Err.Raise gErrhandler.LastErrNo, "loadGOfficer", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not bHavePeriodTime And BUDGET_EQUIP_TYPE <> "B" Then
      Call MsgBox("ไม่สามารถเพิ่มข้อมูลได้ เนื่องจาก ไม่พบช่วงเวลาตรวจสอบครุภัณฑ์ประจำปี " & txtYear.Text, , MSG_TITLE_QUESTION)
      GoTo BEFORE_EXIT
   End If
   
   If Not LodeData_EQUIPAUDIT Then
      Call ClearDataNon_txtYear
      iMode = Initial
      Call ClearDataNon_txtYear
      Call SetModeButton(Me, iMode)
      Call SetButton(iMode)
      cmdAdd.Visible = True
      cmdAdd.enabled = cBoolTag(cmdAdd.tag)
   Else
      iMode = Add
      Call SetButton(iMode)
      Call SetModeButton(Me, iMode)
      Call Change_Check_Box("Edit")
   End If
   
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

Private Function bCheck_Condition() As Boolean
   
   bCheck_Condition = False
   
   If Trim(txtYear.Text) = "" Then
      MsgBox "กรุณากรอกปีงบประมาณก่อน"
      txtYear.SetFocus
      Exit Function
   End If
   
   bCheck_Condition = True
   
End Function

Private Sub ShowDataGrid()
On Error GoTo ErrHandle
   
   With GridData
    
      '//********Row = 1
      msData(1, 1) = "1" 'ลำดับ
      msData(2, 1) = "04-71811-0003-73Check_True" 'หมายเลขรหัสกรม
      msData(3, 1) = "" ' หมายเลขตัวรถ
      msData(4, 1) = "43778" ' หมายเลขเครื่องยนต์
      msData(5, 1) = "E" 'มีอยู่จริง ระบุเป็นสถานะ
      'msData(6, 1) = "B" 'สูญไป
      msData(7, 1) = "20/12/46" 'วันที่ใช้งานครั้งสุดท้าย
      msData(8, 1) = "0" 'สภาพเป็นดัชนี
      msData(9, 1) = "01/10/15" 'วันที่ตรวจสภาพ
      
      '//*********Row = 2
      msData(1, 2) = "2" 'ลำดับ
      msData(2, 2) = "21-71811-6208-95Check_True" 'หมายเลขรหัสกรม
      msData(3, 2) = "TGD-21-E42723" ' หมายเลขตัวรถ
      msData(4, 2) = "BD-25-T202195" ' หมายเลขเครื่องยนต์
      msData(5, 2) = "B" 'มีอยู่จริง ระบุเป็นสถานะ
      'msData(6, 1) = "B" 'สูญไป
      msData(7, 2) = "09/08/45" 'วันที่ใช้งานครั้งสุดท้าย
      msData(8, 2) = "3" 'สภาพเป็นดัชนี
      msData(9, 2) = "02/10/45" 'วันที่ตรวจสภาพ
      
      '//*********Row = 3
      msData(1, 3) = "3" 'ลำดับ
      msData(2, 3) = "36-71811-7741-01-0" 'หมายเลขรหัสกรม
      msData(3, 3) = "R351" ' หมายเลขตัวรถ
      msData(4, 3) = "3195572" ' หมายเลขเครื่องยนต์
      msData(5, 3) = "A" 'มีอยู่จริง ระบุเป็นสถานะ
      msData(6, 3) = False 'สูญไป
      msData(7, 3) = "15/10/45" 'วันที่ใช้งานครั้งสุดท้าย
      msData(8, 3) = "5" 'สภาพเป็นดัชนี
      msData(9, 3) = "03/10/45" 'วันที่ตรวจสภา
       
      '//*********Row = 4
      msData(1, 4) = "4" 'ลำดับ
      msData(2, 4) = "17-71877-0649-66-7" 'หมายเลขรหัสกรม
      msData(3, 4) = "1981095" ' หมายเลขตัวรถ
      msData(4, 4) = "" ' หมายเลขเครื่องยนต์
      msData(5, 4) = "" 'มีอยู่จริง ระบุเป็นสถานะ
      msData(6, 4) = True 'สูญไป
      msData(7, 4) = "12/05/45" 'วันที่ใช้งานครั้งสุดท้าย
      msData(8, 4) = "5" 'สภาพเป็นดัชนี
      msData(9, 4) = "02/10/45" 'วันที่ตรวจสภา
      
      .ItemCount = mlRowCount
      .Rebind
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowDataGrid")
   Err.Raise gErrhandler.LastErrNo, "ShowDataGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Add Then
      iMode = Initial
      Call ClearField
   Else
      Call ClearDataNon_txtYear
      Call GetBUDGET_YEAR
   End If
   
   Call SetButton(iMode)
   Call SetModeButton(Me, iMode)
   Call SetButton_HaveData
  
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

   iMode = Edit
   
   Call SetButton(iMode)
   Call SetModeButton(Me, iMode)
   Call Change_Check_Box("Edit")
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS106 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(GridData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขทะเบียน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขตัวรถ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องยนต์", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "สูญไป", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้งานหลังสุด", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditDropDown, "สภาพ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจสภาพ", 3, jgexAlignCenter, jgexButtonEllipsis, 10)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "มิเตอร์", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "อนุมัติจำหน่าย", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "ควรเก็บ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "ควรจำหน่าย", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "ควรโอน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "หมายเหตุ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "AUDIT_ID", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_OPTION", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DISPOSAL_DATE", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SYS_DATE", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RECEIPT_DATE", 1, jgexAlignLeft, , , False)

   m_TotalWidth = 23

   Call CrateGrid(GridData, m_GXColumns, m_TotalWidth)
     
   GridData.Columns(COL.C_EQ_IND_ID + 1).HasValueList = True
   GridData.Columns(COL.C_EQ_IND_ID + 1).ValueList.Add gEqind.Notuse, gEqind.Notuse & " " & gEqind.Notuse_name
   GridData.Columns(COL.C_EQ_IND_ID + 1).ValueList.Add gEqind.VaryDecay, gEqind.VaryDecay & " " & gEqind.VaryDecay_name
   GridData.Columns(COL.C_EQ_IND_ID + 1).ValueList.Add gEqind.Decay, gEqind.Decay & " " & gEqind.Decay_name
   GridData.Columns(COL.C_EQ_IND_ID + 1).ValueList.Add gEqind.Enough, gEqind.Enough & " " & gEqind.Enough_name
   GridData.Columns(COL.C_EQ_IND_ID + 1).ValueList.Add gEqind.Good, gEqind.Good & " " & gEqind.Good_name
   GridData.Columns(COL.C_EQ_IND_ID + 1).ValueList.Add gEqind.VeryGood, gEqind.VeryGood & " " & gEqind.VeryGood_name
      
   Call mArray.init(COL.C_COUNT)
   Call mGridEX.InitObject(GridData, mArray, , False)
   
   mGridEX.ColumnFormat(COL.C_DOH_NO + 1) = cfNone
   mGridEX.ColumnFormat(COL.C_DOH_NO + 1) = cfNone
   mGridEX.ColumnFormat(COL.C_CHASSIS_NUM + 1) = cfNone
   mGridEX.ColumnFormat(COL.C_ENGINE_CUR_NUM + 1) = cfNone
   mGridEX.ColumnFormat(COL.C_EQ_STATUS_LOST + 1) = cfNone
   mGridEX.ColumnFormat(COL.C_RENT_LASTEST_DATE + 1) = cfNone
   mGridEX.ColumnFormat(COL.C_EQ_IND_DATE + 1) = cfNone
   mGridEX.ColumnFormat(COL.C_FLAG_OPINION_KEEP + 1) = cfNone
   mGridEX.ColumnFormat(COL.C_FLAG_OPINION_SALE + 1) = cfNone
   mGridEX.ColumnFormat(COL.C_FLAG_OPINION_TRANSFER + 1) = cfNone
   mGridEX.ColumnFormat(COL.C_METER + 1) = cfNone
   mGridEX.ColumnFormat(COL.C_REMARK + 1) = cfNone
   
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   
   mGridEX.Prompt_Add (COL.C_EQ_IND_ID + 1)
   mGridEX.Prompt_Add (COL.C_EQ_IND_DATE + 1)
   mGridEX.Prompt_Add (COL.C_EQ_STATUS_LOST + 1)
   mGridEX.Prompt_Add (COL.C_FLAG_OPINION_KEEP + 1)
   mGridEX.Prompt_Add (COL.C_FLAG_OPINION_SALE + 1)
   mGridEX.Prompt_Add (COL.C_FLAG_OPINION_TRANSFER + 1)
   mGridEX.Prompt_Add (COL.C_METER + 1)
   mGridEX.Prompt_Add (COL.C_REMARK + 1)

   GridData.AllowEdit = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub GridData_BeforeColUpdate(ByVal row As Long, ByVal ColIndex As Integer, ByVal OldValue As String, ByVal Cancel As GridEX20.JSRetBoolean)
On Error GoTo ErrHandle

   Dim iRow As Integer
   iRow = GridData.RowIndex(GridData.row)
   
   If Not (ColIndex >= COL.C_FLAG_OPINION_KEEP Or ColIndex <= COL.C_FLAG_OPINION_TRANSFER) Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case mArray(iRow, COL.C_EQ_STATUS)
      Case gEqStatus.Wait_Disposal
         mArray(iRow, ColIndex) = OldValue
         GridData.value(ColIndex) = OldValue
      Case Else
         'Let it go
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridData_BeforeColUpdate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridData_Change()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sRow As String
   Dim iRow As Integer
   
   sRow = GridData.row
   iRow = GridData.RowIndex(GridData.row)
   
   Select Case mArray(iRow, COL.C_EQ_STATUS)
      Case gEqStatus.Disposal
         mArray.data(iRow, COL.C_EQ_STATUS_LOST) = Check_False
         GridData.value(COL.C_EQ_STATUS_LOST + 1) = Check_False
         GridData.value(COL.C_FLAG_OPINION_KEEP + 1) = Check_False: mArray.data(iRow, COL.C_FLAG_OPINION_KEEP) = Check_False
         GridData.value(COL.C_FLAG_OPINION_SALE + 1) = Check_False: mArray.data(iRow, COL.C_FLAG_OPINION_SALE) = Check_False
         GridData.value(COL.C_FLAG_OPINION_TRANSFER + 1) = Check_False: mArray.data(iRow, COL.C_FLAG_OPINION_TRANSFER) = Check_False
         Call mGridEX.RefreshRowIndex(GridData.row)
         Call GetResMsg(0, "เครื่องจักรกลอยู่ในสถานะ" & gEqStatus.DisposalName & "ไม่สามารถแปลี่ยนได้", , vbExclamation, MSG_TITLE_EXCLAMATION)
         GridData.row = sRow
         mLock.UnlockUI: GridData.SetFocus
         GoTo BEFORE_EXIT
      Case gEqStatus.Wait_Disposal
         
   End Select

   If GridData.COL >= COL.C_FLAG_OPINION_KEEP + 1 And GridData.COL <= COL.C_FLAG_OPINION_TRANSFER + 1 Then
      If GridData.value(COL.C_EQ_STATUS_LOST + 1) = "1" Or GridData.value(COL.C_EQ_STATUS_LOST + 1) = "-1" Then
         If GridData.value(GridData.COL) = "1" Or GridData.value(GridData.COL) = "-1" Then
            Call GetResMsg(0, "เครื่องจักรกลอยู่ในสถานะ" & gEqStatus.LostName & "ไม่สามารถแปลี่ยนสถานะได้", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mArray(sRow, GridData.COL - 1) = "0"
            GridData.value(GridData.COL) = "0"
            Call mGridEX.RefreshRowIndex(GridData.row)
         End If
      End If
   End If
      
   Select Case GridData.COL
      Case COL.C_EQ_STATUS_LOST + 1

         If mArray.data(GridData.RowIndex(GridData.row), COL.C_EQ_STATUS) = gEqStatus.Rent Then
            mArray.data(GridData.RowIndex(GridData.row), COL.C_EQ_STATUS_LOST) = Check_False
            GridData.value(COL.C_EQ_STATUS_LOST + 1) = Check_False
            Call mGridEX.RefreshRowIndex(GridData.row)
            Call GetResMsg(0, "เครื่องจักรกลอยู่ในสถานะ" & gEqStatus.rentName & "ไม่สามารถแปลี่ยนสถานะได้", , vbExclamation, MSG_TITLE_EXCLAMATION)
            GridData.row = sRow
            mLock.UnlockUI: GridData.SetFocus
         End If
        
         If GridData.value(COL.C_EQ_STATUS_LOST + 1) = Check_False Then
            GridData.value(COL.C_EQ_STATUS_LOST + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_EQ_STATUS_LOST) = Check_False
            GridData.value(COL.C_FLAG_OPINION_KEEP + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_KEEP) = Check_False
            GridData.value(COL.C_FLAG_OPINION_SALE + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_SALE) = Check_False
            GridData.value(COL.C_FLAG_OPINION_TRANSFER + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_TRANSFER) = Check_False
            Call mGridEX.RefreshRowIndex(GridData.row)
            GoTo BEFORE_EXIT
         Else
            GridData.value(COL.C_EQ_STATUS_LOST + 1) = Check_True: mArray.data(GridData.RowIndex(GridData.row), COL.C_EQ_STATUS_LOST) = Check_True
            GridData.value(COL.C_FLAG_OPINION_KEEP + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_KEEP) = Check_False
            GridData.value(COL.C_FLAG_OPINION_SALE + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_SALE) = Check_False
            GridData.value(COL.C_FLAG_OPINION_TRANSFER + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_TRANSFER) = Check_False
            Call mGridEX.RefreshRowIndex(GridData.row)
         End If

   End Select
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridData_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridData_Click()
On Error GoTo ErrHandle

   Dim sDate As String
   Dim lRow As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   lRow = GridData.row
   
   Select Case GridData.COL

      Case COL.C_FLAG_OPINION_KEEP + 1
         If GridData.value(COL.C_EQ_STATUS_LOST + 1) = Check_True Or GridData.value(COL.C_FLAG_OPINION_KEEP + 1) = Check_False Then
            GridData.value(COL.C_FLAG_OPINION_KEEP + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_KEEP) = Check_False
            GridData.value(COL.C_FLAG_OPINION_SALE + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_SALE) = Check_False
            GridData.value(COL.C_FLAG_OPINION_TRANSFER + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_TRANSFER) = Check_False
            'mGridEX.Rebind
            Call mGridEX.RefreshRowIndex(GridData.row)
            GoTo BEFORE_EXIT
         End If
         GridData.value(COL.C_FLAG_OPINION_KEEP + 1) = Check_True: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_KEEP) = Check_True
         GridData.value(COL.C_FLAG_OPINION_SALE + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_SALE) = Check_False
         GridData.value(COL.C_FLAG_OPINION_TRANSFER + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_TRANSFER) = Check_False
         'mGridEX.Rebind
         Call mGridEX.RefreshRowIndex(GridData.row)

      Case COL.C_FLAG_OPINION_SALE + 1
         If GridData.value(COL.C_EQ_STATUS_LOST + 1) = Check_True Or GridData.value(COL.C_FLAG_OPINION_SALE + 1) = Check_False Then
            GridData.value(COL.C_FLAG_OPINION_KEEP + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_KEEP) = Check_False
            GridData.value(COL.C_FLAG_OPINION_SALE + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_SALE) = Check_False
            GridData.value(COL.C_FLAG_OPINION_TRANSFER + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_TRANSFER) = Check_False
            'mGridEX.Rebind
            Call mGridEX.RefreshRowIndex(GridData.row)
            GoTo BEFORE_EXIT
         End If
         If mArray.data(GridData.RowIndex(GridData.row), COL.C_EQ_STATUS) = gEqStatus.Wait_Disposal Then
            GridData.value(COL.C_FLAG_OPINION_SALE + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_SALE) = Check_False
            Call mGridEX.RefreshRowIndex(GridData.row)
               Call GetResMsg(0, "เครื่องจักรกลอยู่ในสถานะ" & gEqStatus.Wait_DisposalName & vbNewLine & "ไม่สามารถแปลี่ยนได้", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI: GridData.SetFocus
            GoTo BEFORE_EXIT
         End If

         GridData.value(COL.C_FLAG_OPINION_KEEP + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_KEEP) = Check_False
         GridData.value(COL.C_FLAG_OPINION_SALE + 1) = Check_True: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_SALE) = Check_True
         GridData.value(COL.C_FLAG_OPINION_TRANSFER + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_TRANSFER) = Check_False
         'mGridEX.Rebind
         Call mGridEX.RefreshRowIndex(GridData.row)
         
      Case COL.C_FLAG_OPINION_TRANSFER + 1
         If GridData.value(COL.C_EQ_STATUS_LOST + 1) = Check_True Or GridData.value(COL.C_FLAG_OPINION_TRANSFER + 1) = Check_False Then
            GridData.value(COL.C_FLAG_OPINION_KEEP + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_KEEP) = Check_False
            GridData.value(COL.C_FLAG_OPINION_SALE + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_SALE) = Check_False
            GridData.value(COL.C_FLAG_OPINION_TRANSFER + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_TRANSFER) = Check_False
            'mGridEX.Rebind
            Call mGridEX.RefreshRowIndex(GridData.row)
            GoTo BEFORE_EXIT
         End If
         GridData.value(COL.C_FLAG_OPINION_KEEP + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_KEEP) = Check_False
         GridData.value(COL.C_FLAG_OPINION_SALE + 1) = Check_False: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_SALE) = Check_False
         GridData.value(COL.C_FLAG_OPINION_TRANSFER + 1) = Check_True: mArray.data(GridData.RowIndex(GridData.row), COL.C_FLAG_OPINION_TRANSFER) = Check_True
         'mGridEX.Rebind
         Call mGridEX.RefreshRowIndex(GridData.row)
         
   End Select
   
   Call GridData.EnsureVisible(GridData.row)
   
BEFORE_EXIT:
   
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridData_ColButtonClick(ByVal ColIndex As Integer)
On Error GoTo ErrHandle

   Dim sData As String

   sData = GridData.value(COL.C_EQ_IND_DATE + 1)
   If ColIndex = COL.C_EQ_IND_DATE + 1 Then
      GridData.value(COL.C_EQ_IND_DATE + 1) = GetCalendarDate_Grid(sData)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridData_ColButtonClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetCalendarDate_Grid(pmskdate As String) As String
On Error GoTo ErrHandle

   Dim oldDate As String
   Dim newDate As String

   oldDate = pmskdate
   If InStr(1, oldDate, "_") > 0 Or oldDate = "" Then
      oldDate = ""
   Else
      If Not Validate_Date(oldDate, True, , , False, False) Then
         oldDate = ""
      Else
         oldDate = BC2EngDate(oldDate) 'Convert to Eng date
      End If
   End If
   newDate = GetCalendarDate(oldDate)
   If newDate = "" Or InStr(1, newDate, "_") > 0 Then
      newDate = ""
   Else
      newDate = BCDate(newDate)  'Convert to Thai date
   End If
   GetCalendarDate_Grid = newDate

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClickCalendar")
   Err.Raise gErrhandler.LastErrNo, "ClickCalendar", gErrhandler.LastErrMsg
End Function

Private Sub GridData_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If GridData.COL = 9 Then
      If Len(GridData.value(9)) = 2 Then
        
      End If
   End If
   If GridData.COL = 10 Then
      If (KeyAscii < Asc("0") Or KeyAscii > Asc("9")) And KeyAscii <> 8 Then
         KeyAscii = 0
         GoTo BEFORE_EXIT
      End If
      If Len(GridData.value(10)) >= 9 And KeyAscii <> 8 Then
         KeyAscii = 0
         GoTo BEFORE_EXIT
      End If
      
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridData_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridData_LostFocus()
   Dim sDate As String
   '   If GridData.Row <> COL.C_EQ_IND_DATE + 1 Then GoTo BEFORE_EXIT
   '   sDate = mArray.Data(GridData.RowIndex(GridData.Row), COL.C_EQ_IND_DATE)
   '
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle
   
   lbStatus.Caption = ""
   
   If iMode = Add Then
   Else
      Call ClearDataNon_txtYear
      iMode = Initial
   End If
   Call SetButton(iMode)
   Call SetModeButton(Me, iMode)
   Call SetButton_HaveData
   mLock.UnlockUI
   txtYear.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle

   If txtYear.Text <> "" Then
      Call SetHighLightTextBox(txtYear)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyCode <> 13 Then GoTo BEFORE_EXIT
   If Not Validate_Data Then GoTo BEFORE_EXIT
   
   If iMode <> Add Then
      If Not CheckKeyDown_Permission(cmdSearch.tag, KeyCode) Then GoTo BEFORE_EXIT
      Call GetBUDGET_YEAR
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GetBUDGET_YEAR()
On Error GoTo ErrHandle

   Dim errCode As Long
   Dim msg As String
   If Not LodeData_BUDGET_YEAR(errCode, msg) Then
      If errCode = RET_DATA_NOT_FOUND Then
         Call ClearDataNon_txtYear

         cmdAdd.enabled = True
         cmdAdd.Visible = True
      Else
         iMode = Initial
         Call ClearDataNon_txtYear
         Call SetModeButton(Me, iMode)
         Call SetButton(iMode)
      End If
   Else
      iMode = Ready
      Call SetModeButton(Me, iMode)
      Call SetButton(iMode)
      Call SetButton_HaveData
   End If
   mLock.UnlockUI
   txtYear.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetBUDGET_YEAR")
   Err.Raise gErrhandler.LastErrNo, "GetBUDGET_YEAR", gErrhandler.LastErrMsg
End Sub

Private Function LodeData_BUDGET_YEAR(Optional errCode As Long, Optional pMsgDetail As String) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long: Dim rcode As Long: Dim Rowcount As Long
   Dim sData As String: Dim sYear As String: Dim pData() As String
   Dim sOption As String: Dim sStatus_Lost As String: Dim pCode As String
   Dim pMsg As String
   Dim sStatus As String: Dim sRent_Date As String: Dim sDate_cur As String
   Dim StartDate As String
   Dim EndDate As String

   Dim sAuditType As String

   Dim i As Long
   Dim cls As clsPipeData
   Dim Colcount As Long
   Dim pData2() As String

   mArray.Clear
   mGridEX.Rebind
   
   LodeData_BUDGET_YEAR = False

   sYear = Trim$(txtYear.Text)
   pSASD = gSaSc.SASDAlloc

   sAuditType = "Y"
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_TYPE", sAuditType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
  
   If Not CallService(gSaSc, "E1_LstEquipAudit", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   pCode = SASDGetValue(gSaSc, rcode, "RET_CODE")
   If pCode = RET_DATA_NOT_FOUND Then
      pMsgDetail = "ปีงบประมาณ " & txtYear.Text & " ยังไม่เคยทำบัญชีตรวจสอบครุภัณฑ์  " & vbNewLine & "ต้องการเพิ่มข้อมูลใช่หรือไม่"
   Else
      pMsgDetail = ""
      If Not SASDShow_Return_Get(gSaSc, rcode, errCode, , , Label41.Caption & pMsgDetail) Then GoTo BEFORE_EXIT
   End If
   
   auditPeriodId = SASDGetValue(gSaSc, rcode, "AUDIT_PERIOD_ID")
   auditDateFrom = SASDGetValue(gSaSc, rcode, "AUDIT_FROM_DATE")
   auditDateTo = SASDGetValue(gSaSc, rcode, "AUDIT_TO_DATE")
   
   bHavePeriodTime = True
   If auditPeriodId <> "" Then
      lbStatus.Caption = "สามารถบันทึกข้อมูล ตั้งแต่วันที่ " & _
         Internal2THShortDate(auditDateFrom) & _
         " - " & Internal2THShortDate(auditDateTo)
      bHavePeriodTime = True
   Else
      lbStatus.Caption = ""
      bHavePeriodTime = False
   End If
        
   If pCode = RET_DATA_NOT_FOUND Then
      errCode = pCode
      If MsgBox(pMsgDetail, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
         errCode = RET_INVALID_PRECONDITION
      End If
      GoTo BEFORE_EXIT
   End If

   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   
   Rowcount = val(sData)
   txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   createDateTime = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   txtCreateDate.Text = UserDateToThai(createDateTime)
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
   
   mAUDIT_ID = SASDGetValue(gSaSc, rcode, "AUDIT_ID")
   txtYear.Text = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   Org_ID = SASDGetValue(gSaSc, rcode, "ORG_ID")
   auditType = SASDGetValue(gSaSc, rcode, "AUDIT_TYPE")
   StartDate = SASDGetValue(gSaSc, rcode, "AUDIT_DATE_FROM")
   EndDate = SASDGetValue(gSaSc, rcode, "AUDIT_DATE_TO")
   If StartDate <> "" Then mskDate(CD_START_DATE).Text = ThaiDate(StartDate)
   If EndDate <> "" Then mskDate(CD_END_DATE).Text = ThaiDate(EndDate)
   cboComm1Name.Text = SASDGetValue(gSaSc, rcode, "COMM1_NAME")
   txtComm1Pos.Text = SASDGetValue(gSaSc, rcode, "COMM1_POS")
   cboComm2Name.Text = SASDGetValue(gSaSc, rcode, "COMM2_NAME")
   txtComm2Pos.Text = SASDGetValue(gSaSc, rcode, "COMM2_POS")
   cboComm3Name.Text = SASDGetValue(gSaSc, rcode, "COMM3_NAME")
   txtComm3Pos.Text = SASDGetValue(gSaSc, rcode, "COMM3_POS")

   mFLAG_EQ_IND = SASDGetValue(gSaSc, rcode, "UPD_EQUIP_STATUS")

   mAUDIT_ID = SASDGetValue(gSaSc, rcode, "AUDIT_ID")
   sDate_cur = UserDateToThai(SASDGetValue(gSaSc, rcode, "SYS_DATE"))

   If Rowcount < 1 Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, Rowcount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(COL.C_DOH_NO, "DOH_NO")
   Call cls.SetValue(COL.C_DOH_ID, "DOH_ID")
   Call cls.SetValue(COL.C_LICENSE_NUM, "LICENSE_NUM")
   Call cls.SetValue(COL.C_ENGINE_NUM, "ENGINE_NUM")
   Call cls.SetValue(COL.C_CHASSIS_NUM, "CHASSIS_NUM")
   Call cls.SetValue(COL.C_ENGINE_CUR_NUM, "ENGINE_CUR_NUM")
   Call cls.SetValue(COL.C_EQ_STATUS, "EQ_STATUS")
   Call cls.SetValue(COL.C_EQ_STATUS_NAME, "EQ_STATUS_NAME")
   Call cls.SetValue(COL.C_RENT_LASTEST_DATE, "RENT_LATEST_DATE")
   Call cls.SetValue(COL.C_EQ_IND_ID, "EQ_IND_ID")
   Call cls.SetValue(COL.C_EQ_IND_DATE, "EQ_IND_DATE")
   Call cls.SetValue(COL.C_OLD_EQ_IND_ID, "OLD_EQ_IND_ID")
   Call cls.SetValue(COL.C_OLD_EQ_IND_DATE, "OLD_EQ_IND_DATE")
   Call cls.SetValue(COL.C_JN2_DOC_DATE, "DISPOSAL_DATE")
   Call cls.SetValue(COL.C_EQ_STATUS_LOST, "FLAG_LOST")
   Call cls.SetValue(COL.C_FLAG_OPTION, "FLAG_OPINION")
   Call cls.SetValue(COL.C_REMARK, "REMARK")
   Call cls.SetValue(COL.C_METER, "METER")

   ReDim pData(COL.C_COUNT - 1) As String
   mArray.Clear
   For i = 1 To Rowcount
      pData(COL.C_ORDER_NO) = i
      pData(COL.C_AUDIT_ID) = cls.GetValue(COL.C_AUDIT_ID)
      pData(COL.C_DOH_NO) = Format_Machine(cls.GetValue(COL.C_DOH_NO))
      pData(COL.C_DOH_ID) = cls.GetValue(COL.C_DOH_ID)
      pData(COL.C_ENGINE_NUM) = cls.GetValue(COL.C_ENGINE_NUM)

      pData(COL.C_EQ_STATUS) = cls.GetValue(COL.C_EQ_STATUS)
      
      pData(COL.C_LICENSE_NUM) = cls.GetValue(COL.C_LICENSE_NUM)

      pData(COL.C_CHASSIS_NUM) = cls.GetValue(COL.C_CHASSIS_NUM)
      pData(COL.C_ENGINE_CUR_NUM) = cls.GetValue(COL.C_ENGINE_CUR_NUM)
      pData(COL.C_EQ_STATUS_NAME) = getEQStatusName(pData(COL.C_EQ_STATUS))
      
      sOption = cls.GetValue(COL.C_FLAG_OPTION)
      sStatus = pData(COL.C_EQ_STATUS)

      If sStatus = "E" Then
         pData(COL.C_FLAG_EQ_STATUS) = Check_True
      
         pData(COL.C_FLAG_OPINION_KEEP) = Check_False
         pData(COL.C_FLAG_OPINION_SALE) = Check_False
         pData(COL.C_FLAG_OPINION_TRANSFER) = Check_False
      Else
         pData(COL.C_FLAG_EQ_STATUS) = Check_False
      
         Select Case sOption
            Case "1" 'ควรเก็บ
               pData(COL.C_FLAG_OPINION_KEEP) = Check_True
               pData(COL.C_FLAG_OPINION_SALE) = Check_False
               pData(COL.C_FLAG_OPINION_TRANSFER) = Check_False
            Case "2" 'ควรจำหน่าย
               pData(COL.C_FLAG_OPINION_KEEP) = Check_False
               pData(COL.C_FLAG_OPINION_SALE) = Check_True
               pData(COL.C_FLAG_OPINION_TRANSFER) = Check_False
            Case "3" 'ควรโอน
               pData(COL.C_FLAG_OPINION_KEEP) = Check_False
               pData(COL.C_FLAG_OPINION_SALE) = Check_False
               pData(COL.C_FLAG_OPINION_TRANSFER) = Check_True
            Case Else
               pData(COL.C_FLAG_OPINION_KEEP) = Check_False
               pData(COL.C_FLAG_OPINION_SALE) = Check_False
               pData(COL.C_FLAG_OPINION_TRANSFER) = Check_False
         End Select
      End If

      pData(COL.C_EQ_STATUS_LOST) = cls.GetValue(COL.C_EQ_STATUS_LOST)
      If pData(COL.C_EQ_STATUS_LOST) = "Y" Then
         pData(COL.C_EQ_STATUS_LOST) = Check_True
      Else
         pData(COL.C_EQ_STATUS_LOST) = Check_False
      End If
      
      pData(COL.C_RENT_LASTEST_DATE) = ThaiDate(cls.GetValue(COL.C_RENT_LASTEST_DATE))
      pData(COL.C_EQ_IND_ID) = cls.GetValue(COL.C_EQ_IND_ID)
      pData(COL.C_EQ_IND_DATE) = ThaiDate(cls.GetValue(COL.C_EQ_IND_DATE))
      pData(COL.C_METER) = cls.GetValue(COL.C_METER)
      pData(COL.C_REMARK) = cls.GetValue(COL.C_REMARK)

      pData(COL.C_AUDIT_ID) = cls.GetValue(COL.C_AUDIT_ID)
      pData(COL.C_DISPOSAL_DATE) = cls.GetValue(COL.C_DISPOSAL_DATE)
      pData(COL.C_SYSDATE) = cls.GetValue(COL.C_SYSDATE)
      pData(COL.C_RECEIPT_DATE) = cls.GetValue(COL.C_RECEIPT_DATE)
      
      pData(COL.C_OLD_EQ_IND_DATE) = pData(COL.C_EQ_IND_DATE)
      pData(COL.C_OLD_EQ_IND_ID) = pData(COL.C_EQ_IND_ID)
      mArray.Add pData

   Next i
   
   mGridEX.Rebind

   LodeData_BUDGET_YEAR = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LodeData_BUDGET_YEAR")
   Err.Raise gErrhandler.LastErrNo, "LodeData_BUDGET_YEAR", gErrhandler.LastErrMsg
End Function

Private Function LodeData_EQUIPAUDIT() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long: Dim rcode As Long
   Dim Rowcount As Long: Dim sData As String
   Dim sYear As String: Dim pData() As String
   Dim sOption As String: Dim sStatus As String
   Dim pCode As String: Dim pMsg As String
   Dim pMsgDetail As String: Dim sDate_cur As String
   Dim i As Long: Dim sRent_Date As String
   Dim sStatus_Lost As String
   Dim sEq_ind_id As String, sEq_ind_date As String
   Dim sReceipt_date As String, sRemark_Eq As String
   Dim pData2() As String
   Dim strtemp As String
   Dim cls As clsPipeData
   Dim sAuditType As String

   Dim Colcount As Long
   mArray.Clear
   mGridEX.Rebind
   
   LodeData_EQUIPAUDIT = False

   sYear = Trim$(txtYear.Text)

   sAuditType = "Y"
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_EquipAudit", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   '19/10/2004
      
   sDate_cur = UserDateToThai(SASDGetValue(gSaSc, rcode, "SYS_DATE"))

   Rowcount = val(sData)
   Colcount = val(SASDGetValue(gSaSc, rcode, "COL_COUNT"))
   
   mComm1Id = SASDGetValue(gSaSc, rcode, "COMM1_ID")
   mComm2Id = SASDGetValue(gSaSc, rcode, "COMM2_ID")
   mComm3Id = SASDGetValue(gSaSc, rcode, "COMM3_ID")
   
   cboComm1Name.Text = SASDGetValue(gSaSc, rcode, "COMM1_FULL_NAME")
   txtComm1Pos.Text = SASDGetValue(gSaSc, rcode, "COMM1_POS_NAME")
   
   cboComm2Name.Text = SASDGetValue(gSaSc, rcode, "COMM2_FULL_NAME")
   txtComm2Pos.Text = SASDGetValue(gSaSc, rcode, "COMM2_POS_NAME")
   
   cboComm3Name.Text = SASDGetValue(gSaSc, rcode, "COMM3_FULL_NAME")
   txtComm3Pos.Text = SASDGetValue(gSaSc, rcode, "COMM3_POS_NAME")
   
   ReDim pData(COL.C_COUNT - 1) As String
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, Rowcount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(COL.C_DOH_ID, "DOH_ID")
   Call cls.SetValue(COL.C_DOH_NO, "DOH_NO")
   Call cls.SetValue(COL.C_LICENSE_NUM, "LICENSE_NUM")
   Call cls.SetValue(COL.C_CHASSIS_NUM, "CHASSIS_NUM")
   Call cls.SetValue(COL.C_ENGINE_CUR_NUM, "ENGINE_CUR_NUM")
   Call cls.SetValue(COL.C_EQ_STATUS, "EQ_STATUS")
   Call cls.SetValue(COL.C_EQ_IND_DATE, "OLD_EQ_IND_DATE")
   Call cls.SetValue(COL.C_RENT_LASTEST_DATE, "RENT_LATEST_DATE")
   Call cls.SetValue(COL.C_EQ_IND_ID, "OLD_EQ_IND_ID")
   Call cls.SetValue(COL.C_ENGINE_NUM, "ENGINE_NUM")
   Call cls.SetValue(COL.C_DISPOSAL_DATE, "DISPOSAL_DATE")
   Call cls.SetValue(COL.C_SYSDATE, "SYS_DATE")
   Call cls.SetValue(COL.C_RECEIPT_DATE, "RECEIPT_DATE")
   Call cls.SetValue(COL.C_METER, "METER")
   Call cls.SetValue(COL.C_AUDIT_YEAR_REMARK, "AUDIT_YEAR_REMARK")
  
   If Rowcount < 1 Then GoTo BEFORE_EXIT
   
   mArray.Clear
   
   For i = 0 To Rowcount - 1
   
      pData(COL.C_ORDER_NO) = i + 1
      pData(COL.C_DOH_NO) = Format_Machine(cls.GetValue(COL.C_DOH_NO))
      pData(COL.C_DOH_ID) = cls.GetValue(COL.C_DOH_ID)
      pData(COL.C_ENGINE_NUM) = cls.GetValue(COL.C_ENGINE_NUM)

      pData(COL.C_EQ_STATUS) = cls.GetValue(COL.C_EQ_STATUS)

      pData(COL.C_CHASSIS_NUM) = cls.GetValue(COL.C_CHASSIS_NUM)
      pData(COL.C_ENGINE_CUR_NUM) = cls.GetValue(COL.C_ENGINE_CUR_NUM)
      pData(COL.C_EQ_STATUS_NAME) = getEQStatusName(pData(COL.C_EQ_STATUS))
      pData(COL.C_AUDIT_YEAR_REMARK) = cls.GetValue(COL.C_AUDIT_YEAR_REMARK)
      
      pData(COL.C_LICENSE_NUM) = cls.GetValue(COL.C_LICENSE_NUM)
      
      sOption = cls.GetValue(COL.C_FLAG_OPTION)
      sStatus = pData(COL.C_EQ_STATUS)
      
      If sStatus = "E" Then
         pData(COL.C_FLAG_EQ_STATUS) = Check_True
      
         pData(COL.C_FLAG_OPINION_KEEP) = Check_False
         pData(COL.C_FLAG_OPINION_SALE) = Check_False
         pData(COL.C_FLAG_OPINION_TRANSFER) = Check_False
      Else
         pData(COL.C_FLAG_EQ_STATUS) = Check_False
      
         Select Case sOption
            Case "1" 'ควรเก็บ
               pData(COL.C_FLAG_OPINION_KEEP) = Check_True
               pData(COL.C_FLAG_OPINION_SALE) = Check_False
               pData(COL.C_FLAG_OPINION_TRANSFER) = Check_False
            Case "2" 'ควรจำหน่าย
               pData(COL.C_FLAG_OPINION_KEEP) = Check_False
               pData(COL.C_FLAG_OPINION_SALE) = Check_True
               pData(COL.C_FLAG_OPINION_TRANSFER) = Check_False
            Case "3" 'ควรโอน
               pData(COL.C_FLAG_OPINION_KEEP) = Check_False
               pData(COL.C_FLAG_OPINION_SALE) = Check_False
               pData(COL.C_FLAG_OPINION_TRANSFER) = Check_True
            Case Else
               pData(COL.C_FLAG_OPINION_KEEP) = Check_False
               pData(COL.C_FLAG_OPINION_SALE) = Check_False
               pData(COL.C_FLAG_OPINION_TRANSFER) = Check_False
         End Select
      End If

      pData(COL.C_EQ_STATUS_LOST) = cls.GetValue(COL.C_EQ_STATUS_LOST)
      pData(COL.C_RENT_LASTEST_DATE) = ThaiDate(cls.GetValue(COL.C_RENT_LASTEST_DATE))
      pData(COL.C_EQ_IND_ID) = cls.GetValue(COL.C_EQ_IND_ID)
      pData(COL.C_EQ_IND_DATE) = ThaiDate(cls.GetValue(COL.C_EQ_IND_DATE))
      'pData(COL.C_METER) = cls.GetValue(COL.C_METER)
      pData(COL.C_REMARK) = cls.GetValue(COL.C_REMARK)

      pData(COL.C_AUDIT_ID) = cls.GetValue(COL.C_AUDIT_ID)
      pData(COL.C_DISPOSAL_DATE) = cls.GetValue(COL.C_DISPOSAL_DATE)
      pData(COL.C_SYSDATE) = cls.GetValue(COL.C_SYSDATE)
      pData(COL.C_RECEIPT_DATE) = cls.GetValue(COL.C_RECEIPT_DATE)
      
      pData(COL.C_OLD_EQ_IND_DATE) = pData(COL.C_EQ_IND_DATE)
      pData(COL.C_OLD_EQ_IND_ID) = pData(COL.C_EQ_IND_ID)

      mArray.Add pData
   Next i
   
   mGridEX.Rebind

   LodeData_EQUIPAUDIT = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LodeData_EQUIPAUDIT")
   Err.Raise gErrhandler.LastErrNo, "LodeData_EQUIPAUDIT", gErrhandler.LastErrMsg
End Function

Private Function getEQStatusName(Status As String) As String
On Error GoTo ErrHandle

   Select Case Status
      Case gEqStatus.Disposal: getEQStatusName = gEqStatus.DisposalName
      Case gEqStatus.Idle: getEQStatusName = gEqStatus.IdleName
      Case gEqStatus.Lock: getEQStatusName = gEqStatus.LockName
      Case gEqStatus.Lost: getEQStatusName = gEqStatus.LostName
      Case gEqStatus.Rent: getEQStatusName = gEqStatus.rentName
      Case gEqStatus.Repair: getEQStatusName = gEqStatus.RepairName
      Case gEqStatus.Transfer: getEQStatusName = gEqStatus.TransferName
      Case gEqStatus.Wait_Approve: getEQStatusName = gEqStatus.Wait_ApproveName
      Case gEqStatus.Wait_Disposal: getEQStatusName = gEqStatus.Wait_DisposalName
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getEQStatusName")
   Err.Raise gErrhandler.LastErrNo, "getEQStatusName", gErrhandler.LastErrMsg
End Function

Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle

   Validate_Data = False

   If Trim$(txtYear.Text) = "" Then 'ปี
      Call GetResMsg(0, GetMsg(Missing_Data, Label41.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(txtYear.Text) Or Len(txtYear.Text) <> 4 Or val(txtYear.Text) < 2500 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label41.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Validate_Data = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Function Validate_GridData() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Validate_GridData = False
   For i = 1 To mArray.ItemCount
      If Not Validate_Date(mArray.data(i, COL.C_EQ_IND_DATE), False, , "วันที่" & GridData.Columns(COL.C_EQ_IND_DATE + 1).Caption) Then
         mLock.UnlockUI
         GridData.SetFocus
         GridData.row = i
         GridData.COL = (COL.C_EQ_IND_DATE + 1)
         GoTo BEFORE_EXIT
      End If
      
      If mArray.data(i, COL.C_METER) <> "" And Not IsNumeric(mArray.data(i, COL.C_METER)) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, " มิเตอร์ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         GridData.SetFocus
         GridData.row = i
         GridData.COL = (COL.C_METER + 1)
         GoTo BEFORE_EXIT
      End If
      
      If Len(mArray.data(i, COL.C_REMARK)) > 250 Then
         Call MsgBox(" ข้อมูล หมายเหตุ เกิน 250 ตัวอักษร กรุณาระบุใหม่ ", vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         GridData.SetFocus
         GridData.row = i
         GridData.COL = (COL.C_REMARK + 1)
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   Validate_GridData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_GridData")
   Err.Raise gErrhandler.LastErrNo, "Validate_GridData", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         obj.Text = ""
      End If
      If (TypeOf obj Is MaskEdBox) Then
         If obj.Name = mskDate(0).Name Then
            obj.Text = gConstMskDate
         End If
      End If
      If (TypeOf obj Is ComboSelect) Then
         obj.Text = ""
      End If
   Next obj
   mArray.Clear
   mGridEX.Rebind
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDataNon_txtYear()
On Error GoTo ErrHandle

   Dim obj As control

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         If obj.Name <> "txtYear" Then
            obj.Text = ""
         End If
      End If
      If TypeOf obj Is ComboSelect Then
               obj.Text = ""
       End If
      If (TypeOf obj Is MaskEdBox) Then
         If obj.Name = mskDate(0).Name Then
            obj.Text = gConstMskDate
         End If
      End If
   Next obj
   mArray.Clear
   mGridEX.Rebind
   mFLAG_EQ_IND = ""
   mAUDIT_ID = ""

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDataNon_txtYear")
   Err.Raise gErrhandler.LastErrNo, "ClearDataNon_txtYear", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Dim obj As control

   Select Case p_iActMode
      Case Initial
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.Name <> txtYear.Name Then
                  obj.Locked = True
                  obj.enabled = False
               Else
                  obj.Locked = False
                  obj.enabled = True
               End If
            End If
            If TypeOf obj Is GridEx Then
               obj.enabled = True
            End If
            If TypeOf obj Is ComboSelect Then
               obj.enabled = False
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = False
               cmdDate(obj.Index).enabled = False
            End If
            
         Next obj
         
      Case Add
         
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.Name = txtYear.Name Then
                  obj.Locked = True
                  obj.enabled = False
               Else
                  obj.Locked = False
                  obj.enabled = True
               End If
            End If
            If TypeOf obj Is GridEx Then
               obj.enabled = True
            End If
            If TypeOf obj Is ComboSelect Then
               obj.enabled = True 'gCurrBudgetEquipType = "B"
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = True
               cmdDate(obj.Index).enabled = True
            End If
         Next obj

         '         If gCurrBudgetEquipType = "B" Then
         'txtComm1Pos.Locked = False
         'txtComm2Pos.Locked = False
         'txtComm3Pos.Locked = False
         '         End If
      Case Edit
         
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.Name = txtYear.Name Then
                  obj.Locked = True
                  obj.enabled = False
               Else
                  obj.Locked = False
                  obj.enabled = True
               End If
            End If
            If TypeOf obj Is GridEx Then
               obj.enabled = True
            End If
            If TypeOf obj Is ComboSelect Then
               obj.enabled = True ' gCurrBudgetEquipType = "B"
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = True
               cmdDate(obj.Index).enabled = True
            End If
         Next obj
      
         'If gCurrBudgetEquipType = "B" Then
         'txtComm1Pos.Locked = False
         'txtComm2Pos.Locked = False
         'txtComm3Pos.Locked = False
         'End If

      Case Ready
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.Name <> txtYear.Name Then
                  obj.Locked = True
                  obj.enabled = False
               Else
                  obj.Locked = False
                  obj.enabled = True
               End If
            End If
            If TypeOf obj Is GridEx Then
               obj.enabled = True
            End If
            If TypeOf obj Is ComboSelect Then
               obj.enabled = False
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = False
               cmdDate(obj.Index).enabled = False
            End If
         Next obj

   End Select
   
   txtCreateUser.Locked = True
   txtCreateDate.Locked = True
   txtUpdateUser.Locked = True
   txtUpdateDate.Locked = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton_HaveData()
On Error GoTo ErrHandle

   If mArray.ItemCount > 0 Then
      cmdEdit.enabled = cBoolTag(cmdEdit.tag)
      cmdDelete.enabled = cBoolTag(cmdDelete.tag)
      cmdPrint.enabled = cBoolTag(cmdPrint.tag)
      cmdAdd.enabled = False
      If mFLAG_EQ_IND = "N" Then    '-สามารปรับสภาพได้ ถ้า  FLAG_EQ_IND= 'N'
         cmdFlag.enabled = cBoolTag(cmdFlag.tag)
         cmdFlag.Visible = cBoolTag(cmdFlag.tag)
         cmdNoFlag.enabled = False
         cmdNoFlag.Visible = False
         If iMode = Add Or iMode = Edit Then
            Call Change_Check_Box("Edit")
         Else
            Call Change_Check_Box("Edit_non")
         End If
      Else
         iMode = Initial
         Call SetModeButton(Me, iMode)
         Call SetButton(iMode)
         Call Change_Check_Box("Edit_non")
         cmdPrint.enabled = cBoolTag(cmdPrint.tag)
         cmdPrint.Visible = True
         cmdFlag.enabled = False
         cmdFlag.Visible = False
         cmdNoFlag.enabled = True And cBoolTag(cmdNoFlag.tag)
         cmdNoFlag.Visible = True And cBoolTag(cmdNoFlag.tag)
      End If
   Else
      cmdEdit.enabled = False
      cmdDelete.enabled = False
      cmdPrint.enabled = False
      cmdAdd.enabled = cBoolTag(cmdAdd.tag)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton_HaveData")
   Err.Raise gErrhandler.LastErrNo, "SetButton_HaveData", gErrhandler.LastErrMsg
End Sub

Private Sub SetModeButton(pForm As Form, pMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Dim ctl As control
   Dim strName As String
   Dim blnPermission As Boolean

   For Each ctl In pForm
      With ctl
         strName = .Name
         blnPermission = cBoolTag(.tag)
         If TypeOf ctl Is CommandButton Then
            If pMode = Initial Then ' ถ้ามีการแก้ไขรบกวนแจ้งให้ทราบโดยทั่วกัน  NO CHANGE
               Select Case strName
                  Case "cmdAdd"
                     .Visible = False
                     .enabled = False And blnPermission
                  Case "cmdEdit"
                     .Visible = False
                     .enabled = False And blnPermission
                  Case "cmdDelete"
                     .Visible = False
                     .enabled = False And blnPermission
                  Case "cmdSearch"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdPrint"
                     .Visible = False
                     .enabled = False And blnPermission
                  Case "cmdFlag"
                     .Visible = False
                     .enabled = False And blnPermission
                  Case "cmdNoFlag"
                     .Visible = False
                     .enabled = False And blnPermission
                  Case "cmdRunResalt"
                     .Visible = False
                     .enabled = False And blnPermission
                  Case "cmdSave"
                     .Visible = False
                     .enabled = False
                  Case "cmdCancel"
                     .Visible = False
                     .enabled = False
                  Case "cmdExit"
                     .Visible = True
                     .enabled = True
               End Select

            ElseIf pMode = Add Then ' ถ้ามีการแก้ไขรบกวนแจ้งให้ทราบโดยทั่วกัน  NO CHANGE
               Select Case strName
                  Case "cmdAdd"
                     .Visible = True
                     .enabled = False
                  Case "cmdEdit"
                     .Visible = False
                     .enabled = False
                  Case "cmdFlag"
                     .Visible = False
                     .enabled = False
                  Case "cmdNoFlag"
                     .Visible = False
                     .enabled = False
                  Case "cmdDelete"
                     .Visible = False
                     .enabled = False
                  Case "cmdSearch"
                     .Visible = False
                     .enabled = False
                  Case "cmdPrint"
                     .Visible = False
                     .enabled = False
                  Case "cmdRunResalt"
                     .Visible = False
                     .enabled = False
                  Case "cmdSave"
                     .Visible = True
                     .enabled = True
                  Case "cmdCancel"
                     .Visible = True
                     .enabled = True
                  Case "cmdExit"
                     .Visible = False
                     .enabled = False
               End Select

            ElseIf pMode = Edit Then ' ถ้ามีการแก้ไขรบกวนแจ้งให้ทราบโดยทั่วกัน  NO CHANGE
               Select Case strName
                  Case "cmdAdd"
                     .Visible = False
                     .enabled = False
                  Case "cmdEdit"
                     .Visible = True
                     .enabled = False
                  Case "cmdFlag"
                     .Visible = False
                     .enabled = False
                  Case "cmdNoFlag"
                     .Visible = False
                     .enabled = False
                  Case "cmdDelete"
                     .Visible = False
                     .enabled = False
                  Case "cmdSearch"
                     .Visible = False
                     .enabled = False
                  Case "cmdPrint"
                     .Visible = False
                     .enabled = False
                  Case "cmdRunResalt"
                     .Visible = False
                     .enabled = False
                  Case "cmdSave"
                     .Visible = True
                     .enabled = True
                  Case "cmdCancel"
                     .Visible = True
                     .enabled = True
                  Case "cmdExit"
                     .Visible = False
                     .enabled = False
               End Select 'Select Case strName

            ElseIf pMode = Ready Then ' ถ้ามีการแก้ไขรบกวนแจ้งให้ทราบโดยทั่วกัน  NO CHANGE
               Select Case strName
                  Case "cmdAdd"
                     .Visible = False
                     .enabled = False
                  Case "cmdEdit"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdFlag"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdNoFlag"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdDelete"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdSearch"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdPrint"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdRunResalt"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdSave"
                     .Visible = False
                     .enabled = False
                  Case "cmdCancel"
                     .Visible = False
                     .enabled = False
                  Case "cmdExit"
                     .Visible = True
                     .enabled = True
               End Select 'Select Case strName

            End If 'If pMode = modeView Then
         End If 'If TypeOf ctl Is CommandButton Then
      End With 'With ctl
   Next ctl

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeButton")
   Err.Raise gErrhandler.LastErrNo, "SetModeButton", gErrhandler.LastErrMsg
End Sub

Private Function InsertData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String

   InsertData = False

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_InsEquipAudit", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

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

   UpdateData = False

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_ID", mAUDIT_ID) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_UpdEquipAudit", pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function Input_InsVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle

   Dim sDoh_No  As String: Dim sCHASSIS_NUM  As String: Dim sENGINE_CUR_NUM As String
   Dim sEQ_STATUS As String: Dim sEQ_STATUS_LOST As String: Dim sRENT_LATEST_DATE As String
   Dim sEq_ind_id As String: Dim sEq_ind_date As String: Dim sFLAG_OPINION As String
   Dim sMeter As String: Dim sJN2_DOC_DATE As String: Dim sENGINE_NUM As String
   Dim sDOH_ID As String: Dim sOLD_EQ_IND_ID As String: Dim sROWS As Long
   Dim sCOLUMNS  As String: Dim sFLAG_EQ_IND As String: Dim sAUDIT_ID As String: Dim sREMARK As String
   Dim i As Long: Dim sYear As String: Dim sOLD_EQ_IND_DATE As String: Dim sLOST_FLAG As String
   Dim sComm1Name As String
   Dim sComm1Pos As String
   Dim sComm2Name As String
   Dim sComm2Pos As String
   Dim sComm3Name As String
   Dim sComm3Pos As String
   Dim sDateStart As String
   Dim sDateEnd As String
   Dim sAuditYearRemark As String

   Dim sAuditType As String

   Input_InsVarData = False

   sROWS = 0
   sAuditType = "Y"
   
   sComm1Name = Trim$(cboComm1Name.Text)
   sComm1Pos = Trim$(txtComm1Pos.Text)
   sComm2Name = Trim$(cboComm2Name.Text)
   sComm2Pos = Trim$(txtComm2Pos.Text)
   sComm3Name = Trim$(cboComm3Name.Text)
   sComm3Pos = Trim$(txtComm3Pos.Text)
   
   If mskDate(CD_START_DATE).Text <> gConstMskDate Then
      sDateStart = DateDMY2YMD(mskDate(CD_START_DATE).Text)
   Else
      sDateStart = ""
   End If
   
   If mskDate(CD_END_DATE).Text <> gConstMskDate Then
      sDateEnd = DateDMY2YMD(mskDate(CD_END_DATE).Text)
   Else
      sDateEnd = ""
   End If
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   For i = 1 To mArray.ItemCount
      
      sDOH_ID = mArray(i, COL.C_DOH_ID)
      sCHASSIS_NUM = mArray(i, COL.C_CHASSIS_NUM)
      sENGINE_CUR_NUM = mArray(i, COL.C_ENGINE_CUR_NUM)
      sEQ_STATUS = mArray(i, COL.C_EQ_STATUS)
      sRENT_LATEST_DATE = mArray(i, COL.C_RENT_LASTEST_DATE)
      If sRENT_LATEST_DATE <> "" Then
         sRENT_LATEST_DATE = DateDMY2YMD(sRENT_LATEST_DATE)
      End If
       
      sEq_ind_id = mArray(i, COL.C_EQ_IND_ID)
      sEq_ind_date = mArray(i, COL.C_EQ_IND_DATE)
      If sEq_ind_date <> "" Then
         sEq_ind_date = DateDMY2YMD(sEq_ind_date)
      End If
      sOLD_EQ_IND_ID = mArray(i, COL.C_OLD_EQ_IND_ID)
      sOLD_EQ_IND_DATE = mArray(i, COL.C_EQ_IND_DATE)
      
      If sOLD_EQ_IND_DATE <> "" Then
         sOLD_EQ_IND_DATE = DateDMY2YMD(sOLD_EQ_IND_DATE)
      End If
      
      sENGINE_NUM = mArray(i, COL.C_ENGINE_NUM)
      sEQ_STATUS_LOST = mArray(i, COL.C_EQ_STATUS_LOST)
      If sEQ_STATUS_LOST <> "" And sEQ_STATUS_LOST <> "0" Then
         sEQ_STATUS_LOST = gSTATUS_OK
         sFLAG_OPINION = ""
      Else
         sEQ_STATUS_LOST = gSTATUS_CANCEL
         sFLAG_OPINION = ""
         If mArray(i, COL.C_FLAG_OPINION_KEEP) <> "" And mArray(i, COL.C_FLAG_OPINION_KEEP) <> "0" Then
            sFLAG_OPINION = "1"
         ElseIf mArray(i, COL.C_FLAG_OPINION_SALE) <> "" And mArray(i, COL.C_FLAG_OPINION_SALE) <> "0" Then
            sFLAG_OPINION = "2"
         ElseIf mArray(i, COL.C_FLAG_OPINION_TRANSFER) <> "" And mArray(i, COL.C_FLAG_OPINION_TRANSFER) <> "0" Then
            sFLAG_OPINION = "3"
         End If
      End If
      If sEQ_STATUS = "" Then
         sEQ_STATUS = sEQ_STATUS
      End If
      
      sMeter = mArray(i, COL.C_METER)
      sREMARK = mArray(i, COL.C_REMARK)
      sAuditYearRemark = mArray(i, COL.C_AUDIT_YEAR_REMARK)
      If Not SASDAddVar_Array(gSaSc, pSASD, "AUDIT_YEAR_REMARK", sAuditYearRemark, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "DOH_ID", sDOH_ID, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "CHASSIS_NUM", sCHASSIS_NUM, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "ENGINE_NUM", sENGINE_NUM, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "ENGINE_CUR_NUM", sENGINE_CUR_NUM, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_STATUS", sEQ_STATUS, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_LATEST_DATE", sRENT_LATEST_DATE, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_IND_ID", sEq_ind_id, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_IND_DATE", sEq_ind_date, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "OLD_EQ_IND_ID", sOLD_EQ_IND_ID, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "OLD_EQ_IND_DATE", sOLD_EQ_IND_DATE, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "JN2_DOC_DATE", sJN2_DOC_DATE, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "FLAG_LOST", sEQ_STATUS_LOST, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "FLAG_OPINION", sFLAG_OPINION, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "METER", sMeter, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "REMARK", sREMARK, sROWS) Then GoTo BEFORE_EXIT

      sROWS = sROWS + 1
   Next i

   sFLAG_EQ_IND = Trim$(gSTATUS_CANCEL)
   sAUDIT_ID = Trim$(mAUDIT_ID)
   sYear = Trim$(txtYear.Text)
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ROWS", sROWS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FLAG_EQ_IND", sFLAG_EQ_IND) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_ID", sAUDIT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", Org_Center) Then GoTo BEFORE_EXIT
 
   ' ครั้งที่ตรวจสอบครุภัณฑ์ กรณี audit_type = Y นี้กำหนดเป็น 0
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_NO", "0") Then GoTo BEFORE_EXIT
   ' ประจำปี = "Y"
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_TYPE", sAuditType) Then GoTo BEFORE_EXIT
   ' ประจำปี DOC_NO = BUDGET_YEAR
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sYear) Then GoTo BEFORE_EXIT
  
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_DATE_FROM", sDateStart) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_DATE_TO", sDateEnd) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMM1_NAME", sComm1Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMM1_POS", sComm1Pos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMM2_NAME", sComm2Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMM2_POS", sComm2Pos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMM3_NAME", sComm3Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMM3_POS", sComm3Pos) Then GoTo BEFORE_EXIT
   'Y = ปรับสภาพแล้ว  n = ยังไม่ปรับสภาพ
   If Not SASDAddVar(gSaSc, pSASD, "UPD_EQUIP_STATUS", gSTATUS_CANCEL) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT_N", mArray.ItemCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_NO", "0") Then GoTo BEFORE_EXIT
   
   Input_InsVarData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Input_InsVarData")
   Err.Raise gErrhandler.LastErrNo, "Input_InsVarData", gErrhandler.LastErrMsg
End Function

Private Function Input_UpdVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle

   Dim sDoh_No  As String: Dim sCHASSIS_NUM  As String: Dim sENGINE_CUR_NUM As String
   Dim sEQ_STATUS As String: Dim sEQ_STATUS_LOST As String: Dim sRENT_LATEST_DATE As String
   Dim sEq_ind_id As String: Dim sEq_ind_date As String: Dim sFLAG_OPINION As String
   Dim sMeter As String: Dim sJN2_DOC_DATE As String: Dim sENGINE_NUM As String
   Dim sDOH_ID As String: Dim sOLD_EQ_IND_ID As String: Dim sROWS As Long
   Dim sCOLUMNS  As String: Dim sFLAG_EQ_IND As String: Dim sAUDIT_ID As String
   Dim i As Long: Dim sYear As String: Dim sOLD_EQ_IND_DATE As String
   Input_UpdVarData = False

   sROWS = 0
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   For i = 1 To mArray.ItemCount
   
      sDoh_No = Format_Machine(Trim$(mArray.data(i, COL.C_DOH_NO)), False)
      sCHASSIS_NUM = Trim$(mArray.data(i, COL.C_CHASSIS_NUM))
      sENGINE_CUR_NUM = Trim$(mArray.data(i, COL.C_ENGINE_CUR_NUM))

      sEQ_STATUS = Trim$(mArray.data(i, COL.C_EQ_STATUS))
      If Trim$(mArray.data(i, COL.C_EQ_STATUS_LOST)) = Check_True Then
         sEQ_STATUS_LOST = Trim$("Y")
      ElseIf Trim$(mArray.data(i, COL.C_EQ_STATUS_LOST)) = Check_False Then
         sEQ_STATUS_LOST = Trim$("N")
      End If
      
      If Trim$(mArray.data(i, COL.C_RENT_LASTEST_DATE)) <> "" Then
         sRENT_LATEST_DATE = DateDMY2YMD(Trim$(mArray.data(i, COL.C_RENT_LASTEST_DATE)))
      Else
         sRENT_LATEST_DATE = ""
      End If
      
      sEq_ind_id = Trim$(mArray.data(i, COL.C_EQ_IND_ID))
      If Trim$(mArray.data(i, COL.C_EQ_IND_DATE)) <> "" Then
         sEq_ind_date = DateDMY2YMD(Trim$(mArray.data(i, COL.C_EQ_IND_DATE)))
      Else
         sEq_ind_date = ""
      End If
      If Trim$(mArray.data(i, COL.C_FLAG_OPINION_KEEP)) = Check_True Then
         sFLAG_OPINION = gAuditOpinion.Keep
      ElseIf Trim$(mArray.data(i, COL.C_FLAG_OPINION_SALE)) = Check_True Then
         sFLAG_OPINION = gAuditOpinion.Disposal
      ElseIf Trim$(mArray.data(i, COL.C_FLAG_OPINION_TRANSFER)) = Check_True Then
         sFLAG_OPINION = gAuditOpinion.Transfer
      Else
         sFLAG_OPINION = Trim$("")
      End If
   
      sMeter = Trim$(mArray.data(i, COL.C_METER))
      'sJN2_DOC_DATE = Trim$(MArray.Data(i, COL.C_JN2_DOC_DATE))
      sENGINE_NUM = Trim$(mArray.data(i, COL.C_ENGINE_NUM))
      sDOH_ID = Trim$(mArray.data(i, COL.C_REMARK))
      sOLD_EQ_IND_ID = Trim$(mArray.data(i, COL.C_OLD_EQ_IND_ID))
      sOLD_EQ_IND_DATE = Trim$(mArray.data(i, COL.C_OLD_EQ_IND_DATE))

      If Not SASDAddVar_Array(gSaSc, pSASD, "DOH_ID", sDOH_ID, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "DOH_NO", sDoh_No, sROWS) Then GoTo BEFORE_EXIT
      If Trim$(sCHASSIS_NUM) <> "" Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "CHASSIS_NUM", sCHASSIS_NUM, sROWS) Then GoTo BEFORE_EXIT
      End If
      If Trim$(sENGINE_CUR_NUM) <> "" Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "ENGINE_CUR_NUM", sENGINE_CUR_NUM, sROWS) Then GoTo BEFORE_EXIT
      End If
      If Trim$(sENGINE_NUM) <> "" Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "ENGINE_NUM", sENGINE_NUM, sROWS) Then GoTo BEFORE_EXIT
      End If
      If Trim$(sEQ_STATUS) <> "" Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_STATUS", sEQ_STATUS, sROWS) Then GoTo BEFORE_EXIT
      End If
      If Trim$(sEQ_STATUS_LOST) <> "" Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_STATUS_LOST", sEQ_STATUS_LOST, sROWS) Then GoTo BEFORE_EXIT
      End If
      If Trim$(sRENT_LATEST_DATE) <> "" Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_LATEST_DATE", sRENT_LATEST_DATE, sROWS) Then GoTo BEFORE_EXIT
      End If
      If Trim$(sJN2_DOC_DATE) <> "" Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "JN2_DOC_DATE", sJN2_DOC_DATE, sROWS) Then GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_IND_ID", sEq_ind_id, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "OLD_EQ_IND_ID", sOLD_EQ_IND_ID, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_IND_DATE", sEq_ind_date, sROWS) Then GoTo BEFORE_EXIT
      If Trim$(sFLAG_OPINION) <> "" Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "FLAG_OPINION", sFLAG_OPINION, sROWS) Then GoTo BEFORE_EXIT
      End If
      If Trim$(sMeter) <> "" Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "REMARK", sMeter, sROWS) Then GoTo BEFORE_EXIT
      End If
      If Trim$(sOLD_EQ_IND_DATE) <> "" Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "OLD_EQ_IND_DATE", sOLD_EQ_IND_DATE, sROWS) Then GoTo BEFORE_EXIT
      End If
      sROWS = sROWS + 1
   Next i

   sFLAG_EQ_IND = Trim$(mFLAG_EQ_IND)
   sAUDIT_ID = Trim$(mAUDIT_ID)
   sYear = Trim$(txtYear.Text)
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ROWS", sROWS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FLAG_EQ_IND", sFLAG_EQ_IND) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_ID", sAUDIT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", Org_Center) Then GoTo BEFORE_EXIT

   Input_UpdVarData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Input_UpdVarData")
   Err.Raise gErrhandler.LastErrNo, "Input_UpdVarData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim sData As String
   Dim pSASD As Long
   Dim rcode As Long
   Dim sBUDGET_YEAR As String

   DeleteData = False

   sBUDGET_YEAR = Trim$(txtYear.Text)

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREATE_DATETIME", createDateTime) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_ID", mAUDIT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_NO", "0") Then GoTo BEFORE_EXIT
   'ประจำปี AUDIT_TYPE  = Y
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_TYPE", "Y") Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_DelEquipAudit", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function E1_ApprEquipAudit() As Boolean
On Error GoTo ErrHandle

   Dim sData As String
   Dim pSASD As Long
   Dim rcode As Long
   Dim sAUDIT_ID As String

   E1_ApprEquipAudit = False

   sAUDIT_ID = Trim$(mAUDIT_ID)

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_ID", sAUDIT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_NO", "0") Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "CREATE_DATETIME", createDateTime) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_ID", mAUDIT_ID) Then GoTo BEFORE_EXIT
   'ประจำปี AUDIT_TYPE  = Y
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_TYPE", "Y") Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtYear.Text)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E1_ApprEquipAudit", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Run_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

   E1_ApprEquipAudit = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "E1_ApprEquipAudit")
   Err.Raise gErrhandler.LastErrNo, "E1_ApprEquipAudit", gErrhandler.LastErrMsg
End Function

Private Function E1_CancelApprEquipAudit() As Boolean
On Error GoTo ErrHandle

   Dim sData As String
   Dim pSASD As Long
   Dim rcode As Long
   Dim sAUDIT_ID As String

   E1_CancelApprEquipAudit = False

   sAUDIT_ID = Trim$(mAUDIT_ID)

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_ID", sAUDIT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREATE_DATETIME", createDateTime) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_ID", mAUDIT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_NO", "0") Then GoTo BEFORE_EXIT
   'ประจำปี AUDIT_TYPE  = Y
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_TYPE", "Y") Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtYear.Text)) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_CancelApprEquipAudit", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Run_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

   E1_CancelApprEquipAudit = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "E1_CancelApprEquipAudit")
   Err.Raise gErrhandler.LastErrNo, "E1_CancelApprEquipAudit", gErrhandler.LastErrMsg
End Function

Private Sub Change_Check_Box(ByVal enumEdit As String)
On Error GoTo ErrHandle

   If enumEdit = "Edit_non" Then
      GridData.Columns(COL.C_EQ_STATUS_LOST + 1).EditType = jgexEditNone
      GridData.Columns(COL.C_EQ_IND_ID + 1).EditType = jgexEditNone
      GridData.Columns(COL.C_EQ_IND_DATE + 1).EditType = jgexEditNone
      GridData.Columns(COL.C_FLAG_OPINION_KEEP + 1).EditType = jgexEditNone
      GridData.Columns(COL.C_FLAG_OPINION_SALE + 1).EditType = jgexEditNone
      GridData.Columns(COL.C_FLAG_OPINION_TRANSFER + 1).EditType = jgexEditNone
      GridData.Columns(COL.C_METER + 1).EditType = jgexEditNone
      GridData.Columns(COL.C_REMARK + 1).EditType = jgexEditNone
      
      mGridEX.Prompt_Clear
      mGridEX.Rebind
   ElseIf enumEdit = "Edit" Then
      GridData.Columns(COL.C_EQ_STATUS_LOST + 1).EditType = jgexEditCheckBox
      GridData.Columns(COL.C_EQ_IND_ID + 1).EditType = jgexEditDropDown
      GridData.Columns(COL.C_EQ_IND_DATE + 1).EditType = jgexEditTextBox
      GridData.Columns(COL.C_FLAG_OPINION_KEEP + 1).EditType = jgexEditCheckBox
      GridData.Columns(COL.C_FLAG_OPINION_SALE + 1).EditType = jgexEditCheckBox
      GridData.Columns(COL.C_FLAG_OPINION_TRANSFER + 1).EditType = jgexEditCheckBox
      GridData.Columns(COL.C_METER + 1).EditType = jgexEditTextBox
      GridData.Columns(COL.C_REMARK + 1).EditType = jgexEditTextBox
      
      mGridEX.Prompt_Clear
      mGridEX.Prompt_Add (COL.C_EQ_STATUS_LOST + 1)
      mGridEX.Prompt_Add (COL.C_EQ_IND_ID + 1)
      mGridEX.Prompt_Add (COL.C_EQ_IND_DATE + 1)
      mGridEX.Prompt_Add (COL.C_FLAG_OPINION_KEEP + 1)
      mGridEX.Prompt_Add (COL.C_FLAG_OPINION_SALE + 1)
      mGridEX.Prompt_Add (COL.C_FLAG_OPINION_TRANSFER + 1)
      mGridEX.Prompt_Add (COL.C_METER + 1)
      mGridEX.Prompt_Add (COL.C_REMARK + 1)
      mGridEX.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Change_Check_Box")
   Err.Raise gErrhandler.LastErrNo, "Change_Check_Box", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData2() As Boolean
On Error GoTo ErrHandle

   Dim cls As clsValidateCboOfficer
   
   ValidateData2 = False
   If Not Validate_Date(mskDate(CD_START_DATE).Text, False, , Label1.Caption, , False) Then
      mLock.UnlockUI
      If mskDate(CD_START_DATE).enabled Then
         mskDate(CD_START_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CD_END_DATE).Text, False, , Label3.Caption, , False) Then
      mLock.UnlockUI
      If mskDate(CD_END_DATE).enabled Then
         mskDate(CD_END_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Set cls = New clsValidateCboOfficer
   If gCurrBudgetEquipType = "B" Then
   
      If Not cls.AddCombo(cboComm1Name, True) Then
         mLock.UnlockUI
         cboComm1Name.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not cls.AddCombo(cboComm2Name, True) Then
         mLock.UnlockUI
         cboComm2Name.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not cls.AddCombo(cboComm3Name, True) Then
         mLock.UnlockUI
         cboComm3Name.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not cls.Validate Then
         mLock.UnlockUI
         cboComm1Name.SetFocus
         GoTo BEFORE_EXIT
      End If
      
   End If
   
   ValidateData2 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData2")
   Err.Raise gErrhandler.LastErrNo, "ValidateData2", gErrhandler.LastErrMsg
End Function

Private Function Validate_Date2(ByRef pData As String, ByRef pCaption As String) As Boolean
On Error GoTo ErrHandle

   Dim lYear As Long
   Dim lMonth As Long
   Dim lDay As Long

   Validate_Date2 = False
   
   pData = Trim$(pData)
   If InStr(pData, "") = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, pCaption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   If InStr(pData, "/") = 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, " [DD/MM/YYYY พ.ศ.]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   lYear = val(Right$(pData, 4))
   lMonth = val(Mid(pData, 4, 2))
   lDay = val(Left$(pData, 2))
   
   If val(lDay) > 31 Or val(lMonth) > 12 Or val(lYear) < val(gConstYearLimit) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, " [DD/MM/YYYY พ.ศ. ไม่น้อยกว่า 2400]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   pData = Format$(lDay, "00") & "/" & Format$(lMonth, "00") & "/" & Format$(lYear - 543, "0000")
   
   If Not Validate_Date(pData) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, " [DD/MM/YYYY พ.ศ.]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   Validate_Date2 = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Date2")
   Err.Raise gErrhandler.LastErrNo, "Validate_Date2", gErrhandler.LastErrMsg
End Function

