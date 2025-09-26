VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS146 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7845
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11940
   LinkTopic       =   "Form1"
   ScaleHeight     =   7845
   ScaleWidth      =   11940
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   14
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   17
      Top             =   7200
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   16
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   15
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   13
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   12
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   11
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   18
      Top             =   0
      Width           =   11715
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   3
         Left            =   3720
         Style           =   1  'Graphical
         TabIndex        =   41
         Top             =   600
         Width           =   465
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   2
         Left            =   6180
         Style           =   1  'Graphical
         TabIndex        =   40
         Top             =   600
         Width           =   465
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Height          =   1545
         Left            =   150
         TabIndex        =   30
         Top             =   4530
         Width           =   11505
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   350
            Left            =   10110
            TabIndex        =   8
            Top             =   240
            Width           =   1245
         End
         Begin EMS.SmartTextBox txtOrg_name 
            Height          =   315
            Left            =   3240
            TabIndex        =   38
            Top             =   240
            Width           =   5295
            _ExtentX        =   9340
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.CheckBox chkAllowCancel 
            BackColor       =   &H00FFFFFF&
            Caption         =   "อนุญาตให้ยกเลิก"
            Height          =   255
            Left            =   1920
            TabIndex        =   7
            Top             =   1020
            Width           =   1935
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   5910
            Style           =   1  'Graphical
            TabIndex        =   34
            Top             =   630
            Width           =   465
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   3150
            Style           =   1  'Graphical
            TabIndex        =   32
            Top             =   630
            Width           =   465
         End
         Begin VB.CommandButton cmdLookUp 
            Caption         =   "..."
            Height          =   315
            Left            =   2790
            TabIndex        =   31
            Top             =   240
            Width           =   375
         End
         Begin MSMask.MaskEdBox MskOrg_id 
            Height          =   315
            Left            =   1890
            TabIndex        =   4
            Top             =   240
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   1
            Left            =   1920
            TabIndex        =   5
            Top             =   630
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   4680
            TabIndex        =   6
            Top             =   630
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.CommandButton cmdDelDetail 
            Caption         =   "ลบรายการ"
            Height          =   350
            Left            =   10110
            TabIndex        =   10
            Top             =   960
            Width           =   1245
         End
         Begin VB.CommandButton cmdDetailSave 
            Caption         =   "บันทึกรายการ"
            Height          =   350
            Left            =   10110
            TabIndex        =   9
            Top             =   600
            Width           =   1245
         End
         Begin VB.CommandButton cmdDetailCancel 
            Caption         =   "ยกเลิกรายการ"
            Height          =   350
            Left            =   10110
            TabIndex        =   44
            Top             =   960
            Width           =   1245
         End
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   350
            Left            =   10110
            TabIndex        =   39
            Top             =   600
            Width           =   1245
         End
         Begin VB.Label lblSub 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   240
            TabIndex        =   37
            Top             =   240
            Width           =   1575
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่เริ่มบันทึก"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   120
            TabIndex        =   36
            Top             =   630
            Width           =   1695
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "อนุญาต"
            Height          =   255
            Left            =   1080
            TabIndex        =   35
            Top             =   1020
            Width           =   735
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงวันที่"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   3840
            TabIndex        =   33
            Top             =   630
            Width           =   735
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   120
         TabIndex        =   20
         Top             =   6120
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Index           =   0
            Left            =   600
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   90
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   32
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
            Left            =   3300
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   90
            Width           =   2055
            _ExtentX        =   3625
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
            Left            =   6240
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   90
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   32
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
            Left            =   9300
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   90
            Width           =   2055
            _ExtentX        =   3625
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
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   28
            Top             =   90
            Width           =   735
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   27
            Top             =   90
            Width           =   915
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   26
            Top             =   90
            Width           =   855
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   25
            Top             =   90
            Width           =   555
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   435
         Left            =   120
         TabIndex        =   19
         Top             =   6120
         Width           =   11355
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   2490
         TabIndex        =   0
         Top             =   240
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   9999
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
      Begin GridEX20.GridEX grdData 
         Height          =   3585
         Left            =   120
         TabIndex        =   3
         Top             =   960
         Width           =   11505
         _ExtentX        =   20294
         _ExtentY        =   6324
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS146.frx":0000
         FormatStyle(2)  =   "frmEMSS146.frx":015C
         FormatStyle(3)  =   "frmEMSS146.frx":020C
         FormatStyle(4)  =   "frmEMSS146.frx":02C0
         FormatStyle(5)  =   "frmEMSS146.frx":0398
         FormatStyle(6)  =   "frmEMSS146.frx":0450
         FormatStyle(7)  =   "frmEMSS146.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS146.frx":0550
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   3
         Left            =   2490
         TabIndex        =   1
         Top             =   600
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   2
         Left            =   4950
         TabIndex        =   2
         Top             =   600
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   4110
         TabIndex        =   43
         Top             =   600
         Width           =   735
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่เริ่มบันทึกประจำปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   135
         TabIndex        =   42
         Top             =   600
         Width           =   2325
      End
      Begin VB.Label Label41 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   1470
         TabIndex        =   29
         Top             =   240
         Width           =   990
      End
   End
End
Attribute VB_Name = "frmEMSS146"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME As String = "กำหนดช่วงเวลาการตรวจสอบครุภัณฑ์ประจำปี"
Private Const SCREEN_ID As String = "EMSS146"
Private Const MODULE_NAME As String = "frmEMSS146"

Private Const CONST_COL_COUNT = 8
Private Const CONST_COL_SEQ = 0
Private Const CONST_COL_ORG_CODE = 1
Private Const CONST_COL_ORG_NAME = 2
Private Const CONST_COL_AUDIT_ORG_FROM_DATE = 3
Private Const CONST_COL_AUDIT_ORG_TO_DATE = 4
Private Const CONST_COL_FLAG_ALLOW_CANCEL = 5
Private Const CONST_COL_ORG_ID = 6
Private Const CONST_COL_AUDIT_PERIOD_ORG_ID = 7
  
Private Const CD_AUDIT_FROM_DATE = 3
Private Const CD_AUDIT_TO_DATE = 2
Private Const CD_AUDIT_ORG_FROM_DATE = 1
Private Const CD_AUDIT_ORG_TO_DATE = 0

Private Const STATUS_Y_DESC = "อนุญาตให้ยกเลิก"
Private Const STATUS_N_DESC = "ไม่อนุญาตให้ยกเลิก"

Private mCheckFromLoad As Boolean
Private iMode As Enum_ScrMode
Private iModeDetail As Enum_ScrMode
Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private CurrentRow As Long
Private mORG_ID As String
Private mAUDIT_PERIOD_ID As String

Private mBudgetEquipType As String

Public Property Let LET_BUDGET_EQUIP_TYPE(value As String)
   mBudgetEquipType = value
End Property

Private Sub cmdAdd_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   iMode = Add
   Call modUtil.SetMode(Me, iMode)
   Call SetButton(iMode)
   mCArray.Clear
   mCGridEx.Rebind
   mLock.UnlockUI
   txtBudgetYear.SetFocus
   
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

Private Sub cmdAddDetail_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearDetail
   
   iModeDetail = Add
   Call setButtonDetail(iModeDetail)
   mLock.UnlockUI
   MskOrg_id.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
   On Error GoTo ErrHandle
   
   If iMode = Add Then
      Call ClearField
      iMode = Initial
      Call ClearDetail
   ElseIf iMode = Edit Then
      If Not loadDataAuditPeriod Then Call ClearField: GoTo BEFORE_EXIT
      iMode = Ready
   End If
   
   Call modUtil.SetMode(Me, iMode)
   Call SetButton(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

Private Sub cmdDelDetail_Click()
   On Error GoTo ErrHandle

   Dim sDetail As String

   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   Call RemoveDetail
   Call ClearDetail

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelDetail_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdDelDetail_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDelete_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not DeleteClick Then GoTo BEFORE_EXIT
   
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

Private Sub cmdDetailCancel_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   iModeDetail = Ready
   Call setButtonDetail(iModeDetail)
   Call HilightGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetailSave_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateDetail Then GoTo BEFORE_EXIT
   If Not AddDetail Then GoTo BEFORE_EXIT
   Call ClearDetail
   iModeDetail = Add
   Call setButtonDetail(iModeDetail)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailSave_Click")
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
   Call modUtil.SetMode(Me, iMode)
   Call SetButton(iMode)
   mLock.UnlockUI
   grdData.SetFocus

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

Private Sub cmdEditDetail_Click()
   On Error GoTo ErrHandle

   If Not ValidateDetail Then GoTo BEFORE_EXIT
   If Not EditDetail Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdEditDetail_Click", gErrhandler.LastErrMsg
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

Private Sub cmdSearch_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
  
   Dim frm As frmEMSS147
   Set frm = New frmEMSS147
   
   frm.LET_BUDGET_EQUIP_TYPE = mBudgetEquipType
   frm.Show vbModal
   
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   Call ClearDetail
   mAUDIT_PERIOD_ID = frm.AUDIT_PERIOD_ID
   txtBudgetYear.Text = frm.BUDGET_YEAR
   
   If Not loadDataAuditPeriod Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call HilightGrid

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

Private Sub cmdLookUp_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sData As String
   Dim frm As frmEMSS138
   Set frm = New frmEMSS138
   frm.gService_Type = gOrgLevel.Department
   frm.gAmphur_Level = gSTATUS_OK
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      mORG_ID = frm.gORG_ID
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      MskOrg_id = Format_Org(sData)
      txtOrg_name.Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   If MskOrg_id.enabled Then MskOrg_id.SetFocus
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdLookUp_Click")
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
   
   If Not ValidateHead Then GoTo BEFORE_EXIT
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
      iMode = Ready
   ElseIf iMode = Edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
      iMode = Ready
   End If
   
   If Not loadDataAuditPeriod Then GoTo BEFORE_EXIT
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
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

Private Sub ManageTopBanner(pBudgetEquipType As String)
   On Error GoTo ErrHandle

   Select Case pBudgetEquipType
      Case gBudgetEquipType.Gov_Code
         gCurrBudgetEquipType = gBudgetEquipType.Gov_Code
         gCurrBudgetEquipDesc = gBudgetEquipType.Gov_Desc
         gCurrBudgetType = gBudgetType.Gov_Code
         gCurrBudgetDesc = gBudgetType.Gov_Desc
         frmMain.lblBudEquipType = gCurrBudgetEquipDesc
         frmMain.lblScreenName.Caption = TITLE_NAME
         gSelectBudget = gBudgetType.Gov_Code
         Call ChangeBudgetEquipType(gCurrBudgetEquipType)
      Case gBudgetEquipType.NonGov_Code
         gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code
         gCurrBudgetEquipDesc = gBudgetEquipType.NonGov_Desc
         gCurrBudgetType = gBudgetType.NonGov_Code
         gCurrBudgetDesc = gBudgetType.NonGov_Desc
         frmMain.lblBudEquipType = gCurrBudgetEquipDesc
         frmMain.lblScreenName.Caption = TITLE_NAME
         gSelectBudget = gBudgetType.NonGov_Code
         Call ChangeBudgetEquipType(gCurrBudgetEquipType)
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ManageTopBanner")
   Err.Raise gErrhandler.LastErrNo, "ManageTopBanner", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
   On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then Exit Sub
   
   Call ManageTopBanner(mBudgetEquipType)
   
   With cmdDate
      .Item(CD_AUDIT_FROM_DATE).Picture = LoadResPicture("CALENDAR", 0)
      .Item(CD_AUDIT_ORG_FROM_DATE).Picture = LoadResPicture("CALENDAR", 0)
      .Item(CD_AUDIT_ORG_TO_DATE).Picture = LoadResPicture("CALENDAR", 0)
      .Item(CD_AUDIT_TO_DATE).Picture = LoadResPicture("CALENDAR", 0)
   End With
      
   Me.tag = SCREEN_ID & "-" & mBudgetEquipType
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   
   Call InitForm_Style(Me, True, True, True)
   
   iMode = Initial
   iModeDetail = Initial
   
   cmdExit.Top = 6720
   frmMain.lblScreenName = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

   Call modUtil.SetMode(Me, iMode)
   Call SetButton(iMode)
   Call setButtonDetail(iModeDetail)
   Call initGrid
   mCheckFromLoad = True
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub initGrid()
   On Error GoTo ErrHandle

   Dim m_GXColumns() As GXColumn
   Dim m_ColCount As Long
   Dim m_TotalWidth As Long
   Set mCArray = New CgrdArray
   Set mCGridEx = New CGridEX
   Call modUtil.Grid_Init_Default(grdData, False, True, True)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกล", 2, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกล", 3, jgexAlignLeft)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่มบันทึก", 2, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ถึงวันที่", 2, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อนุญาตให้ยกเลิก", 2, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 0, jgexAlignCenter, , , False)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "AUDIT_PERIOD_ORG_ID", 0, jgexAlignCenter, , , False)
   m_TotalWidth = 10
   Call modUtil.CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   grdData.Columns(CONST_COL_SEQ + 1).Width = 765
   grdData.Columns(CONST_COL_ORG_CODE + 1).Width = 1815
   grdData.Columns(CONST_COL_ORG_NAME + 1).Width = 4005
   grdData.Columns(CONST_COL_AUDIT_ORG_FROM_DATE + 1).Width = 1395
   grdData.Columns(CONST_COL_AUDIT_ORG_TO_DATE + 1).Width = 1320
   grdData.Columns(CONST_COL_FLAG_ALLOW_CANCEL + 1).Width = 1890
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
   On Error GoTo ErrHandle

   Dim pData() As String

   If Not mCArray.ItemCount <> 0 Then GoTo BEFORE_EXIT
   iMode = Ready
   grdData.row = CurrentRow

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub Form_Unload(Cancel As Integer)
   On Error GoTo ErrHandle

   Call ManageTopBanner(gBudgetEquipType.NonGov_Code)

   Set frmEMSS146 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function HilightGrid()
   On Error GoTo ErrHandle

   If grdData.ItemCount <= 0 Then GoTo BEFORE_EXIT
   mORG_ID = grdData.value(CONST_COL_ORG_ID + 1)
   MskOrg_id.Text = grdData.value(CONST_COL_ORG_CODE + 1)
   txtOrg_name.Text = grdData.value(CONST_COL_ORG_NAME + 1)
   mskDate(CD_AUDIT_ORG_FROM_DATE) = grdData.value(CONST_COL_AUDIT_ORG_FROM_DATE + 1)
   mskDate(CD_AUDIT_ORG_TO_DATE) = grdData.value(CONST_COL_AUDIT_ORG_TO_DATE + 1)
   If grdData.value(CONST_COL_FLAG_ALLOW_CANCEL + 1) = STATUS_Y_DESC Then
      chkAllowCancel.value = 1
   ElseIf grdData.value(CONST_COL_FLAG_ALLOW_CANCEL + 1) = STATUS_N_DESC Then
      chkAllowCancel.value = 0
   End If

   If iMode = Ready Then GoTo BEFORE_EXIT
   iModeDetail = Edit
   setButtonDetail (iModeDetail)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HilightGrid")
   Err.Raise gErrhandler.LastErrNo, "HilightGrid", gErrhandler.LastErrMsg
End Function

Private Sub grdData_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If grdData.Rowcount <> 1 Then GoTo BEFORE_EXIT
   Call HilightGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_GotFocus()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   CurrentRow = grdData.row
   
   If CurrentRow < 1 Then GoTo BEFORE_EXIT
   
   Call HilightGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   CurrentRow = grdData.row
   
   If CurrentRow < 1 Then GoTo BEFORE_EXIT
   
   MskOrg_id.Text = grdData.value(CONST_COL_ORG_CODE + 1)
   txtOrg_name.Text = grdData.value(CONST_COL_ORG_NAME + 1)
   mORG_ID = grdData.value(CONST_COL_ORG_ID + 1)
   mskDate(CD_AUDIT_ORG_FROM_DATE) = grdData.value(CONST_COL_AUDIT_ORG_FROM_DATE + 1)
   mskDate(CD_AUDIT_ORG_TO_DATE) = grdData.value(CONST_COL_AUDIT_ORG_TO_DATE + 1)
   If grdData.value(CONST_COL_FLAG_ALLOW_CANCEL + 1) = STATUS_Y_DESC Then
      chkAllowCancel.value = 1
   ElseIf grdData.value(CONST_COL_FLAG_ALLOW_CANCEL + 1) = STATUS_N_DESC Then
      chkAllowCancel.value = 0
   End If
   
   If iMode = Ready Then GoTo BEFORE_EXIT
   
   iModeDetail = Edit
   setButtonDetail (iModeDetail)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

Private Sub MskOrg_id_Change()
   On Error GoTo ErrHandle

   '   txtOrg_name.Text = ""
   '   mORG_ID = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrg_id_GotFocus()
   On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(MskOrg_id)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg_id_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrg_id_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If MskOrg_id = gConstOrgFormat Then GoTo BEFORE_EXIT
   If Not Validate_Org(MskOrg_id, , lblSub.Caption) Then mLock.UnlockUI: If MskOrg_id.enabled Then MskOrg_id.SetFocus: GoTo BEFORE_EXIT
   If Not LoadDataOrg Then mLock.UnlockUI:  If MskOrg_id.enabled Then MskOrg_id.SetFocus: GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg_id_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_Change()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Ready Then
      If Not ClearField(False) Then GoTo BEFORE_EXIT
      iMode = Initial
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_GotFocus()
   On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtBudgetYear)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Then GoTo BEFORE_EXIT
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
   If Len(Trim$(txtBudgetYear.Text)) <> 4 Then GoTo BEFORE_EXIT
   If Not loadDataAuditPeriod Then Call ClearField: GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function loadDataAuditPeriod() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim Colcount As Long
   Dim sData As String
   Dim pData() As String

   Dim sBudgetYear As String
   Dim cls As clsPipeData
   Dim i As Long
   loadDataAuditPeriod = False

   sBudgetYear = Trim$(txtBudgetYear.Text)
   
   pSASD = gSaSc.SASDAlloc
   mCArray.Clear
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mBudgetEquipType) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_GetAuditPeriod", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "ปีงบประมาณ") Then GoTo BEFORE_EXIT

   mAUDIT_PERIOD_ID = gSaSc.SASDGetValue(rcode, "AUDIT_PERIOD_ID")
   txtBudgetYear.Text = gSaSc.SASDGetValue(rcode, "BUDGET_YEAR")
   
   mskDate(CD_AUDIT_FROM_DATE).Text = ThaiDate(gSaSc.SASDGetValue(rcode, "AUDIT_FROM_DATE"))
   mskDate(CD_AUDIT_TO_DATE).Text = ThaiDate(gSaSc.SASDGetValue(rcode, "AUDIT_TO_DATE"))
   
   txtCreateUser(0).Text = gSaSc.SASDGetValue(rcode, "CREATE_USER")
   txtUpdateUser.Text = gSaSc.SASDGetValue(rcode, "UPDATE_USER")
   txtCreateDate.Text = UserDateToThai(gSaSc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtUpdateDate.Text = UserDateToThai(gSaSc.SASDGetValue(rcode, "UPDATE_DATETIME"))
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   Colcount = val(SASDGetValue(gSaSc, rcode, "COL_COUNT"))
   
   If Rowcount < 1 Then loadDataAuditPeriod = True: GoTo BEFORE_EXIT
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   Set cls = New clsPipeData
   
   If Not cls.init(gSaSc, ColumnPipe, Rowcount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(CONST_COL_AUDIT_PERIOD_ORG_ID, "AUDIT_PERIOD_ORG_ID")
   Call cls.SetValue(CONST_COL_ORG_ID, "ORG_ID")
   Call cls.SetValue(CONST_COL_AUDIT_ORG_FROM_DATE, "AUDIT_ORG_FROM_DATE")
   Call cls.SetValue(CONST_COL_AUDIT_ORG_TO_DATE, "AUDIT_ORG_TO_DATE")
   Call cls.SetValue(CONST_COL_FLAG_ALLOW_CANCEL, "FLAG_ALLOW_CANCEL")
   Call cls.SetValue(CONST_COL_ORG_CODE, "ORG_CODE")
   Call cls.SetValue(CONST_COL_ORG_NAME, "ORG_NAME")
   
   mCArray.Clear
   For i = 0 To Rowcount - 1
      pData(CONST_COL_SEQ) = i + 1
      pData(CONST_COL_AUDIT_PERIOD_ORG_ID) = cls.GetValue(CONST_COL_AUDIT_PERIOD_ORG_ID)
      pData(CONST_COL_ORG_ID) = cls.GetValue(CONST_COL_ORG_ID)
      pData(CONST_COL_AUDIT_ORG_FROM_DATE) = ThaiDate(cls.GetValue(CONST_COL_AUDIT_ORG_FROM_DATE))
      pData(CONST_COL_AUDIT_ORG_TO_DATE) = ThaiDate(cls.GetValue(CONST_COL_AUDIT_ORG_TO_DATE))
      
      If cls.GetValue(CONST_COL_FLAG_ALLOW_CANCEL) = gSTATUS_OK Then
         pData(CONST_COL_FLAG_ALLOW_CANCEL) = STATUS_Y_DESC
      Else
         pData(CONST_COL_FLAG_ALLOW_CANCEL) = STATUS_N_DESC
      End If
      
      pData(CONST_COL_ORG_CODE) = cls.GetValue(CONST_COL_ORG_CODE)
      pData(CONST_COL_ORG_NAME) = cls.GetValue(CONST_COL_ORG_NAME)
      
      ' gSTATUS_OK
      
      If Not mCArray.Add(pData) Then GoTo BEFORE_EXIT
   Next i
   
   loadDataAuditPeriod = True
   
BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "loadDataAuditPeriod")
   Err.Raise gErrhandler.LastErrNo, "loadDataAuditPeriod", gErrhandler.LastErrMsg
End Function

Private Function LoadDataOrg() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim sDataOrg As String
   Dim aData(1) As String
   LoadDataOrg = False

   sDataOrg = Format_Org(MskOrg_id.Text, False)
   aData(0) = Mid(sDataOrg, 1, 3)
   aData(1) = Mid(sDataOrg, 4, 2)
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , lblSub.Caption) Then mORG_ID = "": GoTo BEFORE_EXIT

   'Output Data
   mORG_ID = ""
   mORG_ID = gSaSc.SASDGetValue(rcode, "ORG_ID")
   txtOrg_name.Text = gSaSc.SASDGetValue(rcode, "ORG_NAME")
   
   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrg")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
End Function

Private Function ValidateHead() As Boolean
   On Error GoTo ErrHandle

   ValidateHead = False
   
   If Trim$(txtBudgetYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label41.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBudgetYear.enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtBudgetYear.Text) < gConstYearLimit Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label41.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBudgetYear.enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CD_AUDIT_FROM_DATE).Text, True, , Label8.Caption, , False) Then
      mLock.UnlockUI
      If mskDate(CD_AUDIT_FROM_DATE).enabled Then mskDate(CD_AUDIT_FROM_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CD_AUDIT_TO_DATE).Text, True, , Label9.Caption, , False) Then
      mLock.UnlockUI
      If mskDate(CD_AUDIT_TO_DATE).enabled Then mskDate(CD_AUDIT_TO_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(CD_AUDIT_FROM_DATE).Text, mskDate(CD_AUDIT_TO_DATE), Label8.Caption, Label9.Caption, False) Then
      mLock.UnlockUI
      If mskDate(CD_AUDIT_FROM_DATE).enabled Then
         mskDate(CD_AUDIT_FROM_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   '   If grdData.Rowcount < 1 Then
   '      Call GetResMsg(0, GetMsg(Missing_Data, "ศูนย์เครื่องจักรกล อย่างน้อย 1 รายการ", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   '      If cmdAddDetail.enabled Then
   '         cmdAddDetail.SetFocus
   '      End If
   '      GoTo BEFORE_EXIT
   '   End If

   ValidateHead = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateHead")
   Err.Raise gErrhandler.LastErrNo, "ValidateHead", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetail() As Boolean
   On Error GoTo ErrHandle

   Dim i As Long
   Dim tmpIndex As Long
   Dim tmpOrgCode As String

   ValidateDetail = False

   If Trim$(txtOrg_name.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSub.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If MskOrg_id.enabled Then MskOrg_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(CD_AUDIT_ORG_FROM_DATE).Text, True, , Label1.Caption, , False) Then
      mLock.UnlockUI
      If mskDate(CD_AUDIT_ORG_FROM_DATE).enabled Then mskDate(CD_AUDIT_ORG_FROM_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CD_AUDIT_ORG_TO_DATE).Text, True, , Label3.Caption, , False) Then
      mLock.UnlockUI
      If mskDate(CD_AUDIT_ORG_TO_DATE).enabled Then mskDate(CD_AUDIT_ORG_TO_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(CD_AUDIT_ORG_FROM_DATE).Text, mskDate(CD_AUDIT_ORG_TO_DATE), Label1.Caption, Label3.Caption, False) Then
      mLock.UnlockUI
      If mskDate(CD_AUDIT_ORG_FROM_DATE).enabled Then
         mskDate(CD_AUDIT_ORG_FROM_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   tmpIndex = grdData.row
   tmpOrgCode = MskOrg_id.Text
   i = 1
   
   If iModeDetail = Add Then
      For i = i To grdData.Rowcount
         grdData.row = i
         If txtOrg_name.Text = grdData.value(CONST_COL_ORG_NAME + 1) Then
            Call GetResMsg(0, GetMsg(Duplicate_Data, "ศูนย์เครื่องจักรกล", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            grdData.row = tmpIndex
            mLock.UnlockUI
            If MskOrg_id.enabled Then MskOrg_id.SetFocus
            GoTo BEFORE_EXIT
         End If
      Next i
   ElseIf iModeDetail = Edit Then
   
'      For i = i To grdData.Rowcount
'         grdData.row = i
'         If tmpOrgName = grdData.value(CONST_COL_ORG_NAME + 1) Then
'            If tmpIndex <> grdData.row Then
'               Call GetResMsg(0, GetMsg(Duplicate_Data, "ศูนย์เครื่องจักรกล", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'               grdData.row = tmpIndex
'               mLock.UnlockUI
'               If MskOrg_id.enabled Then MskOrg_id.SetFocus
'               GoTo BEFORE_EXIT
'            End If
'         End If
'      Next i
      
      For i = 0 To mCArray.ItemCount - 1
         If tmpOrgCode = Trim$(mCArray(i + 1, CONST_COL_ORG_CODE)) Then
            If tmpIndex <> i + 1 Then
               Call GetResMsg(0, GetMsg(Duplicate_Data, "ศูนย์เครื่องจักรกล", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               grdData.row = tmpIndex
               mLock.UnlockUI
               If MskOrg_id.enabled Then MskOrg_id.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
      Next i
      
   End If
   
   grdData.row = tmpIndex
   
   ValidateDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetail", gErrhandler.LastErrMsg
End Function

Private Function ClearField(Optional isBudgetYear As Boolean = True) As Boolean
   On Error GoTo ErrHandle

   ClearField = False
   
   If isBudgetYear Then txtBudgetYear.Text = ""
   mskDate(CD_AUDIT_FROM_DATE) = gConstMskDate
   mskDate(CD_AUDIT_TO_DATE) = gConstMskDate
   mskDate(CD_AUDIT_ORG_FROM_DATE) = gConstMskDate
   mskDate(CD_AUDIT_ORG_FROM_DATE) = gConstMskDate
   
   txtCreateUser(0).Text = ""
   txtCreateDate.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""
   
   mORG_ID = ""
   MskOrg_id.Text = gConstOrgFormat
   txtOrg_name.Text = ""
   chkAllowCancel.value = 0
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   ClearField = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Function

Private Sub setButtonDetail(p_iActMode As Enum_ScrMode)
   On Error GoTo ErrHandle
   
   Select Case p_iActMode
      Case Initial
         cmdAddDetail.enabled = False
         cmdEditDetail.enabled = False
         cmdDelDetail.enabled = False
         
         cmdEditDetail.Visible = True
         cmdDelDetail.Visible = True
         cmdDetailCancel.Visible = False
         cmdDetailSave.Visible = False
         
         MskOrg_id.enabled = False
         txtOrg_name.Locked = True
         
         mskDate(CD_AUDIT_ORG_FROM_DATE).enabled = False
         mskDate(CD_AUDIT_ORG_TO_DATE).enabled = False
         cmdDate(CD_AUDIT_ORG_FROM_DATE).enabled = False
         cmdDate(CD_AUDIT_ORG_TO_DATE).enabled = False
         
         chkAllowCancel.enabled = False
         grdData.enabled = True
         cmdLookUp.enabled = False
      Case Add
         cmdAddDetail.enabled = False
         cmdEditDetail.enabled = False
         cmdDelDetail.enabled = False
         
         cmdEditDetail.Visible = False
         cmdDelDetail.Visible = False
         
         cmdDetailCancel.Visible = True
         cmdDetailSave.Visible = True
         cmdLookUp.enabled = cBoolTag(cmdLookUp.tag)
         
         MskOrg_id.enabled = True
         txtOrg_name.Locked = False
         
         mskDate(CD_AUDIT_ORG_FROM_DATE).enabled = True
         mskDate(CD_AUDIT_ORG_TO_DATE).enabled = True
         cmdDate(CD_AUDIT_ORG_FROM_DATE).enabled = True
         cmdDate(CD_AUDIT_ORG_TO_DATE).enabled = True
         
         chkAllowCancel.enabled = True
         
         grdData.enabled = False
      Case Edit
         cmdAddDetail.enabled = True
         cmdEditDetail.enabled = True
         cmdDelDetail.enabled = True
         cmdEditDetail.Visible = True
         cmdDelDetail.Visible = True
         
         cmdDetailCancel.Visible = False
         cmdDetailSave.Visible = False
         
         MskOrg_id.enabled = True
         txtOrg_name.Locked = False
         
         mskDate(CD_AUDIT_ORG_FROM_DATE).enabled = True
         mskDate(CD_AUDIT_ORG_TO_DATE).enabled = True
         cmdDate(CD_AUDIT_ORG_FROM_DATE).enabled = True
         cmdDate(CD_AUDIT_ORG_TO_DATE).enabled = True
         
         chkAllowCancel.enabled = True
         grdData.enabled = True
         cmdLookUp.enabled = cBoolTag(cmdLookUp.tag)
      Case Ready
         cmdAddDetail.enabled = True
         
         If grdData.Rowcount > 0 Then
            cmdEditDetail.enabled = True
            cmdDelDetail.enabled = True
            MskOrg_id.enabled = True
            txtOrg_name.Locked = False
            mskDate(CD_AUDIT_ORG_FROM_DATE).enabled = True
            mskDate(CD_AUDIT_ORG_TO_DATE).enabled = True
            cmdDate(CD_AUDIT_ORG_FROM_DATE).enabled = True
            cmdDate(CD_AUDIT_ORG_TO_DATE).enabled = True
            chkAllowCancel.enabled = True
            cmdLookUp.enabled = cBoolTag(cmdLookUp.tag)
         Else
            cmdEditDetail.enabled = False
            cmdDelDetail.enabled = False
            MskOrg_id.enabled = False
            txtOrg_name.Locked = True
            mskDate(CD_AUDIT_ORG_FROM_DATE).enabled = False
            mskDate(CD_AUDIT_ORG_TO_DATE).enabled = False
            cmdDate(CD_AUDIT_ORG_FROM_DATE).enabled = False
            cmdDate(CD_AUDIT_ORG_TO_DATE).enabled = False
            chkAllowCancel.enabled = False
            cmdLookUp.enabled = False
         End If
         
         cmdEditDetail.Visible = True
         cmdDelDetail.Visible = True
         
         cmdDetailCancel.Visible = False
         cmdDetailSave.Visible = False
         
         grdData.enabled = True
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setButtonDetail")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetButton(p_iActMode As Enum_ScrMode)
   On Error GoTo ErrHandle

   Dim obj As control
   grdData.enabled = True
   Select Case p_iActMode
      Case Initial
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox And obj.Name <> txtBudgetYear.Name Then
               obj.ForeColor = &H0&
               obj.Locked = True
               obj.enabled = False
            End If
            If TypeOf obj Is CheckBox Then
               obj.enabled = False
            End If
            If TypeOf obj Is MaskEdBox Then
               If obj.Name = MskOrg_id.Name Then
                  obj.enabled = False
                  obj.Text = gConstOrgFormat
               ElseIf obj.Name = "mskDate" Then
                  obj.Text = gConstMskDate
                  obj.enabled = False
                  cmdDate(obj.Index).enabled = False
               End If
            End If
         Next obj
         iModeDetail = Initial
      Case Add
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.ForeColor = &H0&
               obj.Locked = False
               obj.enabled = True
               obj.Text = ""
            End If
            If TypeOf obj Is CheckBox Then
               obj.enabled = True
            End If
            If TypeOf obj Is MaskEdBox Then
               If obj.Name = MskOrg_id.Name Then
                  obj.enabled = True
                  obj.Text = gConstOrgFormat
               ElseIf obj.Name = "mskDate" Then
                  obj.Text = gConstMskDate
                  obj.enabled = True
                  cmdDate(obj.Index).enabled = True
               End If
            End If
         Next obj
         iModeDetail = Initial
      Case Edit
         
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.ForeColor = &H0&
               obj.Locked = False
               obj.enabled = True
            End If
            If TypeOf obj Is CheckBox Then
               obj.enabled = True
            End If
            If TypeOf obj Is MaskEdBox Then
               If obj.Name = MskOrg_id.Name Then
                  obj.enabled = True
                  ' obj.Text = gConstOrgFormat
               ElseIf obj.Name = "mskDate" Then
                  ' obj.Text = gConstMskDate
                  obj.enabled = True
                  cmdDate(obj.Index).enabled = True
               End If
            End If
         Next obj
         iModeDetail = Ready
         txtBudgetYear.Locked = True
         '         mskDate(CD_AUDIT_FROM_DATE).enabled = False
         '         cmdDate(CD_AUDIT_FROM_DATE).enabled = False
         '         mskDate(CD_AUDIT_TO_DATE).enabled = False
         '         cmdDate(CD_AUDIT_TO_DATE).enabled = False

      Case Ready
         For Each obj In Me
            If TypeOf obj Is SmartTextBox And obj.Name <> txtBudgetYear.Name Then
               obj.Locked = True
               obj.enabled = False
            End If
            If TypeOf obj Is CheckBox Then
               obj.enabled = False
            End If
            If TypeOf obj Is MaskEdBox Then
               If obj.Name = MskOrg_id.Name Then
                  obj.enabled = False
                  ' obj.Text = gConstOrgFormat
               ElseIf obj.Name = "mskDate" Then
                  ' obj.Text = gConstMskDate
                  obj.enabled = False
                  cmdDate(obj.Index).enabled = False
               End If
            End If
         Next obj
         cmdAddDetail.enabled = False
         cmdEditDetail.enabled = False
         cmdDelDetail.enabled = False
         iModeDetail = Initial
         grdData.enabled = True
         txtBudgetYear.Locked = False
   End Select

   setButtonDetail (iModeDetail)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Function UpdateData() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim pCode As String
   Dim pMsg As String
   Dim sData As String
   Dim sDoh_No As String
   Dim pMsgDetail As String
   UpdateData = False

   pSASD = gSaSc.SASDAlloc
   
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_PERIOD_ID", mAUDIT_PERIOD_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E1_UpdAuditPeriod", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim pCode As String
   Dim pMsg As String
   Dim sData As String
   Dim sDoh_No As String
   Dim pMsgDetail As String
   InsertData = False

   pSASD = gSaSc.SASDAlloc
   
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E1_InsAuditPeriod", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function AddVar(pSASD As Long) As Boolean
   On Error GoTo ErrHandle

   AddVar = False
   Dim sBUDGET_YEAR As String
   Dim sAUDIT_FROM_DATE As String
   Dim sAUDIT_TO_DATE As String
   Dim sUSER_NAME As String
   Dim sRECORD_COUNT_N As String
   Dim sORG_ID  As String
   Dim sOrg_Code  As String
   Dim sAUDIT_ORG_FROM_DATE  As String
   Dim sAUDIT_ORG_TO_DATE  As String
   Dim sFLAG_ALLOW_CANCEL As String
   Dim i As Long

   sBUDGET_YEAR = Trim$(txtBudgetYear.Text)
   sAUDIT_FROM_DATE = DateDMY2YMD(Trim$(mskDate(CD_AUDIT_FROM_DATE).Text))
   sAUDIT_TO_DATE = DateDMY2YMD(Trim$(mskDate(CD_AUDIT_TO_DATE).Text))
   sUSER_NAME = gUserName
   sRECORD_COUNT_N = mCArray.ItemCount
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_FROM_DATE", sAUDIT_FROM_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_TO_DATE", sAUDIT_TO_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", sUSER_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT_N", sRECORD_COUNT_N) Then GoTo BEFORE_EXIT
   
   For i = 0 To mCArray.ItemCount - 1
         
      sORG_ID = Trim$(mCArray(i + 1, CONST_COL_ORG_ID))
      sOrg_Code = Trim$(mCArray(i + 1, CONST_COL_ORG_CODE))
      sAUDIT_ORG_FROM_DATE = DateDMY2YMD(Trim$(mCArray(i + 1, CONST_COL_AUDIT_ORG_FROM_DATE)))
      sAUDIT_ORG_TO_DATE = DateDMY2YMD(Trim$(mCArray(i + 1, CONST_COL_AUDIT_ORG_TO_DATE)))
      
      If Trim$(mCArray(i + 1, CONST_COL_FLAG_ALLOW_CANCEL)) = STATUS_Y_DESC Then
         sFLAG_ALLOW_CANCEL = gSTATUS_OK
      Else
         sFLAG_ALLOW_CANCEL = gSTATUS_CANCEL
      End If
   
      If Not SASDAddVar_Array(gSaSc, pSASD, "ORG_ID", sORG_ID, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "ORG_CODE", sOrg_Code, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "AUDIT_ORG_FROM_DATE", sAUDIT_ORG_FROM_DATE, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "AUDIT_ORG_TO_DATE", sAUDIT_ORG_TO_DATE, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "FLAG_ALLOW_CANCEL", sFLAG_ALLOW_CANCEL, i) Then GoTo BEFORE_EXIT
   Next i
 
   AddVar = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Function GetPData(pData() As String) As Boolean
   On Error GoTo ErrHandle

   GetPData = False

   ReDim pData(0 To CONST_COL_COUNT) As String
   pData(CONST_COL_SEQ) = mCArray.ItemCount + 1

   pData(CONST_COL_AUDIT_ORG_FROM_DATE) = mskDate(CD_AUDIT_ORG_FROM_DATE).Text
   pData(CONST_COL_AUDIT_ORG_TO_DATE) = mskDate(CD_AUDIT_ORG_TO_DATE).Text
   pData(CONST_COL_AUDIT_PERIOD_ORG_ID) = ""
   If chkAllowCancel.value <> 0 Then
      pData(CONST_COL_FLAG_ALLOW_CANCEL) = STATUS_Y_DESC
      
   Else
      pData(CONST_COL_FLAG_ALLOW_CANCEL) = STATUS_N_DESC
   End If
   
   pData(CONST_COL_ORG_CODE) = MskOrg_id.Text
   
   pData(CONST_COL_ORG_ID) = mORG_ID
   pData(CONST_COL_ORG_NAME) = txtOrg_name.Text

   GetPData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetPData")
   Err.Raise gErrhandler.LastErrNo, "GetPData", gErrhandler.LastErrMsg
End Function

Private Function AddDetail() As Boolean
   On Error GoTo ErrHandle

   AddDetail = False
   Dim pData() As String
   
   If Not GetPData(pData) Then GoTo BEFORE_EXIT
   
   mCArray.Add pData
   mCGridEx.Rebind
   
   AddDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddDetail")
   Err.Raise gErrhandler.LastErrNo, "AddDetail", gErrhandler.LastErrMsg
End Function

Private Function EditDetail() As Boolean
   On Error GoTo ErrHandle

   EditDetail = False
   Dim pData() As String
   Dim currRow As Long
   
   If Not GetPData(pData) Then GoTo BEFORE_EXIT
   currRow = grdData.row
   mCArray(currRow, CONST_COL_AUDIT_ORG_FROM_DATE) = pData(CONST_COL_AUDIT_ORG_FROM_DATE)
   mCArray(currRow, CONST_COL_AUDIT_ORG_TO_DATE) = pData(CONST_COL_AUDIT_ORG_TO_DATE)
   mCArray(currRow, CONST_COL_AUDIT_PERIOD_ORG_ID) = pData(CONST_COL_AUDIT_PERIOD_ORG_ID)
   mCArray(currRow, CONST_COL_FLAG_ALLOW_CANCEL) = pData(CONST_COL_FLAG_ALLOW_CANCEL)
   mCArray(currRow, CONST_COL_ORG_CODE) = pData(CONST_COL_ORG_CODE)
   mCArray(currRow, CONST_COL_ORG_ID) = pData(CONST_COL_ORG_ID)
   mCArray(currRow, CONST_COL_ORG_NAME) = pData(CONST_COL_ORG_NAME)
   
   Call mCGridEx.Rebind
   grdData.row = currRow
   EditDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditDetail")
   Err.Raise gErrhandler.LastErrNo, "EditDetail", gErrhandler.LastErrMsg
End Function

Private Function RemoveDetail() As Boolean
   On Error GoTo ErrHandle

   RemoveDetail = False
   Dim i As Long
   
   Call mCArray.Remove(grdData.row)
   
   For i = 0 To mCArray.ItemCount
      mCArray(i, CONST_COL_SEQ) = i + 1
   Next i
   
   mCGridEx.Rebind
   
   RemoveDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RemoveDetail")
   Err.Raise gErrhandler.LastErrNo, "RemoveDetail", gErrhandler.LastErrMsg
End Function

Private Function ClearDetail() As Boolean
   On Error GoTo ErrHandle

   MskOrg_id.Text = gConstOrgFormat
   txtOrg_name.Text = ""
   mORG_ID = ""
   mskDate(CD_AUDIT_ORG_FROM_DATE).Text = gConstMskDate
   mskDate(CD_AUDIT_ORG_TO_DATE).Text = gConstMskDate
   chkAllowCancel.value = 0
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function DeleteClick() As Boolean
   On Error GoTo ErrHandle

   Dim sDetail As String
   DeleteClick = False

   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If DeleteData Then
      iMode = Initial
      Call ClearField
      mLock.UnlockUI
      If txtBudgetYear.enabled Then txtBudgetYear.SetFocus
   Else
      iMode = Ready
   End If
   
   Call SetButton(iMode)
   Call SetMode(Me, iMode)

   DeleteClick = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteClick")
   Err.Raise gErrhandler.LastErrNo, "DeleteClick", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
   On Error GoTo ErrHandle

   Dim sData As String
   Dim pSASD As Long
   Dim rcode As Long
   Dim sDOH_ID As String
   Dim pCode As String
   Dim pMsg As String
   Dim pMsgDetail As String
   DeleteData = False
   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_PERIOD_ID", mAUDIT_PERIOD_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E1_DelAuditPeriod", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function
