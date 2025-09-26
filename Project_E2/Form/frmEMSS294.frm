VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS294 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   " "
   ClientHeight    =   7680
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12210
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7680
   ScaleWidth      =   12210
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4030
      TabIndex        =   36
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9060
      TabIndex        =   34
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2700
      TabIndex        =   13
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1340
      TabIndex        =   12
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "จัดทำ"
      Height          =   375
      Left            =   0
      TabIndex        =   11
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5390
      TabIndex        =   14
      Top             =   6720
      Width           =   1300
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   17
      Top             =   0
      Width           =   11715
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Left            =   2520
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   240
         Width           =   360
      End
      Begin VB.CommandButton cmdList 
         Caption         =   "แสดงข้อมูล"
         Height          =   315
         Left            =   9720
         TabIndex        =   4
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   8715
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   240
         Width           =   315
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Height          =   1455
         Left            =   120
         TabIndex        =   29
         Top             =   4650
         Width           =   11535
         Begin VB.CommandButton cmdErrorDetail 
            Caption         =   "รายละเอียดเครื่องจักรกลที่มีมิเตอร์ไม่ถูกต้อง"
            Height          =   375
            Left            =   120
            TabIndex        =   40
            Top             =   960
            Width           =   3615
         End
         Begin VB.CheckBox chkHoliday 
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันหยุด"
            Height          =   285
            Left            =   90
            TabIndex        =   5
            Top             =   180
            Width           =   1905
         End
         Begin EMS.ComboSelect cboReporterName 
            Height          =   315
            Left            =   8760
            TabIndex        =   6
            Top             =   300
            Width           =   2445
            _ExtentX        =   4313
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
            RoleName        =   "ผู้รายงาน"
         End
         Begin VB.CommandButton cmdDate 
            Height          =   270
            Index           =   0
            Left            =   9885
            Style           =   1  'Graphical
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   1020
            Width           =   315
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   8760
            TabIndex        =   8
            Top             =   1020
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtReporterPos 
            Height          =   315
            Left            =   8760
            TabIndex        =   7
            Top             =   660
            Width           =   2430
            _ExtentX        =   4286
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin MSMask.MaskEdBox mskReporterTime 
            Height          =   300
            Left            =   10620
            TabIndex        =   10
            Top             =   1020
            Width           =   555
            _ExtentX        =   979
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   5
            Mask            =   "##:##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เวลา"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   1
            Left            =   10245
            TabIndex        =   35
            Top             =   1020
            Width           =   330
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้รายงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   8
            Left            =   8025
            TabIndex        =   32
            Top             =   300
            Width           =   645
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   6
            Left            =   8070
            TabIndex        =   31
            Top             =   660
            Width           =   600
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   8190
            TabIndex        =   30
            Top             =   1020
            Width           =   480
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
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   60
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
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
            Left            =   3390
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   60
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            BackColor       =   14737632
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
            Left            =   6450
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   60
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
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
            Left            =   9480
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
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
            Left            =   5730
            TabIndex        =   27
            Top             =   60
            Width           =   735
         End
         Begin VB.Label Label55 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8550
            TabIndex        =   26
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label56 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2700
            TabIndex        =   25
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label57 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   24
            Top             =   60
            Width           =   555
         End
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   7620
         TabIndex        =   2
         Top             =   240
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin GridEX20.GridEX GridData 
         Height          =   4035
         Left            =   120
         TabIndex        =   37
         Top             =   600
         Width           =   11505
         _ExtentX        =   20294
         _ExtentY        =   7117
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmEMSS294.frx":0000
         Column(2)       =   "frmEMSS294.frx":00C8
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS294.frx":016C
         FormatStyle(2)  =   "frmEMSS294.frx":024C
         FormatStyle(3)  =   "frmEMSS294.frx":03A8
         FormatStyle(4)  =   "frmEMSS294.frx":0458
         FormatStyle(5)  =   "frmEMSS294.frx":050C
         FormatStyle(6)  =   "frmEMSS294.frx":05E4
         FormatStyle(7)  =   "frmEMSS294.frx":069C
         ImageCount      =   0
         PrinterProperties=   "frmEMSS294.frx":06BC
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2940
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   240
         Width           =   3315
         _ExtentX        =   5847
         _ExtentY        =   556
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   300
         Left            =   1815
         TabIndex        =   0
         Top             =   240
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label lblOrgCode 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   480
         TabIndex        =   39
         Top             =   240
         Width           =   1260
      End
      Begin VB.Label Label41 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   6540
         TabIndex        =   18
         Top             =   240
         Width           =   990
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10415
      TabIndex        =   15
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10415
      TabIndex        =   16
      Top             =   6720
      Visible         =   0   'False
      Width           =   1300
   End
   Begin VB.CommandButton cmdFlag 
      Caption         =   "ปรับปรุงข้อมูล"
      Height          =   375
      Left            =   6740
      TabIndex        =   28
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancelFlag 
      Caption         =   "ยกเลิกปรับปรุงข้อมูล"
      Height          =   375
      Left            =   6740
      TabIndex        =   33
      Top             =   6720
      Width           =   1665
   End
End
Attribute VB_Name = "frmEMSS294"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS294"
Private Const SCREEN_ID = "EMSS294"
Private Const TITLE_NAME = "การตรวจสอบเครื่องจักรกลที่ไม่มีสัญญาเช่าประจำวัน"
Private mSCREEN_NO As String

Private iMode As Enum_ScrMode
Private BUDGET_EQUIP_TYPE As String
Private mlRowCount As Long
Private msData() As String
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mMeterArray As CgrdArray

Private Const CONST_COL_COUNT = 17
Private Const CONST_COL_SEQ = 0
Private Const CONST_COL_DOH_NO = 1
Private Const CONST_COL_EQ_STATUS_NAME = 2
Private Const CONST_COL_EQ_STATUS_DATETIME = 3
Private Const CONST_COL_FLAG_READY_USE_Y = 4
Private Const CONST_COL_FLAG_READY_USE_N = 5
Private Const CONST_COL_CAUSE = 6
Private Const CONST_COL_METER = 7
Private Const CONST_COL_WORK_R = 8
Private Const CONST_COL_WORK_Y = 9
Private Const CONST_COL_UPD_DATETIME = 10
Private Const CONST_COL_DOH_ID = 11
Private Const CONST_COL_FLAG_READY_USE = 12
Private Const CONST_COL_FLAG_RENT_CON = 13
Private Const CONST_COL_EQ_STATUS = 14
Private Const CONST_COL_FLAG_RENT_CON_CHK = 15

Private Const CD_DOC_DATE = 1
Private Const CD_REPORTER_DATE = 0


Private Enum COL_ERR
   C_SEQ_NO = 0
   C_DOH_NO
   C_ERR_DESC
   C_COUNT
End Enum


Private Const Check_True As String = -1
Private Const Check_False As String = 0
Private ORG_ID  As String
Private mStatus As String
Private pMsgDetail As String
Private mREPORT_NO_RENT_ID As String

Private Sub cboReporterName_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtReporterPos.Text = cboReporterName.Text2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboReporterName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboReporterName_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtReporterPos.Text = cboReporterName.Text2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboReporterName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub chkHoliday_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   Dim sDetail As String
   
   If iMode <> Add And iMode <> edit Then GoTo BEFORE_EXIT
   
   If val(chkHoliday.value) <> 0 Then
      sDetail = "การเปลี่ยนเป็นวันหยุด ระบบจะทำการลบข้อมูลเดิมก่อน ต้องการเปลี่ยนเป็นวันหยุดใช่หรือไม่"
   Else
      sDetail = "การเปลี่ยนเป็นวันปฏิบัติงาน (ไม่ใช่วันหยุด) ระบบจะทำการลบข้อมูลเดิมก่อน ต้องการเปลี่ยนเป็นวันปกติใช่หรือไม่"
   End If

   If MsgBox(sDetail, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
      

   Call LoadDataDOH(IIf(val(chkHoliday.value) <> 0, "Y", "N"))
   
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkHoliday_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkHoliday_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkHoliday_MouseUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
  
   If Not LoadDataDOH() Then
      Call ClearField
      iMode = Initial
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      cmdAdd.Visible = True
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      Call ChangeGridMode(False)
   Else
      iMode = Add
'      Call InitOrgHeader
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      Call ChangeGridMode(True)
   End If
      
   mskReporterTime.Text = Mid(gCurrentDateTime, 12, 5)
      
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
   
     
   If iMode = edit Then
      Call GetData
      iMode = Ready
   ElseIf iMode = Add Then
      Call ClearField
      iMode = Initial
   End If
   
   Call modUtil.SetMode(Me, iMode)
   Call SetButton(iMode)
   Call ChangeGridMode(False)
   
   cmdCancel.Visible = False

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

Private Sub cmdCancelFlag_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
     
   If MsgBox("ต้องการ ยกเลิกการปรับปรุงข้อมูล EC1 หรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
  
   If Not CancelAdjustReport Then
     ' ClearFieldNonHeader
     ' iMode = Initial
   Else
      Call GetData
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
   End If
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle

Call ClickCalendar(mskDate(Index))
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid()
 On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Dim fmtCon As JSFmtCondition

   Call Grid_Init_Default(GridData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะล่าสุดตั้งแต่วันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "พร้อมใช้", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "ไม่พร้อมใช้", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "สาเหตุที่ไม่พร้อมใช้", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "มิเตอร์", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ซ่อม (ชั่วโมง)", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "รอเช่าใช้ (ชั่วโมง)", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันเวลาที่บันทึก EC1", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_COL_FLAG_READY_USE", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_COL_FLAG_RENT_CON", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_COL_EQ_STATUS", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "เช่า/ใช้แล้ว", 2, jgexAlignCenter)

   m_TotalWidth = 23

   Call CrateGrid(GridData, m_GXColumns, m_TotalWidth)
   Call mArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(GridData, mArray, , False)
   

   GridData.Columns(CONST_COL_SEQ + 1).Width = 510
   GridData.Columns(CONST_COL_DOH_NO + 1).Width = 1695
   GridData.Columns(CONST_COL_EQ_STATUS_NAME + 1).Width = 1505
   GridData.Columns(CONST_COL_EQ_STATUS_DATETIME + 1).Width = 1680
   GridData.Columns(CONST_COL_FLAG_READY_USE_Y + 1).Width = 990
   GridData.Columns(CONST_COL_FLAG_READY_USE_N + 1).Width = 990
   GridData.Columns(CONST_COL_CAUSE + 1).Width = 1650
   GridData.Columns(CONST_COL_METER + 1).Width = 1245
   GridData.Columns(CONST_COL_WORK_R + 1).Width = 1020
   GridData.Columns(CONST_COL_WORK_Y + 1).Width = 1440
   GridData.Columns(CONST_COL_UPD_DATETIME + 1).Width = 1680
   
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True

   Set fmtCon = GridData.FmtConditions.Add(CONST_COL_FLAG_RENT_CON + 1, jgexEqual, "Y")
   fmtCon.FormatStyle.BackColor = COLOR_DISABLED_TEXT

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdDelete_Click
   cmdAdd.Visible = False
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = edit
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call ChangeGridMode(True)
   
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


Private Sub MycmdSave_Click()
On Error GoTo ErrHandle
      
   If Not ValidateData Then GoTo BEFORE_EXIT
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
   End If
   If GridData.row > 1 Then GridData.row = 1
   Call GetData
   Call ChangeGridMode(False)
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyCmdSave_Click")
   Err.Raise gErrhandler.LastErrNo, "MyCmdSave_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdErrorDetail_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS294_3
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mMeterArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Set frm = New frmEMSS294_3
   Set frm.dataArray = mMeterArray
   Load frm
   frm.show vbModal

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Unload frm
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdErrorDetail_Click")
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

Private Sub cmdFlag_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox("ต้องการ ปรับปรุงข้อมูล EC1 หรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
  
   If Not ValidateMeter() Then GoTo BEFORE_EXIT
   
   If Not AdjustReport Then
'      ClearFieldNonHeader
'      iMode = Initial
   Else
      Call GetData
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
   End If
   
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

Private Sub cmdList_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Trim$(mskOrgCode.Text) = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrgCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskOrgCode.Enabled Then mskOrgCode.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not GetOrg_ID(mskOrgCode, lblOrgCode.Caption, txtOrgName) Then
         If mskOrgCode.Enabled Then mskOrgCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Not Validate_Date(mskDate(CD_DOC_DATE).Text, True, , "วันที่", , True) Then
      mLock.UnlockUI
      mskDate(CD_DOC_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call GetData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim tmp As CgrdArray
   Dim mvsp As SVSP
   Dim clsRep As clsRptEMSS294
   Set clsRep = New clsRptEMSS294
   
   Load frmPreview
   Set mvsp = frmPreview.mSVSP
   Set tmp = New CgrdArray
   Set clsRep.clsReport_VSPrinter = mvsp
   Call CloneCGridArray(mArray, tmp)
   Set clsRep.aData = tmp
   clsRep.DOC_DATE = mskDate(CD_DOC_DATE).Text
   clsRep.ReporterDate = mskDate(CD_REPORTER_DATE).Text & "   " & mskReporterTime.Text
   clsRep.ReporterName = cboReporterName.Text
   clsRep.ReporterPos = txtReporterPos.Text
   clsRep.FLAG_HOLIDAY = IIf(val(chkHoliday.value) <> 0, "Y", "N")
   If clsRep.Previews(0) Then
      Call Openform_Child(frmPreview, frmMain.hWnd, True)
   End If
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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

   Call MycmdSave_Click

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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   Dim frm As frmEMSS294_2
   Set frm = New frmEMSS294_2
   
   Load frm
   frm.show vbModal
   
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   
    mskDate(1).Text = frm.DOC_DATE
    If gUser.Org_Center = "Y" Then
        mskOrgCode.tag = frm.ORG_ID
        mskOrgCode.Text = frm.ORG_CODE
        txtOrgName.Text = frm.ORG_NAME
        ORG_ID = frm.ORG_ID
    End If
    
   If Not mLock.LockUI Then Exit Sub

   Call GetData

BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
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
   Set mMeterArray = New CgrdArray
   
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdPrint.tag = "PRINT"
   cmdFlag.tag = "APPROVE"
   cmdCancelFlag.tag = "CANCEL_APPROVE"
   cmdList.tag = "SEARCH"
   cmdSearch.tag = "SEARCH"
   
   cmdDate(CD_DOC_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CD_REPORTER_DATE).Picture = LoadResPicture("CALENDAR", 0)

   Call InitForm_Style(Me, True, True, True)
   Call InitGrid
   
   
   BUDGET_EQUIP_TYPE = gSelectBudget
   
   Call InitOrgHeader
   
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   Call ChangeGridMode(False)
   
   cboReporterName.Clone = gCboOfficer
   cboReporterName.LockLevel = cbsOffice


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

Private Function ValidateMeter() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim RowCount As Long
Dim cls As clsPipeData
Dim i As Long
Dim pData() As String

ValidateMeter = False
   
   mMeterArray.Clear
   Call mMeterArray.init(COL_ERR.C_COUNT)
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REPORT_NO_RENT_ID", mREPORT_NO_RENT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_ValidateMeterNoRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   sData = SASDGetValue(gSASc, rcode, "ROW_COUNT")
   RowCount = val(sData)
     
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, RowCount, COL_ERR.C_COUNT, rcode) Then
       ValidateMeter = True
       GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(COL_ERR.C_DOH_NO, "DOH_NO")
   Call cls.SetValue(COL_ERR.C_ERR_DESC, "ERROR_DESC")
  
   For i = 1 To RowCount
      ReDim pData(0 To COL_ERR.C_COUNT) As String
      pData(COL_ERR.C_SEQ_NO) = i
      pData(COL_ERR.C_DOH_NO) = Format_Machine(cls.GetValue(COL_ERR.C_DOH_NO))
      pData(COL_ERR.C_ERR_DESC) = cls.GetValue(COL_ERR.C_ERR_DESC)
      
      mMeterArray.Add pData
   Next i
   
   If RowCount > 0 Then
      Call GetResMsg(0, "มีเครื่องจักรกลที่มีมิเตอร์ไม่ถูกต้อง", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cmdErrorDetail.Visible = True
      cmdErrorDetail.Enabled = True
      cmdErrorDetail.SetFocus
'      If cmdErrorDetail.Enabled Then cmdErrorDetail.SetFocus
      GoTo BEFORE_EXIT
   End If
   
ValidateMeter = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMeter")
   Err.Raise gErrhandler.LastErrNo, "ValidateMeter", gErrhandler.LastErrMsg
End Function

Private Function AdjustReport() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pMsgUpdateCalRent As String

AdjustReport = False

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REPORT_NO_RENT_ID", mREPORT_NO_RENT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_AdjustReportNoRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   pMsgUpdateCalRent = gSASc.SASDGetValue(rcode, "UPDATE_CAL_RENT")
   If pMsgUpdateCalRent <> "" Then
      Call MsgBox(pMsgUpdateCalRent, vbInformation, MSG_TITLE_INFORMATION)
   End If

   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   AdjustReport = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "AdjustReport")
   Err.Raise gErrhandler.LastErrNo, "AdjustReport", gErrhandler.LastErrMsg
End Function
Private Function CancelAdjustReport() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pMsgUpdateCalRent As String

CancelAdjustReport = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REPORT_NO_RENT_ID", mREPORT_NO_RENT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_CancelAdjustReportNoRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   pMsgUpdateCalRent = gSASc.SASDGetValue(rcode, "UPDATE_CAL_RENT")
   If pMsgUpdateCalRent <> "" Then
      Call MsgBox(pMsgUpdateCalRent, vbInformation, MSG_TITLE_INFORMATION)
   End If

   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT

CancelAdjustReport = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CamcelAdjustReport")
   Err.Raise gErrhandler.LastErrNo, "CamcelAdjustReport", gErrhandler.LastErrMsg
End Function

Private Sub ChangeGridMode(edit As Boolean)
On Error GoTo ErrHandle

   
   If Not edit Then
      GridData.AllowEdit = False
      GridData.Columns(CONST_COL_FLAG_READY_USE_Y + 1).EditType = jgexEditNone
      GridData.Columns(CONST_COL_FLAG_READY_USE_N + 1).EditType = jgexEditNone
      GridData.Columns(CONST_COL_CAUSE + 1).EditType = jgexEditNone
      GridData.Columns(CONST_COL_METER + 1).EditType = jgexEditNone
      GridData.Columns(CONST_COL_WORK_R + 1).EditType = jgexEditNone
      GridData.Columns(CONST_COL_WORK_Y + 1).EditType = jgexEditNone
      mGridEX.Prompt_Clear
      mGridEX.Rebind
   ElseIf edit Then
      GridData.AllowEdit = True
      GridData.Columns(CONST_COL_FLAG_READY_USE_Y + 1).EditType = jgexEditCheckBox
      GridData.Columns(CONST_COL_FLAG_READY_USE_N + 1).EditType = jgexEditCheckBox
      GridData.Columns(CONST_COL_CAUSE + 1).EditType = jgexEditTextBox
      GridData.Columns(CONST_COL_METER + 1).EditType = jgexEditTextBox
      GridData.Columns(CONST_COL_WORK_R + 1).EditType = jgexEditTextBox
      GridData.Columns(CONST_COL_WORK_Y + 1).EditType = jgexEditTextBox
      mGridEX.Prompt_Clear
      mGridEX.Prompt_Add (CONST_COL_FLAG_READY_USE_Y + 1)
      mGridEX.Prompt_Add (CONST_COL_FLAG_READY_USE_N + 1)
      mGridEX.Prompt_Add (CONST_COL_CAUSE + 1)
      mGridEX.Prompt_Add (CONST_COL_METER + 1)
      mGridEX.Prompt_Add (CONST_COL_WORK_R + 1)
      mGridEX.Prompt_Add (CONST_COL_WORK_Y + 1)
      mGridEX.Rebind
   End If
   
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChangeGridMode")
   Err.Raise gErrhandler.LastErrNo, "ChangeGridMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control

   Select Case p_iActMode
      Case Initial
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
            If TypeOf obj Is GridEX Then
               obj.Enabled = False
            End If
            
            If TypeOf obj Is ComboSelect Then
               obj.Locked = True
            End If
            
         Next obj
         cmdAdd.Visible = False
         mskDate(CD_DOC_DATE).Enabled = True
         cmdDate(CD_DOC_DATE).Enabled = True
         mskDate(CD_REPORTER_DATE).Enabled = False
         cmdDate(CD_REPORTER_DATE).Enabled = False
         cmdFlag.Visible = False
         cmdFlag.Enabled = False
         cmdCancelFlag.Visible = False
         cmdCancelFlag.Enabled = False
         cmdErrorDetail.Visible = False
         mskReporterTime.Enabled = False
         cmdList.Enabled = cBoolTag(cmdList.tag)
         chkHoliday.Enabled = False
         If gUser.IsOrgCenter Then
            mskOrgCode.Enabled = True
            cmdOrg.Enabled = True
         Else
            mskOrgCode.Enabled = False
            cmdOrg.Enabled = False
         End If
         
      Case Add
      
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = False
 
            End If
            If TypeOf obj Is GridEX Then
               obj.Enabled = True
            End If
            If TypeOf obj Is ComboSelect Then
               obj.Locked = False
            End If
          Next obj
         mskDate(CD_DOC_DATE).Enabled = False
         cmdDate(CD_DOC_DATE).Enabled = False
         mskDate(CD_REPORTER_DATE).Enabled = True
         cmdDate(CD_REPORTER_DATE).Enabled = True
         cmdFlag.Visible = False
         cmdFlag.Enabled = False
         cmdCancelFlag.Visible = False
         cmdCancelFlag.Enabled = False
         mskReporterTime.Enabled = True
         cmdErrorDetail.Visible = False
         cmdList.Enabled = False
         chkHoliday.Enabled = True
         mskOrgCode.Enabled = False
         cmdOrg.Enabled = False
         
      Case edit
         
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = False

            End If
            If TypeOf obj Is GridEX Then
               obj.Enabled = True
            End If
            
            If TypeOf obj Is ComboSelect Then
               obj.Locked = False
            End If
         Next obj
         mskDate(CD_DOC_DATE).Enabled = False
         cmdDate(CD_DOC_DATE).Enabled = False
         mskDate(CD_REPORTER_DATE).Enabled = True
         cmdDate(CD_REPORTER_DATE).Enabled = True
         cmdFlag.Visible = False
         cmdFlag.Enabled = False
         cmdCancelFlag.Visible = False
         cmdCancelFlag.Enabled = False
         cmdErrorDetail.Visible = False
         mskReporterTime.Enabled = True
         cmdList.Enabled = False
         chkHoliday.Enabled = True
         mskOrgCode.Enabled = False
         cmdOrg.Enabled = False
         
      Case Ready
      
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = True
   
            End If
            If TypeOf obj Is GridEX Then
               obj.Enabled = True
            End If
            If TypeOf obj Is ComboSelect Then
               obj.Locked = True
            End If
         Next obj
          mskDate(CD_DOC_DATE).Enabled = True
          cmdDate(CD_DOC_DATE).Enabled = True
         mskDate(CD_REPORTER_DATE).Enabled = False
         cmdDate(CD_REPORTER_DATE).Enabled = False
         cmdFlag.Visible = True
         cmdFlag.Enabled = cBoolTag(cmdFlag.tag)
         cmdCancelFlag.Visible = True
         cmdCancelFlag.Enabled = cBoolTag(cmdCancelFlag.tag)
         mskReporterTime.Enabled = False
         cmdAdd.Visible = False
         cmdList.Enabled = cBoolTag(cmdList.tag)
         cmdErrorDetail.Visible = False
         chkHoliday.Enabled = False
         If gUser.IsOrgCenter Then
            mskOrgCode.Enabled = True
            cmdOrg.Enabled = True
         Else
            mskOrgCode.Enabled = False
            cmdOrg.Enabled = False
         End If
         
   End Select
   
  Call chkStatus
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Function LoadDataDOH(Optional flagHoliday As String = "") As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long: Dim rcode As Long
Dim RowCount As Long: Dim sData As String
Dim pData() As String
Dim i As Long
Dim BUDGETYEAR As String
Dim cls As clsPipeData
Dim cls2 As clsPipeData
Dim strtemp As String

   mArray.Clear
   mGridEX.Rebind


   LoadDataDOH = False

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT



   'input Data
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(mskDate(CD_DOC_DATE))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_HOLIDAY", flagHoliday) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_ReportNoRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   sData = SASDGetValue(gSASc, rcode, "RECORD_COUNT")
   cboReporterName.Text = SASDGetValue(gSASc, rcode, "REPORTER_NAME")
   txtReporterPos.Text = SASDGetValue(gSASc, rcode, "REPORTER_POS")

   'SASDGetValue(gSaSc, rcode, "REPORTER_DATE")
   RowCount = val(sData)
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   Set cls = New clsPipeData
   Set cls2 = New clsPipeData
   If Not cls.init(gSASc, RowPipe, RowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   If Not cls2.init(gSASc, ColumnPipe, RowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls2.SetValue(CONST_COL_METER, "METER")


   For i = 0 To RowCount - 1
      Call cls.SetValue(i, "RECORD")
      pData(CONST_COL_SEQ) = i + 1
      pData(CONST_COL_DOH_ID) = cls.GetValue(i)
      pData(CONST_COL_DOH_NO) = Format_Machine(cls.GetValue(i))
      pData(CONST_COL_EQ_STATUS) = cls.GetValue(i)
      pData(CONST_COL_EQ_STATUS_NAME) = cls.GetValue(i)
      pData(CONST_COL_EQ_STATUS_DATETIME) = ThaiDate(cls.GetValue(i))
      pData(CONST_COL_FLAG_READY_USE) = cls.GetValue(i)
      pData(CONST_COL_CAUSE) = cls.GetValue(i)
      pData(CONST_COL_WORK_R) = cls.GetValue(i)
      pData(CONST_COL_WORK_Y) = cls.GetValue(i)
      

 
      pData(CONST_COL_METER) = cls2.GetValue(CONST_COL_METER)
      
      pData(CONST_COL_FLAG_RENT_CON) = "N"
      pData(CONST_COL_FLAG_RENT_CON_CHK) = Check_False
      If pData(CONST_COL_FLAG_READY_USE) = "Y" Then
         pData(CONST_COL_FLAG_READY_USE_Y) = Check_True
         pData(CONST_COL_FLAG_READY_USE_N) = Check_False
      Else
         pData(CONST_COL_FLAG_READY_USE_N) = Check_True
         pData(CONST_COL_FLAG_READY_USE_Y) = Check_False
      End If
      mArray.Add pData
   Next i
   
   mGridEX.Rebind
   LoadDataDOH = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataDOH")
   Err.Raise gErrhandler.LastErrNo, "LoadDataDOH", gErrhandler.LastErrMsg
End Function

Private Sub MycmdDelete_Click()
On Error GoTo ErrHandle
Dim sDetail As String

   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT

   iMode = Initial
   Call ClearField
   Call SetButton(iMode)
   Call SetMode(Me, iMode)
   mLock.UnlockUI


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdDelete_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdDelete_Click", gErrhandler.LastErrMsg
End Sub


Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long
Dim sDocDate As String

DeleteData = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sDocDate = DateDMY2YMD(mskDate(CD_DOC_DATE).Text)
   If Not SASDAddVar(gSASc, pSASD, "REPORT_NO_RENT_ID", mREPORT_NO_RENT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", sDocDate) Then GoTo BEFORE_EXIT



   If Not CallService(gSASc, "E2_DelReportNoRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT

DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

InsertData = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
  
   If Not CallService(gSASc, "E2_InsReportNoRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT

InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function
Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

UpdateData = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
  
   If Not CallService(gSASc, "E2_UpdReportNoRent", pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
  
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
   

UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function AddVar(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim sROWS As Long
Dim i As Long
Dim sYear As String

Dim reportName As String
Dim reportPos As String
Dim reportDate As String
Dim DOHNO As String
Dim DOHID As String
Dim flagReady As String
Dim flagRentCon As String
Dim cause As String
Dim eqStatus As String
Dim eqStatusDatetime As String
Dim Meter As String
Dim workR As String
Dim workS As String
Dim workY As String

AddVar = False

   sROWS = 0
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   For i = 1 To mArray.ItemCount

      
      flagReady = Trim$(mArray(i, CONST_COL_FLAG_READY_USE_Y))
      
      If flagReady <> "" And flagReady <> 0 Then
         flagReady = "Y"
      Else
         flagReady = "N"
      End If
      
      cause = Trim$(mArray(i, CONST_COL_CAUSE))
      eqStatus = Trim$(mArray(i, CONST_COL_EQ_STATUS))
      eqStatusDatetime = DateDMY2YMD(Trim$(mArray(i, CONST_COL_EQ_STATUS_DATETIME)))
      Meter = Format_Number(Trim$(mArray(i, CONST_COL_METER)), 0, False)
      workR = Trim$(mArray(i, CONST_COL_WORK_R))
      workY = Trim$(mArray(i, CONST_COL_WORK_Y))
      
      DOHNO = mArray(i, CONST_COL_DOH_NO)
      DOHID = mArray(i, CONST_COL_DOH_ID)
      flagRentCon = mArray(i, CONST_COL_FLAG_RENT_CON)
      
      If Not SASDAddVar_Array(gSASc, pSASD, "DOH_ID", DOHID, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "DOH_NO", DOHNO, sROWS) Then GoTo BEFORE_EXIT

      If Not SASDAddVar_Array(gSASc, pSASD, "FLAG_READY_USE", flagReady, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "CAUSE", cause, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_STATUS", eqStatus, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_STATUS_DATETIME", eqStatusDatetime, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "METER", Meter, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "WORK_R", workR, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "WORK_Y", workY, sROWS) Then GoTo BEFORE_EXIT

      If Not SASDAddVar_Array(gSASc, pSASD, "FLAG_RENT_CON", flagRentCon, sROWS) Then GoTo BEFORE_EXIT
      sROWS = sROWS + 1
   Next i

   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(mskDate(CD_DOC_DATE).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RECORD_COUNT", sROWS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REPORT_NO_RENT_ID", mREPORT_NO_RENT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "UPD_STATUS", mStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REPORT_NO_RENT_ID", mREPORT_NO_RENT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_HOLIDAY", IIf(val(chkHoliday.value) <> 0, "Y", "N")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REPORTER_NAME", Trim$(cboReporterName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REPORTER_POS", Trim$(txtReporterPos.Text)) Then GoTo BEFORE_EXIT
   reportDate = DateDMY2YMD(mskDate(CD_REPORTER_DATE).Text) & " " & mskReporterTime.Text & ":00"
   If Not SASDAddVar(gSASc, pSASD, "REPORTER_DATE", reportDate) Then GoTo BEFORE_EXIT


   AddVar = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function




Private Sub GridData_AfterColEdit(ByVal ColIndex As Integer)

'   If ColIndex = CONST_COL_WORK_R + 1 And Len(GridData.value(CONST_COL_WORK_R + 1)) >= 2 Then
'      'KeyAscii = 0
'      GoTo BEFORE_EXIT
'   ElseIf ColIndex = CONST_COL_WORK_S + 1 And Len(GridData.value(CONST_COL_WORK_S + 1)) >= 2 Then
'      'KeyAscii = 0
'      GoTo BEFORE_EXIT
'   End If
      
BEFORE_EXIT:
End Sub

Private Sub GridData_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
On Error GoTo ErrHandle

   If GridData.value(CONST_COL_FLAG_RENT_CON + 1) = "Y" Then
      Cancel = True
   End If
   If ColIndex = CONST_COL_CAUSE + 1 And (GridData.value(CONST_COL_FLAG_READY_USE_Y + 1) = "-1" Or GridData.value(CONST_COL_FLAG_READY_USE_Y + 1) = "1") Then
      Cancel = True
   End If

'   If GridData.COL = CONST_COL_WORK_R + 1 And Len(GridData.value(CONST_COL_WORK_R + 1)) >= 2 Then
'       Cancel = True
'   ElseIf GridData.COL = CONST_COL_WORK_S + 1 And Len(GridData.value(CONST_COL_WORK_S + 1)) >= 2 Then
'       Cancel = True
'   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridData_BeforeColEdit")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridData_Change()
On Error GoTo ErrHandle

   Dim tmpRow As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   tmpRow = GridData.row
   Dim flagY As String
   Dim flagN As String
 
   If GridData.COL = CONST_COL_FLAG_READY_USE_Y + 1 And GridData.value(CONST_COL_FLAG_READY_USE_Y + 1) <> "" And GridData.value(CONST_COL_FLAG_READY_USE_Y + 1) <> "0" Then
      GridData.value(CONST_COL_FLAG_READY_USE_Y + 1) = Check_True
      GridData.value(CONST_COL_FLAG_READY_USE_N + 1) = Check_False
      GridData.value(CONST_COL_CAUSE + 1) = ""
   ElseIf GridData.COL = CONST_COL_FLAG_READY_USE_N + 1 And GridData.value(CONST_COL_FLAG_READY_USE_N + 1) <> "" And GridData.value(CONST_COL_FLAG_READY_USE_N + 1) <> "0" Then
      GridData.value(CONST_COL_FLAG_READY_USE_Y + 1) = Check_False
      GridData.value(CONST_COL_FLAG_READY_USE_N + 1) = Check_True
   End If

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
Private Function ValidateGrid() As Boolean
On Error GoTo ErrHandle
   ValidateGrid = False
   
   Dim i As Long
   Dim tmpRow As Long
   tmpRow = GridData.row
   If mArray.ItemCount < 1 Then GoTo BEFORE_EXIT
   For i = 1 To mArray.ItemCount
      If (mArray(i, CONST_COL_FLAG_READY_USE_N) = "" Or mArray(i, CONST_COL_FLAG_READY_USE_N) = "0") And (mArray(i, CONST_COL_FLAG_READY_USE_Y) = "" Or mArray(i, CONST_COL_FLAG_READY_USE_Y) = "0") Then
            Call GetResMsg(0, GetMsg(Missing_Data, "สาเหตุที่พร้อมใช้ ไม่พร้อมใช้  ", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            GridData.row = i
            GridData.COL = CONST_COL_FLAG_READY_USE_Y + 1
            mLock.UnlockUI
            GridData.SetFocus
            GoTo BEFORE_EXIT
      End If
      
      If (mArray(i, CONST_COL_FLAG_READY_USE_N) <> "" Or mArray(i, CONST_COL_FLAG_READY_USE_N) <> "0") And _
          mArray(i, CONST_COL_FLAG_READY_USE_Y) <> "1" And mArray(i, CONST_COL_FLAG_READY_USE_Y) <> "-1" Then
         If mArray(i, CONST_COL_CAUSE) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "สาเหตุที่ไม่พร้อมใช้", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            GridData.row = i
            GridData.COL = CONST_COL_CAUSE + 1
            mLock.UnlockUI
            GridData.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
      
      If val(mArray(i, CONST_COL_WORK_R)) + val(mArray(i, CONST_COL_WORK_Y)) <> 7 And mArray(i, CONST_COL_FLAG_RENT_CON) <> "Y" And val(chkHoliday.value) = 0 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ชั่วโมง ซ่อม และ ชั่วโมง รอทุกกรณี รวมกันต้องมีค่า เท่ากับ 7 ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GridData.row = i
         GridData.COL = CONST_COL_WORK_R + 1
         mLock.UnlockUI
         GridData.SetFocus
         GoTo BEFORE_EXIT
      End If
      If mArray(i, CONST_COL_WORK_R) = "" Then mArray(i, CONST_COL_WORK_R) = 0
      If mArray(i, CONST_COL_WORK_Y) = "" Then mArray(i, CONST_COL_WORK_Y) = 0
   Next i
   
   ValidateGrid = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function



Private Sub GridData_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   
   If GridData.COL <> CONST_COL_METER + 1 And GridData.COL <> CONST_COL_WORK_R + 1 And GridData.COL <> CONST_COL_WORK_Y + 1 Then
      GoTo BEFORE_EXIT
   End If
   
   If GridData.value(CONST_COL_FLAG_RENT_CON + 1) = "Y" Then
      KeyAscii = 0
      GoTo BEFORE_EXIT
   End If
   
   If (KeyAscii < Asc("0") Or KeyAscii > Asc("9")) And KeyAscii <> vbKeyBack And Asc(",") <> KeyAscii Then
      KeyAscii = 0
      GoTo BEFORE_EXIT
   End If
   
   If KeyAscii <> vbKeyBack Then
      If GridData.COL = CONST_COL_METER + 1 And Len(Replace(GridData.value(CONST_COL_METER + 1), ",", "")) = 6 Then
         KeyAscii = 0
         GoTo BEFORE_EXIT
'      ElseIf GridData.COL = CONST_COL_WORK_R + 1 And Len(GridData.value(CONST_COL_WORK_R + 1)) >= 2 Then
'         KeyAscii = 0
'         GoTo BEFORE_EXIT
'      ElseIf GridData.COL = CONST_COL_WORK_S + 1 And Len(GridData.value(CONST_COL_WORK_S + 1)) >= 2 Then
'         KeyAscii = 0
'         GoTo BEFORE_EXIT
      End If
   End If
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridData_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim cls As clsValidateCboOfficer
Set cls = New clsValidateCboOfficer
ValidateData = False
   If mskDate(CD_DOC_DATE).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วันที่", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(CD_DOC_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CD_DOC_DATE).Text, True) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "วันที่", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(CD_DOC_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Not ValidateGrid Then GoTo BEFORE_EXIT
   
   Call cls.AddCombo(cboReporterName)
   
   If cboReporterName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อ ผู้รายงาน", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboReporterName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If txtReporterPos.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง ผู้รายงาน", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtReporterPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(CD_REPORTER_DATE).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วันที่ รายงาน", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(CD_REPORTER_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not ValidateTime(mskReporterTime.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "เวลาที่ รายงาน", " [HH:MM] โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskReporterTime.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CD_REPORTER_DATE).Text, False, , , , False) Then
      mLock.UnlockUI
      mskDate(CD_REPORTER_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(CD_REPORTER_DATE).Text <> gConstMskDate Then
      If Not ValidateDateFromTo(mskDate(CD_DOC_DATE).Text, mskDate(CD_REPORTER_DATE).Text, "", "", False, False) Then
         Call GetResMsg(0, "ลงวันที่ต้องไม่น้อยกว่าวันที่จัดทำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskDate(CD_REPORTER_DATE).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not cls.Validate Then
      mLock.UnlockUI
      cboReporterName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
Private Sub chkStatus()
On Error GoTo ErrHandle
   
   If iMode <> Ready Then
      cmdFlag.Enabled = False
      cmdCancelFlag.Enabled = False
      GoTo BEFORE_EXIT
   End If
   
   Select Case mStatus
      Case "":
         cmdFlag.Visible = False
         cmdFlag.Enabled = False
         cmdCancelFlag.Visible = False
         cmdCancelFlag.Enabled = False
      Case "N":
         cmdFlag.Visible = True
         cmdFlag.Enabled = cBoolTag(cmdFlag.tag)
         cmdCancelFlag.Visible = False
         cmdCancelFlag.Enabled = False
         cmdEdit.Visible = True
         cmdDelete.Visible = True
      Case "Y":
         cmdFlag.Visible = False
         cmdFlag.Enabled = False
         cmdCancelFlag.Visible = True
         cmdCancelFlag.Enabled = cBoolTag(cmdCancelFlag.tag)
         cmdEdit.Visible = False
         cmdDelete.Visible = False
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkStatus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Index <> CD_DOC_DATE Then GoTo BEFORE_EXIT
   
   If iMode <> Ready And iMode <> Add Then GoTo BEFORE_EXIT
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call ClearFieldNonHeader
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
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

Private Sub mskDate_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode <> Initial Then GoTo BEFORE_EXIT
   If Index <> CD_DOC_DATE Then GoTo BEFORE_EXIT
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
   If Len(Replace(mskDate(CD_DOC_DATE), "_", "")) <> 10 Then GoTo BEFORE_EXIT

   Call GetData
     
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadData(ByRef errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long: Dim rcode As Long
Dim RowCount As Long: Dim sData As String
Dim pData() As String
Dim i As Long
Dim BUDGETYEAR As String
Dim cls As clsPipeData
Dim strtemp As String
Dim sReporterDate As String
   
   mArray.Clear

   LoadData = False

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   ORG_ID = mskOrgCode.tag

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(mskDate(CD_DOC_DATE))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", ORG_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_LstReportNoRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   errCode = SASDGetValue(gSASc, rcode, "RET_CODE")
   If errCode = RET_DATA_NOT_FOUND Then
      pMsgDetail = " " & mskDate(CD_DOC_DATE).Text & "  ต้องการจัดทำหรือไม่ "
   Else
      pMsgDetail = ""
   End If

   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, 0, , , "วันที่ " & pMsgDetail) Then
      cmdAdd.Visible = True
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      GoTo BEFORE_EXIT
   End If
   
   sData = SASDGetValue(gSASc, rcode, "ROW_COUNT")
   cboReporterName.Text = SASDGetValue(gSASc, rcode, "REPORTER_NAME")
   chkHoliday.value = IIf(SASDGetValue(gSASc, rcode, "FLAG_HOLIDAY") <> "Y", vbUnchecked, vbChecked)
   txtReporterPos.Text = SASDGetValue(gSASc, rcode, "REPORTER_POS")
   sReporterDate = SASDGetValue(gSASc, rcode, "REPORTER_DATE")
   If sReporterDate <> "" Then
      mskDate(CD_REPORTER_DATE).Text = ThaiDate(Left$(sReporterDate, 10))
      mskReporterTime.Text = Mid$(sReporterDate, 12, 5)
   End If
   mREPORT_NO_RENT_ID = SASDGetValue(gSASc, rcode, "REPORT_NO_RENT_ID")
   mStatus = SASDGetValue(gSASc, rcode, "UPD_STATUS")
   txtCreateUser.Text = SASDGetValue(gSASc, rcode, "CREATE_USER")
   txtUpdateUser.Text = SASDGetValue(gSASc, rcode, "UPDATE_USER")
   txtCreateDate.Text = UserDateToThai(SASDGetValue(gSASc, rcode, "CREATE_DATETIME"))
   txtUpdateDate.Text = UserDateToThai(SASDGetValue(gSASc, rcode, "UPDATE_DATETIME"))
   
   RowCount = val(sData)
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, RowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT

   Call cls.SetValue(CONST_COL_DOH_ID, "DOH_ID")
   Call cls.SetValue(CONST_COL_EQ_STATUS, "EQ_STATUS")
   Call cls.SetValue(CONST_COL_EQ_STATUS_NAME, "EQ_STATUS_NAME")
   Call cls.SetValue(CONST_COL_DOH_NO, "DOH_NO")
   Call cls.SetValue(CONST_COL_EQ_STATUS_DATETIME, "EQ_STATUS_DATETIME")
   Call cls.SetValue(CONST_COL_METER, "METER")
   Call cls.SetValue(CONST_COL_FLAG_READY_USE, "FLAG_READY_USE")
   Call cls.SetValue(CONST_COL_CAUSE, "CAUSE")
   Call cls.SetValue(CONST_COL_WORK_R, "WORK_R")
   Call cls.SetValue(CONST_COL_WORK_Y, "WORK_Y")
   Call cls.SetValue(CONST_COL_UPD_DATETIME, "UPD_DATETIME")
   Call cls.SetValue(CONST_COL_FLAG_RENT_CON, "FLAG_RENT_CON")

   For i = 1 To RowCount
      pData(CONST_COL_SEQ) = i
      pData(CONST_COL_DOH_ID) = cls.GetValue(CONST_COL_DOH_ID)
      pData(CONST_COL_EQ_STATUS) = cls.GetValue(CONST_COL_EQ_STATUS)
      pData(CONST_COL_DOH_NO) = Format_Machine(cls.GetValue(CONST_COL_DOH_NO))
      pData(CONST_COL_EQ_STATUS_DATETIME) = ThaiDate(cls.GetValue(CONST_COL_EQ_STATUS_DATETIME))
      pData(CONST_COL_METER) = cls.GetValue(CONST_COL_METER)
      pData(CONST_COL_EQ_STATUS_NAME) = cls.GetValue(CONST_COL_EQ_STATUS_NAME)
      pData(CONST_COL_FLAG_READY_USE) = cls.GetValue(CONST_COL_FLAG_READY_USE)
      pData(CONST_COL_CAUSE) = cls.GetValue(CONST_COL_CAUSE)
      pData(CONST_COL_WORK_R) = cls.GetValue(CONST_COL_WORK_R)
      pData(CONST_COL_WORK_Y) = cls.GetValue(CONST_COL_WORK_Y)
      pData(CONST_COL_UPD_DATETIME) = cls.GetValue(CONST_COL_UPD_DATETIME)
      pData(CONST_COL_FLAG_RENT_CON) = cls.GetValue(CONST_COL_FLAG_RENT_CON)
      If pData(CONST_COL_FLAG_RENT_CON) = "Y" Then
         pData(CONST_COL_FLAG_RENT_CON_CHK) = Check_True
      Else
         pData(CONST_COL_FLAG_RENT_CON_CHK) = Check_False
      End If
      'If i < 10 Then pData(CONST_COL_FLAG_RENT_CON) = "Y"
      If pData(CONST_COL_FLAG_READY_USE) = "Y" Then
         pData(CONST_COL_FLAG_READY_USE_Y) = Check_True
         pData(CONST_COL_FLAG_READY_USE_N) = Check_False
      ElseIf pData(CONST_COL_FLAG_READY_USE) = "N" Then
         pData(CONST_COL_FLAG_READY_USE_Y) = Check_False
         pData(CONST_COL_FLAG_READY_USE_N) = Check_True
      End If
      
      mArray.Add pData
   Next i
   
   mGridEX.Rebind
   
   LoadData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub GetData()
On Error GoTo ErrHandle
Dim errCode As Long
   
   If Not LoadData(errCode) Then
      iMode = Initial
      Call ClearFieldNonHeader
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      If errCode = RET_DATA_NOT_FOUND Then
         cmdAdd.Visible = True
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdAdd.Visible = True
         GoTo BEFORE_EXIT
      End If
   Else
      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      cmdAdd.Visible = False
   End If
   
   mLock.UnlockUI
   'mskDate(CD_DOC_DATE).SetFocus
   If mskOrgCode.Enabled Then
      mskOrgCode.SetFocus
   Else
      mskDate(CD_DOC_DATE).SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearFieldNonHeader()
On Error GoTo ErrHandle
   Dim obj As control
   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         If obj.Name <> txtOrgName.Name Then
            obj.Text = ""
         End If
      End If
      If (TypeOf obj Is ComboSelect) Then
         obj.TextClear
      End If
   Next obj
   
   mskDate(CD_REPORTER_DATE).Text = ClearMskEd(mskDate(CD_REPORTER_DATE))
   chkHoliday.value = vbUnchecked
   mArray.Clear
   mGridEX.Rebind
   mskReporterTime.Text = "__:__"
   mStatus = ""
   mREPORT_NO_RENT_ID = ""
   cmdAdd.Visible = False
   
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearFieldNonHeader")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         obj.Text = ""
      End If
      If (TypeOf obj Is ComboSelect) Then
         obj.TextClear
      End If
      If (TypeOf obj Is MaskEdBox) Then
         obj.Text = ClearMskEd(obj)
      End If
   Next obj
   
   Call InitOrgHeader
   
   mskReporterTime.Text = "__:__"
   mStatus = ""
   mREPORT_NO_RENT_ID = ""
   mArray.Clear
   mGridEX.Rebind
   
BEFORE_EXIT:
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub InitOrgHeader()
On Error GoTo ErrHandle

mskOrgCode.tag = gUser.ORG_ID
mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
txtOrgName.Text = gUser.ORG_NAME
ORG_ID = gUser.ORG_ID

BEFORE_EXIT:
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitOrgHeader")
   Err.Raise gErrhandler.LastErrNo, "InitOrgHeader", gErrhandler.LastErrMsg
End Sub

Private Function ValidateTime(data As String, Optional isRequire As Boolean = False) As Boolean
On Error GoTo ErrHandle
ValidateTime = False
   Dim h As Long
   Dim m As Long
   
   If Len(Replace(data, "_", "")) <> 5 Then GoTo BEFORE_EXIT
   
   If data = "__:__" Then
      If isRequire Then
         GoTo BEFORE_EXIT
      Else
         ValidateTime = True
         GoTo BEFORE_EXIT
      End If
      
   End If
   
   h = val(Left$(data, 2))
   m = val(Right$(data, 2))
   
   If h < 0 Or h > 23 Then GoTo BEFORE_EXIT
   If m < 0 Or m > 59 Then GoTo BEFORE_EXIT
   
ValidateTime = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateTime")
   Err.Raise gErrhandler.LastErrNo, "ValidateTime", gErrhandler.LastErrMsg
End Function

Private Sub mskReporterTime_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskReporterTime)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskReporterTime_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle

   txtOrgName.Text = ""
   ORG_ID = ""

   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call ClearFieldNonHeader

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   Dim pOrgID As String
   Dim pOrgCode As String
   Dim pOrgSubCode As String
   Dim pOrgName As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mskOrgCode.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not Validate_Org(mskOrgCode, , "หน่วยงานต้นสังกัด") Then mLock.UnlockUI: If mskOrgCode.Enabled Then mskOrgCode.SetFocus: GoTo BEFORE_EXIT

      If Not modLookup.GetOrg(pOrgCode, pOrgSubCode, pOrgID, pOrgName, mskOrgCode) Then GoTo BEFORE_EXIT
    
      mskOrgCode.tag = pOrgID
      mskOrgCode.Text = pOrgCode & "-" & pOrgSubCode
      txtOrgName.Text = pOrgName
      ORG_ID = pOrgID
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call LoadDataOrgList(mskOrgCode, txtOrgName)
   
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

Private Sub LoadDataOrgList(ByRef txt As control, ByRef txtName As control)
On Error GoTo ErrHandle
   Dim frm As frmEMSS138
   Dim sData As String

   Set frm = New frmEMSS138
   frm.gService_Type = gOrgLevel.Department
   frm.gAmphur_Level = "Y"
   Load frm
   frm.show vbModal
   
   If Not frm.SelectCancel Then
      mskOrgCode.tag = frm.gORG_ID
      mskOrgCode.Text = frm.gORG_CODE & "-" & frm.gORG_SUBCODE
      txtOrgName.Text = frm.gORG_NAME
      ORG_ID = frm.gORG_ID
   End If
   
   mLock.UnlockUI
   
   mskOrgCode.SetFocus
   
   Unload frm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrgList")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrgList", gErrhandler.LastErrMsg
End Sub

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, DescAdderss As SmartTextBox) As Boolean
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
If Not modUtil.SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not modUtil.CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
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
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSASc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSASc, rcode, "STATUS")
pData(10) = SASDGetValue(gSASc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_Code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
DescAdderss.Text = pData(1)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   Err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle

sOrgCode = Mid$(pData, 1, 3)
sOrgSubCode = Mid$(pData, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   Err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub
