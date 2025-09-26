VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS196 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   -180
   ClientTop       =   2100
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdUse 
      Caption         =   "นำไปใช้งาน"
      Height          =   375
      Left            =   5490
      TabIndex        =   13
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   9
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   10
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   11
      Top             =   6720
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
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   12
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   19
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   435
         Left            =   60
         TabIndex        =   26
         Top             =   6300
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   27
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
            TabIndex        =   28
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
            TabIndex        =   29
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
            TabIndex        =   30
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
            TabIndex        =   34
            Top             =   60
            Width           =   555
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   33
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label35 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   32
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   31
            Top             =   60
            Width           =   735
         End
      End
      Begin VB.Frame Frame 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "เอกสาร"
         Height          =   2160
         Left            =   720
         TabIndex        =   23
         Top             =   150
         Width           =   10320
         Begin VB.CommandButton cmdDoh_id 
            Caption         =   "..."
            Height          =   300
            Left            =   7800
            Style           =   1  'Graphical
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   1440
            Width           =   315
         End
         Begin VB.ComboBox cboNewFlag 
            Height          =   315
            ItemData        =   "frmEMSS196.frx":0000
            Left            =   1725
            List            =   "frmEMSS196.frx":0002
            TabIndex        =   4
            Top             =   1440
            Width           =   2625
         End
         Begin VB.CommandButton cmdEng_Make 
            Caption         =   "..."
            Height          =   300
            Left            =   2460
            TabIndex        =   36
            TabStop         =   0   'False
            Top             =   660
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   2910
            Style           =   1  'Graphical
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   300
            Width           =   315
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Left            =   1725
            TabIndex        =   0
            Top             =   300
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1725
            TabIndex        =   6
            Top             =   1815
            Width           =   7815
            _ExtentX        =   13785
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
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
         Begin EMS.SmartTextBox txtEnMakeCode 
            Height          =   315
            Left            =   1725
            TabIndex        =   1
            Top             =   660
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   3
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
         Begin EMS.SmartTextBox txtEnMakeName 
            Height          =   315
            Left            =   2880
            TabIndex        =   37
            TabStop         =   0   'False
            Top             =   660
            Width           =   6180
            _ExtentX        =   10901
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
         Begin EMS.SmartTextBox txtEngineNum 
            Height          =   315
            Left            =   6450
            TabIndex        =   3
            Top             =   1050
            Width           =   2595
            _ExtentX        =   4577
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   30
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
         Begin MSMask.MaskEdBox MskDoh_id 
            Height          =   300
            Left            =   6450
            TabIndex        =   5
            Top             =   1440
            Width           =   1305
            _ExtentX        =   2302
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtEnModel 
            Height          =   315
            Left            =   1710
            TabIndex        =   2
            Top             =   1050
            Width           =   3045
            _ExtentX        =   5371
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เครื่องยนต์เก่า/ใหม่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   240
            TabIndex        =   42
            Top             =   1440
            Width           =   1395
         End
         Begin VB.Label Label41 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จากหมายเลขเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   4455
            TabIndex        =   41
            Top             =   1440
            Width           =   1920
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รุ่นเครื่องยนต์"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   660
            TabIndex        =   39
            Top             =   1050
            Width           =   975
         End
         Begin VB.Label Label28 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยี่ห้อเครื่องยนต์"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   360
            TabIndex        =   38
            Top             =   660
            Width           =   1275
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเลขเครื่องยนต์"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4965
            TabIndex        =   35
            Top             =   1080
            Width           =   1410
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   960
            TabIndex        =   25
            Top             =   1830
            Width           =   675
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   885
            TabIndex        =   24
            Top             =   300
            Width           =   750
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "การนำไปใช้งาน"
         Height          =   1515
         Left            =   720
         TabIndex        =   20
         Top             =   2430
         Width           =   9960
         Begin VB.CommandButton cmdDohUse 
            Caption         =   "..."
            Height          =   300
            Left            =   6000
            Style           =   1  'Graphical
            TabIndex        =   44
            TabStop         =   0   'False
            Top             =   390
            Width           =   315
         End
         Begin EMS.SmartTextBox txtRemarkUse 
            Height          =   315
            Left            =   1890
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   750
            Width           =   7710
            _ExtentX        =   13600
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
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
         Begin MSMask.MaskEdBox mskDohUse 
            Height          =   300
            Left            =   4650
            TabIndex        =   7
            Top             =   390
            Width           =   1305
            _ExtentX        =   2302
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเลขเครื่องจักรกลที่นำไปใช้"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2340
            TabIndex        =   43
            Top             =   420
            Width           =   2250
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุการนำไปใช้"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   240
            TabIndex        =   22
            Top             =   750
            Width           =   1530
         End
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยังไม่นำไปใช้งาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   540
            TabIndex        =   21
            Top             =   420
            Width           =   1230
         End
      End
   End
   Begin VB.CommandButton cmdCancelUse 
      Caption         =   "ยกเลิกการนำไปใช้งาน"
      Height          =   375
      Left            =   5520
      TabIndex        =   14
      Top             =   6720
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   17
      Top             =   6720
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
End
Attribute VB_Name = "frmEMSS196"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS196"
Private Const SCREEN_ID = "EMSS196"
Private Const TITLE_NAME = "หมายเลขเครื่องยนต์สำรอง"
Private mSCREEN_NO As String

Private iMode As Enum_ScrMode
Private mEnReserveId As String
Private mNewFlag As String
Private mUseFlag As String
Private mUpdStatus As String
Private mUseDohId As String
Private mFrmDohId As String
Private mOldEngineNum As String
Private mOldEnMakeCode As String
Private mOldEnModel As String
Private msForm  As String
Private mAppr As Boolean

Private Sub cboNewFlag_Change()
On Error GoTo ErrHandle
   If cboNewFlag.Text = ENGINE_STATUS_OLD_DESC Then
      mskDoh_id.enabled = True
      cmdDoh_id.enabled = True
   Else
      mskDoh_id.enabled = False
      cmdDoh_id.enabled = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboNewFlag_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboNewFlag_Click()
On Error GoTo ErrHandle
   If cboNewFlag.Text = ENGINE_STATUS_OLD_DESC Then
      mskDoh_id.enabled = True
      cmdDoh_id.enabled = True
   Else
      mskDoh_id.enabled = False
      cmdDoh_id.enabled = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboNewFlag_Click")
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
   
   iMode = Add
   Call ClearAllField
   Call SetMode(Me, iMode)
   Call SetButton(iMode)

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
      Call ClearAllField
      iMode = Initial
   ElseIf iMode = edit Then
      Call ClearFieldNonHeader
      If Not LoadData Then GoTo BEFORE_EXIT
      iMode = Ready
   End If
   Call SetMode(Me, iMode)
   Call SetButton(iMode)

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

Private Sub cmdCancelUse_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox("มีการนำไปใช้งานแล้ว ต้องการยกเลิกการนำไปใช้หรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
  
   If Not CancelApprove Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelUse_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdDate_Click", gErrhandler.LastErrMsg
End Sub


Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sDetail As String
   If mUseFlag = "Y" Then
      sDetail = "มีการนำไปใช้งานแล้ว ต้องการลบข้อมูลหรือไม่"
   Else
      sDetail = "กรุณายืนยันการลบข้อมูลหมายเลขเครื่อยนต์สำรอง"
   End If
   If MsgBox(sDetail, vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   iMode = Initial
   Call ClearAllField
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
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

Private Sub cmdDoh_id_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS128
   If Not mLock.LockUI Then
      Exit Sub
   End If

   msForm = SCREEN_ID
   Set frm = New frmEMSS128
   Load frm
   frm.Show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT

   mskDoh_id.Text = frm.DOH_NO
   Call GetDOH(frm.DOH_NO, gCurrBudgetEquipType, mFrmDohId)
   
BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoh_id_Click")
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

Private Sub cmdEng_Make_Click()
On Error GoTo ErrHandle
  If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS130
   Set frm = New frmEMSS130
   frm.gOPTION_STATUS = True
   Load frm
   frm.Show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   txtEnMakeCode.Text = frm.gBrandId
   txtEnMakeName.Text = frm.gBrandName

BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEng_Make_Click")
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

   Call MySaveClick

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
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call SearchClick
   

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
Private Function SearchClick()
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS197
   Set frm = New frmEMSS197
   
   frm.Show vbModal
   
   If frm.Cencel Then GoTo BEFORE_EXIT
   
   mEnReserveId = frm.RESERVE_ID
   If Not LoadData Then GoTo BEFORE_EXIT
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   If mUseFlag = ENGINE_STATUS_USE_Y Then
      cmdEdit.enabled = False
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchClick")
   Err.Raise gErrhandler.LastErrNo, "SearchClick", gErrhandler.LastErrMsg
End Function
Private Sub cmdUse_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mAppr = True
   iMode = edit
   Call SetMode(Me, iMode)
   Call EnabledUserFrame(True)
   Call EnabledHeader(False)
   
   cmdEdit.Visible = False
   cmdUse.Visible = True
   cmdUse.enabled = False
   
   mLock.UnlockUI
   mskDohUse.SetFocus
   
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUse_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDohUse_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS128
   If Not mLock.LockUI Then
      Exit Sub
   End If

   msForm = SCREEN_ID
   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS128
   Load frm
   frm.Show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   mskDohUse.Text = frm.DOH_NO
   Call GetDOH(frm.DOH_NO, gCurrBudgetEquipType, mUseDohId)
   
BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDohUse_Click")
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
   
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdUse.tag = "APPROVE"
   cmdCancelUse.tag = "CANCEL"
   
   Call InitForm_Style(Me, True, True, True)
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   Call LoadCombo
   mAppr = False
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   mskDoh_id.Mask = GetDohMask
   mskDohUse.Mask = GetDohMask
   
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
Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control

   Select Case p_iActMode
      Case Initial
         Call EnabledHeader(False)
      Case Add
         Call EnabledHeader(True)
      Case edit
         Call EnabledHeader(True)
      Case Ready
         Call EnabledHeader(False)
   End Select
   Call chkStatus
   Call EnabledUserFrame(False)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub
Private Function LoadCombo() As Boolean
On Error GoTo ErrHandle

   Call cboNewFlag.AddItem(ENGINE_STATUS_NEW_DESC)
   Call cboNewFlag.AddItem(ENGINE_STATUS_OLD_DESC)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCombo")
   Err.Raise gErrhandler.LastErrNo, "LoadCombo", gErrhandler.LastErrMsg
End Function
Private Function EnabledHeader(value As Boolean)
On Error GoTo ErrHandle
   txtEnMakeCode.Locked = Not value
   txtEnModel.Locked = Not value
   txtEngineNum.Locked = Not value
   cboNewFlag.enabled = value
   txtRemark.Locked = Not value
   mskDate.enabled = value
   cmdDate.enabled = value
   cmdEng_Make.enabled = value
   
   If cboNewFlag.Text = ENGINE_STATUS_OLD_DESC Then
      mskDoh_id.enabled = True And (iMode <> Ready)
      cmdDoh_id.enabled = True And (iMode <> Ready)
   Else
      mskDoh_id.enabled = False
      cmdDoh_id.enabled = False
   End If
   cmdUse.Visible = value
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnabledHeader")
   Err.Raise gErrhandler.LastErrNo, "EnabledHeader", gErrhandler.LastErrMsg
End Function
Private Function EnabledUserFrame(value As Boolean)
On Error GoTo ErrHandle
   mskDohUse.enabled = value
   cmdDohUse.enabled = value
   txtRemarkUse.Locked = Not value
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnabledUserFrame")
   Err.Raise gErrhandler.LastErrNo, "EnabledUserFrame", gErrhandler.LastErrMsg
End Function

Private Function chkStatus()
On Error GoTo ErrHandle
   
   Select Case mUseFlag
      Case "Y":
         cmdCancelUse.Visible = True And iMode = Ready
         cmdCancelUse.enabled = True And iMode = Ready And cBoolTag(cmdCancelUse.tag)
         cmdUse.Visible = False
      Case "N":
         cmdUse.Visible = True And iMode = Ready
         cmdUse.enabled = True And iMode = Ready And cBoolTag(cmdUse.tag)
         cmdCancelUse.Visible = False
      Case Else
         cmdUse.Visible = False
         cmdCancelUse.Visible = False
   End Select

   
   If mUseFlag = ENGINE_STATUS_USE_Y Then
      cmdEdit.enabled = False
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkStatus")
   Err.Raise gErrhandler.LastErrNo, "ChkStatus", gErrhandler.LastErrMsg
End Function

Private Sub MskDoh_id_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   mFrmDohId = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskDoh_id_Change")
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
   Call gErrhandler.LogError(MODULE_NAME, "MskDoh_id_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskDoh_id_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   Call GetDOH(mskDoh_id.Text, gCurrBudgetEquipType, mFrmDohId)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskDoh_id_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDohUse_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mUseDohId = ""
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDohUse_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDohUse_GotFocus()
On Error GoTo ErrHandle
Call SetHighLightMaskEdBox(mskDohUse)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDohUse_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDohUse_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   Call GetDOH(mskDohUse.Text, gCurrBudgetEquipType, mUseDohId)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDohUse_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEnMakeCode_Change()
On Error GoTo ErrHandle
   txtEnMakeName.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEnMakeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEnMakeCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEnMakeCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEnMakeCode_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtEnMakeCode_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtEnMakeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   Dim modelName As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not GetENMake(Trim$(txtEnMakeCode.Text), Label28.Caption, modelName) Then GoTo BEFORE_EXIT
   txtEnMakeName.Text = modelName
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEnMakeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtEnModel_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEnModel)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEnModel_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtEnModel_GotFocus", gErrhandler.LastErrMsg
End Sub



Private Function ValidateMakeCode() As Boolean
On Error GoTo ErrHandle
   ValidateMakeCode = False
   
   If Trim$(txtEnMakeName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ยี่ห้อเครื่องยนต์", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEnMakeCode.enabled Then txtEnMakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateMakeCode = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMakeCode")
   Err.Raise gErrhandler.LastErrNo, "ValidateMakeCode", gErrhandler.LastErrMsg
End Function


Private Function AddVar(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
   AddVar = False
   Dim sdocDate As String
   Dim sNewFlag As String
   
   sdocDate = DateDMY2YMD(mskDate)
   If cboNewFlag.Text = ENGINE_STATUS_NEW_DESC Then
      sNewFlag = ENGINE_STATUS_NEW
   Else
      sNewFlag = ENGINE_STATUS_OLD
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", sdocDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EN_MAKE_CODE", Trim$(txtEnMakeCode.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EN_MODEL", Trim$(txtEnModel.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ENGINE_NUM", Trim$(txtEngineNum.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "NEW_FLAG", sNewFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_DOH_ID", mFrmDohId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EN_REMARK", Trim$(txtRemark.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EN_RESERVE_ID", mEnReserveId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USE_DOH_ID", mUseDohId) Then GoTo BEFORE_EXIT



AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function
Private Function ValidateAppr() As Boolean
On Error GoTo ErrHandle
ValidateAppr = False

   If mskDohUse.Text = ClearMskEd(mskDohUse) Then
      Call GetResMsg(0, GetMsg(Missing_Data, "หมายเลขเครื่องจักรกลที่นำไปใช้", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDohUse.enabled Then mskDohUse.SetFocus
      GoTo BEFORE_EXIT
   End If
   If mskDohUse.Text <> ClearMskEd(mskDohUse) And mUseDohId = "" Then
      If Not GetDOH(mskDohUse.Text, gCurrBudgetEquipType, mUseDohId) Then
         mLock.UnlockUI
         mskDohUse.enabled = True
         mskDohUse.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
ValidateAppr = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateAppr")
   Err.Raise gErrhandler.LastErrNo, "ValidateAppr", gErrhandler.LastErrMsg
End Function
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False

   If Not Validate_Date(mskDate.Text, True, , "วันที่บันทึก", , False) Then
      mLock.UnlockUI
      If mskDate.enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtEnMakeName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ยี่ห้อเครื่องยนต์", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEnMakeCode.enabled Then txtEnMakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtEnModel.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รุ่นเครื่องยนต์", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEnModel.enabled Then txtEnModel.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtEngineNum.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "หมายเลขเครื่องยนต์", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEngineNum.enabled Then txtEngineNum.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboNewFlag.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เครื่องยนต์เก่า/ใหม่", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboNewFlag.SetFocus
      GoTo BEFORE_EXIT
   End If
   If cboNewFlag.Text = ENGINE_STATUS_OLD_DESC And (mskDoh_id.Text = ClearMskEd(mskDoh_id)) Then
      Call GetResMsg(0, GetMsg(Missing_Data, "จากหมายเลขเครื่องจักรกล", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDoh_id.enabled = True
      mskDoh_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboNewFlag.Text = ENGINE_STATUS_OLD_DESC And mFrmDohId = "" And mskDoh_id.Text <> ClearMskEd(mskDoh_id) Then
      If Not GetDOH(mskDoh_id.Text, gCurrBudgetEquipType, mFrmDohId) Then
         mLock.UnlockUI
         mskDoh_id.enabled = True
         mskDoh_id.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
DeleteData = False
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_DelEngineReserve", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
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
Private Function CancelApprove() As Boolean
On Error GoTo ErrHandle
CancelApprove = False
Dim pSASD As Long
Dim rcode As Long
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OLD_ENGINE_NUM", mOldEngineNum) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OLD_EN_MAKE_CODE", mOldEnMakeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OLD_EN_MODEL", mOldEnModel) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_CancelApprEngineReserve", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
CancelApprove = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CancelApprove")
   Err.Raise gErrhandler.LastErrNo, "CancelApprove", gErrhandler.LastErrMsg
End Function
Private Function ApprEngine() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim useRemark As String
ApprEngine = False
   useRemark = Trim$(txtRemarkUse.Text)
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USE_REMARK", useRemark) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_ApprEngineReserve", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
ApprEngine = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ApprEngine")
   Err.Raise gErrhandler.LastErrNo, "ApprEngine", gErrhandler.LastErrMsg
End Function
Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
UpdateData = False
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_UpdEngineReserve", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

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

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
InsertData = False


   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_InsEngineReserve", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mEnReserveId = gSaSc.SASDGetValue(rcode, "EN_RESERVE_ID")
InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function MySaveClick()
On Error GoTo ErrHandle
   If Not ValidateData Then GoTo BEFORE_EXIT
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
      If Not LoadData Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      If Not mAppr Then
         If Not UpdateData Then GoTo BEFORE_EXIT
      Else
         If Not ValidateAppr Then GoTo BEFORE_EXIT
         If Not ApprEngine Then GoTo BEFORE_EXIT
         mAppr = False
      End If
      If Not LoadData Then GoTo BEFORE_EXIT
   End If
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySaveClick")
   Err.Raise gErrhandler.LastErrNo, "MySaveClick", gErrhandler.LastErrMsg
End Function
Private Function ClearAllField() As Boolean
On Error GoTo ErrHandle
   Call ClearFieldNonHeader
   mEnReserveId = ""
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAllField")
   Err.Raise gErrhandler.LastErrNo, "ClearAllField", gErrhandler.LastErrMsg
End Function
Private Function ClearFieldNonHeader() As Boolean
On Error GoTo ErrHandle
   Dim ctrl As control
   For Each ctrl In Me.Controls
      If TypeOf ctrl Is SmartTextBox Then
         ctrl.Text = ""
      End If
      If TypeOf ctrl Is ComboBox Then
         ctrl.listindex = -1
         ctrl.Text = ""
      End If
      If TypeOf ctrl Is MaskEdBox Then
         ctrl.Text = ClearMskEd(ctrl)
      End If
   Next ctrl
     
   mUseFlag = ""
   mUseDohId = ""
   mFrmDohId = ""
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearFieldNonHeader")
   Err.Raise gErrhandler.LastErrNo, "ClearFieldNonHeader", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim pSASD As Long: Dim rcode As Long
Dim RowCount As Long: Dim sData As String
LoadData = False
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EN_RESERVE_ID", mEnReserveId) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_GetEngineReserve", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   mskDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "DOC_DATE"))
   txtEnMakeCode.Text = gSaSc.SASDGetValue(rcode, "EN_MAKE_CODE")
   txtEnMakeName.Text = gSaSc.SASDGetValue(rcode, "EN_MAKE_NAME")
   txtEnModel.Text = gSaSc.SASDGetValue(rcode, "EN_MODEL")
   txtEngineNum.Text = gSaSc.SASDGetValue(rcode, "ENGINE_NUM")
   mOldEngineNum = gSaSc.SASDGetValue(rcode, "OLD_ENGINE_NUM")
   mOldEnMakeCode = gSaSc.SASDGetValue(rcode, "OLD_EN_MAKE_CODE")
   mOldEnModel = gSaSc.SASDGetValue(rcode, "OLD_EN_MODEL")
   mNewFlag = gSaSc.SASDGetValue(rcode, "NEW_FLAG")
   mFrmDohId = gSaSc.SASDGetValue(rcode, "FROM_DOH_ID")
   mskDoh_id.Text = Format_Machine(gSaSc.SASDGetValue(rcode, "FROM_DOH_NO"))
   txtRemark.Text = gSaSc.SASDGetValue(rcode, "EN_REMARK")
   txtRemarkUse.Text = gSaSc.SASDGetValue(rcode, "USE_REMARK")
   mUseFlag = gSaSc.SASDGetValue(rcode, "USE_FLAG")
   mUseDohId = gSaSc.SASDGetValue(rcode, "USE_DOH_ID")
   mskDohUse.Text = Format_Machine(gSaSc.SASDGetValue(rcode, "USE_DOH_NO"))
   mUpdStatus = gSaSc.SASDGetValue(rcode, "UPD_EQUIP_STATUS")
   txtCreateUser.Text = gSaSc.SASDGetValue(rcode, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(gSaSc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = gSaSc.SASDGetValue(rcode, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(gSaSc.SASDGetValue(rcode, "UPDATE_DATETIME"))

   If mNewFlag = ENGINE_STATUS_NEW Then
      cboNewFlag.Text = ENGINE_STATUS_NEW_DESC
   Else
      cboNewFlag.Text = ENGINE_STATUS_OLD_DESC
   End If
   
   If mUseFlag = ENGINE_STATUS_USE_N Then
      lblStatus.Caption = ENGINE_STATUS_USE_N_DESC
   Else
      lblStatus.Caption = ENGINE_STATUS_USE_Y_DESC
   End If
LoadData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
