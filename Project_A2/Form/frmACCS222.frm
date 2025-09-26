VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS208 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "ค้นหาข้อมูลใบแจ้งเตือนการค้างชำระค่าเช่า"
   ClientHeight    =   10290
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12015
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10290
   ScaleWidth      =   12015
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10395
      TabIndex        =   35
      Top             =   6720
      Width           =   1320
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   34
      Top             =   6720
      Width           =   1320
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   1440
      TabIndex        =   33
      Top             =   6720
      Width           =   1320
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   4560
      TabIndex        =   32
      Top             =   6720
      Width           =   1320
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3120
      TabIndex        =   31
      Top             =   6720
      Width           =   1320
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   30
      Top             =   6720
      Width           =   1320
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6700
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   1640
         Left            =   120
         TabIndex        =   10
         Top             =   120
         Width           =   11480
         Begin VB.ComboBox cboReceiptUser 
            Height          =   315
            Left            =   8100
            Style           =   2  'Dropdown List
            TabIndex        =   38
            Top             =   840
            Width           =   3195
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   5835
            Style           =   1  'Graphical
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   150
            Width           =   375
         End
         Begin VB.CommandButton cmdUser 
            Caption         =   "..."
            Height          =   320
            Left            =   2320
            TabIndex        =   17
            Top             =   500
            Width           =   375
         End
         Begin VB.ComboBox cboType 
            Height          =   315
            Left            =   1600
            Style           =   2  'Dropdown List
            TabIndex        =   16
            Top             =   840
            Width           =   4200
         End
         Begin VB.OptionButton optYes 
            BackColor       =   &H00FFFFFF&
            Caption         =   "อ้างอิงเอกสาร"
            Height          =   255
            Left            =   8100
            TabIndex        =   14
            Top             =   165
            Value           =   -1  'True
            Width           =   1280
         End
         Begin VB.OptionButton optNo 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ไม่อ้างอิงเอกสาร"
            Height          =   255
            Left            =   9480
            TabIndex        =   13
            Top             =   165
            Width           =   1455
         End
         Begin VB.CommandButton cmdInvoice_NO 
            Caption         =   "..."
            Height          =   320
            Left            =   3120
            TabIndex        =   12
            Top             =   150
            Width           =   375
         End
         Begin VB.CommandButton cmdDocRef 
            Caption         =   "..."
            Height          =   320
            Left            =   10920
            TabIndex        =   11
            Top             =   480
            Width           =   375
         End
         Begin EMS.SmartTextBox txtPayment 
            Height          =   315
            Left            =   1600
            TabIndex        =   15
            Top             =   1200
            Width           =   9700
            _ExtentX        =   17119
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            MultiLine       =   -1  'True
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   " ค่าเช่าเครื่องจักรกล (งานก่อสร้าง) ของศูนย์สร้างและบูรณสะพานที่ 3 (ปทุมธานี) ประจำเดือน มี.ค. 53 "
            Alignment       =   0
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
         Begin EMS.SmartTextBox txtInvoice_NO 
            Height          =   315
            Left            =   1600
            TabIndex        =   19
            Top             =   150
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "RC240-53-000235"
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtDocRef 
            Height          =   315
            Left            =   8100
            TabIndex        =   20
            Top             =   480
            Width           =   2775
            _ExtentX        =   4895
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "INV240-53-000123"
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtUser_Code 
            Height          =   315
            Left            =   1600
            TabIndex        =   21
            Top             =   500
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "240-00"
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtUser_Name 
            Height          =   315
            Left            =   2720
            TabIndex        =   22
            Top             =   495
            Width           =   3495
            _ExtentX        =   6165
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   " สำนักเครื่องกลและสื่อสาร"
            Alignment       =   0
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
            Left            =   4710
            TabIndex        =   23
            Top             =   150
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
         Begin VB.Label lblReceiptUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อผู้รับเงิน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7230
            TabIndex        =   37
            Top             =   900
            Width           =   765
         End
         Begin VB.Label Label1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "รูปแบบการอ้างอิง"
            Height          =   195
            Left            =   6765
            TabIndex        =   36
            Top             =   195
            Width           =   1215
         End
         Begin VB.Label lblLocation 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   830
            TabIndex        =   29
            Top             =   560
            Width           =   690
         End
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4290
            TabIndex        =   28
            Top             =   210
            Width           =   315
         End
         Begin VB.Label lblDocRef 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เอกสารอ้างอิงเลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6705
            TabIndex        =   27
            Top             =   540
            Width           =   1290
         End
         Begin VB.Label lblInvoice_NO 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบเสร็จรับเงิน"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   155
            TabIndex        =   26
            Top             =   180
            Width           =   1365
         End
         Begin VB.Label lblType 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทรายรับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   500
            TabIndex        =   25
            Top             =   900
            Width           =   1020
         End
         Begin VB.Label lblPayment 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชำระค่า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   995
            TabIndex        =   24
            Top             =   1260
            Width           =   525
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   315
         Left            =   120
         TabIndex        =   1
         Top             =   6320
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   2
            Top             =   0
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   16777215
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "02/08/2553  10:15:05"
            Alignment       =   2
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
            Left            =   6360
            TabIndex        =   3
            Top             =   0
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   16777215
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ADMIN"
            Alignment       =   0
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
            TabIndex        =   4
            Top             =   0
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   16777215
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "02/08/2553  10:15:05"
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   5
            Top             =   0
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   16777215
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ADMIN"
            Alignment       =   0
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
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Index           =   0
            Left            =   135
            TabIndex        =   9
            Top             =   0
            Width           =   435
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Index           =   1
            Left            =   2835
            TabIndex        =   8
            Top             =   0
            Width           =   645
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8595
            TabIndex        =   7
            Top             =   0
            Width           =   885
         End
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5670
            TabIndex        =   6
            Top             =   0
            Width           =   675
         End
      End
   End
End
Attribute VB_Name = "frmACCS208"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmACCS208"
Private Const SCREEN_ID As String = "ACCS208"
Private Const TITLE_NAME As String = "การบันทึกใบเสร็จรับเงิน"

Private Declare Function SetParent Lib "user32" (ByVal hWndChild As Long, ByVal hWndNewParent As Long) As Long

Private iMode As Enum_ScrMode
Private bFromLoad As Boolean
Private mCurrentForm As String

Private frmACCS208_1 As frmACCS208_1
Private frmACCS208_2 As frmACCS208_2
Private frmACCS208_3 As frmACCS208_3
Private frmACCS208_4 As frmACCS208_4
Private frmACCS208_5 As frmACCS208_5
Private frmACCS208_6 As frmACCS208_6
Private frmACCS208_7 As frmACCS208_7
Private frmACCS208_8 As frmACCS208_8

Private m_OPTION_STATUS As Boolean
Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property

'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub AddData()

   cboType.AddItem ("ค่าเช่าเครื่องจักรกล")
   cboType.AddItem ("ค่าขายทอดตลาดเครื่องจักรกล")
   cboType.AddItem ("ค่าขายทอดตลาดพัสดุชำรุด")
   cboType.AddItem ("ค่าอุบัติเหตุ (ชดใช้ค่าเสียหาย)")
   cboType.AddItem ("ค่าปรับผิดสัญญา")
   cboType.AddItem ("รายรับอื่นๆ")
   cboType.AddItem ("เงินประกันสัญญาขายทอดตลาดเครื่องจักรกล")
   cboType.AddItem ("เงินประกันสัญญาขายทอดตลาดพัสดุชำรุด")
   cboType.AddItem ("เงินประกันสัญญาอื่นๆ")
   cboType.AddItem ("เงินประกันตัวลูกจ้าง")
   cboType.AddItem ("ส่งคืนเงินยืมทดรองจ่าย")
   cboType.AddItem ("ส่งคืนเงินค่าจ้างชั่วคราว")
   cboType.AddItem ("ส่งคืนเงินค่าตอบแทนพนักงานเงินทุน")
   cboType.AddItem ("ส่งคืนเงินค่าเงินช่วยเหลือการครองชีพพิเศษ")
   
   cboReceiptUser.AddItem ("วิมาดา  เจริญวัฒนา")
   cboReceiptUser.AddItem ("ยุภา  มากสุข")
   cboReceiptUser.ListIndex = 0
   
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS204
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS204
   frm.SetForm (5)
   Load frm
   frm.Show vbModal

   Unload frm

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

Private Sub cmdUser_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS252
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS252
   frm.gOPTION_STATUS = True
   Load frm
   frm.Show vbModal

   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUser_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call InitForm_Style(Me, True, True)
   
   bFromLoad = True
    Call AddData
    
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   mskDate.Text = "10/10/2553"
   
   cboType.ListIndex = 0
   txtUser_Code.Text = "755-00"
   txtUser_Name.Text = "ศูนย์สร้างและบูรณสะพานที่ 3 (ปทุมธานี)"
   txtPayment.Text = "ค่าเช่าเครื่องจักรกล (งานก่อสร้าง) ของศูนย์สร้างและบูรณสะพานที่ 3 (ปทุมธานี) ประจำเดือน มี.ค. 53 "
   txtInvoice_NO.Text = "RC755-53-000235"
   mskDate.Text = "06/08/2553"
   txtDocRef.Text = "INV240-53-00123"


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


Private Sub cboType_Click()
    Call ClearSubForm

    Select Case cboType.ListIndex
        Case 0
            InitSubForm ("frmACCS208_1")
        Case 1, 2
            InitSubForm ("frmACCS208_2")
        Case 3
            InitSubForm ("frmACCS208_3")
        Case 4
            InitSubForm ("frmACCS208_4")
        Case 6, 7, 8
            InitSubForm ("frmACCS208_5")
        Case 9
            InitSubForm ("frmACCS208_8")
        Case 10
            InitSubForm ("frmACCS208_6")
        Case 11, 12, 13
            InitSubForm ("frmACCS208_9")
        Case Else
            InitSubForm ("frmACCS208_7")
   End Select
End Sub

Private Sub InitSubForm(FormName As String)
    Select Case FormName
        Case "frmACCS208_1"
            Set frmACCS208_1 = New frmACCS208_1
            Call OpenSubForm(frmACCS208_1, frmACCS208.hwnd, True)
            mCurrentForm = frmACCS208_1.Name
            
            txtUser_Code.Text = "755-00"
            txtUser_Name.Text = "ศูนย์สร้างและบูรณสะพานที่ 3 (ปทุมธานี)"
            txtPayment.Text = "ค่าเช่าเครื่องจักรกล (งานก่อสร้าง) ของศูนย์สร้างและบูรณสะพานที่ 3 (ปทุมธานี) ประจำเดือน มี.ค. 53 "
            txtInvoice_NO.Text = "RC755-53-000235"
            mskDate.Text = "06/08/2553"
            optYes.Value = True
            optNo.Value = False
            txtDocRef.Enabled = True
                         
             If optYes.Value = True Then
                txtDocRef.Text = "INV240-53-000123"
                frmACCS208_1.cboMonth.Enabled = False
                frmACCS208_1.txtYear.Enabled = False
                frmACCS208_1.txtCode.Enabled = False
                frmACCS208_1.txtPeriodDate.Enabled = False
                
             ElseIf optNo.Value = True Then
                txtDocRef.Text = ""
                frmACCS208_1.cboMonth.Enabled = True
                frmACCS208_1.txtYear.Enabled = True
                frmACCS208_1.txtCode.Enabled = True
                frmACCS208_1.txtPeriodDate.Enabled = True
                
             End If
            
            frmACCS208_1.txtReceipt.Text = "ศูนย์สร้างและบูรณะสะพานที่ 3 (ปทุมธานี)"
        Case "frmACCS208_2"
            Set frmACCS208_2 = New frmACCS208_2
            Call OpenSubForm(frmACCS208_2, frmACCS208.hwnd, True)
            mCurrentForm = frmACCS208_2.Name
            
            txtUser_Code.Text = "240-00"
            txtUser_Name.Text = "สำนักเครื่องกลและสื่อสาร"
            
            If cboType.ListIndex = 1 Then
            txtPayment.Text = "ค่าขายทอดตลาดเครื่องจักรกล ตาม สก.(งท.5)/7/2553 ลงวันที่ 16 ก.ค. 53 จ่ายครบ 100%"
            ElseIf cboType.ListIndex = 2 Then
            txtPayment.Text = "ค่าขายทอดตลาดพัสดุชำรุด ตาม สก.(งท.5)/7/2553 ลงวันที่ 16 ก.ค. 53 จ่ายครบ 100%"
            End If
            
            txtInvoice_NO.Text = "RC240-53-000321"
            mskDate.Text = "19/08/2553"
            optYes.Value = True
            optNo.Value = False
            txtDocRef.Enabled = True
            txtDocRef.Text = "สก.(งท.5)/3/2553"
          
           
        Case "frmACCS208_3"
            Set frmACCS208_3 = New frmACCS208_3
            Call OpenSubForm(frmACCS208_3, frmACCS208.hwnd, True)
            mCurrentForm = frmACCS208_3.Name
            
             txtUser_Code.Text = "647-00"
             txtUser_Name.Text = "แขวงการทางกาฬสินธุ์"
             txtPayment.Text = "รับเงินชดใช้ค่าเสียหาย ของนายคำพัน บุญเพ็ง"
             txtInvoice_NO.Text = "RC647-53-004238"
             mskDate.Text = "02/07/2553"
             optYes.Value = False
             optNo.Value = True
             txtDocRef.Enabled = False
             txtDocRef.Text = ""
             
        Case "frmACCS208_4"
            Set frmACCS208_4 = New frmACCS208_4
            Call OpenSubForm(frmACCS208_4, frmACCS208.hwnd, True)
            mCurrentForm = frmACCS208_4.Name
            
            txtUser_Code.Text = "240-00"
            txtUser_Name.Text = "สำนักเครื่องกลและสื่อสาร"
            txtPayment.Text = "ค่าปรับผิดสัญญา จากการจ้างทาสีอาคาร"
            txtInvoice_NO.Text = "RC240-53-000436"
            mskDate.Text = "20/08/2553"
            optYes.Value = True
            optNo.Value = False
            txtDocRef.Enabled = False
            txtDocRef.Text = ""
            
        Case "frmACCS208_5"
            Set frmACCS208_5 = New frmACCS208_5
            Call OpenSubForm(frmACCS208_5, frmACCS208.hwnd, True)
            mCurrentForm = frmACCS208_5.Name
        
            txtUser_Code.Text = "411-00"
            txtUser_Name.Text = "แขวงการทางกรุงเทพ"
            
            If cboType.ListIndex = 6 Then
               txtPayment.Text = "ค่าหลักประกันการเข้าประมูลราคาขายทอดตลาดเครื่องจักร ตามหนังสือที่ สก.(งท.5)/3/2553"
               optYes.Value = True
               optNo.Value = False
               txtDocRef.Enabled = True
               txtDocRef.Text = "สก.(งท.5)/3/2553"
            ElseIf cboType.ListIndex = 7 Then
               txtPayment.Text = "ค่าหลักประกันการเข้าประมูลราคาขายทอดตลาดพัสดุ ตามหนังสือที่ สก.(งท.5)/3/2553"
               optYes.Value = True
               optNo.Value = False
               txtDocRef.Enabled = True
               txtDocRef.Text = "สก.(งท.5)/3/2553"
            ElseIf cboType.ListIndex = 8 Then
               txtPayment.Text = "ค่าหลักประกันการจ้างซ่อมเครื่องจักรกล สก.(งท.5)/3/2553"
               optYes.Value = False
               optNo.Value = True
               txtDocRef.Enabled = False
               txtDocRef.Text = ""
            End If
            
            txtInvoice_NO.Text = "RC411-53-000310"
            mskDate.Text = "19/04/2553"
            
            
            
            If cboType.ListIndex = 8 Then
                frmACCS208_5.txtInvoice.Enabled = True
                frmACCS208_5.MaskEdBox1.Enabled = True
                frmACCS208_5.cmdInsDate.Visible = True
                frmACCS208_5.cmdInsDate.Enabled = True
                frmACCS208_5.txtAddress.Enabled = False
                frmACCS208_5.txtPayment.Enabled = True
                frmACCS208_5.cboCdt.Enabled = True
                frmACCS208_5.cboCdt.ListIndex = 2
                frmACCS208_5.txtReceipt.Text = "บริษัท พี.ที.มงคลชัย จำกัด"
            Else
                frmACCS208_5.txtInvoice.Enabled = False
                frmACCS208_5.MaskEdBox1.Enabled = False
                frmACCS208_5.cmdInsDate.Visible = False
                frmACCS208_5.txtAddress.Enabled = False
                frmACCS208_5.txtPayment.Enabled = False
                frmACCS208_5.cboCdt.Enabled = True
                frmACCS208_5.cboCdt.ListIndex = 4
            End If
            
        Case "frmACCS208_6"
            Set frmACCS208_6 = New frmACCS208_6
            Call OpenSubForm(frmACCS208_6, frmACCS208.hwnd, True)
            mCurrentForm = frmACCS208_6.Name
   
            txtUser_Code.Text = "240-00"
            txtUser_Name.Text = "สำนักเครื่องกลและสื่อสาร"
            txtPayment.Text = "ส่งใช้เงินยืมทดรองจ่าย จากนางสาวนงเยาว์ ภิญโญ"
            txtInvoice_NO.Text = "RC240-53-000310"
            mskDate.Text = "19/04/2553"
            optYes.Value = True
            optNo.Value = False
            txtDocRef.Enabled = True
            txtDocRef.Text = "35/5"
             
        Case "frmACCS208_7"
            Set frmACCS208_7 = New frmACCS208_7
            
            If cboType.ListIndex = 5 Then
                frmACCS208_7.CheckCondition = "Receipt"
            ElseIf cboType.ListIndex = 12 Then
                frmACCS208_7.CheckCondition = "SendMoney"
            End If
            
            Call OpenSubForm(frmACCS208_7, frmACCS208.hwnd, True)
            mCurrentForm = frmACCS208_7.Name
            
             txtUser_Code.Text = "240-00"
             txtUser_Name.Text = "สำนักเครื่องกลและสื่อสาร"
             txtPayment.Text = "ค่าสมัครสอบพนักงานเงินทุนฯ ตำแหน่งนักจัดการงานทั่วไป"
             txtInvoice_NO.Text = "RC240-53-000445"
             mskDate.Text = "24/08/2553"
             optYes.Value = False
             optNo.Value = True
             txtDocRef.Enabled = False
             txtDocRef.Text = ""
             
        Case "frmACCS208_8"
            Set frmACCS208_8 = New frmACCS208_8
            Call OpenSubForm(frmACCS208_8, frmACCS208.hwnd, True)
            mCurrentForm = frmACCS208_8.Name
        
             txtUser_Code.Text = "240-00"
             txtUser_Name.Text = "สำนักเครื่องกลและสื่อสาร"
             txtPayment.Text = "ค่าสมัครสอบพนักงานเงินทุนฯ  ตำแหน่งนักจัดการทั่วไป"
             txtInvoice_NO.Text = "RC240-53-000445"
             mskDate.Text = "24/08/2553"
             optYes.Value = False
             optNo.Value = True
             txtDocRef.Enabled = False
             txtDocRef.Text = ""
             
         Case "frmACCS208_9"
            Set frmACCS208_9 = New frmACCS208_9
            Call OpenSubForm(frmACCS208_9, frmACCS208.hwnd, True)
            mCurrentForm = frmACCS208_9.Name
        
             txtUser_Code.Text = "240-00"
             txtUser_Name.Text = "สำนักเครื่องกลและสื่อสาร"
             If cboType.ListIndex = 11 Then
                txtPayment.Text = " ค่าส่งคืนเงินค่าจ้างชั่วคราว ของนายธนขวัญ  ว่องมาดี "
             ElseIf cboType.ListIndex = 12 Then
                   txtPayment.Text = " ค่าส่งคืนเงินค่าตอบแทนพนักงานเงินทุน ของนายธนขวัญ  ว่องมาดี "
             ElseIf cboType.ListIndex = 13 Then
                   txtPayment.Text = " ค่าส่งคืนเงินช่วยเหลือการครองชีพพิเศษ ของนายธนขวัญ  ว่องมาดี "
             End If
             
             txtInvoice_NO.Text = "RC240-53-000234"
             mskDate.Text = "03/08/2553"
             optYes.Value = False
             optNo.Value = True
             txtDocRef.Enabled = False
             txtDocRef.Text = ""
    End Select
End Sub

Private Sub optNo_Click()
    If cboType.ListIndex <> 0 Then
        Exit Sub
    End If
    
    If cboType.ListIndex = 0 Then
      txtDocRef.Enabled = False
      txtDocRef.Text = ""
    End If
    
   frmACCS208_1.cboMonth.Enabled = True
   frmACCS208_1.txtYear.Enabled = True
   frmACCS208_1.txtCode.Enabled = True

   frmACCS208_1.txtPeriod_W.Text = ""
   frmACCS208_1.txtPeriod_V.Text = ""
   frmACCS208_1.txtPeriod_S.Text = ""
   frmACCS208_1.txtRent_W.Text = ""
   frmACCS208_1.txtRent_V.Text = ""
   frmACCS208_1.txtRent_C.Text = ""
   frmACCS208_1.txtRent_O.Text = ""
   frmACCS208_1.txtRent_S.Text = ""
   frmACCS208_1.txtRent_VAT.Text = ""
   frmACCS208_1.txtRent_Tax.Text = ""
   frmACCS208_1.txtRent_Total.Text = ""
   frmACCS208_1.SmartTextBox16.Text = ""
   frmACCS208_1.SmartTextBox26.Text = ""
   frmACCS208_1.SmartTextBox27.Text = ""
   frmACCS208_1.SmartTextBox28.Text = ""
   frmACCS208_1.SmartTextBox29.Text = ""
   frmACCS208_1.SmartTextBox30.Text = ""
   frmACCS208_1.SmartTextBox31.Text = ""
   frmACCS208_1.SmartTextBox32.Text = ""
   frmACCS208_1.txtPayment_W.Text = "124,000.00"
   frmACCS208_1.txtPayment_V.Text = "5,470.00"
   frmACCS208_1.txtPayment_C.Text = "-"
   frmACCS208_1.txtPayment_O.Text = "-"
   frmACCS208_1.txtPayment_S.Text = "-"
   frmACCS208_1.txtPayment_VAT.Text = "129,470.00"
   frmACCS208_1.txtPayment_Tax.Text = "-"
   frmACCS208_1.txtPayment_Total.Text = "129,470.00"
   frmACCS208_1.txtAmount_W.Text = ""
   frmACCS208_1.txtAmount_V.Text = ""
   frmACCS208_1.txtAmount_C.Text = ""
   frmACCS208_1.txtAmount_O.Text = ""
   frmACCS208_1.txtAmount_S.Text = ""
   frmACCS208_1.txtAmount_VAT.Text = ""
   frmACCS208_1.txtAmount_Tax.Text = ""
   frmACCS208_1.txtAmount_Total.Text = ""
   frmACCS208_1.txtPeriodDate.Text = ""
   
End Sub

Private Sub optYes_Click()
    If cboType.ListIndex <> 0 Then
        Exit Sub
    End If
    
     If cboType.ListIndex = 0 Then
      txtDocRef.Enabled = True
      txtDocRef.Text = "INV240-53-000123"
    End If
    
   frmACCS208_1.cboMonth.Enabled = False
   frmACCS208_1.cboMonth.ListIndex = 2
   frmACCS208_1.txtYear.Enabled = False
   frmACCS208_1.txtCode.Enabled = False

   frmACCS208_1.txtPeriod_W.Text = "5"
   frmACCS208_1.txtPeriod_V.Text = "3"
   frmACCS208_1.txtPeriod_S.Text = "2"
   frmACCS208_1.txtRent_W.Text = "124,000.00"
   frmACCS208_1.txtRent_V.Text = "5,470.00"
   frmACCS208_1.txtRent_C.Text = "-"
   frmACCS208_1.txtRent_O.Text = "-"
   frmACCS208_1.txtRent_S.Text = "2,540.00"
   frmACCS208_1.txtRent_VAT.Text = "132,010.00"
   frmACCS208_1.txtRent_Tax.Text = "-"
   frmACCS208_1.txtRent_Total.Text = "132,010.00"
   frmACCS208_1.SmartTextBox16.Text = "124,000.00"
   frmACCS208_1.SmartTextBox26.Text = "5,470.00"
   frmACCS208_1.SmartTextBox27.Text = "-"
   frmACCS208_1.SmartTextBox28.Text = "-"
   frmACCS208_1.SmartTextBox29.Text = "2,540.00"
   frmACCS208_1.SmartTextBox30.Text = "132,010.00"
   frmACCS208_1.SmartTextBox31.Text = "-"
   frmACCS208_1.SmartTextBox32.Text = "132,010.00"
   frmACCS208_1.txtPayment_W.Text = "124,000.00"
   frmACCS208_1.txtPayment_V.Text = "5,470.00"
   frmACCS208_1.txtPayment_C.Text = "-"
   frmACCS208_1.txtPayment_O.Text = "-"
   frmACCS208_1.txtPayment_S.Text = "-"
   frmACCS208_1.txtPayment_VAT.Text = "129,470.00"
   frmACCS208_1.txtPayment_Tax.Text = "-"
   frmACCS208_1.txtPayment_Total.Text = "129,470.00"
   frmACCS208_1.txtAmount_W.Text = "-"
   frmACCS208_1.txtAmount_V.Text = "-"
   frmACCS208_1.txtAmount_C.Text = "-"
   frmACCS208_1.txtAmount_O.Text = "-"
   frmACCS208_1.txtAmount_S.Text = "2,540.00"
   frmACCS208_1.txtAmount_VAT.Text = "2,540.00"
   frmACCS208_1.txtAmount_Tax.Text = "2,540.00"
   frmACCS208_1.txtAmount_Total.Text = "2,540.00"
   frmACCS208_1.txtPeriodDate.Text = "05/07/2553"
End Sub



'=================================== Button ===================================

Private Sub cmdDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate)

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

Private Sub cmdInvoice_NO_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS209
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS209
   frm.gOPTION_STATUS = True
   Load frm
   frm.Show vbModal
   
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdInvoice_NO_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDocRef_Click()
   Select Case cboType.ListIndex
      Case 0
         On Error GoTo ErrHandle
         Dim frm210 As frmACCS210
         If Not mLock.LockUI Then
          Exit Sub
         End If

         Set frm210 = New frmACCS210
         frm210.gOPTION_STATUS = True
         Load frm210
         frm210.Show vbModal
     
         Unload frm210
      Case 1, 2
       On Error GoTo ErrHandle
         Dim frm211 As frmACCS211
         If Not mLock.LockUI Then
          Exit Sub
         End If

         Set frm211 = New frmACCS211
         frm211.gOPTION_STATUS = True
         Load frm211
         frm211.Show vbModal
      
         Unload frm211
      Case 6, 7, 8
       On Error GoTo ErrHandle
         Dim frm236 As frmACCS236
         If Not mLock.LockUI Then
          Exit Sub
         End If

         Set frm236 = New frmACCS236
         frm236.gOPTION_STATUS = True
         Load frm236
         frm236.Show vbModal
    
         Unload frm236
         
      Case 4
         On Error GoTo ErrHandle
         Dim frm263 As frmACCS263
         If Not mLock.LockUI Then
          Exit Sub
         End If

         Set frm263 = New frmACCS263
         frm263.gOPTION_STATUS = True
         Load frm263
         frm263.Show vbModal
    
         Unload frm263
      Case 10
         On Error GoTo ErrHandle
         Dim frm264 As frmACCS264
         If Not mLock.LockUI Then
          Exit Sub
         End If

         Set frm264 = New frmACCS264
         frm264.gOPTION_STATUS = True
         Load frm264
         frm264.Show vbModal
    
         Unload frm264
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocRef_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS209
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS209
   frm.gOPTION_STATUS = True
   Load frm
   frm.Show vbModal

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   Call ClearSubForm
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function OpenSubForm(sForm As Form, Optional shWndFormParent As Long = 0, Optional sModel As Boolean = False) As Long
On Error GoTo ErrHandle
   
    If shWndFormParent = 0 Then
       shWndFormParent = hwnd_frmMainmenu
    End If
    
    sForm.Width = 11400
    sForm.Height = 4515
    sForm.Left = 150
    sForm.Top = 1730
    SetParent sForm.hwnd, shWndFormParent

    sForm.Show
Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Openform_Child")
   Err.Raise gErrhandler.LastErrNo, "Openform_Child", gErrhandler.LastErrMsg
End Function

Private Sub ClearSubForm()
    If mCurrentForm <> "" Then
        Select Case mCurrentForm
            Case "frmACCS208_1"
                Unload frmACCS208_1
            Case "frmACCS208_2"
                Unload frmACCS208_2
            Case "frmACCS208_3"
                Unload frmACCS208_3
            Case "frmACCS208_4"
                Unload frmACCS208_4
            Case "frmACCS208_5"
                Unload frmACCS208_5
            Case "frmACCS208_6"
                Unload frmACCS208_6
            Case "frmACCS208_7"
                Unload frmACCS208_7
            Case "frmACCS208_8"
                Unload frmACCS208_8
        End Select
    End If
End Sub
