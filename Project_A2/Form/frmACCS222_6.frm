VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS208_6 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "ค้นหาข้อมูลใบแจ้งเตือนการค้างชำระค่าเช่า"
   ClientHeight    =   4530
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11400
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4530
   ScaleWidth      =   11400
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame 
      BackColor       =   &H80000018&
      Height          =   4515
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11400
      Begin VB.Frame Frame11 
         BackColor       =   &H80000018&
         Caption         =   "รายละเอียดการชำระ"
         Height          =   3700
         Left            =   120
         TabIndex        =   19
         Top             =   225
         Width           =   7600
         Begin EMS.SmartTextBox SmartTextBox10 
            Height          =   315
            Left            =   1500
            TabIndex        =   20
            Top             =   1740
            Width           =   1700
            _ExtentX        =   2990
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "15,900.00 "
            Alignment       =   1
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
         Begin EMS.SmartTextBox SmartTextBox9 
            Height          =   315
            Left            =   1500
            TabIndex        =   21
            Top             =   1020
            Width           =   5000
            _ExtentX        =   8811
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "นักวิชาการการเงินและบัญชี"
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
         Begin EMS.SmartTextBox SmartTextBox8 
            Height          =   315
            Left            =   5400
            TabIndex        =   22
            Top             =   1380
            Width           =   1100
            _ExtentX        =   1931
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "28/05/2553"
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
         Begin EMS.SmartTextBox txtUser_Frame3 
            Height          =   315
            Left            =   1500
            TabIndex        =   23
            Top             =   660
            Width           =   2685
            _ExtentX        =   4736
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   " นางสาวนงเยาว์  ภิญโญ"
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
         Begin EMS.SmartTextBox txtMoney_Frame3 
            Height          =   630
            Left            =   1500
            TabIndex        =   24
            Top             =   2100
            Width           =   5925
            _ExtentX        =   10451
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MultiLine       =   -1  'True
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   " ค่าเบี้ยประชุมคณะกรรมการ กรมทางหลวง ครั้งที่ 2/53"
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
         Begin EMS.SmartTextBox txtDate_Frame3 
            Height          =   315
            Left            =   1500
            TabIndex        =   25
            Top             =   1380
            Width           =   1100
            _ExtentX        =   1931
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "28/04/2553"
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
         Begin EMS.SmartTextBox txtInvoice_Frame3 
            Height          =   315
            Left            =   1500
            TabIndex        =   26
            Top             =   300
            Width           =   1350
            _ExtentX        =   2381
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "35/5"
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
         Begin EMS.SmartTextBox txtSendMoney_Frame3 
            Height          =   315
            Left            =   1500
            TabIndex        =   27
            Top             =   2790
            Width           =   1700
            _ExtentX        =   2990
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "2,700.00 "
            Alignment       =   1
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
         Begin VB.Label Label20 
            BackColor       =   &H80000018&
            Caption         =   "ตำแหน่ง"
            Height          =   195
            Left            =   820
            TabIndex        =   37
            Top             =   1080
            Width           =   600
         End
         Begin VB.Label Label19 
            BackColor       =   &H80000018&
            Caption         =   "กำหนดชำระคืนวันที่"
            Height          =   195
            Left            =   3900
            TabIndex        =   36
            Top             =   1440
            Width           =   1395
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "บาท"
            Height          =   195
            Index           =   13
            Left            =   3345
            TabIndex        =   35
            Top             =   2850
            Width           =   285
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "บาท"
            Height          =   195
            Index           =   12
            Left            =   3345
            TabIndex        =   34
            Top             =   1800
            Width           =   285
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "รายละเอียดการยืม"
            Height          =   195
            Index           =   10
            Left            =   130
            TabIndex        =   33
            Top             =   2160
            Width           =   1290
         End
         Begin VB.Label lblSendMoney_Frame3 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "จำนวนเงินที่ส่งคืน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   160
            TabIndex        =   32
            Top             =   2850
            Width           =   1260
         End
         Begin VB.Label lblUser_Frame3 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ชื่อผู้ยืม"
            Height          =   195
            Left            =   910
            TabIndex        =   31
            Top             =   720
            Width           =   510
         End
         Begin VB.Label lblMoney_Frame3 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "จำนวนเงินยืม"
            Height          =   195
            Left            =   445
            TabIndex        =   30
            Top             =   1800
            Width           =   975
         End
         Begin VB.Label lblDate_Frame3 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "วันที่ยืม"
            Height          =   195
            Left            =   895
            TabIndex        =   29
            Top             =   1440
            Width           =   525
         End
         Begin VB.Label lblInvoice_Frame3 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "สัญญาเลขที่"
            Height          =   195
            Left            =   625
            TabIndex        =   28
            Top             =   360
            Width           =   795
         End
      End
      Begin VB.Frame Frame10 
         BackColor       =   &H80000018&
         Caption         =   "ชำระด้วย"
         Height          =   3700
         Left            =   7775
         TabIndex        =   3
         Top             =   225
         Width           =   3400
         Begin VB.ComboBox Combo1 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1350
            Style           =   2  'Dropdown List
            TabIndex        =   41
            Top             =   1710
            Width           =   1900
         End
         Begin VB.ComboBox cboChequeType 
            Enabled         =   0   'False
            Height          =   315
            ItemData        =   "frmACCS208_6.frx":0000
            Left            =   1350
            List            =   "frmACCS208_6.frx":0002
            Style           =   2  'Dropdown List
            TabIndex        =   38
            Top             =   1020
            Width           =   1900
         End
         Begin VB.ComboBox cboBank 
            Enabled         =   0   'False
            Height          =   315
            ItemData        =   "frmACCS208_6.frx":0004
            Left            =   1350
            List            =   "frmACCS208_6.frx":0006
            Style           =   2  'Dropdown List
            TabIndex        =   7
            Top             =   1365
            Width           =   1900
         End
         Begin VB.OptionButton optCheqe 
            BackColor       =   &H80000018&
            Caption         =   " เช็คธนาคาร"
            Height          =   255
            Left            =   120
            TabIndex        =   6
            Top             =   680
            Width           =   1215
         End
         Begin VB.OptionButton optCash 
            BackColor       =   &H80000018&
            Caption         =   "เงินสด"
            Height          =   255
            Left            =   120
            TabIndex        =   5
            Top             =   350
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   2490
            Style           =   1  'Graphical
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   2745
            Width           =   375
         End
         Begin EMS.SmartTextBox txtAccount_NO 
            Height          =   315
            Left            =   1350
            TabIndex        =   8
            Top             =   2385
            Width           =   1125
            _ExtentX        =   1984
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtBranch 
            Height          =   315
            Left            =   1350
            TabIndex        =   9
            Top             =   2025
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtMoney 
            Height          =   315
            Left            =   1350
            TabIndex        =   10
            Top             =   3105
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
            Text            =   ""
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtCash 
            Height          =   315
            Left            =   1350
            TabIndex        =   11
            Top             =   320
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
            Text            =   "2,700.00 "
            Alignment       =   1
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
            Left            =   1350
            TabIndex        =   12
            Top             =   2745
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            Enabled         =   0   'False
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "โอนเข้าบัญชี"
            Height          =   195
            Left            =   420
            TabIndex        =   42
            Top             =   1740
            Width           =   870
         End
         Begin VB.Label lblBank 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "เช็คธนาคาร"
            Height          =   195
            Left            =   450
            TabIndex        =   40
            Top             =   1425
            Width           =   840
         End
         Begin VB.Label lblChequeType 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ประเภทเช็ค"
            Height          =   195
            Left            =   450
            TabIndex        =   39
            Top             =   1080
            Width           =   840
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "บาท"
            Height          =   195
            Index           =   18
            Left            =   2925
            TabIndex        =   18
            Top             =   3165
            Width           =   285
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "บาท"
            Height          =   195
            Index           =   5
            Left            =   2925
            TabIndex        =   17
            Top             =   380
            Width           =   285
         End
         Begin VB.Label lblAccount_NO 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "เลขที่"
            Height          =   195
            Index           =   3
            Left            =   900
            TabIndex        =   16
            Top             =   2445
            Width           =   360
         End
         Begin VB.Label lblBranch 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "สาขา"
            Height          =   195
            Index           =   3
            Left            =   945
            TabIndex        =   15
            Top             =   2085
            Width           =   330
         End
         Begin VB.Label Total 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "จำนวนเงิน"
            Height          =   195
            Index           =   3
            Left            =   495
            TabIndex        =   14
            Top             =   3165
            Width           =   765
         End
         Begin VB.Label lblSaveDate 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ลงวันที่"
            Height          =   195
            Index           =   3
            Left            =   765
            TabIndex        =   13
            Top             =   2805
            Width           =   480
         End
      End
      Begin EMS.SmartTextBox txtReceipt 
         Height          =   315
         Left            =   1215
         TabIndex        =   1
         Top             =   4035
         Width           =   9960
         _ExtentX        =   17568
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   " นางสาวนงเยาว์  ภิญโญ"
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
      Begin VB.Label lblReceipt 
         AutoSize        =   -1  'True
         BackColor       =   &H80000018&
         Caption         =   "ได้รับเงินจาก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   3
         Left            =   180
         TabIndex        =   2
         Top             =   4100
         Width           =   930
      End
   End
End
Attribute VB_Name = "frmACCS208_6"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Const MODULE_NAME As String = "frmACCS208_6"
Private mLock As clsLockUI

Private Sub Form_Load()
    Set mLock = New clsLockUI
    Call mLock.Init(Me)
    
    cmdDate.Picture = LoadResPicture("CALENDAR", 0)

End Sub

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
