VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS208_2 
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
      Begin VB.Frame Frame7 
         BackColor       =   &H80000018&
         Caption         =   "ชำระด้วย"
         Height          =   3800
         Left            =   7775
         TabIndex        =   24
         Top             =   180
         Width           =   3400
         Begin VB.ComboBox Combo1 
            Enabled         =   0   'False
            Height          =   315
            ItemData        =   "frmACCS208_2.frx":0000
            Left            =   1305
            List            =   "frmACCS208_2.frx":0002
            Style           =   2  'Dropdown List
            TabIndex        =   46
            Top             =   1800
            Width           =   1900
         End
         Begin VB.ComboBox cboChequeType 
            Height          =   315
            Left            =   1305
            Style           =   2  'Dropdown List
            TabIndex        =   42
            Top             =   1080
            Width           =   1900
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   2430
            Style           =   1  'Graphical
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   2940
            Width           =   375
         End
         Begin VB.OptionButton optCheqe 
            BackColor       =   &H80000018&
            Caption         =   " เช็คธนาคาร"
            Height          =   255
            Index           =   1
            Left            =   90
            TabIndex        =   27
            Top             =   690
            Value           =   -1  'True
            Width           =   1215
         End
         Begin VB.ComboBox cboBank 
            Height          =   315
            ItemData        =   "frmACCS208_2.frx":0004
            Left            =   1305
            List            =   "frmACCS208_2.frx":0006
            Style           =   2  'Dropdown List
            TabIndex        =   26
            Top             =   1440
            Width           =   1900
         End
         Begin VB.OptionButton optCash 
            BackColor       =   &H80000018&
            Caption         =   "เงินสด"
            Height          =   255
            Index           =   1
            Left            =   90
            TabIndex        =   25
            Top             =   330
            Width           =   855
         End
         Begin EMS.SmartTextBox txtCash 
            Height          =   315
            Index           =   1
            Left            =   1305
            TabIndex        =   29
            Top             =   300
            Width           =   1455
            _ExtentX        =   2566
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
            Index           =   1
            Left            =   1305
            TabIndex        =   30
            Top             =   2160
            Width           =   1905
            _ExtentX        =   3360
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "แจ้งวัฒนะ"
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
         Begin EMS.SmartTextBox txtAccount_NO 
            Height          =   315
            Index           =   1
            Left            =   1305
            TabIndex        =   31
            Top             =   2550
            Width           =   1080
            _ExtentX        =   1905
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "410237"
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Left            =   1305
            TabIndex        =   32
            Top             =   2940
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
         Begin EMS.SmartTextBox txtMoney 
            Height          =   315
            Index           =   1
            Left            =   1305
            TabIndex        =   33
            Top             =   3300
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "31,500.00 "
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
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "โอนเข้าบัญชี"
            Height          =   195
            Left            =   360
            TabIndex        =   47
            Top             =   1860
            Width           =   870
         End
         Begin VB.Label lblBank 
            BackColor       =   &H80000018&
            Caption         =   "เช็คธนาคาร"
            Height          =   195
            Left            =   405
            TabIndex        =   45
            Top             =   1500
            Width           =   825
         End
         Begin VB.Label lblChequeType 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ประเภทเช็ค"
            Height          =   195
            Left            =   420
            TabIndex        =   44
            Top             =   1140
            Width           =   840
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "บาท"
            Height          =   195
            Index           =   2
            Left            =   2880
            TabIndex        =   39
            Top             =   3060
            Width           =   285
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "บาท"
            Height          =   195
            Index           =   3
            Left            =   2880
            TabIndex        =   38
            Top             =   360
            Width           =   285
         End
         Begin VB.Label Total 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "จำนวนเงิน"
            Height          =   195
            Index           =   1
            Left            =   450
            TabIndex        =   37
            Top             =   3360
            Width           =   765
         End
         Begin VB.Label lblSaveDate 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ลงวันที่"
            Height          =   195
            Index           =   1
            Left            =   720
            TabIndex        =   36
            Top             =   3000
            Width           =   480
         End
         Begin VB.Label lblAccount_NO 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "เลขที่"
            Height          =   195
            Index           =   1
            Left            =   855
            TabIndex        =   35
            Top             =   2610
            Width           =   360
         End
         Begin VB.Label lblBranch 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "สาขา"
            Height          =   195
            Index           =   1
            Left            =   900
            TabIndex        =   34
            Top             =   2220
            Width           =   330
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H80000018&
         Caption         =   "รายละเอียดการชำระ"
         Height          =   3800
         Left            =   120
         TabIndex        =   1
         Top             =   180
         Width           =   7580
         Begin EMS.SmartTextBox SmartTextBox3 
            Height          =   315
            Left            =   2205
            TabIndex        =   2
            Top             =   2160
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "31,500.00 "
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
         Begin EMS.SmartTextBox txtAddress_Frame1 
            Height          =   645
            Left            =   2200
            TabIndex        =   3
            Top             =   1050
            Width           =   5175
            _ExtentX        =   9128
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            MultiLine       =   -1  'True
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ห้างหุ้นส่วนจำกัด ส.พาณิชย์จักรกล เลขที่ 1179 หมู่ที่ 1 ต. สำโรงเหนือ อ. เมืองสมุทรปราการ จ. สมุทรปราการ"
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
         Begin EMS.SmartTextBox txtMoney_Frame1 
            Height          =   315
            Left            =   2200
            TabIndex        =   4
            Top             =   660
            Width           =   1700
            _ExtentX        =   2990
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "31,500.00 "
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
         Begin EMS.SmartTextBox txtDate_Frame1 
            Height          =   315
            Left            =   5100
            TabIndex        =   5
            Top             =   270
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "16/07/2553"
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
         Begin EMS.SmartTextBox txtInvoice_Frame1 
            Height          =   315
            Left            =   2200
            TabIndex        =   6
            Top             =   270
            Width           =   1700
            _ExtentX        =   2990
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "สก.(งท.5)/3/2553"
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
         Begin EMS.SmartTextBox txtTotal_Frame1 
            Height          =   315
            Left            =   2205
            TabIndex        =   7
            Top             =   3330
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16711680
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "31,500.00 "
            Alignment       =   1
            ForeColor       =   16711680
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtTax_Frame1 
            Height          =   315
            Left            =   2205
            TabIndex        =   8
            Top             =   2940
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "-  "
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
         Begin EMS.SmartTextBox txtPayment_Frame1 
            Height          =   315
            Left            =   2205
            TabIndex        =   9
            Top             =   2550
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "31,500.00 "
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
         Begin EMS.SmartTextBox SmartTextBox1 
            Height          =   315
            Left            =   2190
            TabIndex        =   43
            Top             =   1770
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "100 %"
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
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "บาท"
            Height          =   195
            Index           =   4
            Left            =   4000
            TabIndex        =   23
            Top             =   3330
            Width           =   285
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "บาท"
            Height          =   195
            Index           =   3
            Left            =   4000
            TabIndex        =   22
            Top             =   2940
            Width           =   285
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "บาท"
            Height          =   195
            Index           =   1
            Left            =   4000
            TabIndex        =   21
            Top             =   2550
            Width           =   285
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "บาท"
            Height          =   195
            Index           =   0
            Left            =   4000
            TabIndex        =   20
            Top             =   720
            Width           =   285
         End
         Begin VB.Label lblTotal_Frame1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "รวมเงินที่ต้องชำระทั้งสิ้น"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   200
            TabIndex        =   19
            Top             =   3390
            Width           =   1890
         End
         Begin VB.Label lblTax_Frame1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "จำนวนเงินที่ค้างชำระ  "
            Height          =   195
            Left            =   645
            TabIndex        =   18
            Top             =   2220
            Width           =   1485
         End
         Begin VB.Label lblPayment_Frame1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ภาษีมูลค่าเพิ่ม"
            Height          =   195
            Left            =   1115
            TabIndex        =   17
            Top             =   3000
            Width           =   975
         End
         Begin VB.Label lblPaymentType 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ร้อยละการชำระ"
            Height          =   195
            Left            =   1025
            TabIndex        =   16
            Top             =   1830
            Width           =   1065
         End
         Begin VB.Label lblAddress_Frame1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ชื่อและที่อยู่ผู้ซื้อ"
            Height          =   195
            Left            =   1000
            TabIndex        =   15
            Top             =   1080
            Width           =   1080
         End
         Begin VB.Label lblMoney_Frame1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ราคาประมูล"
            Height          =   195
            Left            =   1270
            TabIndex        =   14
            Top             =   720
            Width           =   810
         End
         Begin VB.Label lblDate_Frame1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   4500
            TabIndex        =   13
            Top             =   330
            Width           =   480
         End
         Begin VB.Label lblInvoice_Frame1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ประกาศขายทอดตลาดที่"
            Height          =   195
            Left            =   460
            TabIndex        =   12
            Top             =   330
            Width           =   1620
         End
         Begin VB.Label Label16 
            BackColor       =   &H80000018&
            Caption         =   "จำนวนเงินไม่รวม VAT"
            Height          =   195
            Left            =   450
            TabIndex        =   11
            Top             =   2610
            Width           =   1640
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "บาท"
            Height          =   195
            Index           =   28
            Left            =   4000
            TabIndex        =   10
            Top             =   2160
            Width           =   285
         End
      End
      Begin EMS.SmartTextBox txtReceipt 
         Height          =   315
         Left            =   1275
         TabIndex        =   40
         Top             =   4065
         Width           =   9780
         _ExtentX        =   17251
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   "ห้างหุ้นส่วนจำกัด ส.พาณิชย์จักรกล"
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
         Index           =   1
         Left            =   225
         TabIndex        =   41
         Top             =   4120
         Width           =   930
      End
   End
End
Attribute VB_Name = "frmACCS208_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Const MODULE_NAME As String = "frmACCS208_2"
Private mLock As clsLockUI

Private Sub Form_Load()
    Set mLock = New clsLockUI
    Call mLock.Init(Me)
    
    cmdDate.Picture = LoadResPicture("CALENDAR", 0)
    mskDate.Text = "06/08/2553"
    
    cboBank.AddItem ("กรุงไทย")
    cboBank.AddItem ("กสิกรไทย")
    cboBank.AddItem ("ไทยพาณิชย์")
    cboBank.AddItem ("กรุงเทพ")
    cboBank.ListIndex = 0
    
    cboChequeType.AddItem ("เช็คที่สั่งจ่ายกรมฯ")
    cboChequeType.AddItem ("เช็คที่ไม่ได้สั่งจ่ายกรมฯ")
    cboChequeType.AddItem ("เช็คเงินโอน")
    cboChequeType.ListIndex = 0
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

