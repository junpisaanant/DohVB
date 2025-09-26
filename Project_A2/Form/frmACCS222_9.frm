VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS208_9 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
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
      Begin VB.Frame Frame14 
         BackColor       =   &H80000018&
         Caption         =   "ชำระด้วย"
         Height          =   3570
         Left            =   7695
         TabIndex        =   2
         Top             =   270
         Width           =   3420
         Begin VB.ComboBox Combo1 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1380
            Style           =   2  'Dropdown List
            TabIndex        =   40
            Top             =   1770
            Width           =   1900
         End
         Begin VB.ComboBox cboChequeType 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1380
            Style           =   2  'Dropdown List
            TabIndex        =   37
            Top             =   1080
            Width           =   1900
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   2535
            Style           =   1  'Graphical
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   2820
            Width           =   375
         End
         Begin VB.OptionButton optCash 
            BackColor       =   &H80000018&
            Caption         =   "เงินสด"
            Height          =   255
            Left            =   180
            TabIndex        =   5
            Top             =   430
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optCheqe 
            BackColor       =   &H80000018&
            Caption         =   " เช็คธนาคาร"
            Height          =   255
            Left            =   180
            TabIndex        =   4
            Top             =   830
            Width           =   1215
         End
         Begin VB.ComboBox cboBank 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1380
            Style           =   2  'Dropdown List
            TabIndex        =   3
            Top             =   1425
            Width           =   1900
         End
         Begin EMS.SmartTextBox txtAccount_NO 
            Height          =   315
            Left            =   1395
            TabIndex        =   7
            Top             =   2460
            Width           =   1080
            _ExtentX        =   1905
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
            Left            =   1395
            TabIndex        =   8
            Top             =   2100
            Width           =   1770
            _ExtentX        =   3122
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
            Left            =   1395
            TabIndex        =   9
            Top             =   3165
            Width           =   1410
            _ExtentX        =   2487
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
            Left            =   1395
            TabIndex        =   10
            Top             =   400
            Width           =   1410
            _ExtentX        =   2487
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "789.68 "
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
            Left            =   1395
            TabIndex        =   11
            Top             =   2820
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
            Index           =   0
            Left            =   450
            TabIndex        =   41
            Top             =   1830
            Width           =   870
         End
         Begin VB.Label lblBank 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "เช็คธนาคาร"
            Height          =   195
            Left            =   480
            TabIndex        =   39
            Top             =   1485
            Width           =   840
         End
         Begin VB.Label lblChequeType 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ประเภทเช็ค"
            Height          =   195
            Left            =   480
            TabIndex        =   38
            Top             =   1140
            Width           =   840
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   6
            Left            =   2880
            TabIndex        =   17
            Top             =   3225
            Width           =   285
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   7
            Left            =   2880
            TabIndex        =   16
            Top             =   460
            Width           =   285
         End
         Begin VB.Label lblSaveDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Index           =   6
            Left            =   810
            TabIndex        =   15
            Top             =   2880
            Width           =   480
         End
         Begin VB.Label Total 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงิน"
            Height          =   195
            Index           =   6
            Left            =   540
            TabIndex        =   14
            Top             =   3225
            Width           =   765
         End
         Begin VB.Label lblBranch 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "สาขา"
            Height          =   195
            Index           =   6
            Left            =   990
            TabIndex        =   13
            Top             =   2160
            Width           =   330
         End
         Begin VB.Label lblAccount_NO 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่"
            Height          =   195
            Index           =   6
            Left            =   945
            TabIndex        =   12
            Top             =   2520
            Width           =   360
         End
      End
      Begin VB.Frame Frame15 
         BackColor       =   &H80000018&
         Caption         =   "รายละเอียดการชำระ"
         Height          =   3570
         Left            =   135
         TabIndex        =   1
         Top             =   270
         Width           =   7485
         Begin VB.ComboBox cboUser 
            Height          =   315
            Left            =   2310
            Style           =   2  'Dropdown List
            TabIndex        =   36
            Top             =   780
            Width           =   3735
         End
         Begin EMS.SmartTextBox SmartTextBox1 
            Height          =   315
            Left            =   2295
            TabIndex        =   34
            Top             =   1140
            Width           =   3735
            _ExtentX        =   6588
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "  เจ้าหน้าที่การเงิน"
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
         Begin EMS.SmartTextBox txtSendMoney 
            Height          =   315
            Left            =   2295
            TabIndex        =   30
            Top             =   2340
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "789.68 "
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
         Begin EMS.SmartTextBox txtDay 
            Height          =   315
            Left            =   2295
            TabIndex        =   28
            Top             =   1935
            Width           =   780
            _ExtentX        =   1376
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "3"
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
         Begin EMS.SmartTextBox txtSalary 
            Height          =   315
            Left            =   2295
            TabIndex        =   26
            Top             =   1545
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "8,160.00 "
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
         Begin VB.ComboBox cboMonth 
            Height          =   315
            Left            =   2295
            Style           =   2  'Dropdown List
            TabIndex        =   21
            Top             =   360
            Width           =   1275
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   3840
            TabIndex        =   22
            Top             =   360
            Width           =   750
            _ExtentX        =   1323
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxLength       =   4
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "2553"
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
         Begin VB.Label Label3 
            BackColor       =   &H80000018&
            Caption         =   "วัน"
            Height          =   195
            Left            =   3165
            TabIndex        =   35
            Top             =   1995
            Width           =   255
         End
         Begin VB.Label Label1 
            BackColor       =   &H80000018&
            Caption         =   "ตำแหน่ง"
            Height          =   195
            Left            =   1590
            TabIndex        =   33
            Top             =   1215
            Width           =   615
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   0
            Left            =   4020
            TabIndex        =   32
            Top             =   2400
            Width           =   285
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   1
            Left            =   4020
            TabIndex        =   31
            Top             =   1605
            Width           =   285
         End
         Begin VB.Label lblSendMoney 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "จำนวนเงินที่ต้องส่งคืน"
            Height          =   195
            Left            =   675
            TabIndex        =   29
            Top             =   2400
            Width           =   1530
         End
         Begin VB.Label lblDay 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "จำนวนวันที่หยุดงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   810
            TabIndex        =   27
            Top             =   1995
            Width           =   1395
         End
         Begin VB.Label lblSalary 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "เงินเดือน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1545
            TabIndex        =   25
            Top             =   1605
            Width           =   660
         End
         Begin VB.Label lblMonth 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "เดือน / ปี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1545
            TabIndex        =   24
            Top             =   420
            Width           =   660
         End
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   " / "
            Height          =   195
            Left            =   3585
            TabIndex        =   23
            Top             =   420
            Width           =   135
         End
         Begin VB.Label lblUser 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ชื่อลูกจ้าง/พนักงานราชการ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   390
            TabIndex        =   20
            Top             =   825
            Width           =   1860
         End
      End
      Begin EMS.SmartTextBox txtReceipt 
         Height          =   315
         Left            =   1245
         TabIndex        =   18
         Top             =   3980
         Width           =   9855
         _ExtentX        =   17383
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   " นายธนขวัญ  ว่องมาดี "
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
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ได้รับเงินจาก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   6
         Left            =   225
         TabIndex        =   19
         Top             =   4040
         Width           =   930
      End
   End
End
Attribute VB_Name = "frmACCS208_9"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Const MODULE_NAME As String = "frmACCS208_9"
Private mLock As clsLockUI

Private Condition As String
Public Property Let CheckCondition(pForm As String)
   Condition = pForm
End Property

Private Sub LoadComboBox()
   
   cboMonth.AddItem ("มกราคม")
   cboMonth.AddItem ("กุมภาพัธ์")
   cboMonth.AddItem ("มีนาคม")
   cboMonth.AddItem ("เมษายน")
   cboMonth.AddItem ("พฤษภาคม")
   cboMonth.AddItem ("มิถุนายน")
   cboMonth.AddItem ("กรกฏาคม")
   cboMonth.AddItem ("สิงหาคม")
   cboMonth.AddItem ("กันยายน")
   cboMonth.AddItem ("ตุลาคม")
   cboMonth.AddItem ("พฤศจิกายน")
   cboMonth.AddItem ("ธันวาคม")
   cboMonth.ListIndex = 6
   
   cboBank.AddItem ("กรุงไทย")
   cboBank.AddItem ("กรุงเทพ")
   cboBank.AddItem ("กรุงศรีอยุธยา")
   cboBank.AddItem ("ไทยพาณิชย์")
   
   cboChequeType.AddItem ("เช็คที่สั่งจ่ายกรมฯ")
   cboChequeType.AddItem ("เช็คที่ไม่ได้สั่งจ่ายกรมฯ")
   cboChequeType.AddItem ("เช็คเงินโอน")
   
   cboUser.AddItem ("ทางเสมอ  ไชยยศ")
   cboUser.AddItem ("สมโภช  ชนะเรืองสกุลไทย")
   cboUser.AddItem ("ปรีดาวรรณ  ศิริจันทรา")
   cboUser.AddItem ("ธนขวัญ  ว่องมาดี")
   cboUser.ListIndex = 3

End Sub

Private Sub Form_Load()
    Set mLock = New clsLockUI
    Call mLock.Init(Me)
    
    cmdDate.Picture = LoadResPicture("CALENDAR", 0)
      
    LoadComboBox
    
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

Private Sub cmdUser_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS258
   Set frm = New frmACCS258
   frm.Show vbModal

BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmd2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
