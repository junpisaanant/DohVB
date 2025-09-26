VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS208_5 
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
      Index           =   2
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11400
      Begin VB.Frame Frame8 
         BackColor       =   &H80000018&
         Caption         =   "ชำระด้วย"
         Height          =   3700
         Left            =   7775
         TabIndex        =   12
         Top             =   180
         Width           =   3400
         Begin VB.ComboBox Combo1 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1305
            Style           =   2  'Dropdown List
            TabIndex        =   37
            Top             =   1770
            Width           =   1900
         End
         Begin VB.ComboBox cboChequeType 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1305
            Style           =   2  'Dropdown List
            TabIndex        =   34
            Top             =   1050
            Width           =   1905
         End
         Begin VB.OptionButton optCash 
            BackColor       =   &H80000018&
            Caption         =   "เงินสด"
            Height          =   255
            Left            =   90
            TabIndex        =   16
            Top             =   300
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optCheqe 
            BackColor       =   &H80000018&
            Caption         =   " เช็คธนาคาร"
            Height          =   255
            Left            =   90
            TabIndex        =   15
            Top             =   660
            Width           =   1215
         End
         Begin VB.ComboBox cboBank 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1305
            Style           =   2  'Dropdown List
            TabIndex        =   14
            Top             =   1410
            Width           =   1905
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   300
            Left            =   2430
            Style           =   1  'Graphical
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   2850
            Width           =   375
         End
         Begin EMS.SmartTextBox txtCash 
            Height          =   315
            Left            =   1305
            TabIndex        =   17
            Top             =   270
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
            Text            =   "4,710.00"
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
         Begin EMS.SmartTextBox txtBranch 
            Height          =   315
            Left            =   1320
            TabIndex        =   18
            Top             =   2130
            Width           =   1845
            _ExtentX        =   3254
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
         Begin EMS.SmartTextBox txtAccount_NO 
            Height          =   315
            Left            =   1320
            TabIndex        =   19
            Top             =   2490
            Width           =   1440
            _ExtentX        =   2540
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Left            =   1320
            TabIndex        =   20
            Top             =   2850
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
         Begin EMS.SmartTextBox txtMoney 
            Height          =   315
            Left            =   1320
            TabIndex        =   21
            Top             =   3210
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
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "โอนเข้าบัญชี"
            Height          =   195
            Left            =   360
            TabIndex        =   38
            Top             =   1830
            Width           =   870
         End
         Begin VB.Label lblBank 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "เช็คธนาคาร"
            Height          =   195
            Left            =   390
            TabIndex        =   36
            Top             =   1455
            Width           =   840
         End
         Begin VB.Label lblChequeType 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ประเภทเช็ค"
            Height          =   195
            Left            =   390
            TabIndex        =   35
            Top             =   1110
            Width           =   840
         End
         Begin VB.Label lblBranch 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "สาขา"
            Height          =   195
            Index           =   2
            Left            =   900
            TabIndex        =   27
            Top             =   2190
            Width           =   330
         End
         Begin VB.Label lblAccount_NO 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "เลขที่"
            Height          =   195
            Index           =   2
            Left            =   855
            TabIndex        =   26
            Top             =   2580
            Width           =   360
         End
         Begin VB.Label lblSaveDate 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ลงวันที่"
            Height          =   195
            Index           =   2
            Left            =   720
            TabIndex        =   25
            Top             =   2910
            Width           =   480
         End
         Begin VB.Label Total 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "จำนวนเงิน"
            Height          =   195
            Index           =   2
            Left            =   450
            TabIndex        =   24
            Top             =   3300
            Width           =   765
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "บาท"
            Height          =   195
            Index           =   2
            Left            =   2880
            TabIndex        =   23
            Top             =   330
            Width           =   285
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "บาท"
            Height          =   195
            Index           =   17
            Left            =   2880
            TabIndex        =   22
            Top             =   3300
            Width           =   285
         End
      End
      Begin VB.Frame Frame9 
         BackColor       =   &H80000018&
         Caption         =   "รายละเอียดการชำระ"
         Height          =   3700
         Left            =   120
         TabIndex        =   1
         Top             =   180
         Width           =   7580
         Begin VB.CommandButton cmdAdd 
            Caption         =   "เพิ่มชื่อผู้ประกัน"
            Height          =   340
            Left            =   5850
            Style           =   1  'Graphical
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   630
            Width           =   1545
         End
         Begin VB.CommandButton cmdInsDate 
            Enabled         =   0   'False
            Height          =   300
            Left            =   7015
            Style           =   1  'Graphical
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   270
            Width           =   375
         End
         Begin VB.ComboBox cboCdt 
            Enabled         =   0   'False
            Height          =   315
            Left            =   2020
            Style           =   2  'Dropdown List
            TabIndex        =   30
            Top             =   640
            Width           =   3660
         End
         Begin EMS.SmartTextBox txtAddress 
            Height          =   735
            Left            =   2025
            TabIndex        =   2
            Top             =   1080
            Width           =   5325
            _ExtentX        =   6853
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
            Text            =   "เลขที่ 1179 หมู่ที่ 1 ต. สำโรงเหนือ อ. เมืองสมุทรปราการ จ. สมุทรปราการ"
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
         Begin EMS.SmartTextBox txtInvoice 
            Height          =   315
            Left            =   2025
            TabIndex        =   3
            Top             =   270
            Width           =   2895
            _ExtentX        =   5106
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   " สก.(งท.5)/3/2553"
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
         Begin EMS.SmartTextBox txtTotal 
            Height          =   630
            Left            =   2025
            TabIndex        =   4
            Top             =   2280
            Width           =   5325
            _ExtentX        =   9393
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            MultiLine       =   -1  'True
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Alignment       =   0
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
         Begin EMS.SmartTextBox txtPayment 
            Height          =   315
            Left            =   2025
            TabIndex        =   5
            Top             =   1890
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "4,710.00 "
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
         Begin MSMask.MaskEdBox MaskEdBox1 
            Height          =   300
            Left            =   5880
            TabIndex        =   33
            Top             =   270
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            Enabled         =   0   'False
            PromptChar      =   "_"
         End
         Begin VB.Label Label1 
            BackColor       =   &H80000018&
            Caption         =   "ชื่อผู้ประกัน"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   1135
            TabIndex        =   31
            Top             =   670
            Width           =   800
         End
         Begin VB.Label lblInvoice_Frame2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ประกาศกรมทางหลวง ที่"
            Height          =   195
            Left            =   300
            TabIndex        =   11
            Top             =   330
            Width           =   1635
         End
         Begin VB.Label lblDate_Frame2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   5280
            TabIndex        =   10
            Top             =   323
            Width           =   480
         End
         Begin VB.Label lblAddress_Frame2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ที่อยู่ผู้ประกัน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1035
            TabIndex        =   9
            Top             =   1140
            Width           =   900
         End
         Begin VB.Label lblPayment_Frame2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "จำนวนเงินหลักประกัน"
            Height          =   195
            Left            =   375
            TabIndex        =   8
            Top             =   2010
            Width           =   1560
         End
         Begin VB.Label lblTotal_Frame2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1260
            TabIndex        =   7
            Top             =   2340
            Width           =   675
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "บาท"
            Height          =   195
            Index           =   7
            Left            =   3780
            TabIndex        =   6
            Top             =   2010
            Width           =   285
         End
      End
      Begin EMS.SmartTextBox txtReceipt 
         Height          =   315
         Left            =   1260
         TabIndex        =   28
         Top             =   4035
         Width           =   9735
         _ExtentX        =   17171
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
         Index           =   2
         Left            =   270
         TabIndex        =   29
         Top             =   4095
         Width           =   930
      End
   End
End
Attribute VB_Name = "frmACCS208_5"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Const MODULE_NAME As String = "frmACCS208_5"
Private mLock As clsLockUI

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   Dim frm As frmACCS268
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set frm = New frmACCS268
   frm.Show vbModal
   
   Unload frm
   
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

Private Sub cmdInsDate_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdInsDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
    Set mLock = New clsLockUI
    Call mLock.Init(Me)
    
    cmdDate.Picture = LoadResPicture("CALENDAR", 0)
    cmdInsDate.Picture = LoadResPicture("CALENDAR", 0)
    cboCdt.AddItem ("บริษัท ว.บุญชัยอะไหล่ จำกัด")
    cboCdt.AddItem ("บริษัท ริโก้ (ประเทศไทย) จำกัด")
    cboCdt.AddItem ("บริษัทพี.ที.มงคลชัย จำกัด")
    cboCdt.AddItem ("ห้างหุ้นส่วนจำกัด ฟอร์จูน เทรดเดอร์")
    cboCdt.AddItem ("ห้างหุ้นส่วนจำกัด ส.พาณิชย์จักรกล")
    
   MaskEdBox1.Text = "16/12/2552"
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
