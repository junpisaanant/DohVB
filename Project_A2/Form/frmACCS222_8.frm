VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS208_8 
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
         TabIndex        =   8
         Top             =   180
         Width           =   3400
         Begin VB.ComboBox Combo1 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1290
            Style           =   2  'Dropdown List
            TabIndex        =   36
            Top             =   1650
            Width           =   1900
         End
         Begin VB.ComboBox cboChequeType 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1290
            Style           =   2  'Dropdown List
            TabIndex        =   33
            Top             =   990
            Width           =   1905
         End
         Begin VB.OptionButton optCash 
            BackColor       =   &H80000018&
            Caption         =   "เงินสด"
            Height          =   255
            Left            =   90
            TabIndex        =   12
            Top             =   300
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optCheqe 
            BackColor       =   &H80000018&
            Caption         =   " เช็คธนาคาร"
            Height          =   255
            Left            =   90
            TabIndex        =   11
            Top             =   660
            Width           =   1215
         End
         Begin VB.ComboBox cboBank 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1290
            Style           =   2  'Dropdown List
            TabIndex        =   10
            Top             =   1320
            Width           =   1905
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   300
            Left            =   2430
            Style           =   1  'Graphical
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   2730
            Width           =   375
         End
         Begin EMS.SmartTextBox txtCash 
            Height          =   315
            Left            =   1305
            TabIndex        =   13
            Top             =   270
            Width           =   1500
            _extentx        =   2646
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   "10,000.00"
            alignment       =   1
            fixlength       =   0
            textfont        =   "frmACCS208_8.frx":0000
         End
         Begin EMS.SmartTextBox txtBranch 
            Height          =   315
            Left            =   1320
            TabIndex        =   14
            Top             =   2010
            Width           =   1845
            _extentx        =   3254
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            alignment       =   0
            fixlength       =   0
            textfont        =   "frmACCS208_8.frx":002C
         End
         Begin EMS.SmartTextBox txtAccount_NO 
            Height          =   315
            Left            =   1320
            TabIndex        =   15
            Top             =   2370
            Width           =   1440
            _extentx        =   2540
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            alignment       =   0
            fixlength       =   0
            textfont        =   "frmACCS208_8.frx":0058
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Left            =   1320
            TabIndex        =   16
            Top             =   2730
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
            TabIndex        =   17
            Top             =   3090
            Width           =   1500
            _extentx        =   2646
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            alignment       =   1
            fixlength       =   0
            textfont        =   "frmACCS208_8.frx":0084
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "โอนเข้าบัญชี"
            Height          =   195
            Index           =   0
            Left            =   390
            TabIndex        =   37
            Top             =   1710
            Width           =   870
         End
         Begin VB.Label lblBank 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "เช็คธนาคาร"
            Height          =   195
            Left            =   420
            TabIndex        =   35
            Top             =   1395
            Width           =   840
         End
         Begin VB.Label lblChequeType 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ประเภทเช็ค"
            Height          =   195
            Left            =   420
            TabIndex        =   34
            Top             =   1080
            Width           =   840
         End
         Begin VB.Label lblBranch 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "สาขา"
            Height          =   195
            Index           =   2
            Left            =   900
            TabIndex        =   23
            Top             =   2070
            Width           =   330
         End
         Begin VB.Label lblAccount_NO 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "เลขที่"
            Height          =   195
            Index           =   2
            Left            =   855
            TabIndex        =   22
            Top             =   2430
            Width           =   360
         End
         Begin VB.Label lblSaveDate 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ลงวันที่"
            Height          =   195
            Index           =   2
            Left            =   720
            TabIndex        =   21
            Top             =   2790
            Width           =   480
         End
         Begin VB.Label Total 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "จำนวนเงิน"
            Height          =   195
            Index           =   2
            Left            =   450
            TabIndex        =   20
            Top             =   3150
            Width           =   765
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "บาท"
            Height          =   195
            Index           =   2
            Left            =   2880
            TabIndex        =   19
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
            TabIndex        =   18
            Top             =   3150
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
         Begin VB.ComboBox cboUser 
            Height          =   315
            Left            =   2200
            Style           =   2  'Dropdown List
            TabIndex        =   31
            Top             =   720
            Width           =   3165
         End
         Begin VB.CommandButton Command1 
            Caption         =   "..."
            Height          =   300
            Left            =   2900
            Style           =   1  'Graphical
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   360
            Width           =   360
         End
         Begin EMS.SmartTextBox txtInvoice 
            Height          =   315
            Left            =   2200
            TabIndex        =   2
            Top             =   360
            Width           =   680
            _extentx        =   1191
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   "240-00"
            alignment       =   2
            fixlength       =   0
            textfont        =   "frmACCS208_8.frx":00B0
         End
         Begin EMS.SmartTextBox txtTotal 
            Height          =   315
            Left            =   2200
            TabIndex        =   3
            Top             =   1440
            Width           =   3135
            _extentx        =   5530
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   " พนักงานเงินทุนฯ"
            alignment       =   0
            fixlength       =   0
            textfont        =   "frmACCS208_8.frx":00DC
         End
         Begin EMS.SmartTextBox txtPayment 
            Height          =   315
            Left            =   2200
            TabIndex        =   4
            Top             =   1080
            Width           =   1695
            _extentx        =   2990
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   " 1-4000-53000-12-3"
            alignment       =   2
            fixlength       =   0
            textfont        =   "frmACCS208_8.frx":0108
         End
         Begin EMS.SmartTextBox SmartTextBox1 
            Height          =   315
            Left            =   2200
            TabIndex        =   26
            Top             =   1800
            Width           =   1695
            _extentx        =   2990
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   "10,000.00 "
            alignment       =   1
            forecolor       =   16711680
            fixlength       =   0
            textfont        =   "frmACCS208_8.frx":0134
         End
         Begin EMS.SmartTextBox SmartTextBox2 
            Height          =   315
            Left            =   3280
            TabIndex        =   30
            Top             =   360
            Width           =   3975
            _extentx        =   7011
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   " สำนักเครื่องกลและสื่อสาร"
            alignment       =   0
            fixlength       =   0
            textfont        =   "frmACCS208_8.frx":0160
         End
         Begin VB.Label lblUser 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ชื่อลูกจ้าง/พนักงานฯ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   705
            TabIndex        =   32
            Top             =   780
            Width           =   1410
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "บาท"
            Height          =   195
            Index           =   0
            Left            =   3960
            TabIndex        =   28
            Top             =   1860
            Width           =   285
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "จำนวนเงินประกัน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   855
            TabIndex        =   27
            Top             =   1860
            Width           =   1260
         End
         Begin VB.Label lblInvoice_Frame2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "หน่วยงานลูกจ้าง / พนักงานฯ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   120
            TabIndex        =   7
            Top             =   420
            Width           =   1995
         End
         Begin VB.Label lblPayment_Frame2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "เลขประจำตัวประชาชน"
            Height          =   195
            Left            =   555
            TabIndex        =   6
            Top             =   1140
            Width           =   1560
         End
         Begin VB.Label lblTotal_Frame2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1515
            TabIndex        =   5
            Top             =   1500
            Width           =   600
         End
      End
      Begin EMS.SmartTextBox txtReceipt 
         Height          =   315
         Left            =   1260
         TabIndex        =   24
         Top             =   4035
         Width           =   9735
         _extentx        =   17171
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   " นายทางเสมอ  ไชยยศ"
         alignment       =   0
         fixlength       =   0
         textfont        =   "frmACCS208_8.frx":018C
      End
      Begin VB.Label lblReceipt 
         AutoSize        =   -1  'True
         BackColor       =   &H80000018&
         Caption         =   "ได้รับเงินจาก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   2
         Left            =   270
         TabIndex        =   25
         Top             =   4095
         Width           =   930
      End
   End
End
Attribute VB_Name = "frmACCS208_8"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Const MODULE_NAME As String = "frmACCS208_8"
Private mLock As clsLockUI

Private Sub cmd2_Click()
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

Private Sub Command1_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "Command1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
    Set mLock = New clsLockUI
    Call mLock.Init(Me)
    
    cmdDate.Picture = LoadResPicture("CALENDAR", 0)
'    mskDate.Text = "06/08/2553"
    
    optCash.Value = True
    optCheqe.Value = False
    txtCash.Enabled = True
    txtCash.Text = "10,000.00 "
    cboBank.Enabled = False
'    cboBank.Text = ""
    txtMoney.Enabled = False
    txtMoney.Text = ""
    txtBranch.Enabled = False
    txtBranch.Text = ""
    txtAccount_NO.Enabled = False
    txtAccount_NO.Text = ""
    mskDate.Enabled = False
    cmdDate.Enabled = False
'    mskDate.Text = "10/10/2553"
    txtReceipt.Text = "นายทางเสมอ  ไชยยศ"
    
    
   cboUser.AddItem ("ทางเสมอ  ไชยยศ")
   cboUser.AddItem ("สมโภช  ชนะเรืองสกุลไทย")
   cboUser.AddItem ("ปรีดาวรรณ  ศิริจันทรา")
   cboUser.AddItem ("ธนขวัญ  ว่องมาดี")
   cboUser.ListIndex = 0
   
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


