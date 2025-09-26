VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS208_7 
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
      Begin VB.Frame Frame14 
         BackColor       =   &H80000018&
         Caption         =   "ชำระด้วย"
         Height          =   3570
         Left            =   7695
         TabIndex        =   11
         Top             =   270
         Width           =   3420
         Begin VB.ComboBox Combo1 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1380
            Style           =   2  'Dropdown List
            TabIndex        =   32
            Top             =   1800
            Width           =   1900
         End
         Begin VB.ComboBox cboChequeType 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1380
            Style           =   2  'Dropdown List
            TabIndex        =   29
            Top             =   1140
            Width           =   1900
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   2535
            Style           =   1  'Graphical
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   2835
            Width           =   375
         End
         Begin VB.OptionButton optCash 
            BackColor       =   &H80000018&
            Caption         =   "เงินสด"
            Height          =   255
            Left            =   180
            TabIndex        =   14
            Top             =   430
            Width           =   855
         End
         Begin VB.OptionButton optCheqe 
            BackColor       =   &H80000018&
            Caption         =   " เช็คธนาคาร"
            Height          =   255
            Left            =   180
            TabIndex        =   13
            Top             =   830
            Width           =   1215
         End
         Begin VB.ComboBox cboBank 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1380
            Style           =   2  'Dropdown List
            TabIndex        =   12
            Top             =   1485
            Width           =   1900
         End
         Begin EMS.SmartTextBox txtAccount_NO 
            Height          =   315
            Left            =   1395
            TabIndex        =   16
            Top             =   2475
            Width           =   1080
            _extentx        =   1905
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
            textfont        =   "frmACCS208_7.frx":0000
         End
         Begin EMS.SmartTextBox txtBranch 
            Height          =   315
            Left            =   1395
            TabIndex        =   17
            Top             =   2130
            Width           =   1770
            _extentx        =   3122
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
            textfont        =   "frmACCS208_7.frx":002C
         End
         Begin EMS.SmartTextBox txtMoney 
            Height          =   315
            Left            =   1395
            TabIndex        =   18
            Top             =   3180
            Width           =   1410
            _extentx        =   2487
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
            textfont        =   "frmACCS208_7.frx":0058
         End
         Begin EMS.SmartTextBox txtCash 
            Height          =   315
            Left            =   1395
            TabIndex        =   19
            Top             =   400
            Width           =   1410
            _extentx        =   2487
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   "150.00 "
            alignment       =   1
            fixlength       =   0
            textfont        =   "frmACCS208_7.frx":0084
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Left            =   1395
            TabIndex        =   20
            Top             =   2835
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
            TabIndex        =   33
            Top             =   1860
            Width           =   870
         End
         Begin VB.Label lblBank 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "เช็คธนาคาร"
            Height          =   195
            Left            =   480
            TabIndex        =   31
            Top             =   1545
            Width           =   840
         End
         Begin VB.Label lblChequeType 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ประเภทเช็ค"
            Height          =   195
            Left            =   480
            TabIndex        =   30
            Top             =   1200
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
            TabIndex        =   26
            Top             =   3240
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
            TabIndex        =   25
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
            TabIndex        =   24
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
            TabIndex        =   23
            Top             =   3240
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
            TabIndex        =   22
            Top             =   2190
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
            TabIndex        =   21
            Top             =   2535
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
         Begin EMS.SmartTextBox txtTotal_Frame6 
            Height          =   315
            Left            =   2040
            TabIndex        =   2
            Top             =   1240
            Width           =   1635
            _extentx        =   2884
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   "150.00 "
            alignment       =   1
            forecolor       =   16711680
            fixlength       =   0
            textfont        =   "frmACCS208_7.frx":00B0
         End
         Begin EMS.SmartTextBox txtTax_Frame6 
            Height          =   315
            Left            =   2040
            TabIndex        =   3
            Top             =   860
            Width           =   1635
            _extentx        =   2884
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   "-  "
            alignment       =   1
            fixlength       =   0
            textfont        =   "frmACCS208_7.frx":00DC
         End
         Begin EMS.SmartTextBox txtPayment_Frame6 
            Height          =   315
            Left            =   2040
            TabIndex        =   4
            Top             =   480
            Width           =   1635
            _extentx        =   2884
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   "150.00 "
            alignment       =   1
            fixlength       =   0
            textfont        =   "frmACCS208_7.frx":0108
         End
         Begin VB.Label lblPayment_Frame6 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ชำระ "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   10
            Left            =   700
            TabIndex        =   10
            Top             =   540
            Width           =   1260
         End
         Begin VB.Label lblTax_Frame6 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ภาษีมูลค่าเพิ่ม"
            Height          =   195
            Index           =   3
            Left            =   985
            TabIndex        =   9
            Top             =   920
            Width           =   975
         End
         Begin VB.Label lblTotal_Frame6 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมทั้งสิ้น"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   3
            Left            =   1180
            TabIndex        =   8
            Top             =   1300
            Width           =   780
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   8
            Left            =   3840
            TabIndex        =   7
            Top             =   540
            Width           =   285
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   9
            Left            =   3840
            TabIndex        =   6
            Top             =   920
            Width           =   285
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   10
            Left            =   3840
            TabIndex        =   5
            Top             =   1300
            Width           =   285
         End
      End
      Begin EMS.SmartTextBox txtReceipt 
         Height          =   315
         Left            =   1245
         TabIndex        =   27
         Top             =   3940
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
         text            =   "  นางสาววิมาดา มากมี"
         alignment       =   0
         fixlength       =   0
         textfont        =   "frmACCS208_7.frx":0134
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
         TabIndex        =   28
         Top             =   4000
         Width           =   930
      End
   End
End
Attribute VB_Name = "frmACCS208_7"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Const MODULE_NAME As String = "frmACCS208_7"
Private mLock As clsLockUI

Private Condition As String
Public Property Let CheckCondition(pForm As String)
   Condition = pForm
End Property

Private Sub LoadComboBox()

   cboBank.AddItem ("กรุงไทย")
   cboBank.AddItem ("กรุงเทพ")
   cboBank.AddItem ("กรุงศรีอยุธยา")
   cboBank.AddItem ("ไทยพาณิชย์")

End Sub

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
