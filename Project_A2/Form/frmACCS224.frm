VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS224 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "ค้นหาข้อมูลใบแจ้งเตือนการค้างชำระค่าเช่า"
   ClientHeight    =   7635
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12435
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7635
   ScaleWidth      =   12435
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   6780
      TabIndex        =   44
      Top             =   6720
      Width           =   2025
   End
   Begin VB.CommandButton cmdCancelReason 
      Caption         =   "เหตุผลการยกเลิกใบเสร็จ"
      Height          =   375
      Left            =   4770
      TabIndex        =   43
      Top             =   6720
      Width           =   1965
   End
   Begin VB.CommandButton cmdChkInv 
      Caption         =   "..."
      Height          =   345
      Left            =   5580
      TabIndex        =   42
      Top             =   6720
      Visible         =   0   'False
      Width           =   465
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   27
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "ยกเลิกใบเสร็จ"
      Height          =   375
      Left            =   1140
      TabIndex        =   26
      Top             =   6720
      Width           =   1320
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   3630
      TabIndex        =   25
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   2490
      TabIndex        =   24
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9060
      TabIndex        =   23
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
      Begin EMS.ACCU224 usrACCU2241 
         Height          =   4575
         Left            =   120
         TabIndex        =   36
         Top             =   1740
         Width           =   11505
         _ExtentX        =   20294
         _ExtentY        =   8070
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   1640
         Left            =   100
         TabIndex        =   10
         Top             =   120
         Width           =   11505
         Begin EMS.SmartTextBox txtHeadPos 
            Height          =   315
            Left            =   5910
            TabIndex        =   41
            Top             =   1230
            Width           =   2805
            _ExtentX        =   4948
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.ComboSelect cboHeadName 
            Height          =   315
            Left            =   1545
            TabIndex        =   39
            Top             =   1230
            Width           =   2800
            _ExtentX        =   4948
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
            RoleName        =   "หัวหน้างาน"
         End
         Begin VB.ComboBox cboBank 
            Height          =   315
            Left            =   3420
            TabIndex        =   37
            Text            =   "Combo1"
            Top             =   150
            Width           =   975
         End
         Begin VB.CommandButton cmdDocType 
            Caption         =   "..."
            Height          =   320
            Left            =   6840
            TabIndex        =   31
            Top             =   510
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   6480
            Style           =   1  'Graphical
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   150
            Width           =   375
         End
         Begin EMS.SmartTextBox txtRcpDesc 
            Height          =   315
            Left            =   1545
            TabIndex        =   12
            Top             =   870
            Width           =   9850
            _ExtentX        =   17383
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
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
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   1545
            TabIndex        =   15
            Top             =   510
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Left            =   5340
            TabIndex        =   16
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
         Begin EMS.SmartTextBox txtDocTypeName 
            Height          =   315
            Left            =   3345
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   510
            Width           =   3465
            _ExtentX        =   6112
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
         Begin EMS.ComboSelect cboPayeeName 
            Height          =   315
            Left            =   8595
            TabIndex        =   34
            Top             =   150
            Width           =   2800
            _ExtentX        =   4948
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
            RoleName        =   "ผู้รับเงิน"
         End
         Begin EMS.SmartTextBox txtPayeePos 
            Height          =   315
            Left            =   8595
            TabIndex        =   33
            Top             =   510
            Width           =   2800
            _ExtentX        =   4948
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
         Begin EMS.SmartTextBox txtRcpNo 
            Height          =   315
            Left            =   1545
            TabIndex        =   14
            Top             =   150
            Width           =   1470
            _ExtentX        =   2593
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.CommandButton cmdRcpNo 
            Caption         =   "..."
            Height          =   320
            Left            =   3030
            TabIndex        =   11
            Top             =   150
            Width           =   375
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งหัวหน้างาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4440
            TabIndex        =   40
            Top             =   1290
            Width           =   1395
         End
         Begin VB.Label lblHeadName 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หัวหน้างาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   720
            TabIndex        =   38
            Top             =   1290
            Width           =   765
         End
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ:  ยกเลิก"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   8805
            TabIndex        =   30
            Top             =   1290
            Width           =   2400
         End
         Begin VB.Label lblReceiptUser 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้รับเงิน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7950
            TabIndex        =   29
            Top             =   210
            Width           =   570
         End
         Begin VB.Label lblLocation 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   180
            TabIndex        =   22
            Top             =   570
            Width           =   1305
         End
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ใบเสร็จ"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4410
            TabIndex        =   21
            Top             =   210
            Width           =   855
         End
         Begin VB.Label lblDocRef 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่งผู้รับเงิน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7350
            TabIndex        =   20
            Top             =   570
            Width           =   1170
         End
         Begin VB.Label lblType 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทรายรับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2265
            TabIndex        =   18
            Top             =   570
            Width           =   1020
         End
         Begin VB.Label lblPayment 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายละเอียดการชำระ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   60
            TabIndex        =   17
            Top             =   930
            Width           =   1425
         End
         Begin VB.Label lblInvoice_NO 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบเสร็จรับเงิน"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   120
            TabIndex        =   19
            Top             =   210
            Width           =   1365
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   315
         Left            =   120
         TabIndex        =   1
         Top             =   6345
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   0
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   16777215
            DisableForeColor=   0
            Enabled         =   0   'False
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
            Left            =   6360
            TabIndex        =   3
            TabStop         =   0   'False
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
            Left            =   3480
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   0
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   16777215
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   5
            TabStop         =   0   'False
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
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10395
      TabIndex        =   28
      Top             =   6720
      Width           =   1320
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10395
      TabIndex        =   35
      Top             =   6720
      Width           =   1320
   End
End
Attribute VB_Name = "frmACCS224"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME As String = "frmACCS224"
Private Const SCREEN_ID As String = "ACCS224"
Private Const TITLE_NAME As String = "การบันทึกใบเสร็จรับเงิน"

Private Declare Function SetParent Lib "user32" (ByVal hWndChild As Long, ByVal hWndNewParent As Long) As Long
Private mArrayBank As CgrdArray
Private iMode As Enum_ScrMode
Private jrBudgetYear As String
Private mRevenueTypeId As String
Private mVatFlag As String
Private mVatPercent As String
Private mSendFlag As String
Private mGetSendFlag As String
Private mStatus As String
Private mMappingFlag As String
Private mRefundFlag As String
Private mPrintFlag As String
Private mClsJournal As clsAccJournal
Private mDispensorName As String
Private mRefDocNo As String
Private mCrAccId As String
Private mRcpAmt As String
Private mPayType As String
Private mBookBankId As String
Private bFromS251 As Boolean
Private mE13Flag As String
Private mDohId As String
Private mBudgetYear As String
Private mRefDonNo As String
Private mDocOrgId As String
Private bFromM201 As Boolean
Private mCancelReason As String
Private printFlag As String
Private mWarnType As String
Private mWarnId As String

Private mRetSalaryAmt As String
Private mRetLivingAmt As String
Private mLivingFlag As String

Private rpt As clsReport
Private mHavePermissionBankTransf As Boolean

'/* 16/08/2012
Private WithEvents frmPntCond As frmPrintCondition
Attribute frmPntCond.VB_VarHelpID = -1

Public Property Get PRINT_FLAG()
   PRINT_FLAG = mPrintFlag
End Property

Public Property Get RECEIPT_STATUS()
   RECEIPT_STATUS = mStatus
End Property
'*/

Public Property Get GET_SEND_FLAG()
   GET_SEND_FLAG = mGetSendFlag
End Property

Public Property Get MAPPING_FLAG()
   MAPPING_FLAG = mMappingFlag
End Property

Public Property Get REFUND_FLAG()
   REFUND_FLAG = mRefundFlag
End Property

Public Property Let pFrom201(val As Boolean)
   bFromM201 = val
End Property

Public Property Let pRefDocNo(sVal As String)
   mRefDonNo = sVal
End Property

Public Property Let pBudgetYear(sVal As String)
   mBudgetYear = sVal
End Property

Public Property Let pWarnType(sVal As String)
   mWarnType = sVal
End Property

Public Property Let pWarnId(sVal As String)
   mWarnId = sVal
End Property

Public Property Let pE13Flag(sVal As String)
   mE13Flag = sVal
End Property

Public Property Let pFrom251(val As Boolean)
   bFromS251 = val
End Property

Public Property Let pDohID(sVal As String)
   mDohId = sVal
End Property


Private Sub DoExit()
On Error GoTo ErrHandle

   If bFromS251 Then
      frmACCS251.FrmMainMenu = bFromM201
      Call Openform_Child(frmACCS251)
   End If
   
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Function GetDocType() As String
On Error GoTo ErrHandle
   Dim mDocType As String
   
   Select Case val(mRevenueTypeId)
      Case 1, 2: mDocType = "1"                                'ค่าเช่าเครื่องจักรกล
      Case 3, 4, 19, 20, 24: mDocType = "2"            'ค่าขายทอดตลาด
      Case 5: mDocType = "3"                                     'ค่าอุบัติเหตุ (ชดใช้ค่าเสียหาย)
      Case 6: mDocType = "4"                                     'ค่าปรับผิดสัญญา
      Case 7: mDocType = "7"                                     'รายได้เบ็ดเตล็ดอื่นๆ
      Case 8, 9, 10, 17, 18, 23: mDocType = "5"      'เงินหลักประกันสู้ราคาขายทอดตลาด
      Case 11: mDocType = "6"                                   'เงินประกันตัวลูกจ้าง
      Case 12: mDocType = "8"                                   'ส่งคืนเงินยืมทดรองจ่าย
      Case 13: mDocType = "9"                                   'ส่งคืนเงินค่าจ้างชั่วคราว / ค่าครองชีพพิเศษ
      Case 14: mDocType = "11"                                 'ดอกเบี้ยเงินฝากธนาคาร
      Case 21: mDocType = "10"                                 'ส่งคืนเงินประเภทอื่น ๆ เช่น เงินประกันสังคม
   End Select
   
   txtDocTypeName.tag = mDocType
   GetDocType = mDocType
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDocType")
   err.Raise gErrhandler.LastErrNo, "GetDocType", gErrhandler.LastErrMsg
End Function

Private Sub cboPayeeName_Change()
On Error GoTo ErrHandle
   txtPayeePos.Text = cboPayeeName.Position
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboPayeeName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboHeadName_Change()
On Error GoTo ErrHandle
   txtHeadPos.Text = cboHeadName.Position
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboHeadName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboPayeeName_Click()
On Error GoTo ErrHandle
   txtPayeePos.Text = cboPayeeName.Position
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboPayeeName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboHeadName_Click()
On Error GoTo ErrHandle
   txtHeadPos.Text = cboHeadName.Position
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboHeadName_Click")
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

   Call SetIMode(Add, False)
   mLock.UnlockUI
   mskDate.SetFocus
   
'   txtBudgetYear.SetFocus
   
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
      Call SetIMode(Initial)
   Else
   
   End If
   mLock.UnlockUI
'   txtRcpNo.SetFocus
   cmdRcpNo.SetFocus
   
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

Private Sub cmdCancelReason_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmACCS224c
   Set frm = New frmACCS224c
 
   frm.pStatus = mStatus
   frm.pREASON = mCancelReason
   Load frm
   frm.Show vbModal
   
   If frm.Cancel Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelReason_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
Dim frm As frmACCL06
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If
   

Set frm = New frmACCL06
   Load frm
   frm.Show vbModal
   
  If Not frm.SelectCancel Then
      Set frm2 = New frmJournalTracking
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         frm2.P_DOC_TYPE = "A203"
         frm2.P_DOC_ID = txtRcpNo.tag
         frm2.P_SERVICE_OPTION = frm.serviceOption
         frm2.P_APP_CODE = "A2"
         Load frm2
         Call Openform_Child(frm2, frmMain.hwnd, True)
   End If
 
BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDocType_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS224d
   Set frm = New frmACCS224d
   
   If Not AccValidate_Lengh(txtBudgetYear.Text, "ปีงบประมาณ", 4, 4, True) Then
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Date(mskDate.Text, lblDate.Caption, True, True) Then
      mLock.UnlockUI
      mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   jrBudgetYear = GetBudgetYear(mskDate.Text)
   
'   validate budgetYear
   
   frm.pServiceOption = "1"
   frm.pBudgetYear = jrBudgetYear 'txtBudgetYear.Text
   Load frm
   frm.Show vbModal
   
   If frm.Cancel Then GoTo BEFORE_EXIT
   
   txtRcpNo.Text = ""
   
   
   txtDocTypeName.Text = frm.pDocTypeName
   mRevenueTypeId = frm.pRevenueTypeId
   mVatFlag = frm.pVatFlag
   mVatPercent = frm.pVatPercent
   mSendFlag = frm.pSendFlag
   
   'แสดง Label ปีงบประมาณ
   Select Case mRevenueTypeId
      Case 1, 2       'กลุ่มค่าเช่า
         lblLocation.Caption = "ค่าเช่าปีงบประมาณ"
      Case 3, 4, 8, 9, 17, 18, 19, 20, 23, 24     'กลุ่มขายทอดตลาด
         lblLocation.Caption = "ปีงบฯ ที่ประกาศขาย"
      Case Else
          lblLocation.Caption = "ประจำปีงบประมาณ"
   End Select
   
   'Default รายละเอียดการชำระ
   Select Case mRevenueTypeId
      Case 12, 13
         txtRcpDesc.Text = "รับเงินค่า " & txtDocTypeName.Text
      Case 8, 9, 10, 11, 17, 18, 23
         txtRcpDesc.Text = "รับ" & txtDocTypeName.Text
      Case 21
         txtRcpDesc.Text = "ส่งคืนเงินค่า "
      Case Else
          txtRcpDesc.Text = "รับเงิน" & txtDocTypeName.Text
   End Select
        
   If jrBudgetYear < txtBudgetYear.Text Then
       MsgBox lblLocation.Caption & "จะมากกว่าปีงบประมาณที่ลงบัญชีตามวันที่ใบเสร็จไม่ได้กรุณาระบุใหม่ (ปีงบประมาณที่ลงบัญชีคือ " & jrBudgetYear & ")", vbExclamation, MSG_TITLE_EXCLAMATION
       mLock.UnlockUI
       txtBudgetYear.SetFocus
       GoTo BEFORE_EXIT
   End If
   
   Call OnDocTypeChange
   
BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim cls As clsValidateCboOfficer
   
   Set cls = New clsValidateCboOfficer
   
   If Not AccValidate_Lengh(txtBudgetYear.Text, lblLocation.Caption, 4, 4, True) Then
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Date(mskDate.Text, lblDate.Caption, True, True) Then
      mLock.UnlockUI
      mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
'   If mRevenueTypeId <> "1" And mRevenueTypeId <> "2" And mRevenueTypeId <> "13" Then
'      If Not AccValidate_Date_InBudgetYear(mskDate.Text, txtBudgetYear.Text, "วันที่", True) Then
'         mLock.UnlockUI
'         mskDate.SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If

   If Not AccValidate_Lengh(txtDocTypeName.Text, "ประเภทรายรับ", 1, 250, True) Then
      mLock.UnlockUI
      cmdDocType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRcpDesc.Text, "รายละเอียดการชำระ", 1, 250, True) Then
      mLock.UnlockUI
      txtRcpDesc.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Lengh(cboPayeeName.Text, "ผู้รับเงิน", 1, 100, True) Then
      mLock.UnlockUI
      cboPayeeName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtPayeePos.Text, "ตำแหน่งผู้รับเงิน", 1, 100, True) Then
      mLock.UnlockUI
      txtPayeePos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(cboHeadName.Text, "หัวหน้างาน", 1, 100, True) Then
      mLock.UnlockUI
      cboHeadName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Lengh(txtHeadPos.Text, "ตำแหน่งหัวหน้างาน", 1, 100, True) Then
      mLock.UnlockUI
      txtHeadPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call cls.AddCombo(cboPayeeName)
   Call cls.AddCombo(cboHeadName)
   Call usrACCU2241.GetCboOfficer(cls)
   
   If Not usrACCU2241.ValidateData Then GoTo BEFORE_EXIT
   
   If Not cls.Validate Then
'      mLock.UnlockUI
'      cboPayeeName.SetFocus
      GoTo BEFORE_EXIT
   End If
      
      
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmACCS224c
   Set frm = New frmACCS224c
      
   If MsgBox(GetMsg(Confirmation, "ยกเลิก" & TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
      GoTo BEFORE_EXIT
   End If
     
   frm.pStatus = mStatus
   frm.Show vbModal
   
   If frm.Cancel Then GoTo BEFORE_EXIT
   mCancelReason = frm.CancelReason
   
   If Not A2_CancelReceipt Then GoTo BEFORE_EXIT
   
   Call GetData
   
   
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

Private Sub PrintWithOutPreview()
On Error GoTo ErrHandle

   Dim mErrCode As Long
   frmPreview.mSVSP.SaveFile = False

   Set rpt = New clsRptACCF208
   Call rpt.AddParam(txtRcpNo.Text, "RCP_NO")
   Call rpt.AddParam(txtBudgetYear.Text, "BUDGET_YEAR")

   Load frmPreview
   Set rpt.VSPrinter = frmPreview.mSVSP
'#############  Preview report  ################
   If Not rpt.Previews(mErrCode) Then
      GoTo BEFORE_EXIT
   End If
'############# show report  ################
   Dim frm As frmPrintCondition
   Set frm = New frmPrintCondition
   
   Set frm.vsPrinterObject = frmPreview.mSVSP.VSPrinterObj
   mLock.UnlockUI
   frm.Show vbModal
   
   If frm Is Nothing Then GoTo BEFORE_EXIT
   
   printFlag = frm.pPrintScript
   
   Set frm = Nothing

   If printFlag = "Y" Then
      If Not A2_UpdReceipt Then GoTo BEFORE_EXIT
      Call GetData
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OldPrintFunction")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Sub

Private Sub frmPntCond_onPrint(ByVal printFlag As String)
On Error GoTo ErrHandle
Dim mErrCode As Long

   If printFlag = "Y" Then
      If Not A2_UpdReceipt Then GoTo BEFORE_EXIT
      Call GetData
      
      'Redraw Receipt
      If Not rpt Is Nothing Then
         If Not rpt.Previews(mErrCode) Then GoTo BEFORE_EXIT
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmPntCond_onPrint")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
Dim mErrCode As Long
Dim frmPrevDlg As frmPreview
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set frmPrevDlg = New frmPreview
   Set frmPntCond = New frmPrintCondition
   
   frmPrevDlg.mSVSP.SaveFile = False

   Set rpt = New clsRptACCF208
   Call rpt.AddParam(txtRcpNo.Text, "RCP_NO")
   Call rpt.AddParam(txtBudgetYear.Text, "BUDGET_YEAR")

   If mStatus = "Y" And mPrintFlag = "N" Then
      frmPntCond.PRINT_FLAG = False
   Else
      frmPntCond.PRINT_FLAG = True
   End If

   Load frmPrevDlg
   Set rpt.VSPrinter = frmPrevDlg.mSVSP
   
   Set frmPrevDlg.mSVSP.SetFormPrintDialog = frmPntCond
   Set frmPntCond.SET_OWNER_FORM = Me
   
'#############  Preview report  ################
   If Not rpt.Previews(mErrCode) Then GoTo BEFORE_EXIT
   
'############# show report  ################
   Call Openform_Child(frmPrevDlg, frmMain.hwnd, True)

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

Private Sub cmdRcpNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnSearchClick
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRcpNo_Click")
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

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not InsertData Then GoTo BEFORE_EXIT
   
   Call GetData
   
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "CANCEL"
   cmdSearch.tag = "SEARCH"
   cmdRcpNo.tag = "SEARCH"
   cmdChkInv.tag = "NOT_REFER"
   mHavePermissionBankTransf = CheckHavePermission(Me.tag, "BANK_TRANSF")

   Call InitForm_Style(Me, True, True)
   Call SetUI
    
   SendKeys "{Tab}"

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

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate)
   If Not AccValidate_Date(mskDate.Text, "", False, , False) Then GoTo BEFORE_EXIT
   
'   If txtDocTypeName.Text <> "" Then Call ClearField(False)
'   txtDocTypeName.Text = ""
'   txtRcpNo.Text = ""
   
   Call usrACCU2241.OnRcpDateChange(DateDMY2YMD(mskDate.Text))
   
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

Private Sub OnSearchClick()
On Error GoTo ErrHandle
   Dim frm As frmACCS224s
   Set frm = New frmACCS224s
   
   
   If Not AccValidate_Lengh(txtBudgetYear.Text, "ปีงบประมาณ", 4, 4) Then
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   frm.pBudgetYear = txtBudgetYear.Text
   frm.pRevenueTypeId = mRevenueTypeId
   frm.pDocTypeName = txtDocTypeName.Text
   
   frm.Show vbModal
   
   If frm.pCancel Then GoTo BEFORE_EXIT
   txtBudgetYear.Text = frm.pBudgetYear
   txtRcpNo.Text = frm.pRcDocNo
   txtDocTypeName.Text = frm.pDocTypeName
   mRevenueTypeId = frm.pRevenueTypeId
   Call OnDocTypeChange
   Call GetData
   
BEFORE_EXIT:
   Unload frm
   Exit Sub
ErrHandle:
   Unload frm
   Call gErrhandler.LogError(MODULE_NAME, "OnSearchClick")
   err.Raise gErrhandler.LastErrNo, "OnSearchClick", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call OnSearchClick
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

Private Sub RebineData(rcode As Long)
On Error GoTo ErrHandle
   
   mRevenueTypeId = gSaSc.SASDGetValue(rcode, "REVENUE_TYPE_ID")
   mRefDocNo = gSaSc.SASDGetValue(rcode, "REF_DOC_NO")
   mCrAccId = gSaSc.SASDGetValue(rcode, "CR_ACC_ID")

   mRetSalaryAmt = gSaSc.SASDGetValue(rcode, "RETURN_SALARY_AMT")
   mRetLivingAmt = gSaSc.SASDGetValue(rcode, "RETURN_LIVING_AMT")
   mLivingFlag = gSaSc.SASDGetValue(rcode, "LIVING_FLAG")

   mPayType = gSaSc.SASDGetValue(rcode, "PAY_TYPE")
   mBookBankId = gSaSc.SASDGetValue(rcode, "BOOK_BANK_ID")
   mRcpAmt = CDbl(gSaSc.SASDGetValue(rcode, "RCP_AMT")) '+ CDbl(gSaSc.SASDGetValue(rcode, "RCP_VAT_AMT"))

   mDispensorName = gSaSc.SASDGetValue(rcode, "DISPENSER_NAME")
   txtBudgetYear.Text = gSaSc.SASDGetValue(rcode, "BUDGET_YEAR")

   mskDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "RCP_DATE"))
   txtRcpNo.Text = gSaSc.SASDGetValue(rcode, "RCP_NO")
   txtRcpNo.tag = gSaSc.SASDGetValue(rcode, "RCP_ID")
   mRevenueTypeId = gSaSc.SASDGetValue(rcode, "REVENUE_TYPE_ID")
   txtDocTypeName.Text = gSaSc.SASDGetValue(rcode, "REVENUE_TYPE_NAME")
   
   txtRcpDesc.Text = gSaSc.SASDGetValue(rcode, "RCP_DESC")
   
   cboPayeeName.Text = gSaSc.SASDGetValue(rcode, "PAYEE_NAME")
   txtPayeePos.Text = gSaSc.SASDGetValue(rcode, "PAYEE_POS")
   mStatus = gSaSc.SASDGetValue(rcode, "STATUS")
   mGetSendFlag = gSaSc.SASDGetValue(rcode, "SEND_FLAG")
   mMappingFlag = gSaSc.SASDGetValue(rcode, "MAPPING_FLAG")
   mRefundFlag = gSaSc.SASDGetValue(rcode, "REFUND_FLAG")
   mCancelReason = gSaSc.SASDGetValue(rcode, "CANCEL_REASON")
   txtCreateUser.Text = gSaSc.SASDGetValue(rcode, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = gSaSc.SASDGetValue(rcode, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "UPDATE_DATETIME"))
   
   mDocOrgId = gSaSc.SASDGetValue(rcode, "ORG_ID")
   
   cboHeadName.Text = gSaSc.SASDGetValue(rcode, "HEAD_NAME")
   txtHeadPos.Text = gSaSc.SASDGetValue(rcode, "HEAD_POS")
   mPrintFlag = gSaSc.SASDGetValue(rcode, "PRINT_FLAG")
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RebineData")
   err.Raise gErrhandler.LastErrNo, "RebineData", gErrhandler.LastErrMsg
End Sub

Private Function GetData() As Boolean
On Error GoTo ErrHandle
   Dim rcode As Long
   Dim pSASD As Long
   
   If Not AccValidate_Lengh(txtRcpNo.Text, "เลขที่ใบเสร็จรับเงิน", 1, 20, True) Then
      mLock.UnlockUI
      txtRcpNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not A2_GetReceipt Then GoTo BEFORE_EXIT
   
   Call OnDocTypeChange
   
   Call usrACCU2241.OnRcpNoChange(txtRcpNo.Text)
   If Not usrACCU2241.Rebine(rcode, pSASD) Then
      Call SetIMode(Initial, False)
      GoTo BEFORE_EXIT
   End If
   
   Call RebineData(rcode)
   Call SetIMode(Ready)
   GetData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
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

Private Sub SetDefaultControl()
On Error GoTo ErrHandle
   txtBudgetYear.Text = gUser.Default_Budget_Year
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDefaultControl")
   err.Raise gErrhandler.LastErrNo, "SetDefaultControl", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI()
On Error GoTo ErrHandle
Dim i As Integer

   Set usrACCU2241.ClsLockUI = mLock
   cboPayeeName.Clone = gCboOfficer
   cboPayeeName.LockLevel = cbsOffice
   cboHeadName.Clone = gCboOfficer
   cboHeadName.LockLevel = cbsOffice
   
   i = 0
   cboBank.Visible = False
   Call LoadCboBank(cboBank, mArrayBank, False)
   Call SetSmartTextBoxProperty(txtRcpNo, i, , , 20)
   Call SetCtrlProperty(cmdRcpNo, i)
   Call SetCtrlProperty(mskDate, i)
   Call SetCtrlProperty(cmdDate, i)
   Call SetSmartTextBoxProperty(txtBudgetYear, i, , eNumberOnly, 4)
   Call SetCtrlProperty(cmdDocType, i)
   Call SetSmartTextBoxProperty(txtDocTypeName, i, True, , 250)
   Call SetCtrlProperty(cboPayeeName, i)
   Call SetSmartTextBoxProperty(txtPayeePos, i, , , 100)
   Call SetSmartTextBoxProperty(txtRcpDesc, i, , , 250)
   Call SetCtrlProperty(cboHeadName, i)
   Call SetSmartTextBoxProperty(txtHeadPos, i, , , 100)
   
   Call SetCtrlProperty(usrACCU2241, i)
   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdEdit, i)
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdPrint, i)
      
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdCancel, i)
   Call SetCtrlProperty(cmdExit, i)
   
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)

   Call usrACCU2241.InitControl(cboBank, mArrayBank, mHavePermissionBankTransf)
   mRcpAmt = 0
   If bFromS251 Then
      Call SetIMode(Add)
      mskDate.Text = ThaiDate(gCurrentDate)
      txtBudgetYear.Text = mBudgetYear
       Call A2_LstRevenueTypeForRcp
       Call usrACCU2241.OnListWarning(mRefDonNo)
   Else
      Call SetIMode(Initial)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub OnDocTypeChange()
On Error GoTo ErrHandle
        
   Call GetDocType
   usrACCU2241.DocType = txtDocTypeName.tag
   usrACCU2241.revenueTypeId = mRevenueTypeId
   usrACCU2241.budgetYear = txtBudgetYear.Text  'ปีงบเอกสาร
   usrACCU2241.VatFlag = mVatFlag
   usrACCU2241.VatPercent = mVatPercent
   usrACCU2241.SendFlag = mSendFlag
   usrACCU2241.chkInv = cmdChkInv.tag
   usrACCU2241.e13Flag = mE13Flag
   usrACCU2241.warnId = mWarnId
   usrACCU2241.dohId = mDohId
   
   If AccValidate_Date(mskDate.Text, lblDate.Caption, True, , False) Then usrACCU2241.RcpDate = DateDMY2YMD(mskDate.Text)
   
   usrACCU2241.rcpNo = txtRcpNo.Text
   Call usrACCU2241.ResetForm
   Call usrACCU2241.SetMode(iMode)
   Call usrACCU2241.Refresh

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnDocTypeChange")
   err.Raise gErrhandler.LastErrNo, "OnDocTypeChange", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField(Optional bClearHeader As Boolean = True)
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me.Controls
   
      If obj.name = txtRcpNo.name Or obj.name = txtBudgetYear.name Or _
         obj.name = txtDocTypeName.name Or obj.name = mskDate.name Then
         If bClearHeader Then
            Call ClearControlData(obj)
         End If
      Else
         Call ClearControlData(obj)
      End If
   Next obj
   mStatus = ""
   mPrintFlag = ""
   Call usrACCU2241.ResetForm
   Call usrACCU2241.ClearField(True)
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub EnableControl(bVal As Boolean)
On Error GoTo ErrHandle
   
   txtRcpNo.Locked = bVal
   cmdRcpNo.Enabled = Not bVal And cBoolTag(cmdRcpNo.tag)
   
   txtBudgetYear.Locked = Not bVal
   cmdDocType.Enabled = bVal
   
   mskDate.Enabled = bVal
   cmdDate.Enabled = bVal
   txtRcpDesc.Enabled = bVal
   cboPayeeName.Enabled = bVal
   txtPayeePos.Locked = Not bVal
   cboHeadName.Enabled = bVal
   txtHeadPos.Locked = Not bVal
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableControl")
   err.Raise gErrhandler.LastErrNo, "EnableControl", gErrhandler.LastErrMsg
End Sub

Private Sub SetIMode(sMode As Enum_ScrMode, Optional bClearHeader As Boolean = True)
On Error GoTo ErrHandle
   iMode = sMode
   Call SetMode(Me, iMode)
   Call usrACCU2241.SetMode(sMode)
   
   Select Case sMode
      Case Initial
         Call ClearField(bClearHeader)
         Call EnableControl(False)
                  
         txtRcpNo.Locked = False
         txtBudgetYear.Locked = True
         cmdDocType.Enabled = False
         lblStatus.Caption = ""
         txtBudgetYear.Text = ""
         txtDocTypeName.Text = ""
         mskDate.Text = gConstMskDate
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         
      Case Add, edit
         Call EnableControl(True)
         txtRcpNo.Locked = True
         cmdRcpNo.Enabled = False
         
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         
         If iMode = edit Then
            txtBudgetYear.Locked = True
            cmdDocType.Enabled = False
         Else
            Call ClearField(True)
            Call SetDefaultControl
            lblStatus.Caption = ""
         End If
         
      Case Ready
         Call EnableControl(False)
         txtRcpNo.Locked = False
         txtBudgetYear.Locked = True
         cmdDocType.Enabled = False
         If gUser.ORG_ID <> mDocOrgId Then
            cmdEdit.Enabled = False
         End If
         cmdDetail.Visible = True
         cmdDetail.Enabled = True
         
   End Select
   
   Call ChkStatus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetIMode")
   err.Raise gErrhandler.LastErrNo, "SetIMode", gErrhandler.LastErrMsg
End Sub

Private Sub ChkStatus()
On Error GoTo ErrHandle
   Dim allStatus As String
   
  If iMode = Initial Or iMode = Add Then
      lblStatus.Caption = ""
   Else
         If mStatus = "N" Then
             lblStatus.Caption = "สถานะ: ยกเลิก"
         Else
               lblStatus.Caption = ""
               'สถานะการนำส่ง
               If mGetSendFlag = "S" Then
                 allStatus = "นำส่ง / นำฝากแล้ว"
               ElseIf mGetSendFlag = "R" Then
                 allStatus = "รอนำส่ง / นำฝาก"
               ElseIf mGetSendFlag = "T" Then
                 allStatus = "ถอนเงินดอกเบี้ย - รอนำส่ง"
               Else
                allStatus = ""
               End If
                
               'สถานะการ mapping
               If mMappingFlag = "Y" Then
                  allStatus = allStatus & ", " & "Map แล้ว"
               ElseIf mMappingFlag = "N" Then
                 allStatus = allStatus & ", " & "รอ Map"
               End If
               
               'สถานะเงินประกัน
               If mRevenueTypeId = 8 Or mRevenueTypeId = 9 Or mRevenueTypeId = 10 Or mRevenueTypeId = 11 _
                  Or mRevenueTypeId = 17 Or mRevenueTypeId = 18 Then
                  If mRefundFlag = "RP" Then
                     allStatus = allStatus & " คืนเงินแล้ว"
                  ElseIf mRefundFlag = "CF" Then
                    allStatus = allStatus & " ยึดเงินแล้ว"
                  Else
                     allStatus = allStatus & " รอคืนฯ"
                  End If
               End If
               
               If allStatus <> "" Then lblStatus.Caption = "สถานะ: " & allStatus
         End If
   End If
   
   If mStatus = "N" Then
      cmdEdit.Visible = False
      cmdCancelReason.Visible = True
   Else
      cmdCancelReason.Visible = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkStatus")
   err.Raise gErrhandler.LastErrNo, "ChkStatus", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
      
      Call usrACCU2241.UnloadCtrl
      Unload frmACCS224
      Set frmACCS224 = Nothing
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_DESC", Trim$(txtRcpDesc.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAYEE_NAME", Trim$(cboPayeeName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAYEE_POS", Trim$(txtPayeePos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "HEAD_NAME", Trim$(cboHeadName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "HEAD_POS", Trim$(txtHeadPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_FLAG", IIf(mSendFlag = "R", "N", mSendFlag)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   AddVar = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
   
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not usrACCU2241.Insert(pSASD) Then GoTo BEFORE_EXIT
   
   txtRcpNo.Text = usrACCU2241.rcpNo
   InsertData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

'Private Sub mFrmPreview_UnloadForm()
'   On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'    If mFrmPreview Is Nothing Then GoTo BEFORE_EXIT
'
'   printFlag = mFrmPreview.mPrint_Flag
'
'   Set mFrmPreview = Nothing
'
'   If printFlag = "Y" Then
'       If Not A2_UpdReceipt Then GoTo BEFORE_EXIT
'       Call GetData
'   End If
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub mskDate_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDate)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_LostFocus()
On Error GoTo ErrHandle
      
   If Not AccValidate_Date(mskDate.Text, lblDate.Caption, , , False) Then GoTo BEFORE_EXIT
   
   Call usrACCU2241.OnRcpDateChange(DateDMY2YMD(mskDate.Text))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change()
On Error GoTo ErrHandle
'   If txtDocTypeName.Text <> "" Then Call ClearField(False)
'   txtDocTypeName.Text = ""
'   txtRcpNo.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle
'   If txtDocTypeName.Text <> "" Then Call ClearField(False)
'   txtDocTypeName.Text = ""
'   txtRcpNo.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_LostFocus()
On Error GoTo ErrHandle

   Call usrACCU2241.OnBudgetYearChange(txtBudgetYear.Text)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRcpNo_Change()
On Error GoTo ErrHandle

   If iMode <> Ready Then GoTo BEFORE_EXIT
   Call SetIMode(Initial, False)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRcpNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRcpNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, 13) Then GoTo BEFORE_EXIT
   If Not GetData Then GoTo BEFORE_EXIT
   mLock.UnlockUI
   If ChkSetFocus(txtRcpNo) And Not txtRcpNo.Locked Then txtRcpNo.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRcpNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function ShowLookUPAcc() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long

   Set mClsJournal = New clsAccJournal
   
   Call mClsJournal.Initialize(A2_LstReceiptJR)
   Call mClsJournal.AddHeader(txtBudgetYear.Text, gUser.ORG_ID, DateDMY2YMD(mskDate), "", "EF18")
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LST_OPTION", "2") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEPENSER_NAME", mDispensorName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", mRefDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_NO", txtRcpNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE", DateDMY2YMD(mskDate)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT", mRcpAmt) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "RETURN_SALARY_AMT", mRetSalaryAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RETURN_LIVING_AMT", mRetLivingAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LIVING_FLAG", mLivingFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CR_ACC_ID", mCrAccId) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   
   If Not mClsJournal.AddVar_A2_LstReceiptJR(pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "PAY_TYPE", mPayType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", mBookBankId) Then GoTo BEFORE_EXIT
   
   If Not mClsJournal.ShowLookUpAccJR Then GoTo BEFORE_EXIT
   
   ShowLookUPAcc = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowLookUPAcc")
   err.Raise gErrhandler.LastErrNo, "ShowLookUPAcc", gErrhandler.LastErrMsg
End Function

Private Function AddVarCancel(pSASD As Long) As Boolean
On Error GoTo ErrHandle
   
   If Not ShowLookUPAcc Then GoTo BEFORE_EXIT

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CANCEL_REASON", mCancelReason) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_ID", txtRcpNo.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not mClsJournal.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT
   
   AddVarCancel = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarCancel")
   err.Raise gErrhandler.LastErrNo, "AddVarCancel", gErrhandler.LastErrMsg
End Function

Private Function A2_CancelReceipt() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   pSASD = gSaSc.SASDAlloc
   
   If Not AddVarCancel(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_CancelReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   A2_CancelReceipt = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_CancelReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_CancelReceipt", gErrhandler.LastErrMsg
End Function

Private Function A2_GetReceipt() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   pSASD = gSaSc.SASDAlloc
     
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_NO", txtRcpNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "G") Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_GetReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mBudgetYear = gSaSc.SASDGetValue(rcode, "BUDGET_YEAR")
   mRevenueTypeId = gSaSc.SASDGetValue(rcode, "REVENUE_TYPE_ID")
   txtDocTypeName.Text = gSaSc.SASDGetValue(rcode, "REVENUE_TYPE_NAME")
   mskDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "RCP_DATE"))
   txtDocTypeName.tag = mRevenueTypeId
   txtBudgetYear.Text = mBudgetYear
   txtRcpNo.Text = gSaSc.SASDGetValue(rcode, "RCP_NO")
   
   
   A2_GetReceipt = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_GetReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_GetReceipt", gErrhandler.LastErrMsg
End Function

Private Function A2_UpdReceipt() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   pSASD = gSaSc.SASDAlloc
     
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_ID", txtRcpNo.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_NO", txtRcpNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_UpdReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   A2_UpdReceipt = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_UpdReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_UpdReceipt", gErrhandler.LastErrMsg
End Function


Private Sub usrACCU2241_InvlidPrecondition(ControlName As String)
On Error GoTo ErrHandle
   
   Select Case ControlName
      Case mskDate.name
         mLock.UnlockUI
         mskDate.SetFocus
      
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "usrACCU2241_InvlidPrecondition")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function A2_LstRevenueTypeForRcp() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim revenueType As String
   
   A2_LstRevenueTypeForRcp = False
   pSASD = gSaSc.SASDAlloc

   If mWarnType = "10" Then
      revenueType = "8"
   ElseIf mWarnType = "11" Then
      revenueType = "9"
   ElseIf mWarnType = "12" Then
      revenueType = "17"
   ElseIf mWarnType = "13" Then
      revenueType = "18"
   ElseIf mWarnType = "14" Then
      revenueType = "3"
   ElseIf mWarnType = "15" Then
      revenueType = "4"
   ElseIf mWarnType = "16" Then
      revenueType = "19"
   ElseIf mWarnType = "17" Then
      revenueType = "20"
   ElseIf mWarnType = "25" Then
      revenueType = "14"
   ElseIf mWarnType = "26" Then
      revenueType = "23"
   ElseIf mWarnType = "27" Then
      revenueType = "24"
   End If
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   
   If mWarnType = "3" Then
      If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", "4") Then GoTo BEFORE_EXIT
      If gUser.ORG_CENTER = "Y" Then
            If Not SASDAddVar(gSaSc, pSASD, "WARN_DOC_NO", mRefDonNo) Then GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", "1") Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", revenueType) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "SEND_FLAG", mSendFlag) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A2_LstRevenueTypeForRcp", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   txtDocTypeName.Text = gSaSc.SASDGetValue(rcode, "REVENUE_TYPE_NAME")
   txtDocTypeName.tag = gSaSc.SASDGetValue(rcode, "REVENUE_TYPE_ID")
   mRevenueTypeId = gSaSc.SASDGetValue(rcode, "REVENUE_TYPE_ID")
   mVatFlag = gSaSc.SASDGetValue(rcode, "VAT_FLAG")
   mVatPercent = gSaSc.SASDGetValue(rcode, "VAT_PERCENT")
   mSendFlag = gSaSc.SASDGetValue(rcode, "SEND_FLAG")

   
   Call OnDocTypeChange
   
   Select Case mRevenueTypeId
      Case 12, 13
         txtRcpDesc.Text = "รับเงินค่า " & txtDocTypeName.Text
      Case 8, 9, 10, 11, 17, 18
         txtRcpDesc.Text = "รับ" & txtDocTypeName.Text
      Case Else
          txtRcpDesc.Text = "รับเงิน" & txtDocTypeName.Text
   End Select

   A2_LstRevenueTypeForRcp = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstRevenueTypeForRcp")
   err.Raise gErrhandler.LastErrNo, "A2_LstRevenueTypeForRcp", gErrhandler.LastErrMsg
End Function


