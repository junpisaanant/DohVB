VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS506 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8670
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12135
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8670
   ScaleWidth      =   12135
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelCloseBook 
      Caption         =   "ยกเลิกการปิดสมุดบัญชี"
      Height          =   375
      Left            =   6150
      TabIndex        =   47
      Top             =   6680
      Width           =   1965
   End
   Begin VB.CommandButton cmdCancelSend 
      Caption         =   "ยกเลิกส่งส่วนกลาง"
      Height          =   375
      Left            =   4140
      TabIndex        =   46
      Top             =   6680
      Width           =   1545
   End
   Begin VB.CommandButton cmdCancelApprove 
      Caption         =   "ยกเลิกยืนยันการใช้งาน"
      Height          =   375
      Left            =   4140
      TabIndex        =   45
      Top             =   6680
      Width           =   1965
   End
   Begin VB.CommandButton cmdApprove 
      Caption         =   "ยืนยันการใช้งาน"
      Height          =   375
      Left            =   4140
      TabIndex        =   42
      Top             =   6680
      Width           =   1965
   End
   Begin VB.CommandButton cmdCloseBookBank 
      Caption         =   "ปิดสมุดบัญชี"
      Height          =   375
      Left            =   6150
      TabIndex        =   44
      Top             =   6680
      Width           =   1965
   End
   Begin VB.CommandButton cmdSend 
      Caption         =   "ส่งส่วนกลาง"
      Height          =   375
      Left            =   4140
      TabIndex        =   43
      Top             =   6680
      Width           =   1545
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8880
      TabIndex        =   15
      Top             =   6680
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   14
      Top             =   6680
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   13
      Top             =   6680
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   12
      Top             =   6680
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6705
      Left            =   0
      TabIndex        =   18
      Top             =   -90
      Width           =   11715
      Begin GridEX20.GridEX grdData 
         Height          =   2895
         Left            =   210
         TabIndex        =   3
         Top             =   750
         Width           =   11250
         _ExtentX        =   19844
         _ExtentY        =   5106
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS506.frx":0000
         FormatStyle(2)  =   "frmACCS506.frx":00E0
         FormatStyle(3)  =   "frmACCS506.frx":023C
         FormatStyle(4)  =   "frmACCS506.frx":02EC
         FormatStyle(5)  =   "frmACCS506.frx":03A0
         FormatStyle(6)  =   "frmACCS506.frx":0478
         FormatStyle(7)  =   "frmACCS506.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS506.frx":0550
      End
      Begin MSMask.MaskEdBox MskOrgCode 
         Height          =   315
         Left            =   2400
         TabIndex        =   1
         Top             =   300
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   3495
         TabIndex        =   34
         TabStop         =   0   'False
         Top             =   300
         Width           =   4785
         _ExtentX        =   8440
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   330
         Left            =   3090
         TabIndex        =   2
         Top             =   290
         Width           =   375
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   375
         Left            =   120
         TabIndex        =   20
         Top             =   6280
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9440
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   0
            Width           =   1920
            _ExtentX        =   3387
            _ExtentY        =   556
            Alignment       =   2
            BorderWidth     =   0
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6310
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   0
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   0
            Width           =   1920
            _ExtentX        =   3387
            _ExtentY        =   556
            Alignment       =   2
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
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
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   0
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5600
            TabIndex        =   24
            Top             =   0
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8480
            TabIndex        =   23
            Top             =   0
            Width           =   885
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2760
            TabIndex        =   22
            Top             =   0
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   120
            TabIndex        =   21
            Top             =   0
            Width           =   435
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   2550
         Left            =   210
         TabIndex        =   19
         Top             =   3600
         Width           =   11250
         Begin EMS.SmartTextBox txtBalanceAmt 
            Height          =   315
            Left            =   2115
            TabIndex        =   10
            Top             =   2070
            Width           =   2115
            _ExtentX        =   3731
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
            MaxLength       =   20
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
         Begin VB.ComboBox cboBankType 
            Height          =   315
            Left            =   2120
            Style           =   2  'Dropdown List
            TabIndex        =   4
            Top             =   630
            Width           =   3150
         End
         Begin EMS.SmartTextBox txtOrg 
            Height          =   315
            Left            =   2120
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   260
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtDepositExcqId 
            Height          =   315
            Left            =   6675
            TabIndex        =   7
            Top             =   1730
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   5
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
         Begin EMS.SmartTextBox txtBranch 
            Height          =   315
            Left            =   6675
            TabIndex        =   9
            Top             =   1380
            Width           =   3975
            _ExtentX        =   7011
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtAccountName 
            Height          =   315
            Left            =   2120
            TabIndex        =   5
            Top             =   1020
            Width           =   8535
            _ExtentX        =   15055
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxLength       =   150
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
         Begin VB.ComboBox cboBank 
            Height          =   315
            Left            =   2120
            TabIndex        =   8
            Text            =   "cboBank"
            Top             =   1380
            Width           =   3360
         End
         Begin MSMask.MaskEdBox mskAccountCode 
            Height          =   315
            Left            =   2120
            TabIndex        =   6
            Top             =   1730
            Width           =   1545
            _ExtentX        =   2725
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtUsableAmt 
            Height          =   315
            Left            =   6675
            TabIndex        =   11
            Top             =   2070
            Width           =   2115
            _ExtentX        =   3731
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
            MaxLength       =   20
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            Height          =   195
            Left            =   8880
            TabIndex        =   41
            Top             =   2130
            Width           =   285
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            Height          =   195
            Left            =   4290
            TabIndex        =   40
            Top             =   2130
            Width           =   285
         End
         Begin VB.Label lblUsableAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยอดเงินที่สามารถใช้ได้"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4980
            TabIndex        =   0
            Top             =   2130
            Width           =   1605
         End
         Begin VB.Label lblBalanceAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยอดเงินตั้งต้นของสมุดบัญชี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   155
            TabIndex        =   39
            Top             =   2130
            Width           =   1875
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสศูนย์ต้นทุน"
            Height          =   195
            Left            =   930
            TabIndex        =   37
            Top             =   320
            Width           =   1080
         End
         Begin VB.Label lblAccountType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทบัญชี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1130
            TabIndex        =   36
            Top             =   690
            Width           =   900
         End
         Begin VB.Label lblCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสเงินฝากคลัง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5475
            TabIndex        =   35
            Top             =   1790
            Width           =   1110
         End
         Begin VB.Label lblBranch 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สาขา"
            Height          =   195
            Left            =   6255
            TabIndex        =   28
            Top             =   1440
            Width           =   330
         End
         Begin VB.Label lblBank 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บัญชีธนาคาร"
            Height          =   195
            Left            =   1130
            TabIndex        =   27
            Top             =   1440
            Width           =   900
         End
         Begin VB.Label lblAccount_Code 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่บัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1325
            TabIndex        =   26
            Top             =   1790
            Width           =   705
         End
         Begin VB.Label lblAccountName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อบัญชี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1490
            TabIndex        =   25
            Top             =   1080
            Width           =   540
         End
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงานเจ้าของสมุดบัญชี"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   495
         TabIndex        =   33
         Top             =   360
         Width           =   1830
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   17
      Top             =   6680
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10320
      TabIndex        =   16
      Top             =   6680
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS506"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmACCS506"
Private Const SCREEN_ID As String = "ACCS506"
Private Const TITLE_NAME As String = "ข้อมูลสมุดบัญชีเงินฝากธนาคาร"
Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private mClsOrg As clsOrg
Private mBankId() As String
Private mBankName() As String
Private mBookBankNoMaxUnit() As String
Private mFirstLoad As Boolean

Private iMode As Enum_ScrMode
Private firstLoad As Boolean

Public mAccountStyle As String
Public mAccountFormat As String

Private Enum COL
   BOOK_BANK_TYPE_NAME = 0
   BOOK_BANK_NAME
   BOOK_BANK
   BANK_NAME
   Status
   branch_name
   DEPOSIT_EXCQ_ID
   BOOK_BANK_NO
   ORG_ID
   ORG_CODE
   ORG_NAME
   BOOK_BANK_TYPE
   BANK_ID
   BOOK_BANK_ID
   Create_User
   CREATE_DATETIME
   Update_User
   UPDATE_DATETIME
   BALANCE_AMT
   USEABLE_AMT
   STATUS_FLAG
   count
End Enum

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If obj.name <> txtOrg.name And obj.name <> txtOrgName.name And obj.name <> MskOrgCode.name Then
         Call ClearControlData(obj)
      End If
   Next obj
   txtOrg.Text = mClsOrg.FUND_CODE
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetControl(pFlag As Boolean)
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Locked = Not pFlag
      End If

      If TypeOf obj Is CheckBox Then
         obj.Enabled = pFlag
      End If
      
      If TypeOf obj Is ComboBox Then
         obj.Enabled = pFlag
      End If
   Next

   mskAccountCode.Enabled = pFlag
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControl")
   Err.Raise gErrhandler.LastErrNo, "SetControl", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim iBookBankNoMaxUnit As Integer
   Dim sAccountStyle As String
   Dim sAccountFormat As String
   Dim i As Integer
   
   ValidateData = False

   If cboBankType.listindex < 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblAccountType.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboBankType.Enabled Then cboBankType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtAccountName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblAccountName.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAccountName.Enabled Then txtAccountName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If gUser.ORG_CENTER = "Y" Then
      Select Case cboBankType.listindex
         Case 0, 1, 2, 5, 6 'BOOK_BANK_TYPE = S, M, C, O, K

            Call GetListIndexByText(cboBank)
            If cboBank.listindex < 0 Then
               Call GetResMsg(0, GetMsg(Missing_Data, lblBank.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If cboBank.Enabled Then cboBank.SetFocus
               GoTo BEFORE_EXIT
            End If

            If txtBranch.Text = "" Then
               Call GetResMsg(0, GetMsg(Missing_Data, lblBranch.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtBranch.Enabled Then txtBranch.SetFocus
               GoTo BEFORE_EXIT
            End If

            iBookBankNoMaxUnit = GetAccountFormat(cboBank, sAccountStyle, sAccountFormat)
            If mskAccountCode.Text = sAccountStyle Then
               Call GetResMsg(0, GetMsg(Missing_Data, lblAccount_Code.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If mskAccountCode.Enabled Then mskAccountCode.SetFocus
               GoTo BEFORE_EXIT
            Else
               If Len(Trim$(Replace(Replace(mskAccountCode.Text, "-", ""), "_", ""))) <> iBookBankNoMaxUnit Then
                  Call GetResMsg(0, GetMsg(Invalid_Data, lblAccount_Code.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  If mskAccountCode.Enabled Then mskAccountCode.SetFocus
                  GoTo BEFORE_EXIT
               End If
            End If
         Case 3, 4 ''BOOK_BANK_TYPE = E, T
            If txtDepositExcqId.Text = "" Then
               Call GetResMsg(0, GetMsg(Missing_Data, lblCode.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtDepositExcqId.Enabled Then txtDepositExcqId.SetFocus
               GoTo BEFORE_EXIT
            End If
            If Len(txtDepositExcqId.Text) <> 5 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, lblCode.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtDepositExcqId.Enabled Then txtDepositExcqId.SetFocus
               GoTo BEFORE_EXIT
            End If
            
      End Select
   Else
      Select Case cboBankType.listindex
         Case 0, 1, 2, 4, 5 'BOOK_BANK_TYPE = S, M, C, O, K

            Call GetListIndexByText(cboBank)
            If cboBank.listindex < 0 Then
               Call GetResMsg(0, GetMsg(Missing_Data, lblBank.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If cboBank.Enabled Then cboBank.SetFocus
               GoTo BEFORE_EXIT
            End If

            If txtBranch.Text = "" Then
               Call GetResMsg(0, GetMsg(Missing_Data, lblBranch.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtBranch.Enabled Then txtBranch.SetFocus
               GoTo BEFORE_EXIT
            End If

            iBookBankNoMaxUnit = GetAccountFormat(cboBank, sAccountStyle, sAccountFormat)
            If mskAccountCode.Text = sAccountStyle Then
               Call GetResMsg(0, GetMsg(Missing_Data, lblAccount_Code.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If mskAccountCode.Enabled Then mskAccountCode.SetFocus
               GoTo BEFORE_EXIT
            Else
               If Len(Trim$(Replace(Replace(mskAccountCode.Text, "-", ""), "_", ""))) <> iBookBankNoMaxUnit Then
                  Call GetResMsg(0, GetMsg(Invalid_Data, lblAccount_Code.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  If mskAccountCode.Enabled Then mskAccountCode.SetFocus
                  GoTo BEFORE_EXIT
               End If
            End If
         Case 3 'BOOK_BANK_TYPE = T
            If txtDepositExcqId.Text = "" Then
               Call GetResMsg(0, GetMsg(Missing_Data, lblCode.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtDepositExcqId.Enabled Then txtDepositExcqId.SetFocus
               GoTo BEFORE_EXIT
            End If
            If Len(txtDepositExcqId.Text) <> 5 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, lblCode.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtDepositExcqId.Enabled Then txtDepositExcqId.SetFocus
               GoTo BEFORE_EXIT
            End If
            
      End Select
   End If
   
   If Trim$(txtBalanceAmt.Text) = "" Then
      MsgBox GetMsg(Missing_Data, lblBalanceAmt.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtBalanceAmt.Visible And txtBalanceAmt.Enabled Then
         txtBalanceAmt.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
'   If CDbl(Unformat_Money(txtBalanceAmt.Text)) = 0 Then
'      MsgBox "ข้อมูล" & lblBalanceAmt.Caption & "ไม่ถูกต้อง " & lblBalanceAmt.Caption & "ต้องมากกว่า 0 โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
'      mLock.UnlockUI
'      If txtBalanceAmt.Visible And txtBalanceAmt.Enabled Then
'         txtBalanceAmt.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
   
   If Trim$(txtUsableAmt.Text) = "" Then
      MsgBox GetMsg(Missing_Data, lblUsableAmt.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtUsableAmt.Visible And txtUsableAmt.Enabled Then
         txtUsableAmt.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
'   If CDbl(Unformat_Money(txtUsableAmt.Text)) = 0 Then
'      MsgBox "ข้อมูล" & lblUsableAmt.Caption & "ไม่ถูกต้อง " & lblUsableAmt.Caption & "ต้องมากกว่า 0 โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
'      mLock.UnlockUI
'      If txtUsableAmt.Visible And txtUsableAmt.Enabled Then
'         txtUsableAmt.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
   
   If CDbl(Unformat_Money(txtUsableAmt.Text)) > CDbl(Unformat_Money(txtBalanceAmt.Text)) Then
      MsgBox "ข้อมูลไม่ถูกต้อง ยอดเงินที่ใช้ได้ต้องไม่มากกว่ายอดเงินตั้งต้นของสมุดบัญชี โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtUsableAmt.Visible And txtUsableAmt.Enabled Then
         txtUsableAmt.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SetFocusGrid()
On Error GoTo ErrHandle

   Dim i As Long
   Dim sAccountStyle As String
   Dim sAccountFormat As String

   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   If grdData.row < 1 Then GoTo BEFORE_EXIT
   
   i = grdData.row

   If grdData.row = -1 Then
      grdData.row = 0
   End If

   cboBankType.Text = mCArray(grdData.row, COL.BOOK_BANK_TYPE_NAME)
   txtAccountName.Text = mCArray(grdData.row, COL.BOOK_BANK_NAME)
   cboBank.Text = mCArray(grdData.row, COL.BANK_NAME)
   txtBranch.Text = mCArray(grdData.row, COL.branch_name)

   Call GetAccountFormat(cboBank, sAccountStyle, sAccountFormat)
   mskAccountCode.Mask = sAccountFormat
   mskAccountCode.Text = sAccountStyle
   mskAccountCode.Text = IIf(mCArray(grdData.row, COL.BOOK_BANK_NO) = "", sAccountStyle, mCArray(grdData.row, COL.BOOK_BANK_NO))
   txtDepositExcqId.Text = mCArray(grdData.row, COL.DEPOSIT_EXCQ_ID)
   txtBalanceAmt.Text = mCArray(grdData.row, COL.BALANCE_AMT)
   txtUsableAmt.Text = mCArray(grdData.row, COL.USEABLE_AMT)

   txtCreateUser.Text = mCArray(grdData.row, COL.Create_User)
   txtCreateDate.Text = mCArray(grdData.row, COL.CREATE_DATETIME)
   txtUpdateUser.Text = mCArray(grdData.row, COL.Update_User)
   txtUpdateDate.Text = mCArray(grdData.row, COL.UPDATE_DATETIME)
   
   txtOrg.Text = mClsOrg.FUND_CODE

   Call checkBankType
   Call CheckStatusMode

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   Err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub CheckStatusMode()
On Error GoTo ErrHandle

   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If iMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   
   Dim i As Long
   
   Call ChkOrg
   i = grdData.row
   
   Select Case mCArray(i, COL.STATUS_FLAG)
      Case "O"
            If gUser.IsOrgCenter Then
               If mClsOrg.ORG_ID = gUser.ORG_ID Then
                  cmdApprove.Visible = True
                  cmdApprove.Enabled = True
                  cmdCancelApprove.Visible = False
                  
                  'Edited By Booboo 2012-08-10
                  cmdSend.Visible = False
                  cmdSend.Enabled = False
                  cmdCancelSend.Visible = False
                  cmdCancelSend.Enabled = False
               Else
                  cmdSend.Visible = False
                  cmdCancelSend.Visible = False
                  cmdApprove.Visible = False
                  cmdCancelApprove.Visible = False
               End If
            Else
               cmdSend.Visible = True
               cmdSend.Enabled = True
               cmdCancelSend.Visible = False
               cmdApprove.Visible = False
               cmdCancelApprove.Visible = False
            End If
                  
         If mClsOrg.ORG_ID = gUser.ORG_ID Then
            cmdEdit.Enabled = True
            cmdDelete.Enabled = True
         End If
         
         cmdCloseBookBank.Visible = False
         cmdCancelCloseBook.Visible = False
         
      Case "S"    'สถานะส่งส่วนกลาง
         
         If gUser.IsOrgCenter Then
            cmdSend.Visible = False
            cmdApprove.Visible = True
            cmdApprove.Enabled = True
            cmdCancelApprove.Visible = False
         Else
            cmdSend.Visible = False
            cmdCancelSend.Visible = True
            cmdCancelSend.Enabled = True
            cmdApprove.Visible = False
            cmdCancelApprove.Visible = False
         End If
                  
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
         cmdCloseBookBank.Visible = False
         cmdCancelCloseBook.Visible = False
                  
      Case "Y"   'สถานะยืนยันการใช้งานแล้ว
      
         If gUser.IsOrgCenter Then
            cmdSend.Visible = False
            cmdCancelSend.Visible = False
            cmdApprove.Visible = False
            cmdCancelApprove.Visible = True
            cmdCancelApprove.Enabled = True
         Else
            cmdSend.Visible = False
            cmdCancelSend.Visible = False
            cmdApprove.Visible = False
            cmdCancelApprove.Visible = False
         End If
         
         If mClsOrg.ORG_ID = gUser.ORG_ID Then
            cmdCloseBookBank.Caption = "ปิดสมุดบัญชี"
            cmdCloseBookBank.Visible = True
            cmdCloseBookBank.Enabled = True
            cmdCancelCloseBook.Visible = False
         Else
            cmdCloseBookBank.Visible = False
            cmdCancelCloseBook.Visible = False
         End If
         
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
         
      Case "N"  'สถานะปิดสมุดบัญชี
         If mClsOrg.ORG_ID = gUser.ORG_ID Then
            cmdCloseBookBank.Visible = False
            cmdCloseBookBank.Enabled = False
            cmdCancelCloseBook.Visible = True
            cmdCancelCloseBook.Enabled = True
         Else
            cmdCloseBookBank.Visible = False
            cmdCancelCloseBook.Visible = False
         End If
         
         cmdSend.Visible = False
         cmdCancelSend.Visible = False
         cmdApprove.Visible = False
         cmdCancelApprove.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckStatusMode")
   Err.Raise gErrhandler.LastErrNo, "CheckStatusMode", gErrhandler.LastErrMsg
End Sub


Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทบัญชี", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อบัญชี", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บัญชี/รหัสเงินฝากคลัง", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "บัญชีธนาคาร", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignCenter)
   
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.Init(COL.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

   grdData.Columns(1).Width = 2130
   grdData.Columns(2).Width = 2655
   grdData.Columns(3).Width = 2000
   grdData.Columns(4).Width = 2400
   grdData.Columns(5).Width = 1500

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pdata() As String
   Dim sAccCategoryID As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
      
   LoadData = False

   mCArray.Clear
   mCGridEX.Rebind
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A5_LstBookBank", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If mFirstLoad Then
      If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If
   
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, rcode)

   Call cls.SetValue(COL.BOOK_BANK_ID, "BOOK_BANK_ID")
   Call cls.SetValue(COL.ORG_ID, "ORG_ID")
   Call cls.SetValue(COL.ORG_CODE, "ORG_CODE")
   Call cls.SetValue(COL.ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.BOOK_BANK_NAME, "BOOK_BANK_NAME")
   Call cls.SetValue(COL.BOOK_BANK_TYPE, "BOOK_BANK_TYPE")
   Call cls.SetValue(COL.BOOK_BANK_NO, "BOOK_BANK_NO")
   Call cls.SetValue(COL.BANK_ID, "BANK_ID")
   Call cls.SetValue(COL.BANK_NAME, "BANK_NAME")
   Call cls.SetValue(COL.branch_name, "BRANCH_NAME")
   Call cls.SetValue(COL.DEPOSIT_EXCQ_ID, "DEPOSIT_EXCQ_ID")
   Call cls.SetValue(COL.STATUS_FLAG, "STATUS")
   Call cls.SetValue(COL.Create_User, "CREATE_USER")
   Call cls.SetValue(COL.CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL.Update_User, "UPDATE_USER")
   Call cls.SetValue(COL.UPDATE_DATETIME, "UPDATE_DATETIME")
   Call cls.SetValue(COL.BALANCE_AMT, "BALANCE_AMT")
   Call cls.SetValue(COL.USEABLE_AMT, "USABLE_AMT")
   
   ReDim pdata(COL.count)
   For i = 0 To RowCount - 1
      pdata(COL.BOOK_BANK_NAME) = cls.GetValue(COL.BOOK_BANK_NAME)
      pdata(COL.BOOK_BANK_NO) = Format_BookBankNo(cls.GetValue(COL.BOOK_BANK_NO))
      pdata(COL.BANK_NAME) = cls.GetValue(COL.BANK_NAME)
      pdata(COL.branch_name) = cls.GetValue(COL.branch_name)
      pdata(COL.DEPOSIT_EXCQ_ID) = cls.GetValue(COL.DEPOSIT_EXCQ_ID)
      
      pdata(COL.STATUS_FLAG) = cls.GetValue(COL.STATUS_FLAG)
      
      Select Case pdata(COL.STATUS_FLAG)
         Case "O"
            pdata(COL.Status) = "จัดทำ"
         Case "S"
            pdata(COL.Status) = "ส่งส่วนกลาง"
         Case "Y"
            pdata(COL.Status) = "ส่วนกลางยืนยันแล้ว"
         Case "N"
            pdata(COL.Status) = "ปิดสมุดบัญชีแล้ว"
      End Select

      pdata(COL.BOOK_BANK_ID) = cls.GetValue(COL.BOOK_BANK_ID)
      pdata(COL.ORG_ID) = cls.GetValue(COL.ORG_ID)
      pdata(COL.ORG_CODE) = cls.GetValue(COL.ORG_CODE)
      pdata(COL.ORG_NAME) = cls.GetValue(COL.ORG_NAME)
      
      pdata(COL.BOOK_BANK_TYPE) = cls.GetValue(COL.BOOK_BANK_TYPE)
      Select Case pdata(COL.BOOK_BANK_TYPE)
         Case BOOK_BANK_TYPE_S
            pdata(COL.BOOK_BANK_TYPE_NAME) = BOOK_BANK_TYPE_S_NAME
            pdata(COL.BOOK_BANK) = pdata(COL.BOOK_BANK_NO)
         Case BOOK_BANK_TYPE_M
            pdata(COL.BOOK_BANK_TYPE_NAME) = BOOK_BANK_TYPE_M_NAME
            pdata(COL.BOOK_BANK) = pdata(COL.BOOK_BANK_NO)
         Case BOOK_BANK_TYPE_C
            pdata(COL.BOOK_BANK_TYPE_NAME) = BOOK_BANK_TYPE_C_NAME
            pdata(COL.BOOK_BANK) = pdata(COL.BOOK_BANK_NO)
         Case BOOK_BANK_TYPE_E
            pdata(COL.BOOK_BANK_TYPE_NAME) = BOOK_BANK_TYPE_E_NAME
            pdata(COL.BOOK_BANK) = pdata(COL.DEPOSIT_EXCQ_ID)
         Case BOOK_BANK_TYPE_T
            pdata(COL.BOOK_BANK_TYPE_NAME) = BOOK_BANK_TYPE_T_NAME
            pdata(COL.BOOK_BANK) = pdata(COL.DEPOSIT_EXCQ_ID)
         Case BOOK_BANK_TYPE_O
            pdata(COL.BOOK_BANK_TYPE_NAME) = BOOK_BANK_TYPE_O_NAME
            pdata(COL.BOOK_BANK) = pdata(COL.BOOK_BANK_NO)
         Case BOOK_BANK_TYPE_K
            pdata(COL.BOOK_BANK_TYPE_NAME) = BOOK_BANK_TYPE_K_NAME
            pdata(COL.BOOK_BANK) = pdata(COL.BOOK_BANK_NO)
      End Select
      
      pdata(COL.BANK_ID) = cls.GetValue(COL.BANK_ID)
      pdata(COL.Create_User) = cls.GetValue(COL.Create_User)
      pdata(COL.CREATE_DATETIME) = modDate.ThaiDate(cls.GetValue(COL.CREATE_DATETIME))
      pdata(COL.Update_User) = cls.GetValue(COL.Update_User)
      pdata(COL.UPDATE_DATETIME) = modDate.ThaiDate(cls.GetValue(COL.UPDATE_DATETIME))
      pdata(COL.BALANCE_AMT) = Format_Money(cls.GetValue(COL.BALANCE_AMT))
      pdata(COL.USEABLE_AMT) = Format_Money(cls.GetValue(COL.USEABLE_AMT))

      mCArray.Add pdata
   Next i


   mCGridEX.Rebind
   
   Call CheckStatusMode
   LoadData = True

BEFORE_EXIT:
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadComboData()
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim bankCount As Long

   Dim cls As clsPipeData

   Dim BankID As Long
   Dim BankName As Long
   Dim BookBankNoMaxUnit As Long
   Dim i As Long

   BankID = 0
   BankName = 1
   BookBankNoMaxUnit = 2
   bankCount = 3

   cboBank.Clear

   'บัญชีธนาคาร
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, "A5_LstBankCbo", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, bankCount, rcode) Then
      GoTo BEFORE_EXIT
   End If

   Call cls.SetValue(BankID, "BANK_ID")
   Call cls.SetValue(BankName, "BANK_NAME_TH")
   Call cls.SetValue(BookBankNoMaxUnit, "BOOK_BANK_NO_MAX_UNIT")

   ReDim mBankId(RowCount)
   ReDim mBankName(RowCount)
   ReDim mBookBankNoMaxUnit(RowCount)
   cboBank.AddItem ""
   For i = 0 To RowCount - 1
      mBankId(i) = cls.GetValue(BankID)
      mBankName(i) = cls.GetValue(BankName)
      mBookBankNoMaxUnit(i) = cls.GetValue(BookBankNoMaxUnit)
      cboBank.AddItem (mBankName(i))
   Next i

   'ประเภทบัญชี
   cboBankType.AddItem BOOK_BANK_TYPE_S_NAME
   cboBankType.AddItem BOOK_BANK_TYPE_M_NAME
   cboBankType.AddItem BOOK_BANK_TYPE_C_NAME
   If gUser.ORG_CENTER = "Y" Then
      cboBankType.AddItem BOOK_BANK_TYPE_E_NAME
   End If
   cboBankType.AddItem BOOK_BANK_TYPE_T_NAME
   cboBankType.AddItem BOOK_BANK_TYPE_O_NAME
   cboBankType.AddItem BOOK_BANK_TYPE_K_NAME

BEFORE_EXIT:
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "loadcombodata")
   Err.Raise gErrhandler.LastErrNo, "loadcombodata", gErrhandler.LastErrMsg
End Function

Private Function SaveData(Optional sUpdFlag As String = "E") As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   Dim sBookBankId As String
   Dim sOrgID As String
   Dim sBookBankName As String
   Dim sBookBankType As String
   Dim sBookBankNo As String
   Dim sBankID As String
   Dim sBranchName As String
   Dim sDepositExcqID As String
   Dim sBalanceAmt As String
   Dim sUsableAmt As String
   Dim Status As String
   Dim pMsgDetail  As String
   Dim pMsg As String
   Dim pCode As String
   Dim i As Long

   SaveData = False

   sOrgID = gUser.ORG_ID
   sBookBankName = Trim$(txtAccountName.Text)
      
   If gUser.ORG_CENTER = "Y" Then
      Select Case cboBankType.listindex
         Case 0 '"ออมทรัพย์ - เงินเดือนลูกจ้าง"
            sBookBankType = "S"
         Case 1 '"ออมทรัพย์ - เงินทดรองจ่าย"
            sBookBankType = "M"
         Case 2 '"กระแสรายวัน GFMIS"
            sBookBankType = "C"
         Case 3 '"เงินฝากกระทรวงการคลัง"
            sBookBankType = "E"
         Case 4 '"เงินฝากคลังจังหวัด"
            sBookBankType = "T"
         Case 5 '"เงินฝากธนาคารออมสิน"
            sBookBankType = "O"
         Case 6 ''"กระแสรายวัน KTB Corp. Online"
            sBookBankType = "K"
      End Select
   Else
      Select Case cboBankType.listindex
         Case 0 '"ออมทรัพย์ - เงินเดือนลูกจ้าง"
            sBookBankType = "S"
         Case 1 '"ออมทรัพย์ - เงินทดรองจ่าย"
            sBookBankType = "M"
         Case 2 '"กระแสรายวัน GFMIS"
            sBookBankType = "C"
         Case 3 '"เงินฝากคลังจังหวัด"
            sBookBankType = "T"
         Case 4 '"เงินฝากธนาคารออมสิน"
            sBookBankType = "O"
         Case 5 ''"กระแสรายวัน KTB Corp. Online"
            sBookBankType = "K"
      End Select
   End If

   sBookBankNo = Unformat_BookBankNo(Trim$(mskAccountCode.Text))

   For i = 0 To cboBank.ListCount - 1
      If mBankName(i) = cboBank.Text And cboBank.Text <> "" Then
         sBankID = mBankId(i)
         Exit For
      End If
   Next i

   sBranchName = Trim$(txtBranch.Text)
   sDepositExcqID = Trim$(txtDepositExcqId.Text)

   sBalanceAmt = Unformat_Money(Trim$(txtBalanceAmt.Text))
   sUsableAmt = Unformat_Money(Trim$(txtUsableAmt.Text))

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_NAME", sBookBankName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_TYPE", sBookBankType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_NO", sBookBankNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BANK_ID", sBankID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BRANCH_NAME", sBranchName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEPOSIT_EXCQ_ID", sDepositExcqID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", Status) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BALANCE_AMT", sBalanceAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USABLE_AMT", sUsableAmt) Then GoTo BEFORE_EXIT

   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "A5_InsBookBank", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode, , , , True) Then GoTo BEFORE_EXIT
   Else
      sBookBankId = Trim$(mCArray.data(grdData.RowIndex(grdData.row), COL.BOOK_BANK_ID))
      If Not SASDAddVar(gSaSc, pSASD, "UPD_OPTION", sUpdFlag) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", sBookBankId) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "A5_UpdBookBank", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode, , , , True) Then GoTo BEFORE_EXIT
   End If

   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Function ApproveData(sUpdFlag As String) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   Dim sUpdOption As String
   Dim sOrgCenter As String
   Dim sBookBankId As String
   Dim sOrgID As String
   Dim sBookBankName As String

   ApproveData = False

   sOrgCenter = gUser.ORG_CENTER
   sBookBankId = mCArray(grdData.row, COL.BOOK_BANK_ID)
   sOrgID = gUser.ORG_ID
   sBookBankName = mCArray(grdData.row, COL.BOOK_BANK_NAME)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "UPD_OPTION", sUpdFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", sOrgCenter) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", sBookBankId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_NAME", sBookBankName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_TYPE", mCArray(grdData.row, COL.BOOK_BANK_TYPE)) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A5_ApprBookBank", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode, , , , True) Then GoTo BEFORE_EXIT

   ApproveData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ApproveData")
   Err.Raise gErrhandler.LastErrNo, "ApproveData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sOrgID As String
   Dim sBookBankId As String

   DeleteData = False
   sOrgID = Trim$(mCArray.data(grdData.RowIndex(grdData.row), COL.ORG_ID))
   sBookBankId = Trim$(mCArray.data(grdData.RowIndex(grdData.row), COL.BOOK_BANK_ID))
   

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", sBookBankId) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A5_DelBookBank", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode, , , , True) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   MskOrgCode.tabIndex = Index
   Index = Index + 1
   cmdOrg.tabIndex = Index
   Index = Index + 1
   txtOrgName.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   cboBankType.tabIndex = Index
   Index = Index + 1
   txtAccountName.tabIndex = Index
   Index = Index + 1
   cboBank.tabIndex = Index
   Index = Index + 1
   txtBranch.tabIndex = Index
   Index = Index + 1
   mskAccountCode.tabIndex = Index
   Index = Index + 1
   txtDepositExcqId.tabIndex = Index
   Index = Index + 1
   txtBalanceAmt.tabIndex = Index
   Index = Index + 1
   txtUsableAmt.tabIndex = Index
   Index = Index + 1
   cmdAdd.tabIndex = Index
   Index = Index + 1
   cmdEdit.tabIndex = Index
   Index = Index + 1
   cmdDelete.tabIndex = Index
   Index = Index + 1
   cmdSave.tabIndex = Index
   Index = Index + 1
   cmdCancel.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub checkBankType()
On Error GoTo ErrHandle

   If gUser.ORG_CENTER = "Y" Then
      Select Case cboBankType.listindex
         Case 0, 1, 2, 5, 6 'BOOK_BANK_TYPE = S, M, C, O, K
            If iMode = Initial Or iMode = Ready Then
               mskAccountCode.Enabled = False
               cboBank.Enabled = False
            Else
               mskAccountCode.Enabled = True
               cboBank.Enabled = True
            End If
            txtBranch.Enabled = True
            txtAccountName.Enabled = True
            txtDepositExcqId.Enabled = False
            lblAccount_Code.ForeColor = &HFF0000
            lblBank.ForeColor = &HFF0000
            lblBranch.ForeColor = &HFF0000
            lblCode.ForeColor = &H0&
         Case 3, 4 'BOOK_BANK_TYPE = E, T
            mskAccountCode.Enabled = False
            cboBank.Enabled = False
            txtBranch.Enabled = False
            txtAccountName.Enabled = True
            txtDepositExcqId.Enabled = True
            lblAccount_Code.ForeColor = &H0&
            lblBank.ForeColor = &H0&
            lblBranch.ForeColor = &H0&
            lblCode.ForeColor = &HFF0000
      End Select
   Else
      Select Case cboBankType.listindex
         Case 0, 1, 2, 4, 5 'BOOK_BANK_TYPE = S, M, C, O, K
            If iMode = Initial Or iMode = Ready Then
               mskAccountCode.Enabled = False
               cboBank.Enabled = False
            Else
               mskAccountCode.Enabled = True
               cboBank.Enabled = True
            End If
            txtBranch.Enabled = True
            txtAccountName.Enabled = True
            txtDepositExcqId.Enabled = False
            lblAccount_Code.ForeColor = &HFF0000
            lblBank.ForeColor = &HFF0000
            lblBranch.ForeColor = &HFF0000
            lblCode.ForeColor = &H0&
         Case 3 'BOOK_BANK_TYPE = T
            mskAccountCode.Enabled = False
            cboBank.Enabled = False
            txtBranch.Enabled = False
            txtAccountName.Enabled = True
            txtDepositExcqId.Enabled = True
            lblAccount_Code.ForeColor = &H0&
            lblBank.ForeColor = &H0&
            lblBranch.ForeColor = &H0&
            lblCode.ForeColor = &HFF0000
      End Select
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "checkBankType")
   Err.Raise gErrhandler.LastErrNo, "checkBankType", gErrhandler.LastErrMsg
End Sub

Private Sub cboBank_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub
   Dim sAccountStyle As String
   Dim sAccountFormat As String
   
   Call GetListIndexByText(cboBank)
   If cboBank.listindex < 0 Then GoTo BEFORE_EXIT
   Call GetAccountFormat(cboBank, sAccountStyle, sAccountFormat)
   mskAccountCode.Mask = sAccountFormat
   mskAccountCode.Text = sAccountStyle
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBank_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdApprove_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim str As String
   str = txtAccountName.Text
   
'   If mCArray(grdData.row, COL.STATUS_FLAG) = "S" Then
      If Not ApproveData("A") Then
         GoTo BEFORE_EXIT
      End If
'   ElseIf mCArray(grdData.row, COL.STATUS_FLAG) = "Y" Then
'      If Not ApproveData("C") Then
'         GoTo BEFORE_EXIT
'      End If
'   End If
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   grdData.row = mCArray.FindPattern(COL.BOOK_BANK_NAME, str)
   
   Call CheckStatusMode

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdApprove_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelApprove_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Confirmation, "ยกเลิกยืนยันการใช้งาน"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   
   Dim str As String
   str = txtAccountName.Text
      
   If Not ApproveData("C") Then
      GoTo BEFORE_EXIT
   End If
      
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   grdData.row = mCArray.FindPattern(COL.BOOK_BANK_NAME, str)
   
   Call CheckStatusMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelApprove_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelCloseBook_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(GetMsg(Confirmation, "ยกเลิกการปิดสมุดบัญชี"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT

   Dim str As String
   str = txtAccountName.Text
   
   If Not ApproveData("U") Then
      GoTo BEFORE_EXIT
   End If
      
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   grdData.row = mCArray.FindPattern(COL.BOOK_BANK_NAME, str)
   
   Call CheckStatusMode

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelCloseBook_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelSend_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim str As String
   str = txtAccountName.Text
   
   If Not SaveData("C") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   grdData.row = mCArray.FindPattern(COL.BOOK_BANK_NAME, str)
   
   Call CheckStatusMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelSend_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCloseBookBank_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(GetMsg(Confirmation, "ปิดสมุดบัญชี"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT

   Dim str As String
   str = txtAccountName.Text
   

      If Not ApproveData("N") Then
         GoTo BEFORE_EXIT
      End If
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   grdData.row = mCArray.FindPattern(COL.BOOK_BANK_NAME, str)
   
   Call CheckStatusMode

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCloseBookBank_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSend_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim str As String
   str = txtAccountName.Text
   
'   If mCArray(grdData.row, COL.STATUS_FLAG) = "O" Then
      If Not SaveData("S") Then
         GoTo BEFORE_EXIT
      End If
'   ElseIf mCArray(grdData.row, COL.STATUS_FLAG) = "S" Then
'      If Not SaveData("C") Then
'         GoTo BEFORE_EXIT
'      End If
'   End If
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   grdData.row = mCArray.FindPattern(COL.BOOK_BANK_NAME, str)
   
   Call CheckStatusMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSend_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   
   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS506 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Call SetFocusGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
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

   
   If Not OnCmdOrgClick(MskOrgCode, txtOrgName, mClsOrg) Then
      GoTo BEFORE_EXIT
   End If
   txtOrg.Text = mClsOrg.FUND_CODE
   Call GetData
   Call ChkOrg
   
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

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

Dim sYear As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If txtOrgName.Text = "" Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "หน่วยงานเจ้าของสมุดบัญชี", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtOrgName.Enabled Then txtOrgName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   iMode = Add
   
   Call ClearField
   Call SetControl(True)
   
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   MskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   Call GetOrg_Acc(mClsOrg, MskOrgCode)
   txtOrg.Text = mClsOrg.FUND_CODE
   
   mskAccountCode.Enabled = True
   txtDepositExcqId.Enabled = True
   cboBank.Enabled = True
   txtBranch.Enabled = True
   
   mLock.UnlockUI
   If cboBankType.Enabled Then cboBankType.SetFocus
   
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

Private Sub cboBankType_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call checkBankType
   If gUser.ORG_CENTER = "Y" Then
      Select Case cboBankType.listindex
         Case 0, 1, 2, 5, 6 'BOOK_BANK_TYPE = S, M, C, O, K
            txtDepositExcqId.Text = ""
         Case 3, 4 'BOOK_BANK_TYPE = E, T
            mskAccountCode.Mask = ""
            mskAccountCode.Text = ""
'            mskAccountCode.Text = gConstAccount
            cboBank.listindex = -1
            cboBank.Text = ""
            txtBranch.Text = ""
      End Select
   Else
      Select Case cboBankType.listindex
         Case 0, 1, 2, 4, 5 'BOOK_BANK_TYPE = S, M, C, O, K
            txtDepositExcqId.Text = ""
         Case 3 'BOOK_BANK_TYPE = T
            mskAccountCode.Mask = ""
            mskAccountCode.Text = ""
'            mskAccountCode.Text = gConstAccount
            cboBank.listindex = -1
            cboBank.Text = ""
            txtBranch.Text = ""
      End Select
   End If
   
   If cboBankType.Text = BOOK_BANK_TYPE_M_NAME Then
      If gUser.IsOrgCenter Then
         txtBalanceAmt.Text = Format_Money("200000")
         txtUsableAmt.Text = Format_Money("200000")
      Else
         txtBalanceAmt.Text = Format_Money("50000")
         txtUsableAmt.Text = Format_Money("50000")
      End If
   Else
      txtBalanceAmt.Text = ""
      txtUsableAmt.Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBankType_Click")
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
      
   If grdData.ItemCount = 0 Then
      Call ClearField
      iMode = Initial
   Else
      iMode = Ready
   End If
   
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call SetControl(False)
   Call SetFocusGrid
      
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim str As String
   
   str = txtAccountName.Text
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
   Else
      iMode = Ready
   End If
   
   Call SetFocusGrid
   Call SetControl(False)
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   grdData.row = mCArray.FindPattern(COL.BOOK_BANK_NAME, str)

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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = edit
   
   Call SetControl(True)
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call checkBankType
   
   mLock.UnlockUI
   If cboBankType.Visible And cboBankType.Enabled Then
      cboBankType.SetFocus
   End If
   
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   
   
   Dim sRow As String
   sRow = grdData.row
   
   Dim sDetail As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call LoadData
   If Not grdData.ItemCount > 0 Then
      Call ClearField
      iMode = Initial
      mLock.UnlockUI
   Else
      grdData.row = sRow
      Call grdData_RowColChange(grdData.row, 1)
      iMode = Ready
   End If
   
   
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


Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mClsOrg = New clsOrg
   
   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSend.tag = "SEND"
   cmdCancelSend.tag = "CANCEL_SEND"
   cmdApprove.tag = "APPROVE"
   cmdCancelApprove.tag = "CANCEL_APPROVE"
   cmdCloseBookBank.tag = "CLOSE"
   cmdCancelCloseBook.tag = "CANCEL_CLOSE"
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call LoadComboData
   Call SetTabIndex
   
   Call SetControl(False)
'   mskAccountCode.Mask = gConstAccountFormat
   MskOrgCode.Mask = gConstOrg
   MskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   Call GetOrg_Acc(mClsOrg, MskOrgCode)
   txtOrg.Text = mClsOrg.FUND_CODE
   
   iMode = Initial
   mFirstLoad = True
   If Not LoadData Then
      iMode = Initial
   Else
      iMode = Ready
   End If

   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call SetFocusGrid
   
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
   
   If firstLoad Then
      Call SetFocusGrid
      firstLoad = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskAccountCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskAccountCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskAccountCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   If iMode <> Ready Then GoTo BEFORE_EXIT
   Set mClsOrg = New clsOrg
   txtOrg.Text = ""
   txtOrgName.Text = ""
   Call ClearField
   Call ClearGrid
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   mCArray.Clear
   mCGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub
Private Function GetData()
On Error GoTo ErrHandle
   
   mFirstLoad = False
   If Not LoadData Then GoTo BEFORE_EXIT
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(MskOrgCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   Set mClsOrg = New clsOrg
   If Not GetOrg_Acc(mClsOrg, MskOrgCode) Then
      GoTo BEFORE_EXIT
   End If
   
   txtOrgName.Text = mClsOrg.ORG_NAME
   Call GetData
   Call ChkOrg
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub ChkOrg()
On Error GoTo ErrHandle
   
   If mClsOrg.ORG_ID <> gUser.ORG_ID Then
      cmdAdd.Enabled = False
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkOrg")
   Err.Raise gErrhandler.LastErrNo, "ChkOrg", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton(sMode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   Select Case sMode
      
      Case Initial, Ready
         If gUser.ORG_CENTER <> "Y" Then
            MskOrgCode.Enabled = False
            cmdOrg.Enabled = False
         Else
            MskOrgCode.Enabled = True
            cmdOrg.Enabled = True
         End If
         
         If sMode = Initial Then
            cmdSend.Visible = False
            cmdCancelSend.Visible = False
            cmdApprove.Visible = False
            cmdCancelApprove.Visible = False
            cmdCloseBookBank.Visible = False
            cmdCancelCloseBook.Visible = False
         ElseIf sMode = Ready Then
            Call CheckStatusMode
         End If
         
      Case Add, edit
         MskOrgCode.Enabled = False
         cmdOrg.Enabled = False
         cmdSend.Visible = False
         cmdCancelSend.Visible = False
         cmdApprove.Visible = False
         cmdCancelApprove.Visible = False
         cmdCloseBookBank.Visible = False
         cmdCancelCloseBook.Visible = False
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Sub txtAccountName_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtAccountName)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccountName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBalanceAmt_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtBalanceAmt)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBalanceAmt_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBranch_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtBranch)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBranch_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDepositExcqId_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDepositExcqId)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDepositExcqId_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtUsableAmt_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtUsableAmt)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtUsableAmt_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Function GetAccountFormat(cbo As ComboBox, ByRef AccountStyle As String, ByRef AccountFormat As String) As Integer
On Error GoTo ErrHandle
   Dim i As Long
   Dim iBookBankNoMaxUnit As Integer
   iBookBankNoMaxUnit = 0

   If cboBank.listindex < 0 Then GoTo BEFORE_EXIT
   For i = 0 To cboBank.ListCount - 1
      If mBankName(i) = cboBank.Text And cboBank.Text <> "" Then
         iBookBankNoMaxUnit = CInt(mBookBankNoMaxUnit(i))
         Exit For
      End If
   Next i

   If iBookBankNoMaxUnit = 10 Then
      AccountStyle = gConstAccount
      AccountFormat = gConstAccountFormat
   ElseIf iBookBankNoMaxUnit = 12 Then
      AccountStyle = gConstAccount_GSB
      AccountFormat = gConstAccountFormat_GSB
   Else
      AccountStyle = ""
      AccountFormat = ""
   End If

   GetAccountFormat = iBookBankNoMaxUnit
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetAccountFormat")
   Err.Raise gErrhandler.LastErrNo, "GetListIndexByText", gErrhandler.LastErrMsg
End Function
