VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS380 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   1440
      TabIndex        =   47
      Top             =   6660
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10350
      TabIndex        =   16
      Top             =   6660
      Width           =   1305
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   15
      Top             =   6660
      Width           =   1305
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   14
      Top             =   6660
      Width           =   1305
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6615
      Left            =   30
      TabIndex        =   17
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdSearch 
         Caption         =   "แสดงข้อมูล"
         Height          =   315
         Left            =   8790
         TabIndex        =   42
         Top             =   330
         Width           =   1335
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   315
         Left            =   3090
         TabIndex        =   37
         TabStop         =   0   'False
         Top             =   330
         Width           =   375
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   60
         TabIndex        =   27
         Top             =   6030
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
            Left            =   3300
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   135
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtAcc_UpdateUser 
            Height          =   315
            Left            =   6240
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtAcc_UpdateDate 
            Height          =   315
            Left            =   9300
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   135
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   35
            Top             =   180
            Width           =   735
         End
         Begin VB.Label lblUpdateDate 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   34
            Top             =   180
            Width           =   915
         End
         Begin VB.Label lblCreateDate 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   33
            Top             =   180
            Width           =   855
         End
         Begin VB.Label lblCreateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   32
            Top             =   180
            Width           =   555
         End
      End
      Begin VB.ComboBox cboSevice_option 
         Height          =   315
         ItemData        =   "frmACCS380.frx":0000
         Left            =   2400
         List            =   "frmACCS380.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   690
         Width           =   1845
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   2775
         Left            =   120
         TabIndex        =   18
         Top             =   3270
         Width           =   11415
         Begin VB.ComboBox cboBank 
            Height          =   315
            Left            =   1650
            Style           =   2  'Dropdown List
            TabIndex        =   7
            Top             =   1320
            Width           =   2655
         End
         Begin MSMask.MaskEdBox mskTaxId 
            Height          =   315
            Left            =   1650
            TabIndex        =   4
            Top             =   930
            Width           =   1890
            _ExtentX        =   3334
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskBookNo 
            Height          =   315
            Left            =   1650
            TabIndex        =   10
            Top             =   1680
            Width           =   1980
            _ExtentX        =   3493
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            PromptChar      =   "_"
         End
         Begin VB.ComboBox cboAccountType 
            Height          =   315
            Left            =   9090
            Style           =   2  'Dropdown List
            TabIndex        =   9
            Top             =   1320
            Width           =   1875
         End
         Begin VB.ComboBox cboTaxGroup 
            Height          =   315
            Left            =   4980
            Style           =   2  'Dropdown List
            TabIndex        =   5
            Top             =   945
            Width           =   2415
         End
         Begin EMS.SmartTextBox txtSupplier_code 
            Height          =   315
            Left            =   1650
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   570
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   556
            Alignment       =   2
            NoChange        =   -1  'True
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
         Begin EMS.SmartTextBox txtGfmis_code 
            Height          =   315
            Left            =   9270
            TabIndex        =   6
            Top             =   930
            Width           =   1740
            _ExtentX        =   3069
            _ExtentY        =   556
            NoChange        =   -1  'True
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   9999999999
            MaxLength       =   10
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
         Begin EMS.SmartTextBox txtAcc_remark 
            Height          =   585
            Left            =   1650
            TabIndex        =   12
            Top             =   2070
            Width           =   9315
            _ExtentX        =   16431
            _ExtentY        =   556
            NoChange        =   -1  'True
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   250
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
         Begin EMS.SmartTextBox txtFlag 
            Height          =   315
            Left            =   1650
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   180
            Width           =   9315
            _ExtentX        =   15901
            _ExtentY        =   556
            NoChange        =   -1  'True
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
         Begin EMS.SmartTextBox txtBranchName 
            Height          =   315
            Left            =   4995
            TabIndex        =   8
            Top             =   1320
            Width           =   2580
            _ExtentX        =   4551
            _ExtentY        =   556
            NoChange        =   -1  'True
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
         Begin EMS.SmartTextBox txtSupplier_name 
            Height          =   315
            Left            =   5445
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   570
            Width           =   5520
            _ExtentX        =   9737
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtBook_name 
            Height          =   315
            Left            =   4995
            TabIndex        =   11
            Top             =   1680
            Width           =   5970
            _ExtentX        =   10530
            _ExtentY        =   556
            NoChange        =   -1  'True
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   100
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
         Begin VB.Label lblAccType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8100
            TabIndex        =   45
            Top             =   1350
            Width           =   900
         End
         Begin VB.Label lblBranch 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สาขา"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4575
            TabIndex        =   44
            Top             =   1350
            Width           =   330
         End
         Begin VB.Label lblBank 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ธนาคาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1020
            TabIndex        =   43
            Top             =   1350
            Width           =   555
         End
         Begin VB.Label lblTaxGroup 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมวดภาษี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4200
            TabIndex        =   41
            Top             =   960
            Width           =   705
         End
         Begin VB.Label lblFlag 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทสินค้า"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   13
            Left            =   630
            TabIndex        =   36
            Top             =   210
            Width           =   945
         End
         Begin VB.Label lblAcc_remark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   900
            TabIndex        =   26
            Top             =   2070
            Width           =   675
         End
         Begin VB.Label lblBook_name 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4365
            TabIndex        =   25
            Top             =   1710
            Width           =   540
         End
         Begin VB.Label lblTax_id 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขประจำตัวผู้เสียภาษี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   15
            TabIndex        =   24
            Top             =   960
            Width           =   1560
         End
         Begin VB.Label lblBook_no 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่บัญชีธนาคาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   315
            TabIndex        =   23
            Top             =   1710
            Width           =   1260
         End
         Begin VB.Label lblGfmis_code 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสผู้ขาย GFMIS"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7950
            TabIndex        =   22
            Top             =   960
            Width           =   1200
         End
         Begin VB.Label lblSupplier_code 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสผู้ขาย EMS"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   525
            TabIndex        =   20
            Top             =   570
            Width           =   1050
         End
         Begin VB.Label lblSupplier_name 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้ขาย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4830
            TabIndex        =   19
            Top             =   570
            Width           =   570
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   2205
         Left            =   120
         TabIndex        =   1
         Top             =   1050
         Width           =   11400
         _ExtentX        =   20108
         _ExtentY        =   3889
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmACCS380.frx":0004
         FormatStyle(2)  =   "frmACCS380.frx":0160
         FormatStyle(3)  =   "frmACCS380.frx":0210
         FormatStyle(4)  =   "frmACCS380.frx":02C4
         FormatStyle(5)  =   "frmACCS380.frx":039C
         FormatStyle(6)  =   "frmACCS380.frx":0454
         ImageCount      =   0
         PrinterProperties=   "frmACCS380.frx":0534
      End
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Left            =   2400
         TabIndex        =   39
         Top             =   330
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   3510
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   330
         Width           =   3600
         _ExtentX        =   6350
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน "
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1620
         TabIndex        =   40
         Top             =   360
         Width           =   735
      End
      Begin VB.Label lblS 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เรียงข้อมูลตาม "
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   810
         TabIndex        =   21
         Top             =   720
         Width           =   1545
      End
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   60
      TabIndex        =   13
      Top             =   6660
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS380"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS380"
Private Const SCREEN_ID = "ACCS380"
Private Const TITLE_NAME = "การผูกหลักผู้ขาย"
Private iMode As Enum_ScrMode
Private CountAct As Long
Private tempSupplierID As String
Private tempRow As Integer

Private mCBank As CgrdArray

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mLockedOrg As Boolean

Public mAccountStyle As String
Public mAccountFormat As String

Private Enum COL
   Flag_Type = 0
   supplier_code
   supplier_name
   TAX_ID
   GFMIS_CODE
   BANK_NAME
   branch_name
   account_type_name
   BOOK_NO
   BOOK_NAME
   ORG_ID
   supplier_id
   ADdress
   Prv_id
   post_code
   phone
   FAX
   Remark
   status
   part_flag
   off_mat_flag
   ass_eq_flag
   ass_off_flag
   Create_User
   create_datetime
   Update_User
   update_datetime
   tax_group
   ACC_REMARK
   acc_update_user
   acc_update_datetime
   account_type
   BANK_ID
   count
End Enum

Dim blnEOF As Boolean

Private Sub cboBank_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub
   Dim sAccountStyle As String
   Dim sAccountFormat As String

   Call GetListIndexByText(cboBank)
   If cboBank.listindex < 0 Then GoTo BEFORE_EXIT
   Call GetAccountFormat(cboBank, sAccountStyle, sAccountFormat)
   mskBookNo.Mask = sAccountFormat
   mskBookNo.Text = sAccountStyle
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
      cmdEdit.SetFocus
   Else
      iMode = Ready
      Call SetFocusGrid
   End If
   
   Call SetMode(Me, iMode)
   Call SetControl(False)
   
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle

   If MsgBox("ยืนยันลบข้อมูลการผูกหลักผู้ขาย", vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If

   Call DeleteData
   
   Call LoadData
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
   Else
      iMode = Ready
   End If
   grdData.Row = tempRow
   Call SetFocusGrid
   Call SetControl(False)
   Call SetMode(Me, iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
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
   
   mLock.UnlockUI
   If txtGfmis_code.Enabled Then txtGfmis_code.SetFocus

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

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   Dim mClsOrg As clsOrg
   Call OnCmdOrgClick(mskOrgCode, txtOrgName, mClsOrg)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()

On Error GoTo ErrHandle
Dim sData As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
   
   Call LoadData
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
   Else
      iMode = Ready
   End If
   grdData.Row = tempRow
   Call SetFocusGrid
   Call SetControl(False)
   Call SetMode(Me, iMode)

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

Private Function SaveData() As Boolean
On Error GoTo ErrHandle
   SaveData = False
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not EditData Then GoTo BEFORE_EXIT

   SaveData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySaveClick")
   Err.Raise gErrhandler.LastErrNo, "MySaveClick", gErrhandler.LastErrMsg
End Function

Private Function EditData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long: Dim rcode As Long: Dim sData As String
Dim Rowcount As Long
Dim pMsgDetail  As String: Dim pMsg As String: Dim pCode As String
Dim i As Long
Dim sSUPPLIER_ID As String
Dim sGFMIS_CODE As String
Dim sTAX_ID As String
Dim sBOOK_NO As String
Dim sBOOK_NAME As String
Dim sACC_REMARK As String
Dim sUSER_NAME As String

   EditData = False

   sSUPPLIER_ID = Trim$(mCArray(grdData.Row, COL.supplier_id))
   sGFMIS_CODE = Trim$(txtGfmis_code.Text)
   sTAX_ID = Unformat_TaxId(mskTaxId.Text)
   sBOOK_NO = Unformat_BookBankNo(mskBookNo.Text)
   sBOOK_NAME = Trim$(txtBook_name.Text)
   sACC_REMARK = Trim$(txtAcc_remark.Text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SUPPLIER_ID", sSUPPLIER_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GFMIS_CODE", sGFMIS_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TAX_ID", sTAX_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BANK_ID", mCBank(cboBank.listindex + 1, COL_BANK.C_BANK_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BRANCH_NAME", txtBranchName.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_NO", sBOOK_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_NAME", sBOOK_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_REMARK", sACC_REMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.ORG_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TAX_GROUP", EncodeTaxGroup(cboTaxGroup.listindex)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACCOUNT_TYPE", EncodeAccountType(cboAccountType.listindex)) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A3_UpdSupplier", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   tempSupplierID = sSUPPLIER_ID
   
   EditData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "EditData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long: Dim rcode As Long: Dim sData As String
Dim Rowcount As Long
Dim pMsgDetail  As String: Dim pMsg As String: Dim pCode As String
Dim i As Long
Dim sSUPPLIER_ID As String
Dim sUSER_NAME As String

   DeleteData = False

   sSUPPLIER_ID = Trim$(mCArray(grdData.Row, COL.supplier_id))

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SUPPLIER_ID", sSUPPLIER_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.ORG_NAME) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A3_DelSupplier", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, lblOrg.Caption, True) Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
   mCGridEX.Rebind
   
   If LoadData() Then
      
   Else
      mCArray.Clear
      mCGridEX.Rebind
      GoTo BEFORE_EXIT
   End If
   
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

Private Sub Command1_Click()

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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Me.tag = SCREEN_ID
   Call InitForm_Style(Me, True, True)
   Call initGrid
   
   mLockedOrg = False
   
   If gUser.ORG_CENTER = gOrgCenter.Org_Center_Y_Code Then
      If mLockedOrg Then
         mskOrgCode.Enabled = False
         cmdOrg.Enabled = False
      Else
         mskOrgCode.Enabled = True
         cmdOrg.Enabled = True
      End If
   Else
      mskOrgCode.Enabled = False
      cmdOrg.Enabled = False
   End If

   mskOrgCode.Text = Format_Org(gUser.Org_Code & gUser.Org_SubCode)
   txtOrgName.Text = gUser.ORG_NAME
   mskOrgCode.tag = gUser.ORG_ID

   mskBookNo.Mask = gConstAccountFormat
   mskBookNo.Text = gConstAccount

   mskTaxId.Mask = gConstTaxIdFormat
   mskTaxId.Text = gConstTaxId

   Call LoadComboData
   Call ShowData
'   Call LoadData
'
'   If grdData.ItemCount > 0 Then
'      iMode = Ready
'   Else
'      iMode = Initial
'   End If
'   Call SetMode(Me, iMode)
'   Call SetControl(False)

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

Private Sub DoExit()
On Error GoTo ErrHandle
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทสินค้า", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสผู้ขาย EMS", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้ขาย", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขประจำตัวผู้เสียภาษี", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสผู้ขาย GFMIS", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ธนาคาร", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สาขา", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทบัญชี", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บัญชี", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อบัญชี", 7, jgexAlignLeft)

   m_TotalWidth = 50
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(COL.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Function LoadComboData() As Boolean
On Error GoTo ErrHandle

   LoadComboData = False
   
   cboSevice_option.AddItem ("ประเภทสินค้า")
   cboSevice_option.AddItem ("รหัสผู้ขาย EMS")
   cboSevice_option.AddItem ("ชื่อผู้ขาย")
   cboSevice_option.AddItem ("รหัสผู้ขาย GFMIS")
   cboSevice_option.listindex = 0
   
   cboTaxGroup.Clear
   cboTaxGroup.AddItem ""
   cboTaxGroup.AddItem "หมวด 1 บุคคลธรรมดา"
   cboTaxGroup.AddItem "หมวด 2 ห้างหุ้นส่วนไม่จำกัด"
   cboTaxGroup.AddItem "หมวด 3 บริษัทจำกัด, ห้างหุ้นส่วนจำกัด"
   cboTaxGroup.AddItem "หมวด 4 ส่วนราชการ"
   cboTaxGroup.listindex = 0
   
   cboAccountType.Clear
   cboAccountType.AddItem ""
   cboAccountType.AddItem "บัญชีออมทรัพย์"
   cboAccountType.AddItem "บัญชีกระแสรายวัน"
   cboAccountType.listindex = 0
   
   LoadCboBank cboBank, mCBank
   
   LoadComboData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboData")
   Err.Raise gErrhandler.LastErrNo, "LoadComboData", gErrhandler.LastErrMsg
End Function

Private Function ClearData() As Boolean
On Error GoTo ErrHandle

   ClearData = False
   
   mCArray.Clear
   mCGridEX.Rebind
   
   ClearField
   
   ClearData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim iBookBankNoMaxUnit As Integer
   Dim sAccountStyle As String
   Dim sAccountFormat As String

   ValidateData = False

   If Not AccValidate_Lengh(Unformat_TaxId(mskTaxId.Text), lblTax_id.Caption, 13, 13, True, True) Then
      mLock.UnlockUI
      If mskTaxId.Enabled And mskTaxId.Enabled Then mskTaxId.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Unformat_TaxId(mskTaxId.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblTax_id.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskTaxId.Visible And mskTaxId.Enabled Then mskTaxId.SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboTaxGroup.listindex <= 0 Then
      MsgBox GetMsg(Require_Data_Combo, lblTaxGroup), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboTaxGroup.Enabled And cboTaxGroup.Visible Then
         cboTaxGroup.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(Trim$(txtGfmis_code.Text), "รหัสผู้ขาย GFMIS", 10, 10) Then
      'Call GetResMsg(0, GetMsg(Missing_Data, lblGfmis_code.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtGfmis_code.Visible And txtGfmis_code.Enabled Then txtGfmis_code.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Len(txtGfmis_code.Text) = 10 Then
      If cboBank.listindex <= 0 Then
         MsgBox GetMsg(Require_Data_Combo, lblBank), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If cboBank.Enabled And cboBank.Visible Then
            cboBank.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If

      If Trim$(txtBranchName.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblBranch.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtBranchName.Visible And txtBranchName.Enabled Then txtBranchName.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Unformat_BookBankNo(mskBookNo.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblBook_no.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If mskBookNo.Visible And mskBookNo.Enabled Then mskBookNo.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Trim$(txtBook_name.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblBook_name.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtBook_name.Visible And txtBook_name.Enabled Then txtBook_name.SetFocus
         GoTo BEFORE_EXIT
      End If

      If cboAccountType.listindex <= 0 Then
         MsgBox GetMsg(Require_Data_Combo, lblAccType), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If cboAccountType.Enabled And cboAccountType.Visible Then
            cboAccountType.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   If Unformat_BookBankNo(mskBookNo.Text) <> "" Then
      If cboBank.listindex <= 0 Then
         MsgBox GetMsg(Require_Data_Combo, lblBank), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If cboBank.Enabled And cboBank.Visible Then cboBank.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If cboBank.listindex > 0 Then
      iBookBankNoMaxUnit = GetAccountFormat(cboBank, sAccountStyle, sAccountFormat)
      If mskBookNo.Text = sAccountStyle Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblBook_no.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
            If mskBookNo.Visible And mskBookNo.Enabled Then mskBookNo.SetFocus
         GoTo BEFORE_EXIT
      Else
         If Len(Trim$(Unformat_BookBankNo(mskBookNo.Text))) <> iBookBankNoMaxUnit Then
            Call GetResMsg(0, GetMsg(Invalid_Data, lblBook_no.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskBookNo.Visible And mskBookNo.Enabled Then mskBookNo.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim sOption As String
Dim cls As clsPipeData
Dim sflag As String


   LoadData = False

   mCArray.Clear
   mCGridEX.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If cboSevice_option.Text = "ประเภทสินค้า" Then
      sOption = "1"
   ElseIf cboSevice_option.Text = "รหัสผู้ขาย EMS" Then
      sOption = "2"
   ElseIf cboSevice_option.Text = "ชื่อผู้ขาย" Then
      sOption = "3"
   ElseIf cboSevice_option.Text = "รหัสผู้ขาย GFMIS" Then
      sOption = "4"
   End If
'
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mskOrgCode.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sOption) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A3_SrhSupplier", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))

   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, COL.count, rcode)
   
   Call cls.SetValue(COL.supplier_code, "SUPPLIER_CODE")
   Call cls.SetValue(COL.supplier_name, "SUPPLIER_NAME")
   Call cls.SetValue(COL.GFMIS_CODE, "GFMIS_CODE")
   Call cls.SetValue(COL.TAX_ID, "TAX_ID")
   Call cls.SetValue(COL.BOOK_NO, "BOOK_NO")
   Call cls.SetValue(COL.BOOK_NAME, "BOOK_NAME")
   
   Call cls.SetValue(COL.ORG_ID, "ORG_ID")
   Call cls.SetValue(COL.supplier_id, "SUPPLIER_ID")
   Call cls.SetValue(COL.ADdress, "ADDRESS")
   Call cls.SetValue(COL.Prv_id, "PRV_ID")
   Call cls.SetValue(COL.post_code, "POST_CODE")
   Call cls.SetValue(COL.phone, "PHONE")
   Call cls.SetValue(COL.FAX, "FAX")
   Call cls.SetValue(COL.Remark, "REMARK")
   Call cls.SetValue(COL.status, "STATUS")
   Call cls.SetValue(COL.part_flag, "PART_FLAG")
   Call cls.SetValue(COL.off_mat_flag, "OFF_MAT_FLAG")
   Call cls.SetValue(COL.ass_eq_flag, "ASS_EQ_FLAG")
   Call cls.SetValue(COL.ass_off_flag, "ASS_OFF_FLAG")
   Call cls.SetValue(COL.Create_User, "CREATE_USER")
   Call cls.SetValue(COL.create_datetime, "CREATE_DATETIME")
   Call cls.SetValue(COL.Update_User, "UPDATE_USER")
   Call cls.SetValue(COL.update_datetime, "UPDATE_DATETIME")
   Call cls.SetValue(COL.tax_group, "TAX_GROUP")
   Call cls.SetValue(COL.ACC_REMARK, "ACC_REMARK")
   Call cls.SetValue(COL.acc_update_user, "ACC_UPDATE_USER")
   Call cls.SetValue(COL.acc_update_datetime, "ACC_UPDATE_DATETIME")
   Call cls.SetValue(COL.BANK_ID, "BANK_ID")
   Call cls.SetValue(COL.BANK_NAME, "BANK_NAME")
   Call cls.SetValue(COL.branch_name, "BRANCH_NAME")
   Call cls.SetValue(COL.account_type, "ACCOUNT_TYPE")

   mCArray.Clear
   ReDim pData(COL.count) As String
   For i = 0 To Rowcount - 1
   
      sflag = ""
      pData(COL.supplier_code) = cls.GetValue(COL.supplier_code)
      pData(COL.supplier_name) = cls.GetValue(COL.supplier_name)
      pData(COL.GFMIS_CODE) = cls.GetValue(COL.GFMIS_CODE)
      pData(COL.TAX_ID) = Format_TaxId(cls.GetValue(COL.TAX_ID))
      pData(COL.BOOK_NO) = Format_BookBankNo(cls.GetValue(COL.BOOK_NO))
      pData(COL.BOOK_NAME) = cls.GetValue(COL.BOOK_NAME)
      
      pData(COL.ORG_ID) = cls.GetValue(COL.ORG_ID)
      pData(COL.supplier_id) = cls.GetValue(COL.supplier_id)
      pData(COL.ADdress) = cls.GetValue(COL.ADdress)
      pData(COL.Prv_id) = cls.GetValue(COL.Prv_id)
      pData(COL.post_code) = cls.GetValue(COL.post_code)
      pData(COL.FAX) = cls.GetValue(COL.FAX)
      pData(COL.Remark) = cls.GetValue(COL.Remark)
      pData(COL.status) = cls.GetValue(COL.status)
      
      pData(COL.part_flag) = cls.GetValue(COL.part_flag)
      pData(COL.off_mat_flag) = cls.GetValue(COL.off_mat_flag)
      pData(COL.ass_eq_flag) = cls.GetValue(COL.ass_eq_flag)
      pData(COL.ass_off_flag) = cls.GetValue(COL.ass_off_flag)
      
      If pData(COL.part_flag) = "Y" Then
         sflag = "อะไหล่ "
      End If
      If pData(COL.off_mat_flag) = "Y" Then
         sflag = sflag + IIf(Len(sflag) > 0, ", ", "") + "วัสดุสำนักงาน "
      End If
      If pData(COL.ass_eq_flag) = "Y" Then
         sflag = sflag + IIf(Len(sflag) > 0, ", ", "") + "ครุภัณฑ์เครื่องจักรกล "
      End If
      If pData(COL.ass_off_flag) = "Y" Then
         sflag = sflag + IIf(Len(sflag) > 0, ", ", "") + "ครุภัณฑ์สำนักงาน "
      End If

      pData(COL.Create_User) = cls.GetValue(COL.Create_User)
      pData(COL.create_datetime) = ThaiDate(cls.GetValue(COL.create_datetime))
      pData(COL.Update_User) = cls.GetValue(COL.Update_User)
      pData(COL.update_datetime) = ThaiDate(cls.GetValue(COL.update_datetime))
      pData(COL.tax_group) = cls.GetValue(COL.tax_group)
      pData(COL.ACC_REMARK) = cls.GetValue(COL.ACC_REMARK)
      pData(COL.acc_update_user) = cls.GetValue(COL.acc_update_user)
      pData(COL.acc_update_datetime) = ThaiDate(cls.GetValue(COL.acc_update_datetime))
      pData(COL.BANK_ID) = cls.GetValue(COL.BANK_ID)
      pData(COL.BANK_NAME) = cls.GetValue(COL.BANK_NAME)
      pData(COL.branch_name) = cls.GetValue(COL.branch_name)
      pData(COL.account_type) = cls.GetValue(COL.account_type)
      If pData(COL.account_type) = "S" Then
         pData(COL.account_type_name) = "บัญชีออมทรัพย์"
      ElseIf pData(COL.account_type) = "T" Then
         pData(COL.account_type_name) = "บัญชีกระแสรายวัน"
      Else
         pData(COL.account_type_name) = ""
      End If
      
      pData(COL.Flag_Type) = sflag
      
      If tempSupplierID = pData(COL.supplier_id) Then
         tempRow = i + 1
      End If

      mCArray.Add pData
   Next i
   

   mCGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS380 = Nothing
   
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
   If Not mLock.LockUI Then
      GoTo BEFORE_EXIT
   End If

   Call SetFocusGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetFocusGrid()
On Error GoTo ErrHandle

   Dim i As Long
   Dim iBookBankNoMaxUnit As Integer
   Dim sAccountStyle As String
   Dim sAccountFormat As String

   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   If grdData.Row < 1 Then GoTo BEFORE_EXIT
   
   i = grdData.Row

   txtFlag.Text = mCArray(grdData.Row, COL.Flag_Type)
   txtSupplier_code.Text = mCArray(grdData.Row, COL.supplier_code)
   txtSupplier_name.Text = mCArray(grdData.Row, COL.supplier_name)
   txtGfmis_code.Text = mCArray(grdData.Row, COL.GFMIS_CODE)
   If Len(Unformat_TaxId(mCArray(grdData.Row, COL.TAX_ID))) = 13 Then
      mskTaxId.Text = IIf(Unformat_TaxId(mCArray(grdData.Row, COL.TAX_ID)) = "", gConstTaxId, FormatTaxId(Unformat_TaxId(mCArray(grdData.Row, COL.TAX_ID))))
   ElseIf Len(Unformat_TaxId(mCArray(grdData.Row, COL.TAX_ID))) = 10 Then
      mskTaxId.Text = IIf(Unformat_TaxId(mCArray(grdData.Row, COL.TAX_ID)) = "", gConstTaxId, FormatTaxId(Unformat_TaxId(mCArray(grdData.Row, COL.TAX_ID))))
   Else
      mskTaxId.Text = gConstTaxId
   End If
   cboTaxGroup.listindex = DecodeTaxGroup(mCArray(grdData.Row, COL.tax_group))

   cboAccountType.listindex = DecodeAccountType(mCArray(grdData.Row, COL.account_type))
   txtBranchName.Text = mCArray(grdData.Row, COL.branch_name)
   For i = 1 To mCBank.ItemCount
      If mCBank(i, COL_BANK.C_BANK_ID) = mCArray(grdData.Row, COL.BANK_ID) Then
         cboBank.listindex = i - 1
         Exit For
      End If
   Next i

   iBookBankNoMaxUnit = GetAccountFormat(cboBank, sAccountStyle, sAccountFormat)
   If cboBank.listindex > 1 Then
      If Len(Unformat_BookBankNo(mCArray(grdData.Row, COL.BOOK_NO))) = iBookBankNoMaxUnit Then
         mskBookNo.Mask = sAccountFormat
         mskBookNo.Text = IIf(Unformat_BookBankNo(mCArray(grdData.Row, COL.BOOK_NO)) = "", sAccountStyle, mCArray(grdData.Row, COL.BOOK_NO))
      Else
         mskBookNo.Mask = ""
         mskBookNo.Text = mCArray(grdData.Row, COL.BOOK_NO)
      End If
   Else
      If Len(Unformat_BookBankNo(mCArray(grdData.Row, COL.BOOK_NO))) = 10 Then
         mskBookNo.Mask = gConstAccountFormat
         mskBookNo.Text = IIf(Unformat_BookBankNo(mCArray(grdData.Row, COL.BOOK_NO)) = "", gConstAccount, mCArray(grdData.Row, COL.BOOK_NO))
      Else
         mskBookNo.Mask = ""
         mskBookNo.Text = mCArray(grdData.Row, COL.BOOK_NO)
      End If
   End If

   txtBook_name.Text = mCArray(grdData.Row, COL.BOOK_NAME)
   txtAcc_remark.Text = mCArray(grdData.Row, COL.ACC_REMARK)
   txtCreateUser.Text = mCArray(grdData.Row, COL.Create_User)
   txtCreateDate.Text = mCArray(grdData.Row, COL.create_datetime)
   txtAcc_UpdateUser.Text = mCArray(grdData.Row, COL.acc_update_user)
   txtAcc_UpdateDate.Text = mCArray(grdData.Row, COL.acc_update_datetime)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   Err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub


Private Sub SetControl(pFlag As Boolean)
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Locked = Not pFlag
      End If
      If TypeOf obj Is ComboBox Then
         obj.Enabled = Not pFlag
      End If
   Next
   
   cboTaxGroup.Enabled = pFlag
   cboBank.Enabled = pFlag
   cboAccountType.Enabled = pFlag
   mskBookNo.Enabled = pFlag
   mskTaxId.Enabled = pFlag
   If iMode = Ready Then
      mskOrgCode.Enabled = True And (gUser.ORG_CENTER = "Y")
      cmdOrg.Enabled = True And (gUser.ORG_CENTER = "Y")
      cboSevice_option.Enabled = True
   ElseIf iMode = edit Then
      mskOrgCode.Enabled = False
      cmdOrg.Enabled = False
      cboSevice_option.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControl")
   Err.Raise gErrhandler.LastErrNo, "SetControl", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next obj
   
   cboTaxGroup.listindex = -1
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   
   txtOrgName.Text = ""
   mskOrgCode.tag = ""
   
   ClearData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskOrgCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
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
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Dim clsOrg As clsOrg
   Set clsOrg = New clsOrg
   If Not GetOrg_Acc(clsOrg, mskOrgCode) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrgCode.Text = clsOrg.ORG_FULLCODE
   txtOrgName.Text = clsOrg.ORG_NAME
   mskOrgCode.tag = clsOrg.ORG_ID

BEFORE_EXIT:
   Set clsOrg = Nothing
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

Private Function ShowData() As Boolean
On Error GoTo ErrHandle

   ShowData = False
   
   Call LoadData
   
   If grdData.ItemCount > 0 Then
      iMode = Ready
   Else
      iMode = Initial
   End If
   Call SetMode(Me, iMode)
   Call SetControl(False)
   
   If gUser.ORG_ID <> mskOrgCode.tag Then
      cmdEdit.Enabled = False
   Else
      cmdEdit.Enabled = True
   End If
   
   ShowData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowData")
   Err.Raise gErrhandler.LastErrNo, "ShowData", gErrhandler.LastErrMsg
End Function

Private Function EncodeTaxGroup(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case 1
         EncodeTaxGroup = "1"
      Case 2
         EncodeTaxGroup = "2"
      Case 3
         EncodeTaxGroup = "3"
      Case 4
         EncodeTaxGroup = "4"
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeTaxGroup")
   Err.Raise gErrhandler.LastErrNo, "EncodeTaxGroup", gErrhandler.LastErrMsg
End Function

Private Function EncodeAccountType(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case 1
         EncodeAccountType = "S"
      Case 2
         EncodeAccountType = "T"
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeAccountType")
   Err.Raise gErrhandler.LastErrNo, "EncodeAccountType", gErrhandler.LastErrMsg
End Function

Private Function DecodeTaxGroup(value As String) As Integer
On Error GoTo ErrHandle
   
   Select Case value
      Case "1"
         DecodeTaxGroup = 1
      Case "2"
         DecodeTaxGroup = 2
      Case "3"
         DecodeTaxGroup = 3
      Case "4"
         DecodeTaxGroup = 4
      Case Else
         DecodeTaxGroup = -1
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeTaxGroup")
   Err.Raise gErrhandler.LastErrNo, "DecodeTaxGroup", gErrhandler.LastErrMsg
End Function

Private Function DecodeAccountType(value As String) As Integer
On Error GoTo ErrHandle
   
   Select Case value
      Case "S"
         DecodeAccountType = 1
      Case "T"
         DecodeAccountType = 2
      Case Else
         DecodeAccountType = -1
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeAccountType")
   Err.Raise gErrhandler.LastErrNo, "DecodeAccountType", gErrhandler.LastErrMsg
End Function

Public Function GetAccountFormat(cbo As ComboBox, ByRef accountStyle As String, ByRef accountFormat As String) As Integer
On Error GoTo ErrHandle
   Dim i As Long
   Dim iBookBankNoMaxUnit As Integer
   iBookBankNoMaxUnit = 0

   If cboBank.listindex <= 0 Then GoTo BEFORE_EXIT
   If mCBank(cboBank.listindex + 1, COL_BANK.C_BOOK_BANK_NO_MAX_UNIT) <> "" Then
      iBookBankNoMaxUnit = CInt(mCBank(cboBank.listindex + 1, COL_BANK.C_BOOK_BANK_NO_MAX_UNIT))
   End If

   If iBookBankNoMaxUnit = 10 Then
      accountStyle = gConstAccount
      accountFormat = gConstAccountFormat
   ElseIf iBookBankNoMaxUnit = 12 Then
      accountStyle = gConstAccount_GSB
      accountFormat = gConstAccountFormat_GSB
   Else
      accountStyle = ""
      accountFormat = ""
   End If

   GetAccountFormat = iBookBankNoMaxUnit
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetAccountFormat")
   Err.Raise gErrhandler.LastErrNo, "GetListIndexByText", gErrhandler.LastErrMsg
End Function
