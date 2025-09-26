VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS212 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7110
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11775
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7110
   ScaleWidth      =   11775
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCopy 
      Caption         =   "คัดลอก"
      Height          =   375
      Left            =   6930
      TabIndex        =   34
      Top             =   6615
      Width           =   1335
   End
   Begin VB.CommandButton cmdExport 
      Caption         =   "นำลงไฟล์"
      Height          =   375
      Left            =   5550
      TabIndex        =   33
      Top             =   6615
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8880
      TabIndex        =   8
      Top             =   6615
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4170
      TabIndex        =   7
      Top             =   6615
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2790
      TabIndex        =   6
      Top             =   6615
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1410
      TabIndex        =   5
      Top             =   6615
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม "
      Height          =   375
      Left            =   30
      TabIndex        =   4
      Top             =   6615
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6555
      Left            =   30
      TabIndex        =   10
      Top             =   30
      Width           =   11580
      Begin VB.CommandButton cmdDeleteDetail 
         Caption         =   "ลบรายการ"
         Height          =   375
         Left            =   9930
         TabIndex        =   46
         Top             =   3780
         Width           =   1500
      End
      Begin VB.CommandButton cmdEditDetail 
         Caption         =   "แก้ไขรายการ"
         Height          =   375
         Left            =   8340
         TabIndex        =   45
         Top             =   3780
         Width           =   1500
      End
      Begin VB.CommandButton cmdAddDetail 
         Caption         =   "เพิ่มรายการ"
         Height          =   375
         Left            =   6750
         TabIndex        =   44
         Top             =   3780
         Width           =   1500
      End
      Begin VB.Frame FrameIndex2 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รหัส - กลุ่มเครื่องจักรกลทดแทน"
         Height          =   1725
         Left            =   150
         TabIndex        =   23
         Top             =   4290
         Width           =   11300
         Begin VB.CommandButton cmdEditList 
            Caption         =   "แก้ไขรายการ"
            Height          =   375
            Left            =   9510
            TabIndex        =   37
            Top             =   720
            Width           =   1500
         End
         Begin VB.CommandButton cmdAddList 
            Caption         =   "เพิ่มรายการ"
            Height          =   375
            Left            =   9510
            TabIndex        =   36
            Top             =   300
            Width           =   1500
         End
         Begin VB.CommandButton cmdDeleteList 
            Caption         =   "ลบรายการ"
            Height          =   375
            Left            =   9510
            TabIndex        =   35
            Top             =   1140
            Width           =   1500
         End
         Begin GridEX20.GridEX grdData2 
            Height          =   1155
            Left            =   120
            TabIndex        =   24
            Top             =   330
            Width           =   9075
            _ExtentX        =   16007
            _ExtentY        =   2037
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
            FormatStyle(1)  =   "frmEMSS212.frx":0000
            FormatStyle(2)  =   "frmEMSS212.frx":015C
            FormatStyle(3)  =   "frmEMSS212.frx":020C
            FormatStyle(4)  =   "frmEMSS212.frx":02C0
            FormatStyle(5)  =   "frmEMSS212.frx":0398
            FormatStyle(6)  =   "frmEMSS212.frx":0450
            FormatStyle(7)  =   "frmEMSS212.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmEMSS212.frx":0550
         End
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   2
         Left            =   6420
         Style           =   1  'Graphical
         TabIndex        =   30
         Top             =   570
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   3570
         Style           =   1  'Graphical
         TabIndex        =   28
         Top             =   570
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   9600
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   210
         Width           =   375
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   2460
         TabIndex        =   3
         Top             =   210
         Width           =   690
         _ExtentX        =   1217
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   4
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
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   90
         TabIndex        =   11
         Top             =   6030
         Width           =   11355
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9430
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   120
            Width           =   1900
            _ExtentX        =   3360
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6300
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   120
            Width           =   1900
            _ExtentX        =   3360
            _ExtentY        =   556
            Alignment       =   2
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
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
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
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5580
            TabIndex        =   15
            Top             =   130
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8440
            TabIndex        =   14
            Top             =   130
            Width           =   885
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2760
            TabIndex        =   13
            Top             =   130
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   80
            TabIndex        =   12
            Top             =   130
            Width           =   435
         End
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   8490
         TabIndex        =   1
         Top             =   210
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
      Begin EMS.SmartTextBox txtBookNo 
         Height          =   315
         Left            =   5310
         TabIndex        =   0
         Top             =   210
         Width           =   2280
         _ExtentX        =   4022
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   40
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
         Index           =   1
         Left            =   2460
         TabIndex        =   29
         Top             =   570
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   2
         Left            =   5310
         TabIndex        =   31
         Top             =   570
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
      Begin GridEX20.GridEX grdData 
         Height          =   1980
         Left            =   150
         TabIndex        =   32
         Top             =   1320
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   3493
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
         FormatStyle(1)  =   "frmEMSS212.frx":0728
         FormatStyle(2)  =   "frmEMSS212.frx":0884
         FormatStyle(3)  =   "frmEMSS212.frx":0934
         FormatStyle(4)  =   "frmEMSS212.frx":09E8
         FormatStyle(5)  =   "frmEMSS212.frx":0AC0
         FormatStyle(6)  =   "frmEMSS212.frx":0B78
         FormatStyle(7)  =   "frmEMSS212.frx":0C58
         ImageCount      =   0
         PrinterProperties=   "frmEMSS212.frx":0C78
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   2460
         TabIndex        =   38
         Top             =   930
         Width           =   7530
         _ExtentX        =   13282
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   40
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
      Begin EMS.SmartTextBox txtLeast 
         Height          =   315
         Left            =   7560
         TabIndex        =   40
         TabStop         =   0   'False
         Top             =   3390
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   40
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
      Begin EMS.SmartTextBox txtRentRate 
         Height          =   315
         Left            =   8880
         TabIndex        =   41
         TabStop         =   0   'False
         Top             =   3390
         Width           =   2550
         _ExtentX        =   4498
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   40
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
      Begin EMS.SmartTextBox txtNo 
         Height          =   315
         Left            =   6240
         TabIndex        =   42
         TabStop         =   0   'False
         Top             =   3390
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   40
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
      Begin VB.Label lblSum 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวม"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5880
         TabIndex        =   43
         Top             =   3390
         Width           =   285
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1725
         TabIndex        =   39
         Top             =   930
         Width           =   675
      End
      Begin VB.Label lblDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่สิ้นสุด"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   2
         Left            =   4530
         TabIndex        =   27
         Top             =   570
         Width           =   720
      End
      Begin VB.Label lblDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่เริ่มใช้"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   1
         Left            =   1620
         TabIndex        =   26
         Top             =   570
         Width           =   780
      End
      Begin VB.Label lblBookNo 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่หนังสืออนุมัติ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3990
         TabIndex        =   22
         Top             =   210
         Width           =   1260
      End
      Begin VB.Label lblDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   7950
         TabIndex        =   21
         Top             =   210
         Width           =   480
      End
      Begin VB.Label lblYear 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "อัตราค่าเช่าประจำปีงบประมาณ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   300
         TabIndex        =   20
         Top             =   210
         Width           =   2100
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10275
      TabIndex        =   9
      Top             =   6615
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10275
      TabIndex        =   25
      Top             =   6615
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS212"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS212"
Private Const SCREEN_ID = "EMSS212"
Private Const TITLE_NAME = "บัญชีอัตราค่าเช่าสำหรับชุดเครื่องจักรประจำหมวดการทางแบบเหมาจ่ายรายปี"

Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCArray_Detail As CgrdArray
Private mCArray_ToFile As CgrdArray
Private mCGridEX As CGridEX
Private mcGridEX_Detail As CGridEX
Private iMode As Enum_ScrMode
Private mColle As Collection
Private mColumns() As String

Private Enum COL
   C_CODE_GROUP
   C_RENT_GROUP_NAME
   C_MAX_QUANTITY
   C_MIN_QUANTITY
   C_TOT_RATE_AMT
   C_EQ_TYPE_CODE
   C_EQ_TYPE_NAME
   C_RENT_GROUP_CODE
   C_RATE_D_ID
   C_RATE_ID
   C_COUNT
End Enum

Private Enum COL_DETAIL
   C_INS_CODE_GROUP
   C_INS_RENT_GROUP_NAME
   C_INS_EQ_TYPE_CODE
   C_INS_EQ_TYPE_NAME
   C_INS_RENT_GROUP_CODE
   C_RATE_INSTEAD_ID
   C_RATE_D_ID
   C_COUNT
End Enum

Private Enum COL_TOFILE
   C_BUDGET_YEAR
   C_DOC_NO
   C_DOC_DATE
   C_EFF_DATE
   C_EXP_DATE
   C_EQ_TYPE_CODE
   C_RENT_GROUP_CODE
   C_RENT_GROUP_NAME
   C_MAX_QUANTITY
   C_MIN_QUANTITY
   C_TOT_RATE_AMT
   C_INS_EQ_TYPE_CODE
   C_INS_RENT_GROUP_CODE
   C_INS_RENT_GROUP_NAME
   C_COUNT
End Enum


Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearData
   Set mColle = New Collection
   Call Set_Mode(Add)
   
   txtYear.Text = ""
   mLock.UnlockUI
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
   End If
   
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

Private Sub ChkCmdDetail()
On Error GoTo ErrHandle

   If iMode <> edit And iMode <> Add Then
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount > 0 Then
      cmdEditDetail.Enabled = True
      cmdDeleteDetail.Enabled = True
      cmdAddList.Enabled = True
   Else
      cmdEditDetail.Enabled = False
      cmdDeleteDetail.Enabled = False
      cmdAddList.Enabled = False
   End If
   
   Call ChkCmdInsDetail

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkCmdDetail")
   Err.Raise gErrhandler.LastErrNo, "ChkCmdDetail", gErrhandler.LastErrMsg
End Sub

Private Sub ChkCmdInsDetail()
On Error GoTo ErrHandle

   If iMode <> edit And iMode <> Add Then
      GoTo BEFORE_EXIT
   End If
      
   If mCArray_Detail.ItemCount > 0 Then
      cmdEditList.Enabled = True
      cmdDeleteList.Enabled = True
   Else
      cmdEditList.Enabled = False
      cmdDeleteList.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkCmdInsDetail")
   Err.Raise gErrhandler.LastErrNo, "ChkCmdInsDetail", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim tmpArray As CgrdArray
   Set tmpArray = New CgrdArray
   Dim frm As frmEMSS212_1
   Set frm = New frmEMSS212_1
   
   Dim pData(COL.C_COUNT) As String
   Dim sCode As String
   
   Call tmpArray.init(COL_DETAIL.C_COUNT)
   
   frm.Show vbModal
   
   If frm.pCancel Then
      GoTo BEFORE_EXIT
   End If
   
   pData(COL.C_EQ_TYPE_CODE) = frm.pEqtypeCode
   pData(COL.C_EQ_TYPE_NAME) = frm.pEqTypeName
   pData(COL.C_RENT_GROUP_CODE) = frm.pRentGroupCode
   pData(COL.C_RENT_GROUP_NAME) = frm.pRentGroupName
   pData(COL.C_MAX_QUANTITY) = frm.pQty
   pData(COL.C_MIN_QUANTITY) = frm.pLeast
   pData(COL.C_TOT_RATE_AMT) = frm.pRentRate
   pData(COL.C_CODE_GROUP) = pData(COL.C_EQ_TYPE_CODE) & "-" & pData(COL.C_RENT_GROUP_CODE)
   
   sCode = pData(COL.C_CODE_GROUP)
   
   If Not chkDupicateAllData(pData(COL.C_CODE_GROUP), Add, True) Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Add pData
   mCGridEX.Rebind
      
   tmpArray.Clear
   mColle.Add tmpArray
   
   Call ChkCmdDetail
   Call CalculateSumData
   
   grdData.row = mCArray.FindPattern(COL.C_CODE_GROUP, sCode)

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function chkDupicateAllData(pCodeGroup As String, eMode As Enum_ScrMode, bFromHead As Boolean) As Boolean
On Error GoTo ErrHandle

   Dim tmpArray As CgrdArray
   Set tmpArray = New CgrdArray
   Call tmpArray.init(COL_DETAIL.C_COUNT)
   
   Dim i As Long
   Dim j As Long
   
   chkDupicateAllData = False
   
   For i = 1 To mCArray.ItemCount
      If i = grdData.row And eMode = edit And bFromHead Then
         i = i + 1
      End If
      
      If pCodeGroup = mCArray(i, COL.C_CODE_GROUP) Then
         If bFromHead Then
            MsgBox GetMsg(Duplicate_Data, "รหัส-กลุ่มเครื่องจักรกล"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If eMode = Add Then
               If cmdAddDetail.Visible And cmdAddDetail.Enabled Then
                  cmdAddDetail.SetFocus
               End If
            ElseIf eMode = edit Then
               If cmdEditDetail.Visible And cmdEditDetail.Enabled Then
                  cmdEditDetail.SetFocus
               End If
            End If
         Else
            MsgBox GetMsg(Invalid_data, "รหัส-กลุ่มเครื่องจักรกลทดแทน", "รหัส - กลุ่มเครื่องจักรกลทดแทน ถูกนำไปใช้อ้างอิงใน รหัส - กลุ่มเครื่องจักรกล แล้ว"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If eMode = Add Then
               If cmdAddList.Visible And cmdAddList.Enabled Then
                  cmdAddList.SetFocus
               End If
            ElseIf eMode = edit Then
               If cmdEditList.Visible And cmdEditList.Enabled Then
                  cmdEditList.SetFocus
               End If
            End If
         End If
         GoTo BEFORE_EXIT
      End If
   Next i
   
   For i = 1 To mColle.count
   Call CloneMarray(mColle.Item(i), tmpArray)
   
      For j = 1 To tmpArray.ItemCount
         If i = grdData.row And j = grdData2.row And eMode = edit And Not bFromHead Then
            j = j + 1
         End If
         
         If pCodeGroup = tmpArray(j, COL_DETAIL.C_INS_CODE_GROUP) Then
            If bFromHead Then
               MsgBox GetMsg(Invalid_data, "รหัส - กลุ่มเครื่องจักรกล", _
                     "รหัส - กลุ่มเครื่องจักรกลถูกนำไปอ้างอิงในรหัส - กลุ่มเครื่องจักรกลทดแทนของ " & _
                     mCArray(i, COL.C_CODE_GROUP) & " แล้ว"), _
                     vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               If eMode = Add Then
                  If cmdAddDetail.Visible And cmdAddDetail.Enabled Then
                     cmdAddDetail.SetFocus
                  End If
               ElseIf eMode = edit Then
                  If cmdEditDetail.Visible And cmdEditDetail.Enabled Then
                     cmdEditDetail.SetFocus
                  End If
               End If
            Else
               If i = grdData.row Then
                  MsgBox GetMsg(Duplicate_Data, "รหัส - กลุ่มเครื่องจักรกลทดแทน"), vbExclamation, MSG_TITLE_EXCLAMATION
               Else
                  MsgBox GetMsg(Invalid_data, "รหัส - กลุ่มเครื่องจักรกลทดแทน", _
                     "รหัส - กลุ่มเครื่องจักรกลทดแทนถูกนำไปอ้างอิงในรหัส - กลุ่มเครื่องจักรกลทดแทนของ " & _
                     mCArray(i, COL.C_CODE_GROUP) & " แล้ว"), _
                     vbExclamation, MSG_TITLE_EXCLAMATION
               End If
               mLock.UnlockUI
               If eMode = Add Then
                  If cmdAddList.Visible And cmdAddList.Enabled Then
                     cmdAddList.SetFocus
                  End If
               ElseIf eMode = edit Then
                  If cmdEditList.Visible And cmdEditList.Enabled Then
                     cmdEditList.SetFocus
                  End If
               End If
            End If
            GoTo BEFORE_EXIT
         End If
      Next j
   
   Next i
   
   chkDupicateAllData = True
   
BEFORE_EXIT:
   Set tmpArray = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkDupicateAllData")
   Err.Raise gErrhandler.LastErrNo, "chkDupicateAllData", gErrhandler.LastErrMsg
End Function

Private Sub cmdAddList_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS212_2
   Set frm = New frmEMSS212_2
   
   Dim pData(COL_DETAIL.C_COUNT) As String
   Dim sCode As String
   
   frm.Show vbModal
   
   If frm.pCancel Then
      GoTo BEFORE_EXIT
   End If
   
   pData(COL_DETAIL.C_INS_EQ_TYPE_CODE) = frm.pEqtypeCode
   pData(COL_DETAIL.C_INS_EQ_TYPE_NAME) = frm.pEqTypeName
   pData(COL_DETAIL.C_INS_RENT_GROUP_CODE) = frm.pRentGroupCode
   pData(COL_DETAIL.C_INS_RENT_GROUP_NAME) = frm.pRentGroupName
   pData(COL_DETAIL.C_INS_CODE_GROUP) = pData(COL_DETAIL.C_INS_EQ_TYPE_CODE) & "-" & pData(COL_DETAIL.C_INS_RENT_GROUP_CODE)
   
   If Not chkDupicateAllData(pData(COL_DETAIL.C_INS_CODE_GROUP), Add, False) Then
      GoTo BEFORE_EXIT
   End If
   
   sCode = pData(COL_DETAIL.C_INS_CODE_GROUP)
   mCArray_Detail.Add pData
   mcGridEX_Detail.Rebind
      
   Call CloneMarray(mCArray_Detail, mColle.Item(grdData.row))
   
   Call ChkCmdInsDetail
   
   grdData2.row = mCArray_Detail.FindPattern(COL_DETAIL.C_INS_CODE_GROUP, sCode)
   
BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddList_Click")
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
      Call ClearData
      txtYear.Text = ""
      Call Set_Mode(initial)
   Else
      If Not GetData Then
         GoTo BEFORE_EXIT
      End If
      Call Set_Mode(Ready)
   End If
   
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

Private Sub cmdCopy_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS212_3
   Set frm = New frmEMSS212_3
   
   Dim strBudgetYear As String
   
   frm.Show vbModal
   
   If frm.pCancel Then
      GoTo BEFORE_EXIT
   End If
   
   strBudgetYear = frm.pBudgetYear
   
   If Not GetData(True, strBudgetYear) Then
      GoTo BEFORE_EXIT
   End If
   
   Call Set_Mode(Add)

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCopy_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(index))
   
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteData Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearData
   txtYear.Text = ""
   Call Set_Mode(initial)
   mLock.UnlockUI
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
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

Private Sub cmdDeleteDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "รายละเอียด" & TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   Call mColle.Remove(grdData.row)
   Call mCArray.Remove(grdData.row)
   mCGridEX.Rebind
   
   If Not mCArray.ItemCount > 0 Then
      mCArray_Detail.Clear
      mcGridEX_Detail.Rebind
   End If
   
   Call ChkCmdDetail
   Call CalculateSumData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDeleteList_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(GetMsg(Delete_Data_Confirm, FrameIndex2.Caption), vbQuestion + vbYesNo + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   Call mCArray_Detail.Remove(grdData2.row)
   mcGridEX_Detail.Rebind
   
   Call CloneMarray(mCArray_Detail, mColle.Item(grdData.row))
   Call ChkCmdInsDetail
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteList_Click")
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

   Call Set_Mode(edit)
   
   mLock.UnlockUI
   If txtBookNo.Visible And txtBookNo.Enabled Then
      txtBookNo.SetFocus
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

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS212_1
   Set frm = New frmEMSS212_1
   
   Dim strCodeGroup As String
   Dim strEqTypeCode As String
   Dim strRentGroupCode As String
      
   frm.pEditEqTypeCode = mCArray(grdData.row, COL.C_EQ_TYPE_CODE)
   frm.pEditEqTypeName = mCArray(grdData.row, COL.C_EQ_TYPE_NAME)
   frm.pEditRentGroupCode = mCArray(grdData.row, COL.C_RENT_GROUP_CODE)
   frm.pEditRentGroupName = mCArray(grdData.row, COL.C_RENT_GROUP_NAME)
   frm.pEditQty = mCArray(grdData.row, COL.C_MAX_QUANTITY)
   frm.pEditLeast = mCArray(grdData.row, COL.C_MIN_QUANTITY)
   frm.pEditRentRate = mCArray(grdData.row, COL.C_TOT_RATE_AMT)
   
   frm.Show vbModal

   If frm.pCancel Then
      GoTo BEFORE_EXIT
   End If
   
   strEqTypeCode = frm.pEqtypeCode
   strRentGroupCode = frm.pRentGroupCode
   strCodeGroup = strEqTypeCode & "-" & strRentGroupCode
   
   If Not chkDupicateAllData(strCodeGroup, edit, True) Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray(grdData.row, COL.C_EQ_TYPE_CODE) = strEqTypeCode
   mCArray(grdData.row, COL.C_EQ_TYPE_NAME) = frm.pEqTypeName
   mCArray(grdData.row, COL.C_RENT_GROUP_CODE) = strRentGroupCode
   mCArray(grdData.row, COL.C_RENT_GROUP_NAME) = frm.pRentGroupName
   mCArray(grdData.row, COL.C_MAX_QUANTITY) = frm.pQty
   mCArray(grdData.row, COL.C_MIN_QUANTITY) = frm.pLeast
   mCArray(grdData.row, COL.C_TOT_RATE_AMT) = frm.pRentRate
   mCArray(grdData.row, COL.C_CODE_GROUP) = strCodeGroup
   
   mCGridEX.Rebind
   
   Call CalculateSumData
   
   grdData.row = mCArray.FindPattern(COL.C_CODE_GROUP, strCodeGroup)
   
BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditList_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS212_2
   Set frm = New frmEMSS212_2
   
   Dim strEqTypeCode As String
   Dim strRentGroupCode As String
   Dim strCodeGroup As String
   
   frm.pInEqTypeCode = mCArray_Detail(grdData2.row, COL_DETAIL.C_INS_EQ_TYPE_CODE)
   frm.pInEqTypeName = mCArray_Detail(grdData2.row, COL_DETAIL.C_INS_EQ_TYPE_NAME)
   frm.pInRentGroupCode = mCArray_Detail(grdData2.row, COL_DETAIL.C_INS_RENT_GROUP_CODE)
   frm.pInRentGroupName = mCArray_Detail(grdData2.row, COL_DETAIL.C_INS_RENT_GROUP_NAME)
   
   frm.Show vbModal
   
   If frm.pCancel Then
      GoTo BEFORE_EXIT
   End If
   
   strEqTypeCode = frm.pEqtypeCode
   strRentGroupCode = frm.pRentGroupCode
   strCodeGroup = strEqTypeCode & "-" & strRentGroupCode
   
   If Not chkDupicateAllData(strCodeGroup, edit, False) Then
      GoTo BEFORE_EXIT
   End If

   mCArray_Detail(grdData2.row, COL_DETAIL.C_INS_EQ_TYPE_CODE) = strEqTypeCode
   mCArray_Detail(grdData2.row, COL_DETAIL.C_INS_EQ_TYPE_NAME) = frm.pEqTypeName
   mCArray_Detail(grdData2.row, COL_DETAIL.C_INS_RENT_GROUP_CODE) = strRentGroupCode
   mCArray_Detail(grdData2.row, COL_DETAIL.C_INS_RENT_GROUP_NAME) = frm.pRentGroupName
   mCArray_Detail(grdData2.row, COL_DETAIL.C_INS_CODE_GROUP) = strEqTypeCode & "-" & strRentGroupCode
   
   mcGridEX_Detail.Rebind
   
   Call CloneMarray(mCArray_Detail, mColle.Item(grdData.row))
   
   grdData2.row = mCArray_Detail.FindPattern(COL_DETAIL.C_INS_CODE_GROUP, strCodeGroup)
   
BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditList_Click")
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

Private Sub cmdExport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS212_4
   Set frm = New frmEMSS212_4
   
   Dim strBgYear As String
   Dim strFileName As String
   
   frm.Show vbModal
   
   If frm.pCancel Then
      GoTo BEFORE_EXIT
   End If
   
   strBgYear = frm.pBudgetYear
   strFileName = frm.pFileName
   
   If Not GetDataToFile(strBgYear) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ExportFile.ExportFile(strFileName, mColumns, mCArray_ToFile) Then GoTo BEFORE_EXIT
   Call MsgBox(GetMsg(Export_Complete), vbInformation)
   
BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExport_Click")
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
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If

   If Not SaveData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetData Then
      GoTo BEFORE_EXIT
   End If
   
   Call Set_Mode(Ready)
   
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS212s
   Set frm = New frmEMSS212s
   
   frm.Show vbModal
   
   If frm.pCancel Then
      GoTo BEFORE_EXIT
   End If
   
   txtYear.Text = frm.pBudgetYear
   
   If Not GetData Then
      GoTo BEFORE_EXIT
   End If
   
   Call Set_Mode(Ready)
   
BEFORE_EXIT:
   Set frmEMSS212s = Nothing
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
   Call mLock.init(Me)

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call initGrid
   Call SetProperty
   Call SetTabIndex
   Call InitData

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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCArray_Detail = Nothing
   Set mCGridEX = Nothing
   Set mcGridEX_Detail = Nothing
   Set frmEMSS212 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'=============================SUB & FUNCTION===================================

Private Sub initGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_ColCount_Detail As Long
   Dim m_GXColumns() As GXColumn
   Dim m_GXColumns_Detail() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEX = New CGridEX
   Set mcGridEX_Detail = New CGridEX

   Set mCArray = New CgrdArray
   Set mCArray_Detail = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   Call Grid_Init_Default(grdData2, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส - กลุ่มเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อกลุ่มเครื่องจักรกล", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน (คัน)", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เช่าขั้นต่ำ (คัน)", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อัตราค่าเช่ารวม (บาท)", 4, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns_Detail, m_ColCount_Detail, jgexText, jgexEditNone, "รหัส - กลุ่มเครื่องจักรกล", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_Detail, m_ColCount_Detail, jgexText, jgexEditNone, "ชื่อกลุ่มเครื่องจักรกล", 12, jgexAlignLeft)

   m_TotalWidth = 17
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call CrateGrid(grdData2, m_GXColumns_Detail, m_TotalWidth, 300)

   Call mCArray.init(COL.C_COUNT)
   Call mCArray_Detail.init(COL_DETAIL.C_COUNT)

   Call mCGridEX.InitObject(grdData, mCArray, , False)
   Call mcGridEX_Detail.InitObject(grdData2, mCArray_Detail, , False)
   
   ReDim mColumns(COL_TOFILE.C_COUNT) As String
   Set mCArray_ToFile = New CgrdArray
   Call mCArray_ToFile.init(COL_TOFILE.C_COUNT)
   
   mColumns(COL_TOFILE.C_BUDGET_YEAR) = "ปีงบประมาณ"
   mColumns(COL_TOFILE.C_DOC_NO) = "เลขที่หนังสืออนุมัติ"
   mColumns(COL_TOFILE.C_DOC_DATE) = "ลงวันที่"
   mColumns(COL_TOFILE.C_EFF_DATE) = "วันที่เริ่มใช้"
   mColumns(COL_TOFILE.C_EXP_DATE) = "วันที่สิ้นสุด"
   mColumns(COL_TOFILE.C_EQ_TYPE_CODE) = "รหัสเครื่องจักรกล"
   mColumns(COL_TOFILE.C_RENT_GROUP_CODE) = "รหัสกลุ่มเครื่องจักรกล"
   mColumns(COL_TOFILE.C_RENT_GROUP_NAME) = "ชื่อกลุ่มเครื่องจักรกล"
   mColumns(COL_TOFILE.C_MAX_QUANTITY) = "จำนวน (คัน)"
   mColumns(COL_TOFILE.C_MIN_QUANTITY) = "จำนวนเช่าขั้นต่ำ (คัน)"
   mColumns(COL_TOFILE.C_TOT_RATE_AMT) = "อัตราค่าเช่ารวม (บาท)"
   mColumns(COL_TOFILE.C_INS_EQ_TYPE_CODE) = "รหัสเครื่องจักรกลทดแทน"
   mColumns(COL_TOFILE.C_INS_RENT_GROUP_CODE) = "รหัสกลุ่มเครื่องจักรกลทดแทน"
   mColumns(COL_TOFILE.C_INS_RENT_GROUP_NAME) = "ชื่อกลุ่มเครื่องจักรกลทดแทน"

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle

   Dim i As Long

   txtYear.alignment = vbCenter
   txtYear.Enabled = True
   txtYear.InputStyle = eNumberOnly
   txtYear.MaxLength = 4
   txtYear.MaxValue = 0
   
   txtBookNo.alignment = vbLeftJustify
   txtBookNo.Enabled = True
   txtBookNo.InputStyle = eNormal
   txtBookNo.MaxLength = 40
   txtBookNo.MaxValue = 0
   
   For i = 0 To mskDate.count - 1
      mskDate(i).Mask = gConstMskDateFormat
      mskDate(i).Text = gConstMskDate
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
      If i <> 0 Then
         mskDate(i).Enabled = False
         cmdDate(i).Enabled = False
      Else
         mskDate(i).Enabled = True
         cmdDate(i).Enabled = True
      End If
   Next i
   
   txtRemark.alignment = vbLeftJustify
   txtRemark.Enabled = True
   txtRemark.InputStyle = eNormal
   txtRemark.MaxLength = 250
   txtRemark.MaxValue = 0
   
   txtNo.alignment = vbCenter
   txtNo.Enabled = False
   
   txtLeast.alignment = vbCenter
   txtLeast.Enabled = False
   
   txtRentRate.alignment = vbRightJustify
   txtRentRate.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   Err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim index As Integer
   
   index = 0
   txtYear.TabIndex = index
   index = index + 1
   txtBookNo.TabIndex = index
   index = index + 1
   mskDate(0).TabIndex = index
   index = index + 1
   cmdDate(0).TabIndex = index
   index = index + 1
   mskDate(1).TabIndex = index
   index = index + 1
   cmdDate(1).TabIndex = index
   index = index + 1
   mskDate(2).TabIndex = index
   index = index + 1
   cmdDate(2).TabIndex = index
   index = index + 1
   txtRemark.TabIndex = index
   index = index + 1
   grdData.TabIndex = index
   index = index + 1
   txtNo.TabIndex = index
   index = index + 1
   txtLeast.TabIndex = index
   index = index + 1
   txtRentRate.TabIndex = index
   index = index + 1
   cmdAddDetail.TabIndex = index
   index = index + 1
   cmdEditDetail.TabIndex = index
   index = index + 1
   cmdDeleteDetail.TabIndex = index
   index = index + 1
   grdData2.TabIndex = index
   index = index + 1
   cmdAddList.TabIndex = index
   index = index + 1
   cmdEditList.TabIndex = index
   index = index + 1
   cmdDeleteList.TabIndex = index
   index = index + 1
   cmdAdd.TabIndex = index
   index = index + 1
   cmdEdit.TabIndex = index
   index = index + 1
   cmdDelete.TabIndex = index
   index = index + 1
   cmdSearch.TabIndex = index
   index = index + 1
   cmdExport.TabIndex = index
   index = index + 1
   cmdCopy.TabIndex = index
   index = index + 1
   cmdSave.TabIndex = index
   index = index + 1
   cmdCancel.TabIndex = index
   index = index + 1
   cmdExit.TabIndex = index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdExport.tag = "EXPORT"
   cmdCopy.tag = "IMPORT"
   
   Call InitForm_Style(Me, True, True)
   
   Set mColle = New Collection
   
   Call Set_Mode(initial)
   
   SendKeys "{TAB}"
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   Err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub Set_Mode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Call SetMode(Me, Mode)
   iMode = Mode
   
   mskDate(1).Enabled = False
   cmdDate(1).Enabled = False
   mskDate(2).Enabled = False
   cmdDate(2).Enabled = False
   
   cmdAddDetail.Visible = True
   cmdEditDetail.Visible = True
   cmdDeleteDetail.Visible = True
   
   cmdAddList.Visible = True
   cmdEditList.Visible = True
   cmdDeleteList.Visible = True
   
   grdData.Enabled = True
   grdData2.Enabled = True
   
   Select Case Mode
      Case initial, Ready
         cmdExport.Visible = True
         cmdExport.Enabled = cBoolTag(cmdExport.tag)
         cmdCopy.Visible = False
         cmdCopy.Enabled = False
         
         cmdAddDetail.Enabled = False
         cmdEditDetail.Enabled = False
         cmdDeleteDetail.Enabled = False
         cmdAddList.Enabled = False
         cmdEditList.Enabled = False
         cmdDeleteList.Enabled = False
         
         txtYear.Locked = False
         txtBookNo.Locked = True
         mskDate(0).Enabled = False
         cmdDate(0).Enabled = False
         txtRemark.Locked = True
         If iMode = initial Then
            grdData.TabStop = False
            grdData2.TabStop = False
         Else
            grdData.TabStop = True
            grdData2.TabStop = True
         End If
         
      Case Add, edit
         cmdExport.Visible = False
         cmdExport.Enabled = False
         
         cmdAddDetail.Enabled = True
         Call ChkCmdDetail
         
         If iMode = Add Then
            txtYear.Locked = False
            cmdCopy.Visible = True
            cmdCopy.Enabled = cBoolTag(cmdCopy.tag)
         ElseIf iMode = edit Then
            txtYear.Locked = True
            cmdCopy.Visible = False
            cmdCopy.Enabled = False
         End If
         
         txtBookNo.Locked = False
         mskDate(0).Enabled = True
         cmdDate(0).Enabled = True
         txtRemark.Locked = False
         grdData.TabStop = True
         grdData2.TabStop = True
         
   End Select
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_Mode")
   Err.Raise gErrhandler.LastErrNo, "Set_Mode", gErrhandler.LastErrMsg
End Sub

Private Function GetData(Optional ByVal pFromCopy As Boolean = False, Optional ByVal pBudgetYear = "") As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim j As Long
   Dim pData() As String
   Dim tmpArray As CgrdArray
   Dim tmpArray2 As CgrdArray

   GetData = False
   
   Set mColle = New Collection
   
   mCArray.Clear
   mCArray_Detail.Clear
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If pBudgetYear = "" Then
      pBudgetYear = Trim$(txtYear.Text)
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", pBudgetYear) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_GetRateGatherYear", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   If Not pFromCopy Then
      txtBookNo.Text = gSASc.SASDGetValue(rcode, "DOC_NO")
      mskDate(0).Text = ThaiDate(gSASc.SASDGetValue(rcode, "DOC_DATE"))
      mskDate(1).Text = ThaiDate(gSASc.SASDGetValue(rcode, "EFF_DATE"))
      mskDate(2).Text = ThaiDate(gSASc.SASDGetValue(rcode, "EXP_DATE"))
      txtRemark.Text = gSASc.SASDGetValue(rcode, "REMARK")
      txtCreateUser.Text = gSASc.SASDGetValue(rcode, "CREATE_USER")
      txtCreateDate.Text = ThaiDate(gSASc.SASDGetValue(rcode, "CREATE_DATETIME"))
      txtUpdateUser.Text = gSASc.SASDGetValue(rcode, "UPDATE_USER")
      txtUpdateDate.Text = ThaiDate(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME"))
   End If
   
   RowCount = Val(gSASc.SASDGetValue(rcode, "ROW_DETAIL"))
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(COL.C_RATE_D_ID, "RATE_D_ID")
   Call cls.SetValue(COL.C_RATE_ID, "RATE_ID")
   Call cls.SetValue(COL.C_EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(COL.C_EQ_TYPE_NAME, "EQ_TYPE_NAME")
   Call cls.SetValue(COL.C_RENT_GROUP_CODE, "RENT_GROUP_CODE")
   Call cls.SetValue(COL.C_RENT_GROUP_NAME, "RENT_GROUP_NAME")
   Call cls.SetValue(COL.C_MAX_QUANTITY, "MAX_QUANTITY")
   Call cls.SetValue(COL.C_MIN_QUANTITY, "MIN_QUANTITY")
   Call cls.SetValue(COL.C_TOT_RATE_AMT, "TOT_RATE_AMT")
   
   ReDim pData(COL.C_COUNT) As String
   For i = 1 To RowCount
      pData(COL.C_RATE_D_ID) = cls.GetValue(COL.C_RATE_D_ID)
      pData(COL.C_RATE_ID) = cls.GetValue(COL.C_RATE_ID)
      pData(COL.C_EQ_TYPE_CODE) = cls.GetValue(COL.C_EQ_TYPE_CODE)
      pData(COL.C_EQ_TYPE_NAME) = cls.GetValue(COL.C_EQ_TYPE_NAME)
      pData(COL.C_RENT_GROUP_CODE) = cls.GetValue(COL.C_RENT_GROUP_CODE)
      pData(COL.C_RENT_GROUP_NAME) = cls.GetValue(COL.C_RENT_GROUP_NAME)
      pData(COL.C_MAX_QUANTITY) = cls.GetValue(COL.C_MAX_QUANTITY)
      pData(COL.C_MIN_QUANTITY) = cls.GetValue(COL.C_MIN_QUANTITY)
      pData(COL.C_TOT_RATE_AMT) = Format_Number(cls.GetValue(COL.C_TOT_RATE_AMT))
      
      pData(COL.C_CODE_GROUP) = pData(COL.C_EQ_TYPE_CODE) & "-" & pData(COL.C_RENT_GROUP_CODE)

      mCArray.Add pData
   Next i

   RowCount = Val(gSASc.SASDGetValue(rcode, "ROW_COUNT"))
   
   Set tmpArray = New CgrdArray
   Call tmpArray.init(COL_DETAIL.C_COUNT)
   ReDim pData(COL_DETAIL.C_COUNT)
   For i = 0 To RowCount
      pData(COL_DETAIL.C_RATE_D_ID) = SASDGetValue_Array(gSASc, rcode, "RATE_D_ID", i)
      pData(COL_DETAIL.C_RATE_INSTEAD_ID) = SASDGetValue_Array(gSASc, rcode, "RATE_INSTEAD_ID", i)
      pData(COL_DETAIL.C_INS_EQ_TYPE_CODE) = SASDGetValue_Array(gSASc, rcode, "INS_EQ_TYPE_CODE", i)
      pData(COL_DETAIL.C_INS_EQ_TYPE_NAME) = SASDGetValue_Array(gSASc, rcode, "INS_EQ_TYPE_NAME", i)
      pData(COL_DETAIL.C_INS_RENT_GROUP_CODE) = SASDGetValue_Array(gSASc, rcode, "INS_RENT_GROUP_CODE", i)
      pData(COL_DETAIL.C_INS_RENT_GROUP_NAME) = SASDGetValue_Array(gSASc, rcode, "INS_RENT_GROUP_NAME", i)
      pData(COL_DETAIL.C_INS_CODE_GROUP) = pData(COL_DETAIL.C_INS_EQ_TYPE_CODE) & "-" & pData(COL_DETAIL.C_INS_RENT_GROUP_CODE)
      
      tmpArray.Add pData
   Next i
   
   For i = 1 To mCArray.ItemCount
      Set tmpArray2 = New CgrdArray
      Call tmpArray2.init(COL_DETAIL.C_COUNT)
      For j = 1 To tmpArray.ItemCount
         If mCArray(i, COL.C_RATE_D_ID) = tmpArray(j, COL_DETAIL.C_RATE_D_ID) Then
            pData(COL_DETAIL.C_RATE_D_ID) = tmpArray(j, COL_DETAIL.C_RATE_D_ID)
            pData(COL_DETAIL.C_RATE_INSTEAD_ID) = tmpArray(j, COL_DETAIL.C_RATE_INSTEAD_ID)
            pData(COL_DETAIL.C_INS_EQ_TYPE_CODE) = tmpArray(j, COL_DETAIL.C_INS_EQ_TYPE_CODE)
            pData(COL_DETAIL.C_INS_EQ_TYPE_NAME) = tmpArray(j, COL_DETAIL.C_INS_EQ_TYPE_NAME)
            pData(COL_DETAIL.C_INS_RENT_GROUP_CODE) = tmpArray(j, COL_DETAIL.C_INS_RENT_GROUP_CODE)
            pData(COL_DETAIL.C_INS_RENT_GROUP_NAME) = tmpArray(j, COL_DETAIL.C_INS_RENT_GROUP_NAME)
            pData(COL_DETAIL.C_INS_CODE_GROUP) = tmpArray(j, COL_DETAIL.C_INS_CODE_GROUP)
            
            tmpArray2.Add pData
         End If
      Next j
      
      mColle.Add tmpArray2
   Next i
   
   Call CalculateSumData
   
   GetData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   mcGridEX_Detail.Rebind
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long
   Dim j As Long
   Dim tmpArray As CgrdArray
   Set tmpArray = New CgrdArray
   Call tmpArray.init(COL_DETAIL.C_COUNT)
   
   SaveData = False

   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_NAME", gUser.ORG_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", Trim$(txtYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", Trim$(txtBookNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", Trim$(txtRemark.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REC_COUNT_N", mCArray.ItemCount) Then GoTo BEFORE_EXIT
   
   For i = 0 To mCArray.ItemCount - 1
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_TYPE_CODE", mCArray(i + 1, COL.C_EQ_TYPE_CODE), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_GROUP_CODE", mCArray(i + 1, COL.C_RENT_GROUP_CODE), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "MAX_QUANTITY", mCArray(i + 1, COL.C_MAX_QUANTITY), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "MIN_QUANTITY", mCArray(i + 1, COL.C_MIN_QUANTITY), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "TOT_RATE_AMT", UnFormat_Number(mCArray(i + 1, COL.C_TOT_RATE_AMT)), i) Then GoTo BEFORE_EXIT
      
      Call CloneMarray(mColle.Item(i + 1), tmpArray)
      If Not SASDAddVar_Array(gSASc, pSASD, "REC_COUNT_P", tmpArray.ItemCount, i) Then GoTo BEFORE_EXIT
      
      For j = 0 To tmpArray.ItemCount - 1
         If Not SASDAddVar_Array_2D(gSASc, pSASD, "INS_EQ_TYPE_CODE", tmpArray(j + 1, COL_DETAIL.C_INS_EQ_TYPE_CODE), i, j) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array_2D(gSASc, pSASD, "INS_RENT_GROUP_CODE", tmpArray(j + 1, COL_DETAIL.C_INS_RENT_GROUP_CODE), i, j) Then GoTo BEFORE_EXIT
      Next j

   Next i
   
   If iMode = Add Then
      If Not CallService(gSASc, "E2_InsRateGatherYear", pSASD, rcode, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      If Not SASDAddVar(gSASc, pSASD, "RATE_ID", mCArray(1, COL.C_RATE_ID)) Then GoTo BEFORE_EXIT
      If Not CallService(gSASc, "E2_UpdRateGatherYear", pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
   End If
   
   SaveData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long

   DeleteData = False
   
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_NAME", gUser.ORG_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RATE_ID", mCArray(1, COL.C_RATE_ID)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_DelRateGatherYear", pSASD, rcode, CALL_SERVICE_TIMEOUT, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Sub ClearData()
On Error GoTo ErrHandle
   
   Dim i As Long
   
   txtBookNo.Text = ""
   
   For i = 0 To mskDate.count - 1
      mskDate(i).Text = gConstMskDate
   Next i
   
   txtRemark.Text = ""
   txtNo.Text = ""
   txtLeast.Text = ""
   txtRentRate.Text = ""
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   If mCArray_Detail.ItemCount > 0 Then
      mCArray_Detail.Clear
      mcGridEX_Detail.Rebind
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearHeader")
   Err.Raise gErrhandler.LastErrNo, "ClearHeader", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If Not Validate_Lengh(txtYear.Text, lblYear.Caption, 4, 4, True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Lengh(txtBookNo.Text, lblBookNo.Caption, 1, 40, True) Then
      mLock.UnlockUI
      If txtBookNo.Visible And txtBookNo.Enabled Then
         txtBookNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, True, , lblDate(0).Caption, , False) Then
      mLock.UnlockUI
      If mskDate(0).Visible And mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount < 1 Then
      MsgBox "กรุณาใส่ข้อมูลรายละเอียด" & TITLE_NAME & " อย่างน้อย 1 รายการ", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cmdAddDetail.Visible And cmdAddDetail.Enabled Then
         cmdAddDetail.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validatedata")
   Err.Raise gErrhandler.LastErrNo, "Validatedata", gErrhandler.LastErrMsg
End Function

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle

   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If mColle.count < 1 Then
      GoTo BEFORE_EXIT
   End If
   
   'mcArray_Detail.Clear
   Call CloneMarray(mColle.Item(grdData.row), mCArray_Detail)
   mcGridEX_Detail.Rebind
   
   Call ChkCmdInsDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBookNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtBookNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBookNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRemark)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

   If iMode = Add Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   Err.Raise gErrhandler.LastErrNo, "txtYear_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYear)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Add Or iMode = edit Then
      GoTo BEFORE_EXIT
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Lengh(txtYear.Text, lblYear.Caption, 4, 4, True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetData Then
      GoTo BEFORE_EXIT
   End If
   
   Call Set_Mode(Ready)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CalculateSumData()
On Error GoTo ErrHandle
   
   Dim lngSumQty As Long
   Dim lngSumLeast As Long
   Dim dblSumTotal As Double
   Dim i As Long
   
   If Not mCArray.ItemCount > 0 Then
      txtNo.Text = ""
      txtLeast.Text = ""
      txtRentRate.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mCArray.ItemCount
      lngSumQty = lngSumQty + mCArray(i, COL.C_MAX_QUANTITY)
      lngSumLeast = lngSumLeast + Val(mCArray(i, COL.C_MIN_QUANTITY))
      dblSumTotal = dblSumTotal + CDbl(UnFormat_Number(mCArray(i, COL.C_TOT_RATE_AMT)))
   Next i
   
   txtNo.Text = str(lngSumQty)
   txtLeast.Text = str(lngSumLeast)
   txtRentRate.Text = Format_Number(str(dblSumTotal))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateSumData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetDataToFile(ByVal pBudgetYear As String) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim pData() As String

   GetDataToFile = False
      
   mCArray_ToFile.Clear
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", pBudgetYear) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_GetExpRateGatherYear", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = Val(gSASc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, RowCount, COL_TOFILE.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(COL_TOFILE.C_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL_TOFILE.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL_TOFILE.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL_TOFILE.C_EFF_DATE, "EFF_DATE")
   Call cls.SetValue(COL_TOFILE.C_EXP_DATE, "EXP_DATE")
   Call cls.SetValue(COL_TOFILE.C_EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(COL_TOFILE.C_RENT_GROUP_CODE, "RENT_GROUP_CODE")
   Call cls.SetValue(COL_TOFILE.C_RENT_GROUP_NAME, "RENT_GROUP_NAME")
   Call cls.SetValue(COL_TOFILE.C_MAX_QUANTITY, "MAX_QUANTITY")
   Call cls.SetValue(COL_TOFILE.C_MIN_QUANTITY, "MIN_QUANTITY")
   Call cls.SetValue(COL_TOFILE.C_TOT_RATE_AMT, "TOT_RATE_AMT")
   Call cls.SetValue(COL_TOFILE.C_INS_EQ_TYPE_CODE, "INS_EQ_TYPE_CODE")
   Call cls.SetValue(COL_TOFILE.C_INS_RENT_GROUP_CODE, "INS_RENT_GROUP_CODE")
   Call cls.SetValue(COL_TOFILE.C_INS_RENT_GROUP_NAME, "INS_RENT_GROUP_NAME")
 
   ReDim pData(COL_TOFILE.C_COUNT) As String
   For i = 1 To RowCount
      pData(COL_TOFILE.C_BUDGET_YEAR) = cls.GetValue(COL_TOFILE.C_BUDGET_YEAR)
      pData(COL_TOFILE.C_DOC_NO) = cls.GetValue(COL_TOFILE.C_DOC_NO)
      pData(COL_TOFILE.C_DOC_DATE) = ThaiDate(cls.GetValue(COL_TOFILE.C_DOC_DATE))
      pData(COL_TOFILE.C_EFF_DATE) = ThaiDate(cls.GetValue(COL_TOFILE.C_EFF_DATE))
      pData(COL_TOFILE.C_EXP_DATE) = ThaiDate(cls.GetValue(COL_TOFILE.C_EXP_DATE))
      pData(COL_TOFILE.C_EQ_TYPE_CODE) = cls.GetValue(COL_TOFILE.C_EQ_TYPE_CODE)
      pData(COL_TOFILE.C_RENT_GROUP_CODE) = cls.GetValue(COL_TOFILE.C_RENT_GROUP_CODE)
      pData(COL_TOFILE.C_RENT_GROUP_NAME) = cls.GetValue(COL_TOFILE.C_RENT_GROUP_NAME)
      pData(COL_TOFILE.C_MAX_QUANTITY) = cls.GetValue(COL_TOFILE.C_MAX_QUANTITY)
      pData(COL_TOFILE.C_MIN_QUANTITY) = cls.GetValue(COL_TOFILE.C_MIN_QUANTITY)
      pData(COL_TOFILE.C_TOT_RATE_AMT) = Format_Number(cls.GetValue(COL_TOFILE.C_TOT_RATE_AMT))
      pData(COL_TOFILE.C_INS_EQ_TYPE_CODE) = cls.GetValue(COL_TOFILE.C_INS_EQ_TYPE_CODE)
      pData(COL_TOFILE.C_INS_RENT_GROUP_CODE) = cls.GetValue(COL_TOFILE.C_INS_RENT_GROUP_CODE)
      pData(COL_TOFILE.C_INS_RENT_GROUP_NAME) = cls.GetValue(COL_TOFILE.C_INS_RENT_GROUP_NAME)
      
      mCArray_ToFile.Add pData
   Next i
      
   GetDataToFile = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetDataToFile")
   Err.Raise gErrhandler.LastErrNo, "GetDataToFile", gErrhandler.LastErrMsg
End Function
