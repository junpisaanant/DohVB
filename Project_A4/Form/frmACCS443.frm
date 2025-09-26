VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS443 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7725
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7725
   ScaleWidth      =   12000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdApproveAudit 
      Caption         =   "ยืนยันการตรวจสอบ"
      Height          =   375
      Left            =   6900
      TabIndex        =   41
      Top             =   6720
      Width           =   1665
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4120
      TabIndex        =   40
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2750
      TabIndex        =   39
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   38
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "จัดทำบัญชี"
      Height          =   375
      Left            =   0
      TabIndex        =   37
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5500
      TabIndex        =   36
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   35
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   34
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Height          =   1440
         Left            =   120
         TabIndex        =   12
         Top             =   4635
         Width           =   11505
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   2895
            Style           =   1  'Graphical
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   240
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   1
            Left            =   6330
            Style           =   1  'Graphical
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   240
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   1665
            TabIndex        =   15
            Top             =   240
            Width           =   1185
            _ExtentX        =   2090
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   1
            Left            =   5100
            TabIndex        =   16
            Top             =   240
            Width           =   1185
            _ExtentX        =   2090
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtComm1Pos 
            Height          =   315
            Left            =   1650
            TabIndex        =   17
            Top             =   980
            Width           =   2535
            _ExtentX        =   4471
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   3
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
         Begin EMS.SmartTextBox txtComm2Pos 
            Height          =   315
            Left            =   5100
            TabIndex        =   18
            Top             =   980
            Width           =   2520
            _ExtentX        =   4445
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   3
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
         Begin EMS.SmartTextBox txtComm3Pos 
            Height          =   315
            Left            =   8700
            TabIndex        =   19
            Top             =   980
            Width           =   2520
            _ExtentX        =   4445
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   3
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
         Begin EMS.ComboSelect cboComm1Name 
            Height          =   315
            Left            =   1650
            TabIndex        =   20
            Top             =   620
            Width           =   2535
            _ExtentX        =   4471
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
            RoleName        =   "ประธานกรรมการ"
         End
         Begin EMS.ComboSelect cboComm2Name 
            Height          =   315
            Left            =   5100
            TabIndex        =   21
            Top             =   620
            Width           =   2535
            _ExtentX        =   4471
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
            RoleName        =   "กรรมการ1"
         End
         Begin EMS.ComboSelect cboComm3Name 
            Height          =   315
            Left            =   8700
            TabIndex        =   22
            Top             =   620
            Width           =   2535
            _ExtentX        =   4471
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
            RoleName        =   "กรรมการ2"
         End
         Begin VB.Label lblAuditStartDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ทำการตรวจสอบ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   150
            TabIndex        =   30
            Top             =   300
            Width           =   1425
         End
         Begin VB.Label lblAuditEndDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่แล้วเสร็จ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4060
            TabIndex        =   29
            Top             =   270
            Width           =   960
         End
         Begin VB.Label lblComm1Name 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประธานกรรมการ"
            Height          =   195
            Left            =   345
            TabIndex        =   28
            Top             =   680
            Width           =   1215
         End
         Begin VB.Label lblComm2Name 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "กรรมการ"
            Height          =   195
            Left            =   4360
            TabIndex        =   27
            Top             =   680
            Width           =   660
         End
         Begin VB.Label lblComm3Name 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "กรรมการ"
            Height          =   195
            Left            =   7940
            TabIndex        =   26
            Top             =   680
            Width           =   660
         End
         Begin VB.Label lblComm1Pos 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            Height          =   165
            Index           =   2
            Left            =   960
            TabIndex        =   25
            Top             =   1055
            Width           =   600
         End
         Begin VB.Label lblComm2Pos 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            Height          =   165
            Index           =   0
            Left            =   4420
            TabIndex        =   24
            Top             =   1055
            Width           =   600
         End
         Begin VB.Label lbllComm3Pos 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            Height          =   165
            Index           =   1
            Left            =   8000
            TabIndex        =   23
            Top             =   1055
            Width           =   600
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   435
         Left            =   120
         TabIndex        =   3
         Top             =   6120
         Width           =   11505
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   700
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   40
            Width           =   1800
            _ExtentX        =   3175
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3540
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   40
            Width           =   1900
            _ExtentX        =   3360
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
            Left            =   6480
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   45
            Width           =   1800
            _ExtentX        =   3175
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9540
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   45
            Width           =   1900
            _ExtentX        =   3360
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5700
            TabIndex        =   11
            Top             =   105
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8520
            TabIndex        =   10
            Top             =   105
            Width           =   885
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2820
            TabIndex        =   9
            Top             =   100
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   120
            TabIndex        =   8
            Top             =   100
            Width           =   435
         End
      End
      Begin GridEX20.GridEX GridData 
         Height          =   4065
         Left            =   120
         TabIndex        =   31
         Top             =   585
         Width           =   11505
         _ExtentX        =   20294
         _ExtentY        =   7170
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmACCS443.frx":0000
         FormatStyle(2)  =   "frmACCS443.frx":015C
         FormatStyle(3)  =   "frmACCS443.frx":020C
         FormatStyle(4)  =   "frmACCS443.frx":02C0
         FormatStyle(5)  =   "frmACCS443.frx":0398
         FormatStyle(6)  =   "frmACCS443.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmACCS443.frx":0530
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   4590
         TabIndex        =   32
         Top             =   180
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   9999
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
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ : "
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   10665
         TabIndex        =   42
         Top             =   240
         Width           =   600
      End
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   3645
         TabIndex        =   33
         Top             =   240
         Width           =   870
      End
   End
   Begin VB.CommandButton cmdCancelApproveAudit 
      Caption         =   "ยกเลิกการตรวจสอบ"
      Height          =   375
      Left            =   6900
      TabIndex        =   1
      Top             =   7200
      Width           =   1665
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   0
      Top             =   7170
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS443"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS443"
Private Const SCREEN_ID = "ACCS443"
Private Const TITLE_NAME = "ตรวจสอบครุภัณฑ์สำรวจประจำปี"

Private Const DRAFTING As String = "O"
Private Const APPROVED As String = "C"
Private Const OPERATED As String = "D"

Private Const ChkFlagTrue As String = "Y"
Private Const ChkFlagFalse As String = "N"

Private Const GridChkTrue As Integer = -1
Private Const GridChkFalse As Integer = 0

Private Const AUDIT_APPROVE As String = "A"
Private Const AUDIT_CANCEL_APPROVE As String = "C"

Private Enum ServiceTYPE
   Insert = 0
   Update
End Enum

Private Enum GCOL
   C_ORDER_NO = 0
   C_MAKE_NAME
   C_ASSET_SURVEY_NAME
   C_SURVEY_NO
   C_SERIAL_NO
   'สถานะ
   C_STATUS_A 'สภาพดี
   C_STATUS_B 'ชำรุด
   C_STATUS_C 'เสื่อมคุณภาพ
   C_STATUS_D 'สูญไป
   C_STATUS_E 'เก็บไว้นาน ไม่นำไปใช้
   C_STATUS_F 'หมดความจำเป็น
   C_REMARK
   'Hidden Column
   C_SURVEY_AUDIT_D_ID
   C_SURVEY_ID
   C_UNIT_ID
   C_PRICE
   C_COUNT
End Enum

Private Enum AuditDate
   START_DATE = 0
   END_DATE
End Enum

Private pData() As String

Private iMode As Enum_ScrMode
Private dMode As Enum_ScrMode

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

'Private Members
Private mSurveyAuditId As String

Private isShowAddBtn As Boolean
Private mBudgetYear As String
Private mAuditStatus As String

Private sAuditDateFr As String
Private sAuditDateTo As String
Private sComm1Name As String
Private sComm2Name As String
Private sComm3Name As String
Private sComm1Pos As String
Private sComm2Pos As String
Private sComm3Pos As String

'------------------
'Service Caller
'------------------
Private Function A4_ApproveSurveyAudit(RequestType As String) As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String
   
   A4_ApproveSurveyAudit = False

   sServiceName = "A4_ApproveSurveyAudit"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", RequestType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SURVEY_AUDIT_ID", mSurveyAuditId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", Trim$(txtBudgetYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Confirm_approve) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   A4_ApproveSurveyAudit = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "A4_ApproveSurveyAudit")
   Err.Raise gErrhandler.LastErrNo, "A4_ApproveSurveyAudit", gErrhandler.LastErrMsg
End Function

Private Function BindGridData(gSaSc As SASc_5, lngSout As Long) As Boolean
   On Error GoTo ErrHandle
   Dim lngI As Long
   Dim cls As clsPipeData
   Dim lngRowCount As Long

   mCArray.Clear
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   
   If lngRowCount > 0 Then
      ReDim pData(GCOL.C_COUNT) As String
      Set cls = New clsPipeData
      With cls
      
         Call cls.init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout)
   
         'Visible Columns
         Call .SetValue(GCOL.C_MAKE_NAME, "MAKE_NAME")
         Call .SetValue(GCOL.C_ASSET_SURVEY_NAME, "ASSET_SURVEY_NAME")
         Call .SetValue(GCOL.C_SURVEY_NO, "SURVEY_NO")
         Call .SetValue(GCOL.C_SERIAL_NO, "SERIAL_NO")
      
         Call .SetValue(GCOL.C_STATUS_A, "STATUS_A")
         Call .SetValue(GCOL.C_STATUS_B, "STATUS_B")
         Call .SetValue(GCOL.C_STATUS_C, "STATUS_C")
         Call .SetValue(GCOL.C_STATUS_D, "STATUS_D")
         Call .SetValue(GCOL.C_STATUS_E, "STATUS_E")
         Call .SetValue(GCOL.C_STATUS_F, "STATUS_F")
      
         Call .SetValue(GCOL.C_REMARK, "REMARK")
      
         'Hidden Columns
         Call .SetValue(GCOL.C_SURVEY_AUDIT_D_ID, "SURVEY_AUDIT_D_ID")
         Call .SetValue(GCOL.C_SURVEY_ID, "SURVEY_ID")
         Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
         Call .SetValue(GCOL.C_PRICE, "PRICE")
      
         For lngI = 0 To lngRowCount - 1
         
            pData(GCOL.C_ORDER_NO) = lngI + 1
            pData(GCOL.C_SURVEY_AUDIT_D_ID) = .GetValue(GCOL.C_SURVEY_AUDIT_D_ID)
            pData(GCOL.C_ASSET_SURVEY_NAME) = .GetValue(GCOL.C_ASSET_SURVEY_NAME)
            pData(GCOL.C_SURVEY_ID) = .GetValue(GCOL.C_SURVEY_ID)
            pData(GCOL.C_SURVEY_NO) = .GetValue(GCOL.C_SURVEY_NO)
            pData(GCOL.C_SERIAL_NO) = .GetValue(GCOL.C_SERIAL_NO)
            pData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
            pData(GCOL.C_MAKE_NAME) = .GetValue(GCOL.C_MAKE_NAME)
            pData(GCOL.C_PRICE) = .GetValue(GCOL.C_PRICE)
            pData(GCOL.C_STATUS_A) = IIf(.GetValue(GCOL.C_STATUS_A) = ChkFlagTrue, GridChkTrue, GridChkFalse)
            pData(GCOL.C_STATUS_B) = IIf(.GetValue(GCOL.C_STATUS_B) = ChkFlagTrue, GridChkTrue, GridChkFalse)
            pData(GCOL.C_STATUS_C) = IIf(.GetValue(GCOL.C_STATUS_C) = ChkFlagTrue, GridChkTrue, GridChkFalse)
            pData(GCOL.C_STATUS_D) = IIf(.GetValue(GCOL.C_STATUS_D) = ChkFlagTrue, GridChkTrue, GridChkFalse)
            pData(GCOL.C_STATUS_E) = IIf(.GetValue(GCOL.C_STATUS_E) = ChkFlagTrue, GridChkTrue, GridChkFalse)
            pData(GCOL.C_STATUS_F) = IIf(.GetValue(GCOL.C_STATUS_F) = ChkFlagTrue, GridChkTrue, GridChkFalse)
            pData(GCOL.C_REMARK) = .GetValue(GCOL.C_REMARK)
         
            mCArray.Add pData
         
         Next
      
      End With
   
   End If
   
   mCGridEX.Rebind

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "BindingData")
   Err.Raise gErrhandler.LastErrNo, "BindingData", gErrhandler.LastErrMsg
End Function

Private Function A4_ProcessSurveyAudit() As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRowCount As Long
   Dim lngRowCountDtl As Long
   Dim cls As clsPipeData
   Dim clsDtl As clsPipeData
   Dim sServiceName As String
   Dim sBudgetYear As String
   
   'Prepare Data ---------------
   sBudgetYear = Trim$(txtBudgetYear.Text)
   
   A4_ProcessSurveyAudit = False
   
   sServiceName = "A4_ProcessSurveyAudit"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, No_Data_Found) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout, , , True) Then GoTo BEFORE_EXIT
   
   Call BindGridData(gSaSc, lngSout)
   
   A4_ProcessSurveyAudit = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "A4_ProcessSurveyAudit")
   Err.Raise gErrhandler.LastErrNo, "A4_ProcessSurveyAudit", gErrhandler.LastErrMsg
End Function

Private Function A4_GetSurveyAudit() As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRowCount As Long
   Dim lngRowCountDtl As Long
   Dim cls As clsPipeData
   Dim clsDtl As clsPipeData
   Dim sServiceName As String
   Dim sBudgetYear As String
   
   'Prepare Data ---------------
   sBudgetYear = Trim$(txtBudgetYear.Text)
   
   A4_GetSurveyAudit = False
   
   sServiceName = "A4_GetSurveyAudit"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   
   If mSurveyAuditId <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "SURVEY_AUDIT_ID", mSurveyAuditId) Then GoTo BEFORE_EXIT
   ElseIf sBudgetYear <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   Else
      Call MsgBox("Coding Bug [ID & BudgetYear] Are Null!!!", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, No_Data_Found) Then GoTo BEFORE_EXIT
   If SASDGetValue(gSaSc, lngSout, "RET_CODE") = RET_DATA_NOT_FOUND Then
      GoTo BEFORE_EXIT
   End If
   
   mSurveyAuditId = SASDGetValue(gSaSc, lngSout, "SURVEY_AUDIT_ID")
   mAuditStatus = SASDGetValue(gSaSc, lngSout, "STATUS")
   txtBudgetYear.Text = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")

   Dim tmpDate As String
   tmpDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "AUDIT_DATE_FR"))
   mskDate(AuditDate.START_DATE).Text = IIf(tmpDate = "", gConstMskDate, tmpDate)
   tmpDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "AUDIT_DATE_TO"))
   mskDate(AuditDate.END_DATE).Text = IIf(tmpDate = "", gConstMskDate, tmpDate)
   
   cboComm1Name.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_NAME")
   cboComm2Name.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_NAME")
   cboComm3Name.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_NAME")
   txtComm1Pos.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_POS")
   txtComm2Pos.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_POS")
   txtComm3Pos.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_POS")
   
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtCreateUser.Text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   
   If mAuditStatus = "O" Then
      lblStatus.Caption = "สถานะ : จัดทำบัญชี"
   ElseIf mAuditStatus = "C" Then
      lblStatus.Caption = "สถานะ : ยืนยันการตรวจสอบแล้ว"
   ElseIf mAuditStatus = "D" Then
      lblStatus.Caption = "สถานะ : จัดทำ จน.5 แล้ว"
   Else
      lblStatus.Caption = "สถานะ : "
   End If

   Call BindGridData(gSaSc, lngSout)
   A4_GetSurveyAudit = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "A4_GetSurveyAudit ")
   Err.Raise gErrhandler.LastErrNo, "A4_GetSurveyAudit ", gErrhandler.LastErrMsg
End Function

Private Function ConvertIntStatusFlag(pValue As String) As String
On Error GoTo ErrHandle
Dim temp As String

   temp = pValue
   temp = Replace$(temp, "" & GridChkTrue, ChkFlagTrue)
   temp = Replace$(temp, "" & GridChkFalse, ChkFlagFalse)
   
   ConvertIntStatusFlag = temp

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ConvertIntStatusFlag")
   Err.Raise gErrhandler.LastErrNo, "ConvertIntStatusFlag", gErrhandler.LastErrMsg
End Function

Private Function AssignDetailVars(gSaSc As SASc_5, lngSin As Long, sType As ServiceTYPE) As Boolean
On Error GoTo ErrHandle
Dim i As Integer

   Dim lngRowCount As Long: lngRowCount = mCArray.ItemCount
      
   AssignDetailVars = False
   
   Dim sAuditDateFr As String: sAuditDateFr = DateDMY2YMD(mskDate(AuditDate.START_DATE))
   Dim sAuditDateTo As String: sAuditDateTo = DateDMY2YMD(mskDate(AuditDate.END_DATE))
   Dim sComm1Name As String: sComm1Name = Trim$(cboComm1Name.Text)
   Dim sComm2Name As String: sComm2Name = Trim$(cboComm2Name.Text)
   Dim sComm3Name As String: sComm3Name = Trim$(cboComm3Name.Text)
   Dim sComm1Pos As String: sComm1Pos = Trim$(txtComm1Pos.Text)
   Dim sComm2Pos As String: sComm2Pos = Trim$(txtComm2Pos.Text)
   Dim sComm3Pos As String: sComm3Pos = Trim$(txtComm3Pos.Text)
   
   'Header
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "AUDIT_DATE_FR", sAuditDateFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "AUDIT_DATE_TO", sAuditDateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE1_NAME", sComm1Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE1_POS", sComm1Pos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE2_NAME", sComm2Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE2_POS", sComm2Pos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE3_NAME", sComm3Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE3_POS", sComm3Pos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   
   'Detail
   If Not SASDAddVar(gSaSc, lngSin, "REC_COUNT", mCArray.ItemCount) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVarPipe(gSaSc, lngSin, "SURVEY_ID", mCArray, GCOL.C_SURVEY_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "SURVEY_AUDIT_D_ID", mCArray, GCOL.C_SURVEY_AUDIT_D_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "SERIAL_NO", mCArray, GCOL.C_SERIAL_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "UNIT_ID", mCArray, GCOL.C_UNIT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "PRICE", mCArray, GCOL.C_PRICE) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "REMARK", mCArray, GCOL.C_REMARK) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "STATUS_A", ConvertIntStatusFlag(ConvertGrdArrayToColumnPipe(mCArray, GCOL.C_STATUS_A))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STATUS_B", ConvertIntStatusFlag(ConvertGrdArrayToColumnPipe(mCArray, GCOL.C_STATUS_B))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STATUS_C", ConvertIntStatusFlag(ConvertGrdArrayToColumnPipe(mCArray, GCOL.C_STATUS_C))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STATUS_D", ConvertIntStatusFlag(ConvertGrdArrayToColumnPipe(mCArray, GCOL.C_STATUS_D))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STATUS_E", ConvertIntStatusFlag(ConvertGrdArrayToColumnPipe(mCArray, GCOL.C_STATUS_E))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STATUS_F", ConvertIntStatusFlag(ConvertGrdArrayToColumnPipe(mCArray, GCOL.C_STATUS_F))) Then GoTo BEFORE_EXIT
   
   AssignDetailVars = True
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AssignDetailVars")
   Err.Raise gErrhandler.LastErrNo, "AssignDetailVars", gErrhandler.LastErrMsg
End Function

Private Function A4_InsSurveyAudit() As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String

   A4_InsSurveyAudit = False
   
   sServiceName = "A4_InsSurveyAudit"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   'Add Service Variable Stuff
   If Not AssignDetailVars(gSaSc, lngSin, Insert) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   mSurveyAuditId = SASDGetValue(gSaSc, lngSout, "SURVEY_AUDIT_ID")
   
   A4_InsSurveyAudit = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "A4_InsSurveyAudit")
   Err.Raise gErrhandler.LastErrNo, "A4_InsSurveyAudit", gErrhandler.LastErrMsg
End Function

Private Function A4_UpdSurveyAudit() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String

   A4_UpdSurveyAudit = False
   
   sServiceName = "A4_UpdSurveyAudit"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   'Add Service Variable Stuff
   If Not SASDAddVar(gSaSc, lngSin, "SURVEY_AUDIT_ID", mSurveyAuditId) Then GoTo BEFORE_EXIT
   If Not AssignDetailVars(gSaSc, lngSin, Update) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   A4_UpdSurveyAudit = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "A4_UpdSurveyAudit ")
   Err.Raise gErrhandler.LastErrNo, "A4_UpdSurveyAudit ", gErrhandler.LastErrMsg
End Function

Private Function A4_DelSurveyAudit() As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String

   A4_DelSurveyAudit = False
   
   sServiceName = "A4_DelSurveyAudit"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   'Add Service Variable Stuff
   If Not SASDAddVar(gSaSc, lngSin, "SURVEY_AUDIT_ID", mSurveyAuditId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", Trim$(txtBudgetYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   A4_DelSurveyAudit = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "A4_DelSurveyAudit")
   Err.Raise gErrhandler.LastErrNo, "A4_DelSurveyAudit", gErrhandler.LastErrMsg
End Function

'------------------
'END Service Caller
'------------------
Private Function initCtrlProperties() As Boolean
On Error GoTo ErrHandle
Dim tIdx As Integer

   Call SetCtrlProperty(txtBudgetYear, tIdx)
   Call SetCtrlProperty(GridData, tIdx)
   
   Call SetCtrlProperty(mskDate(AuditDate.START_DATE), tIdx)
   Call SetCtrlProperty(cmdCalen(AuditDate.START_DATE), tIdx)
   Call SetCtrlProperty(mskDate(AuditDate.END_DATE), tIdx)
   Call SetCtrlProperty(cmdCalen(AuditDate.END_DATE), tIdx)
   
   Call SetCtrlProperty(cboComm1Name, tIdx)
   Call SetSmartTextBoxProperty(txtComm1Pos, tIdx, , , 100)
   
   Call SetCtrlProperty(cboComm2Name, tIdx)
   Call SetSmartTextBoxProperty(txtComm2Pos, tIdx, , , 100)
   
   Call SetCtrlProperty(cboComm3Name, tIdx)
   Call SetSmartTextBoxProperty(txtComm3Pos, tIdx, , , 100)
   
   
   Call SetCtrlProperty(cmdAdd, tIdx)
   Call SetCtrlProperty(cmdEdit, tIdx)
   Call SetCtrlProperty(cmdDelete, tIdx)
   Call SetCtrlProperty(cmdSearch, tIdx)
   Call SetCtrlProperty(cmdPrint, tIdx)
   Call SetCtrlProperty(cmdApproveAudit, tIdx)
   Call SetCtrlProperty(cmdCancelApproveAudit, tIdx)
   
   Call SetCtrlProperty(cmdSave, tIdx)
   Call SetCtrlProperty(cmdCancel, tIdx)
   
   Call SetCtrlProperty(cmdExit, tIdx)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initCtrlProperties")
   Err.Raise gErrhandler.LastErrNo, "initCtrlProperties", gErrhandler.LastErrMsg
End Function

Private Sub LoadInput()
On Error GoTo ErrHandle

   mBudgetYear = txtBudgetYear.Text
   
   sAuditDateFr = DateDMY2YMD(mskDate(AuditDate.START_DATE).Text)
   sAuditDateTo = DateDMY2YMD(mskDate(AuditDate.END_DATE).Text)
   
   sComm1Name = cboComm1Name.Text
   sComm2Name = cboComm2Name.Text
   sComm3Name = cboComm3Name.Text
   
   sComm1Pos = Trim$(txtComm1Pos.Text)
   sComm2Pos = Trim$(txtComm2Pos.Text)
   sComm3Pos = Trim$(txtComm3Pos.Text)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadInput")
   Err.Raise gErrhandler.LastErrNo, "LoadInput", gErrhandler.LastErrMsg
End Sub

Private Sub ClearScreen(Optional clearId As Boolean = False)
On Error GoTo ErrHandle

   If clearId Then
      mSurveyAuditId = ""
   End If
   
   isShowAddBtn = False
   
   txtBudgetYear.Text = ""
   
   ClearDetail
   ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearScreen")
   Err.Raise gErrhandler.LastErrNo, "ClearScreen", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDetail()
On Error GoTo ErrHandle

   mskDate(AuditDate.START_DATE).Text = gConstMskDate
   mskDate(AuditDate.END_DATE).Text = gConstMskDate
   
   cboComm1Name.Text = ""
   cboComm2Name.Text = ""
   cboComm3Name.Text = ""
   
   txtComm1Pos.Text = ""
   txtComm2Pos.Text = ""
   txtComm3Pos.Text = ""
   
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""
   lblStatus.Caption = "สถานะ : "

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearDetail", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Prompt_Clear
   GridData.AllowEdit = False
   mCGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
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

   Call Grid_Init_Default(GridData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขทะเบียน" & vbCrLf & "หมายเลขเครื่อง" & vbCrLf & "(ถ้ามี)", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "สภาพดี", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "สภาพชำรุด", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "เสื่อมคุณภาพ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "สูญไป", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "เก็บไว้นาน" & vbCrLf & "ไม่นำไปใช้งาน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "หมดความจำเป็น" & vbCrLf & "ต้องใช้ในราชการ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ความเห็นของ" & vbCrLf & "คณะกรรมการฯ", 4, jgexAlignLeft, , 250)
   
   m_TotalWidth = 15
   Call CrateGrid(GridData, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(GridData, mCArray, , False)
   
   'Set Fixed Column width
   GridData.Columns(GCOL.C_STATUS_A + 1).Width = 630
   GridData.Columns(GCOL.C_STATUS_B + 1).Width = 900
   GridData.Columns(GCOL.C_STATUS_C + 1).Width = 1035
   GridData.Columns(GCOL.C_STATUS_D + 1).Width = 555
   GridData.Columns(GCOL.C_STATUS_E + 1).Width = 1965
   GridData.Columns(GCOL.C_STATUS_F + 1).Width = 2505
   
   GridData.AllowEdit = False
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetEditableGridData()
On Error GoTo ErrHandle

   mCGridEX.Prompt_Clear
   
   Call mCGridEX.Prompt_Add(GCOL.C_STATUS_A + 1)
   Call mCGridEX.Prompt_Add(GCOL.C_STATUS_B + 1)
   Call mCGridEX.Prompt_Add(GCOL.C_STATUS_C + 1)
   Call mCGridEX.Prompt_Add(GCOL.C_STATUS_D + 1)
   Call mCGridEX.Prompt_Add(GCOL.C_STATUS_E + 1)
   Call mCGridEX.Prompt_Add(GCOL.C_STATUS_F + 1)
   
   Call mCGridEX.Prompt_Add(GCOL.C_REMARK + 1)
   
   GridData.AllowEdit = True

   mCGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEditableGridData")
   Err.Raise gErrhandler.LastErrNo, "SetEditableGridData", gErrhandler.LastErrMsg
End Sub

Private Sub InitInterface()
On Error GoTo ErrHandle

   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call initCtrlProperties
   Call LoadP2PicCalen(cmdCalen(AuditDate.START_DATE), cmdCalen(AuditDate.END_DATE))
   
   'Reposition Button
   cmdExit.Top = cmdCancel.Top
   cmdCancelApproveAudit.Top = cmdApproveAudit.Top
   
   iMode = initial
   Call SetMode(Me, iMode)
   
   dMode = initial
   Call SetLocalMode(dMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitInterface")
   Err.Raise gErrhandler.LastErrNo, "InitInterface", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(dMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case dMode
      Case initial
         txtBudgetYear.Enabled = True
      
         GridData.Enabled = False
         
         mskDate(AuditDate.START_DATE).Enabled = False
         mskDate(AuditDate.END_DATE).Enabled = False
         
         cmdCalen(AuditDate.START_DATE).Enabled = False
         cmdCalen(AuditDate.END_DATE).Enabled = False
         
         cboComm1Name.Enabled = False
         cboComm2Name.Enabled = False
         cboComm3Name.Enabled = False
         
         txtComm1Pos.Enabled = False
         txtComm2Pos.Enabled = False
         txtComm3Pos.Enabled = False
         '================================================
         
         If Not isShowAddBtn Then
            cmdAdd.Visible = False
         Else
            cmdAdd.Visible = True
         End If
         
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         
         cmdApproveAudit.Visible = False
         cmdApproveAudit.Enabled = False
         
         cmdCancelApproveAudit.Visible = False
         cmdCancelApproveAudit.Enabled = False
         
      Case Ready
         cmdAdd.Visible = False ' ซ่อนปุ่มจัดทำ
      
         txtBudgetYear.Enabled = True
      
         GridData.Enabled = True
         GridData.AllowEdit = False
         
         mskDate(AuditDate.START_DATE).Enabled = False
         mskDate(AuditDate.END_DATE).Enabled = False
         
         cmdCalen(AuditDate.START_DATE).Enabled = False
         cmdCalen(AuditDate.END_DATE).Enabled = False
         
         cboComm1Name.Enabled = False
         cboComm2Name.Enabled = False
         cboComm3Name.Enabled = False
         
         txtComm1Pos.Enabled = False
         txtComm2Pos.Enabled = False
         txtComm3Pos.Enabled = False
         '================================================
      
         cmdAdd.Visible = False
         
         If mAuditStatus = DRAFTING Then
         
            cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
            cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
         
            cmdApproveAudit.Visible = True
            cmdApproveAudit.Enabled = cBoolTag(cmdApproveAudit.tag)
            
            cmdCancelApproveAudit.Visible = False
            cmdCancelApproveAudit.Enabled = False
            '================================================
         ElseIf mAuditStatus = APPROVED Or mAuditStatus = OPERATED Then
         
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
         
            cmdApproveAudit.Visible = False
            cmdApproveAudit.Enabled = False
            
            cmdCancelApproveAudit.Visible = True
            cmdCancelApproveAudit.Enabled = cBoolTag(cmdCancelApproveAudit.tag)
            '================================================
            
         Else
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
         
            cmdApproveAudit.Visible = False
            cmdApproveAudit.Enabled = False
            
            cmdCancelApproveAudit.Visible = False
            cmdCancelApproveAudit.Enabled = False
         
            '================================================
         End If
      
      Case Enum_ScrMode.Add, Enum_ScrMode.edit
      
         Call SetEditableGridData
      
         txtBudgetYear.Enabled = False
      
         GridData.Enabled = True
         
         mskDate(AuditDate.START_DATE).Enabled = True
         mskDate(AuditDate.END_DATE).Enabled = True
         
         cmdCalen(AuditDate.START_DATE).Enabled = True
         cmdCalen(AuditDate.END_DATE).Enabled = True
         
         cboComm1Name.Enabled = True
         cboComm2Name.Enabled = True
         cboComm3Name.Enabled = True
         
         txtComm1Pos.Enabled = True
         txtComm2Pos.Enabled = True
         txtComm3Pos.Enabled = True
      
         cmdApproveAudit.Visible = False
         cmdApproveAudit.Enabled = False
         
         cmdCancelApproveAudit.Visible = False
         cmdCancelApproveAudit.Enabled = False
      
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim enErrType As Enum_ErrorType
   Dim i As Long
   Dim cboRoleName As String
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   
   ValidateData = False
   
   If iMode = accept Then  'ยืนยันการตรวจสอบ
      If Not AccValidate_Date_FromTo(mskDate(AuditDate.START_DATE), mskDate(AuditDate.END_DATE), lblAuditStartDate.Caption, lblAuditEndDate.Caption, True, True, enErrType) Then
         mLock.UnlockUI
         Call CtrlSetFocusFromTo(mskDate(AuditDate.START_DATE), mskDate(AuditDate.END_DATE), enErrType)
         GoTo BEFORE_EXIT
      End If

        ' Validate ประธานกรรมการ
        If cboComm1Name.Text = "" Then
           MsgBox GetMsg(Missing_Data, lblComm1Name.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
           mLock.UnlockUI
           Call CtrlSetFocus(cboComm1Name)
           GoTo BEFORE_EXIT
        End If
        
        If Trim$(txtComm1Pos.Text) = "" Then
           MsgBox GetMsg(Missing_Data, "ตำแหน่ง" & lblComm1Name.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
           mLock.UnlockUI
           Call CtrlSetFocus(txtComm1Pos)
           GoTo BEFORE_EXIT
        End If
        
        'Validate กรรมการ 1
        If cboComm2Name.Text = "" Then
           MsgBox GetMsg(Missing_Data, lblComm2Name.Caption & " (คนที่ 1)"), vbExclamation, MSG_TITLE_EXCLAMATION
           mLock.UnlockUI
           Call CtrlSetFocus(cboComm2Name)
           GoTo BEFORE_EXIT
        End If
        
        If Trim$(txtComm2Pos.Text) = "" Then
           MsgBox GetMsg(Missing_Data, "ตำแหน่ง" & lblComm2Name.Caption & " (คนที่ 1)"), vbExclamation, MSG_TITLE_EXCLAMATION
           mLock.UnlockUI
           Call CtrlSetFocus(txtComm2Pos)
           GoTo BEFORE_EXIT
        End If
        
        'Validate กรรมการ 2
        If cboComm3Name.Text = "" Then
           MsgBox GetMsg(Missing_Data, lblComm3Name.Caption & " (คนที่ 2)"), vbExclamation, MSG_TITLE_EXCLAMATION
           mLock.UnlockUI
           Call CtrlSetFocus(cboComm3Name)
           GoTo BEFORE_EXIT
        End If
        
        If Trim$(txtComm3Pos.Text) = "" Then
           MsgBox GetMsg(Missing_Data, "ตำแหน่ง" & lblComm3Name.Caption & " (คนที่ 2)"), vbExclamation, MSG_TITLE_EXCLAMATION
           mLock.UnlockUI
           Call CtrlSetFocus(txtComm3Pos)
           GoTo BEFORE_EXIT
        End If

   Else
      If Not AccValidate_Date_FromTo_Ex(mskDate(AuditDate.START_DATE), mskDate(AuditDate.END_DATE), lblAuditStartDate.Caption, lblAuditEndDate.Caption, False, False, , enErrType) Then
         mLock.UnlockUI
         Call CtrlSetFocusFromTo(mskDate(AuditDate.START_DATE), mskDate(AuditDate.END_DATE), enErrType)
         GoTo BEFORE_EXIT
      End If
   End If
   
   cls.AddCombo cboComm1Name
   cls.AddCombo cboComm2Name
   cls.AddCombo cboComm3Name
   If Not cls.Validate Then GoTo BEFORE_EXIT
   If cls.IsDupplicate2(cboRoleName) Then
      If MsgBox("ชื่อ" & cboRoleName & " ซ้ำ ต้องการบันทึกหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   End If

   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateGridData() As Boolean
On Error GoTo ErrHandle

   ValidateGridData = False
   
   'TODO: Validate Data that inside grid data
   
   ValidateGridData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateGridData")
   Err.Raise gErrhandler.LastErrNo, "ValidateGridData", gErrhandler.LastErrMsg
End Function

Private Function ValidateBudGetYear() As Boolean
On Error GoTo ErrHandle
Dim retErr As Enum_ErrorType

   ValidateBudGetYear = False
   
   If Trim$(txtBudgetYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call CtrlSetFocus(txtBudgetYear)
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtBudgetYear.Text) <> 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call CtrlSetFocus(txtBudgetYear)
      GoTo BEFORE_EXIT
   End If
   
   ValidateBudGetYear = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cboComm1Name_Change()
   txtComm1Pos.Text = cboComm1Name.Text2
End Sub

Private Sub cboComm1Name_Click()
   txtComm1Pos.Text = cboComm1Name.Text2
End Sub

Private Sub cboComm2Name_Change()
   txtComm2Pos.Text = cboComm2Name.Text2
End Sub

Private Sub cboComm2Name_Click()
   txtComm2Pos.Text = cboComm2Name.Text2
End Sub

Private Sub cboComm3Name_Change()
   txtComm3Pos.Text = cboComm3Name.Text2
End Sub

Private Sub cboComm3Name_Click()
   txtComm3Pos.Text = cboComm3Name.Text2
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not A4_ProcessSurveyAudit Then GoTo BEFORE_EXIT

   iMode = Add
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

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
   
   If iMode = edit Then
      Call ClearScreen
      If Not A4_GetSurveyAudit Then GoTo BEFORE_EXIT
      iMode = Ready
   Else
      Call ClearScreen
      isShowAddBtn = False
      iMode = initial
   End If
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Confirmation, "ลบข้อมูล"), vbQuestion + vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   If Not A4_DelSurveyAudit Then GoTo BEFORE_EXIT

   Call ClearScreen(True)
   
   iMode = initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   iMode = edit
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
If Not mLock.LockUI Then
   Exit Sub
End If

Dim mvsp As SVSP
Dim frmPrev As frmPreview
Dim mReport As clsRptACCS443

   Set frmPrev = New frmPreview
   Set mReport = New clsRptACCS443
   
   Load frmPrev
   Set mvsp = frmPrev.mSVSP
   Set mReport.SetVsp = mvsp

   mReport.SurveyAuditID = mSurveyAuditId
   mReport.orgName = gUser.org_name & " (" & gUser.Org_Code & ") " & gUser.Parent_Org_Name
   mReport.SubOrgName = gUser.Parent_Org_Name
         
   If mReport.ShowData Then
      Call Openform_Child(frmPrev, frmMain.hwnd, True)
   End If
   
   Set mvsp = Nothing
   Set mReport = Nothing
   Set frmPrev = Nothing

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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call LoadInput
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not ValidateGridData Then GoTo BEFORE_EXIT

   If iMode = Add Then
      If Not A4_InsSurveyAudit Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      If Not A4_UpdSurveyAudit Then GoTo BEFORE_EXIT
   Else
      Call MsgBox("Invalid ScreenMode", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   If Not A4_GetSurveyAudit Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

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

'------------------------------- FORM EVENT -------------------------------
Private Sub Form_Activate()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
ReDim pData(GCOL.C_COUNT)
Set mLock = New clsLockUI
Call mLock.init(Me)
If Not mLock.LockUI Then
   Exit Sub
End If

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   txtBudgetYear.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdApproveAudit.tag = "APPROVE"
   cmdCancelApproveAudit.tag = "REJECT"
   
   Call SetTagPermission(Me, SCREEN_ID, True)
   
   isShowAddBtn = False
   
   cboComm1Name.Clone = gCboOfficer
   cboComm1Name.LockLevel = cbsOffice
   
   cboComm2Name.Clone = gCboOfficer
   cboComm2Name.LockLevel = cbsOffice
   
   cboComm3Name.Clone = gCboOfficer
   cboComm3Name.LockLevel = cbsOffice
'   txtBudgetYear.SetFocus

   Call InitInterface
   
   SendKeys "{TAB}"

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
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS427 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdApproveAudit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Confirmation, "ยืนยันการตรวจสอบ"), vbQuestion + vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   iMode = accept
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not A4_ApproveSurveyAudit(AUDIT_APPROVE) Then GoTo BEFORE_EXIT
   If Not A4_GetSurveyAudit Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdApproveAudit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalen_Click(index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(index))
   mLock.UnlockUI
   If mskDate(index).Visible And mskDate(index).Enabled Then
      mskDate(index).SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelApproveAudit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(GetMsg(Confirmation, "ยกเลิกการตรวจสอบ"), vbQuestion + vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   If Not A4_ApproveSurveyAudit(AUDIT_CANCEL_APPROVE) Then GoTo BEFORE_EXIT
   
   Call ClearScreen
   If Not A4_GetSurveyAudit Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelApproveAudit_Click")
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

Private Sub cmdSearch_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmACCS443s
   Set frm = New frmACCS443s

   frm.show vbModal
   If frm.getDlgResult <> vbOK Then GoTo BEFORE_EXIT
   
   mSurveyAuditId = frm.getSurveyAuditId
   
   If Not A4_GetSurveyAudit Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
BEFORE_EXIT:
   Unload frm
   If Not frm Is Nothing Then Set frm = Nothing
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

Private Sub GridData_Change()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim i As Integer
   Dim lngRow As Long: lngRow = GridData.rowindex(GridData.row)
   Dim iCol As Integer: iCol = GridData.COL
   
   If lngRow < 0 Then GoTo BEFORE_EXIT
   If (iCol < GCOL.C_STATUS_A + 1) Or (iCol > GCOL.C_STATUS_F + 1) Then GoTo BEFORE_EXIT
   
   For i = GCOL.C_STATUS_A To GCOL.C_STATUS_F
      mCArray(lngRow, i) = GridChkFalse
      GridData.value(i + 1) = GridChkFalse
   Next i
   
   mCArray(lngRow, iCol - 1) = GridChkTrue
   GridData.value(iCol) = GridChkTrue
   
   mCGridEX.RefreshRowIndex (lngRow)

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridData_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mSurveyAuditId = ""
   
   ClearDetail
   ClearGrid
   
   isShowAddBtn = False
   
   iMode = initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
If Not mLock.LockUI Then
   Exit Sub
End If

   Dim result As VbMsgBoxResult
   
   If KeyCode <> 13 Then GoTo BEFORE_EXIT
   If Not ValidateBudGetYear Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyCode) Then GoTo BEFORE_EXIT
      
   If Not A4_GetSurveyAudit Then
      result = MsgBox("ไม่พบข้อมูลการตรวจสอบครุภัณฑ์สำรวจ ประจำปีงบประมาณ" & txtBudgetYear.Text & "  ต้องการจัดทำข้อมูลใช่หรือไม่", vbYesNo, MSG_TITLE_INFORMATION)
      If result = vbYes Then
         isShowAddBtn = True
      Else
         isShowAddBtn = False
      End If
      iMode = initial
   Else
      iMode = Ready
   End If
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

