VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS133 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7200
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11850
   LinkTopic       =   "Form1"
   ScaleHeight     =   7200
   ScaleWidth      =   11850
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdBudgetAvailable 
      Caption         =   "งบประมาณคงเหลือ"
      Height          =   375
      Left            =   7320
      TabIndex        =   42
      Top             =   6740
      Width           =   1575
   End
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   5250
      TabIndex        =   41
      Top             =   6740
      Width           =   2025
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8970
      TabIndex        =   12
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancelSend 
      Caption         =   "ยกเลิกการส่ง"
      Enabled         =   0   'False
      Height          =   375
      Left            =   3930
      TabIndex        =   11
      Top             =   6740
      Width           =   1275
   End
   Begin VB.CommandButton cmdSendToBranch 
      Caption         =   "ส่งให้ภูมิภาค"
      Enabled         =   0   'False
      Height          =   375
      Left            =   2610
      TabIndex        =   10
      Top             =   6740
      Width           =   1275
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1305
      TabIndex        =   9
      Top             =   6740
      Width           =   1275
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   8
      Top             =   6740
      Width           =   1275
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   15
      Top             =   -90
      Width           =   11715
      Begin VB.CommandButton cmdDeleteDetail 
         Caption         =   "ลบรายการ"
         Height          =   375
         Left            =   10200
         TabIndex        =   34
         Top             =   4650
         Width           =   1335
      End
      Begin VB.CommandButton cmdEditDetail 
         Caption         =   "แก้ไขรายการ"
         Height          =   375
         Left            =   8820
         TabIndex        =   33
         Top             =   4650
         Width           =   1335
      End
      Begin VB.CommandButton cmdAddDetail 
         Caption         =   "เพิ่มรายการ"
         Height          =   375
         Left            =   7440
         TabIndex        =   32
         Top             =   4650
         Width           =   1335
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   675
         Left            =   90
         TabIndex        =   31
         Top             =   5070
         Width           =   11535
         Begin VB.CommandButton cmdEditData 
            Caption         =   "แก้ไขข้อมูล"
            Height          =   375
            Left            =   10110
            TabIndex        =   40
            Top             =   180
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtGfmisNo 
            Height          =   315
            Left            =   2100
            TabIndex        =   39
            Top             =   240
            Width           =   2085
            _ExtentX        =   3678
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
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
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Left            =   7860
            Style           =   1  'Graphical
            TabIndex        =   36
            TabStop         =   0   'False
            Top             =   240
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Left            =   6690
            TabIndex        =   37
            Top             =   240
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่บันทึกเงินโอน GFMIS"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4755
            TabIndex        =   38
            Top             =   270
            Width           =   1845
         End
         Begin VB.Label lblGfmisNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่อ้างอิงตามระบบ GFMIS"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   75
            TabIndex        =   35
            Top             =   270
            Width           =   1965
         End
      End
      Begin VB.CommandButton cmdImportData 
         Caption         =   "Import ข้อมูลเงินโอนขายบิล"
         Height          =   375
         Left            =   5940
         TabIndex        =   7
         Top             =   5820
         Width           =   2295
      End
      Begin VB.CommandButton cmdExportData 
         Caption         =   "Export ข้อมูลเงินโอนขายบิล"
         Height          =   375
         Left            =   3600
         TabIndex        =   6
         Top             =   5820
         Width           =   2295
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Left            =   8700
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   270
         Width           =   375
      End
      Begin EMS.SmartTextBox txtPeriodNo 
         Height          =   315
         Left            =   5280
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   270
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin VB.ComboBox cboSendNo 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   315
         ItemData        =   "frmACCS133.frx":0000
         Left            =   3270
         List            =   "frmACCS133.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   270
         Width           =   1035
      End
      Begin VB.ComboBox cboBudgetYear 
         Height          =   315
         ItemData        =   "frmACCS133.frx":0004
         Left            =   1110
         List            =   "frmACCS133.frx":0006
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   270
         Width           =   1215
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   435
         Left            =   120
         TabIndex        =   16
         Top             =   6240
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6420
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9600
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   24
            Top             =   60
            Width           =   735
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   23
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   22
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   21
            Top             =   60
            Width           =   555
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3855
         Left            =   90
         TabIndex        =   5
         Top             =   720
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   6800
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
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS133.frx":0008
         FormatStyle(2)  =   "frmACCS133.frx":0164
         FormatStyle(3)  =   "frmACCS133.frx":0214
         FormatStyle(4)  =   "frmACCS133.frx":02C8
         FormatStyle(5)  =   "frmACCS133.frx":03A0
         FormatStyle(6)  =   "frmACCS133.frx":0458
         FormatStyle(7)  =   "frmACCS133.frx":0538
         ImageCount      =   0
         PrinterProperties=   "frmACCS133.frx":0558
      End
      Begin EMS.SmartTextBox txtStage 
         Height          =   315
         Left            =   1590
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   5820
         Width           =   1455
         _ExtentX        =   2566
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
      Begin MSMask.MaskEdBox mskSendDate 
         Height          =   315
         Left            =   7530
         TabIndex        =   3
         Top             =   270
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblSendDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6765
         TabIndex        =   30
         Top             =   330
         Width           =   690
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ครั้งที่ "
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2835
         TabIndex        =   29
         Top             =   330
         Width           =   420
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ขั้นตอน"
         Height          =   255
         Left            =   960
         TabIndex        =   28
         Top             =   5850
         Width           =   555
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "งวดที่ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4815
         TabIndex        =   25
         Top             =   330
         Width           =   420
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   135
         TabIndex        =   26
         Top             =   330
         Width           =   870
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10350
      TabIndex        =   13
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   14
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS133"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS133"
Private Const SCREEN_ID = gA1_FORM_BRANCH_BUDGET_CODE
Private Const TITLE_NAME = "จัดทำเงินโอนขายบิล"

Private Const TEXT_STAGE_S = "ส่งให้ภูมิภาค"
Private Const TEXT_STAGE_D = "ร่าง"

Private Const GRID_TEXT_ALIGN_CENTER = 0
Private Const GRID_TEXT_ALIGN_LEFT = 1
Private Const GRID_TEXT_ALIGN_RIGHT = 2

Private Const COL_TOTAL_AMT = 0
Private Const ODD_ROW As String = "O"
Private Const EVEN_ROW As String = "E"

Private Const SEND_OPTION As String = "S"
Private Const CANCEL_OPTION As String = "C"

Private Const ORG_ROW_TYPE As String = "R"
Private Const ORG_COLUMN_TYPE As String = "C"

Public Event UnloadForm()

Private mSendDocDate As String
Private mTotalAmt As String
Private mBranchBudgetDId() As String
Private mOpenSendCmd As Boolean
Private mOpenCancelCmd As Boolean

Private mBudgetType() As String
Private mExpGroupID() As String
Private mExpGroupName() As String
Private mFromMisFlag() As String

Private Enum MASSEQ
   MS_EXP_ID = 0
   MS_EXP_CODE
   MS_EXP_NAME
   MS_EXP_NAME_ABBR
   MS_BUDGET_TYPE
   MS_EXP_GROUP_ID
   MS_EXP_GROUP_NAME
   MS_MASTER_COUNT
End Enum

Private Enum DTLSEQ
   DS_ORG_ID = 0
   DS_ORG_FULLCODE
   DS_ORG_NAME
   DS_SEND_DOC_NO
   DS_SEND_DOC_DATE
   DS_TOTAL_AMT
   DS_BUDGET_TYPE
   DS_EXP_CODE
   DS_EXP_AMT
   DS_SEND_USER
   DS_SEND_DATETIME
   DS_CANCEL_SEND_USER
   DS_CANCEL_SEND_DATETIME
   DS_STAGE
   DS_SEND_JOURNAL_ID
   DS_EXP_GROUP_ID
   DS_EXP_GROUP_NAME
   DS_BRANCH_BUDGET_D_ID
   DS_COUNT
End Enum

Private Enum GRDCOL
   C_ORG_ID = 0
   C_ORG_CODE_NAME
   C_SEND_DOC_NO
   C_SEND_DOC_DATE
   C_ORG_TOTAL_AMT
   C_ROW_FLAG
   C_D_STAGE
   C_BRANCH_BUDGET_D_ID
   C_COUNT
End Enum

Private Enum S133_EXP_DATA
   E_EXP_ID = 0
   E_EXP_NAME
   E_EXP_AMT
   E_COUNT
End Enum

Private Enum SEND
   C_NO = 0
   C_COUNT
End Enum

Private ExpItemCount As Integer

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private clsExpItem As clsExpense
Private clsExpDat As clsExpenseData
Private mCAccJournal As clsAccJournal

Private mJournalId As String

Private mBudgetTypeInRowPipe As String
Private mBudgetTypeParamIndex As Long
Private mBranchBudgetId As String

Private mDocStage As String

Private mPipeMExpID As String
Private mlngPipeMExpID As Long

Private mFirstLoad As Boolean

'3 Item of EXP ->
'1. EXP_CODE Keep in grdData.Columns(i).Tag
'2. EXP_NAME Keep in grdData.Columns(i).Caption
'3. BUDGET_TYPE Keep in Variable RowPipe Form

' REMEMBER COLUMN OF CgrdArray Start@ 0 grdData.Columns Start@ 1 But Row Are Same Start @ 1

Private MainMode As Enum_ScrMode
Private DetailMode As Enum_ScrMode
Private mCOrg As clsOrg
Private blnEOF As Boolean
Private mCExp As clsExpense

Private mBlnLoadFirstSuccess As Boolean
Private mBlnFromMis As Boolean
Private mFromMisBudgetYear As String
Private mFromMisPeriodNo As String
Private mCostPlanId As String

Public Property Get P_BUDGET_YEAR() As String
   P_BUDGET_YEAR = cboBudgetYear.text
End Property

Public Property Get LoadFirstSuccess() As Boolean
   LoadFirstSuccess = mBlnLoadFirstSuccess
End Property

Public Property Let FROM_MIS(ByVal value As Boolean)
   mBlnFromMis = value
End Property

Public Property Let FROM_MIS_BUDGET_YEAR(ByVal value As String)
   mFromMisBudgetYear = value
End Property

Public Property Let FROM_MIS_PERIOD_NO(ByVal value As String)
   mFromMisPeriodNo = value
End Property

Public Property Let CostPlanId(ByVal value As String)
   mCostPlanId = value
End Property

'##################################################################
'#                                                                #
'#                        FUNCTION ZONE                           #
'#                                                                #
'##################################################################

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim tabIndex As Integer

   Call SetCtrlProperty(cboBudgetYear, tabIndex)
   Call SetCtrlProperty(cboSendNo, tabIndex)
   Call SetCtrlProperty(txtPeriodNo, tabIndex)
   Call SetCtrlProperty(mskSendDate, tabIndex)
   Call SetCtrlProperty(cmdCalen, tabIndex)
   
   Call SetCtrlProperty(grdData, tabIndex)
   
   Call SetCtrlProperty(cmdAddDetail, tabIndex)
   Call SetCtrlProperty(cmdEditDetail, tabIndex)
   Call SetCtrlProperty(cmdDeleteDetail, tabIndex)
   
   Call SetSmartTextBoxProperty(txtGfmisNo, tabIndex, , eNumberOnly, 10, Align_Left)
   Call SetCtrlProperty(mskDate, tabIndex)
   Call SetCtrlProperty(cmdDate, tabIndex)
   Call SetCtrlProperty(cmdEditData, tabIndex)
   
   Call SetCtrlProperty(cmdImportData, tabIndex)
   Call SetCtrlProperty(cmdExportData, tabIndex)
   
   Call SetCtrlProperty(cmdAdd, tabIndex)
   Call SetCtrlProperty(cmdEdit, tabIndex)
   Call SetCtrlProperty(cmdSendToBranch, tabIndex)
   Call SetCtrlProperty(cmdCancelSend, tabIndex)
   Call SetCtrlProperty(cmdDetail, tabIndex)
   Call SetCtrlProperty(cmdBudgetAvailable, tabIndex)
   Call SetCtrlProperty(cmdSave, tabIndex)
   Call SetCtrlProperty(cmdCancel, tabIndex)
   Call SetCtrlProperty(cmdExit, tabIndex)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(LocalMode As Enum_ScrMode)
On Error GoTo ErrHandle

'   Select Case (mDocStage)
'      Case "S"
'         txtStage.text = TEXT_STAGE_S
'
'         cmdSendToBranch.Enabled = False
'         cmdCancelSend.Enabled = cBoolTag(cmdCancelSend.Tag)
'
'         cmdEdit.Enabled = False
'      Case "D"
'         txtStage.text = TEXT_STAGE_D
'
'         cmdSendToBranch.Enabled = cBoolTag(cmdSendToBranch.Tag)
'         cmdCancelSend.Enabled = False
'
'         'cmdEdit.Enabled = cBoolTag(cmdEdit.Tag)
'      Case Else
'         txtStage.text = ""
'
'         cmdSendToBranch.Enabled = False
'         cmdCancelSend.Enabled = False
'
'   End Select
   
   Select Case LocalMode
      Case Initial
         'Up
         cboBudgetYear.Enabled = True
         
         If cboSendNo.ListCount > 0 Then
            cboSendNo.Enabled = True
         Else
            cboSendNo.Enabled = False
         End If
         
         txtPeriodNo.Enabled = False
         mskSendDate.Enabled = False
         cmdCalen.Enabled = False
         
         'Middle
         grdData.Enabled = False
         
         txtGfmisNo.Locked = True
         mskDate.Enabled = False
         cmdDate.Enabled = False
         cmdEditData.Enabled = False
         
         'Buttom
         cmdExportData.Enabled = False
         cmdImportData.Enabled = False
         
         cmdSendToBranch.Visible = False
         cmdCancelSend.Visible = False
         cmdSendToBranch.Enabled = False
         cmdCancelSend.Enabled = False
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         cmdBudgetAvailable.Visible = True
         cmdBudgetAvailable.Enabled = True

      Case Ready
         'Up
         cboBudgetYear.Enabled = True
         cboSendNo.Enabled = True
         txtPeriodNo.Enabled = False
         mskSendDate.Enabled = False
         cmdCalen.Enabled = False
         
         'Middle
         grdData.Enabled = True
         
         txtGfmisNo.Locked = True
         mskDate.Enabled = False
         cmdDate.Enabled = False
         cmdEditData.Enabled = False
         
         'Buttom
         cmdExportData.Enabled = cBoolTag(cmdExportData.tag)
         cmdImportData.Enabled = False
         
         cmdSendToBranch.Visible = True
         cmdCancelSend.Visible = True
         cmdSendToBranch.Enabled = cBoolTag(cmdSendToBranch.tag) And mOpenSendCmd
         cmdCancelSend.Enabled = cBoolTag(cmdCancelSend.tag) And mOpenCancelCmd
         cmdBudgetAvailable.Visible = True
         cmdBudgetAvailable.Enabled = True

         If Not mOpenSendCmd Then
            cmdEdit.Enabled = False
         End If

      Case Add
         'Up
         cboBudgetYear.Enabled = False
         cboSendNo.Enabled = False
         
         mskSendDate.Enabled = True
         cmdCalen.Enabled = True
         
         'Buttom
         cmdExportData.Enabled = False
         cmdImportData.Enabled = False
         
         grdData.Enabled = True
         
         cmdSendToBranch.Enabled = False
         cmdCancelSend.Enabled = False
         
         txtGfmisNo.Locked = False
         mskDate.Enabled = True
         cmdDate.Enabled = True
         cmdEditData.Enabled = True
                  
         cmdExportData.Enabled = False
         cmdImportData.Enabled = cBoolTag(cmdImportData.tag) And (Not mBlnFromMis)
         
         cmdSendToBranch.Visible = False
         cmdCancelSend.Visible = False
         cmdSendToBranch.Enabled = False
         cmdCancelSend.Enabled = False
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         cmdBudgetAvailable.Visible = False
         cmdBudgetAvailable.Enabled = False
         
      Case edit
         cboBudgetYear.Enabled = False
         cboSendNo.Enabled = False
      
         mskSendDate.Enabled = True
         cmdCalen.Enabled = True
         
         grdData.Enabled = True
                  
         txtGfmisNo.Locked = False
         mskDate.Enabled = True
         cmdDate.Enabled = True
         
         cmdExportData.Enabled = False
         cmdImportData.Enabled = False
         
         cmdSendToBranch.Visible = False
         cmdCancelSend.Visible = False
         cmdSendToBranch.Enabled = False
         cmdCancelSend.Enabled = False
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         cmdBudgetAvailable.Visible = False
         cmdBudgetAvailable.Enabled = False

         Call SetEnabledEditDataCmd

   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ReCalculateTotalAmount() As Boolean
On Error GoTo ErrHandle
Dim TotalAmtByExp() As Double
Dim TotalAmtByOrg() As Double
Dim TotalAmtAllOrg As Double
Dim LastRow As Integer
Dim iCol As Integer
Dim iRow As Integer
Dim i As Integer

   ReCalculateTotalAmount = False

   ReDim TotalAmtByExp(mCArray.ColumnCount - GRDCOL.C_COUNT) As Double
   ReDim TotalAmtByOrg(mCArray.ItemCount) As Double
   
'Reset Value
   For i = 0 To UBound(TotalAmtByExp)
      TotalAmtByExp(i) = 0#
   Next i
   
   For i = 0 To UBound(TotalAmtByOrg)
      TotalAmtByOrg(i) = 0#
   Next i
   
   TotalAmtAllOrg = 0#

'Sum Amount
   For iRow = 1 To (mCArray.ItemCount - 1)
      For iCol = 1 To (mCArray.ColumnCount - GRDCOL.C_COUNT)
         TotalAmtByExp(iCol) = TotalAmtByExp(iCol) + Unformat_Money(mCArray(iRow, (iCol + GRDCOL.C_COUNT - 1)))
         TotalAmtByOrg(iRow) = TotalAmtByOrg(iRow) + Unformat_Money(mCArray(iRow, (iCol + GRDCOL.C_COUNT - 1)))
      Next iCol
      
      TotalAmtAllOrg = TotalAmtAllOrg + TotalAmtByOrg(iRow)
   Next iRow
  
   LastRow = mCArray.ItemCount
   
   For iCol = GRDCOL.C_COUNT To mCArray.ColumnCount
      mCArray(LastRow, iCol - 1) = Format_Money(str(TotalAmtByExp(iCol - GRDCOL.C_COUNT)))
   Next iCol
   
   For iRow = 1 To mCArray.ItemCount
      mCArray(iRow, GRDCOL.C_ORG_TOTAL_AMT) = Format_Money(str(TotalAmtByOrg(iRow)))
   Next iRow
   
   mCArray(LastRow, GRDCOL.C_ORG_TOTAL_AMT) = Format_Money(str(TotalAmtAllOrg))
   
   For i = 1 To mCArray.ItemCount
      If i Mod 2 = 0 Then
         mCArray(i, GRDCOL.C_ROW_FLAG) = EVEN_ROW
      Else
         mCArray(i, GRDCOL.C_ROW_FLAG) = ODD_ROW
      End If
   Next i

   mCGridEX.Rebind

   ReCalculateTotalAmount = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ReCalculateTotalAmount")
   Err.Raise gErrhandler.LastErrNo, "ReCalculateTotalAmount", gErrhandler.LastErrMsg
End Function

Private Sub SetDetailMode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case (Mode)
      Case Initial
         cmdAddDetail.Enabled = False
         cmdEditDetail.Enabled = False
         cmdDeleteDetail.Enabled = False
      Case Ready
         cmdAddDetail.Enabled = True
         cmdEditDetail.Enabled = True
         cmdDeleteDetail.Enabled = True
      Case Add
         cmdAddDetail.Enabled = True And (Not mBlnFromMis)
         cmdEditDetail.Enabled = False
         cmdDeleteDetail.Enabled = False
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField(Optional ByVal ExceptBudgetYear As Boolean = True)
On Error GoTo ErrHandle

'CboBudgetYear
   If Not ExceptBudgetYear Then
      If cboBudgetYear.ListCount > 0 Then
         cboBudgetYear.listindex = 0
      Else
         cboBudgetYear.listindex = -1
      End If
   End If
   
'CboSendNo
   Call cboSendNo.Clear
   txtPeriodNo.text = ""
'mskSendDAte
   mskSendDate.text = gConstMskDate

'GrdData
   If Not clsExpDat.DataCount = 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   txtGfmisNo.text = ""
   mskDate.text = gConstMskDate

'Stage
   mDocStage = ""
   txtStage.text = ""

'->>>
   txtCreateUser.text = ""
   txtCreateDate.text = ""
   txtUpdateUser.text = ""
   txtUpdateDate.text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function InitDynamicGrid(Optional ByVal ExpCode As String, _
                                 Optional ByVal ExpName As String, _
                                 Optional ByVal ExpItemCnt As Integer) As Boolean
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim i As Integer

Dim sEXPNAME As String
Dim lExpName As Long

Dim sExpCode As String
Dim lExpId As Long
Dim fmtCon As JSFmtCondition

'User After InitColumnExp or Loaded BranchData

'ID -> Column(i).Tag
'Name -> Column(i).Caption
'ItemCount -> Loop

InitDynamicGrid = False

Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

Dim bNoExpData As Boolean

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่อ้างอิงตามระบบ GFMIS", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึกเงินโอน GFMIS", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินรวม", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ROW_FLAG", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "STAGE", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BRANCH_BUDGET_D_ID", 0, jgexAlignLeft, , , False)

   If clsExpDat.DataCount = 0 Then
      bNoExpData = True
      If Not mFirstLoad Then GoTo NOT_CREATE_EXP_COLUMN
      MsgBox "ไม่พบรายการค่าใช้จ่ายของปีงบประมาณ " & cboBudgetYear.text & " กรุณาจัดทำ รายการค่าใช้จ่ายก่อน", _
             vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo NOT_CREATE_EXP_COLUMN
   End If
   
   If (ExpCode <> "" And ExpName <> "" And ExpItemCnt <> 0) Then
      lExpName = 1
   
      For i = 0 To ExpItemCnt - 1
         sEXPNAME = GetParam(ExpName, lExpName, blnEOF)
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, sEXPNAME, 3, jgexAlignRight)
      Next i
        
   Else
   
      For i = 0 To clsExpDat.DataCount - 1
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, clsExpDat.EXP_NAME(i), 3, jgexAlignRight)
      Next i
      
   End If
   
NOT_CREATE_EXP_COLUMN:
   
   m_TotalWidth = 9
   
   If clsExpDat.DataCount > 6 Then
      m_TotalWidth = m_TotalWidth + 18
   ElseIf clsExpDat.DataCount > 0 Then
      m_TotalWidth = m_TotalWidth + (clsExpDat.DataCount * 3)
   Else
      
   End If
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(GRDCOL.C_COUNT + (IIf(ExpItemCnt = 0, clsExpDat.DataCount, ExpItemCnt)))
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   If (ExpCode <> "" And ExpName <> "" And ExpItemCnt <> 0) Then
      lExpId = 1
      For i = GRDCOL.C_COUNT + 1 To grdData.Columns.count
         sExpCode = GetParam(ExpCode, lExpId, blnEOF)
         grdData.Columns(i).tag = sExpCode
      Next i
   Else
      lExpId = 0
      ReDim mBudgetType(grdData.Columns.count) As String
      ReDim mExpGroupID(grdData.Columns.count) As String
      ReDim mExpGroupName(grdData.Columns.count) As String
      ReDim mFromMisFlag(grdData.Columns.count) As String
      
      For i = GRDCOL.C_COUNT + 1 To grdData.Columns.count
         sExpCode = clsExpDat.EXP_CODE(CInt(lExpId))
         grdData.Columns(i).tag = sExpCode
         mBudgetType(i) = clsExpDat.EXP_BUDGET_TYPE(CInt(lExpId))
         mExpGroupID(i) = clsExpDat.EXP_GROUP_ID(CInt(lExpId))
         mExpGroupName(i) = clsExpDat.EXP_GROUP_NAME(CInt(lExpId))
         mFromMisFlag(i) = clsExpDat.EXP_FROM_MIS_FLAG(CInt(lExpId))
         lExpId = lExpId + 1
      Next i
   End If

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
   grdData.FrozenColumns = 2
   grdData.FrozenColumns = 3
   grdData.FrozenColumns = 4
   grdData.FrozenColumns = 5

   Set fmtCon = grdData.FmtConditions.Add(GRDCOL.C_ROW_FLAG + 1, jgexEqual, EVEN_ROW)
   fmtCon.FormatStyle.BackColor = &HBFFFFF

If bNoExpData Then bNoExpData = False: GoTo BEFORE_EXIT

InitDynamicGrid = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Function

Private Function EXPItemsCounter(ByVal iRow As Integer, _
                                 Optional ByVal startCol As Integer = GRDCOL.C_COUNT, _
                                 Optional ByVal endCol As Integer = 0) As Integer
On Error GoTo ErrHandle
Dim i As Integer
Dim Cnt As Integer

   If endCol = 0 Then endCol = mCArray.ColumnCount - 1

   For i = startCol To endCol
      If Unformat_Money(mCArray(iRow, i)) <> 0 Then Cnt = Cnt + 1
   Next i
   
   EXPItemsCounter = Cnt

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EXPCounter")
   Err.Raise gErrhandler.LastErrNo, "EXPCounter", gErrhandler.LastErrMsg
End Function

Private Function UpdateBranchBudgetStage(Optional ByVal sToStage As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
Dim inSendDate As String
Dim i As Long
Dim inDetailCount As String
UpdateBranchBudgetStage = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   sServiceName = "A1_UpdBranchBudgetStage"
   
   inSendDate = DateDMY2YMD(mSendDocDate)
   inDetailCount = UBound(mBranchBudgetDId)
      
   If Not mCAccJournal.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT
      
   If Not SASDAddVar(gSaSc, pSASD, "BRANCH_BUDGET_ID", mBranchBudgetId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_STAGE", sToStage) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_DOC_DATE", inSendDate) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "DETAIL_COUNT", inDetailCount) Then GoTo BEFORE_EXIT
   
   For i = 0 To UBound(mBranchBudgetDId) - 1
      If Not SASDAddVar_Array(gSaSc, pSASD, "BRANCH_BUDGET_D_ID", mBranchBudgetDId(i), i) Then GoTo BEFORE_EXIT
   Next i
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

UpdateBranchBudgetStage = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateBranchBudgetDStage")
   Err.Raise gErrhandler.LastErrNo, "UpdateBranchBudgetDStage", gErrhandler.LastErrMsg
End Function

Private Function UpdateToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowIndex As Long
Dim ColIndex As Long
Dim ExpColIndex As Long
Dim sServiceName As String

Dim inORGCount As String
Dim inSendDate As String

'-> In Loop [i]
Dim inORGID As String
Dim inTotalAmt As String
Dim inEXPCount As String
Dim inSendDocNo As String
Dim inSendDocDate As String

'-> In Loop [j]
Dim inBudgetType As String
Dim inEXPID As String
Dim inEXPAmt As String

'-> Service Array Index
Dim iArrIndex As Integer
Dim strRow As String

Dim cntRow As Integer

UpdateToDB = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   sServiceName = "A1_UpdBranchBudget"
   
   inSendDate = DateDMY2YMD(mskSendDate.text)
   
   If Not SASDAddVar(gSaSc, pSASD, "BRANCH_BUDGET_ID", mBranchBudgetId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_DATE", inSendDate) Then GoTo BEFORE_EXIT
   
   cntRow = 0
   
   If Not mCArray.ItemCount = 0 Then
      For RowIndex = 1 To mCArray.ItemCount - 1 'Minus Total Row
         
         If mCArray(RowIndex, GRDCOL.C_D_STAGE) <> "S" Then
            inORGID = mCArray(RowIndex, GRDCOL.C_ORG_ID)
            inTotalAmt = Unformat_Money(mCArray(RowIndex, GRDCOL.C_ORG_TOTAL_AMT))
            inEXPCount = Trim$(str$(EXPItemsCounter(RowIndex)))
            inSendDocNo = mCArray(RowIndex, GRDCOL.C_SEND_DOC_NO)
            inSendDocDate = DateDMY2YMD(mCArray(RowIndex, GRDCOL.C_SEND_DOC_DATE))
            
            If Not SASDAddVar_Array(gSaSc, pSASD, "ORG_ID", inORGID, cntRow) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "TOTAL_AMT", inTotalAmt, cntRow) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_COUNT", inEXPCount, cntRow) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "SEND_DOC_NO", inSendDocNo, cntRow) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "SEND_DOC_DATE", inSendDocDate, cntRow) Then GoTo BEFORE_EXIT
            
            mBudgetTypeParamIndex = 1
            iArrIndex = 0
            mlngPipeMExpID = 1
            For ColIndex = GRDCOL.C_COUNT To mCArray.ColumnCount - 1 'Start With 0
      
               inEXPAmt = Unformat_Money(mCArray(RowIndex, ColIndex))
               
               If Val(inEXPAmt) = 0 Then
                  inBudgetType = GetParam(mBudgetTypeInRowPipe, mBudgetTypeParamIndex, blnEOF)
                  GoTo NEXT_LOOP
               End If
               
               inBudgetType = GetParam(mBudgetTypeInRowPipe, mBudgetTypeParamIndex, blnEOF)
               
               inEXPID = clsExpDat.EXP_ID(ColIndex - GRDCOL.C_COUNT) 'GetParam(mPipeMExpID, mlngPipeMExpID, blnEOF) 'grdData.Columns(ColIndex + 1).Tag
               
               strRow = Trim$(str$(RowIndex - 1))
      
               If Not SASDAddVar_Array_2D(gSaSc, pSASD, "BUDGET_TYPE", inBudgetType, cntRow, iArrIndex) Then GoTo BEFORE_EXIT
               If Not SASDAddVar_Array_2D(gSaSc, pSASD, "EXP_ID", inEXPID, cntRow, iArrIndex) Then GoTo BEFORE_EXIT
               If Not SASDAddVar_Array_2D(gSaSc, pSASD, "EXP_AMT", inEXPAmt, cntRow, iArrIndex) Then GoTo BEFORE_EXIT
      
               iArrIndex = iArrIndex + 1
NEXT_LOOP:
               
            Next ColIndex
            
            cntRow = cntRow + 1
         End If
         
      Next RowIndex
   End If
  
   inORGCount = cntRow
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_COUNT", inORGCount) Then GoTo BEFORE_EXIT
   
  
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
UpdateToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateToDB")
   Err.Raise gErrhandler.LastErrNo, "UpdateToDB", gErrhandler.LastErrMsg
End Function

Private Function InsertToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowIndex As Long
Dim ColIndex As Long
Dim ExpColIndex As Long
Dim sServiceName As String

Dim inORGCount As String
Dim inSendDate As String

'-> In Loop [i]
Dim inORGID As String
Dim inTotalAmt As String
Dim inEXPCount As String
Dim inSendDocNo As String
Dim inSendDocDate As String

'-> In Loop [j]
Dim inBudgetType As String
Dim inEXPID As String
Dim inEXPAmt As String

'-> Service Array Index
Dim iArrIndex As Integer
Dim strRow As String

InsertToDB = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   sServiceName = "A1_InsBranchBudget"
   
   inSendDate = DateDMY2YMD(mskSendDate.text)
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_NO", inSendDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_DATE", inSendDate) Then GoTo BEFORE_EXIT
   If mCostPlanId <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "COST_PLAN_ID", mCostPlanId) Then GoTo BEFORE_EXIT
   End If
   
   inORGCount = mCArray.ItemCount - 1
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_COUNT", inORGCount) Then GoTo BEFORE_EXIT
   
   For RowIndex = 1 To mCArray.ItemCount - 1 'Minus Total Row
   
      inORGID = mCArray(RowIndex, GRDCOL.C_ORG_ID)
      inTotalAmt = Unformat_Money(mCArray(RowIndex, GRDCOL.C_ORG_TOTAL_AMT))
      inEXPCount = Trim$(str$(EXPItemsCounter(RowIndex)))
      inSendDocNo = mCArray(RowIndex, GRDCOL.C_SEND_DOC_NO)
      inSendDocDate = DateDMY2YMD(mCArray(RowIndex, GRDCOL.C_SEND_DOC_DATE))
      
      If Not SASDAddVar_Array(gSaSc, pSASD, "ORG_ID", inORGID, RowIndex - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "TOTAL_AMT", inTotalAmt, RowIndex - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_COUNT", inEXPCount, RowIndex - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "SEND_DOC_NO", inSendDocNo, RowIndex - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "SEND_DOC_DATE", inSendDocDate, RowIndex - 1) Then GoTo BEFORE_EXIT
      
      mBudgetTypeParamIndex = 1
      iArrIndex = 0
      mlngPipeMExpID = 1
      For ColIndex = GRDCOL.C_COUNT To mCArray.ColumnCount - 1 'Start With 0

         inEXPAmt = Unformat_Money(mCArray(RowIndex, ColIndex))
         
         If Val(inEXPAmt) = 0 Then
            inBudgetType = GetParam(mBudgetTypeInRowPipe, mBudgetTypeParamIndex, blnEOF)
            GoTo NEXT_LOOP
         End If
         
         If mBudgetTypeInRowPipe <> "" Then
            inBudgetType = GetParam(mBudgetTypeInRowPipe, mBudgetTypeParamIndex, blnEOF)
         Else
            inBudgetType = clsExpDat.EXP_BUDGET_TYPE(iArrIndex)
         End If
         
         inEXPID = clsExpDat.EXP_ID(ColIndex - GRDCOL.C_COUNT) 'GetParam(mPipeMExpID, mlngPipeMExpID, blnEOF) 'grdData.Columns(ColIndex + 1).Tag

         If Not SASDAddVar_Array_2D(gSaSc, pSASD, "BUDGET_TYPE", inBudgetType, RowIndex - 1, iArrIndex) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array_2D(gSaSc, pSASD, "EXP_ID", inEXPID, RowIndex - 1, iArrIndex) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array_2D(gSaSc, pSASD, "EXP_AMT", inEXPAmt, RowIndex - 1, iArrIndex) Then GoTo BEFORE_EXIT

         iArrIndex = iArrIndex + 1
         
NEXT_LOOP:
         
      Next ColIndex
   Next RowIndex
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
      
   mBranchBudgetId = SASDGetValue(gSaSc, rcode, "BRANCH_BUDGET_ID")
   
InsertToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertToDB")
   Err.Raise gErrhandler.LastErrNo, "InsertToDB", gErrhandler.LastErrMsg
End Function

Private Function FoundTextInCbo(ByVal pCbo As ComboBox, ByVal pStr As String) As Boolean
On Error GoTo ErrHandle
Dim i As Integer

FoundTextInCbo = False

   For i = 0 To pCbo.ListCount
      If (pCbo.List(i) = pStr) Then
         FoundTextInCbo = True
         GoTo BEFORE_EXIT
      End If
   Next i

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FindTextInCbo")
   Err.Raise gErrhandler.LastErrNo, "FindTextInCbo", gErrhandler.LastErrMsg
End Function

Private Function LoadBranchData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim pDataDetail() As String
Dim i As Long

Dim row As Integer
Dim ExpCol As Integer

Dim MColCnt As String
Dim MRowCnt As String

Dim DRowCnt As String
Dim DColCnt As String

Dim sBudgetYear As String
Dim sSendNo As String

Dim sServiceName As String

Dim M_ExpCode As String
Dim D_ExpCode As String

Dim DynamicCol As Integer

Dim clsDtl As clsPipeData
Dim clsMas As clsPipeData

'Variable of Master EXP_DATA by Budget_year
Dim out_exp_code_fr_master As String
Dim lng_exp_code_fr_master As Long

'Variable of Detail EXP_DATA by ORG_ID
Dim out_budget_type As String

Dim out_exp_name As String

Dim pTotalAmt() As Double

LoadBranchData = False

   mCArray.Clear
   mCGridEX.Rebind

   sServiceName = "A1_GetBranchBudget"
   
   sBudgetYear = cboBudgetYear.text
   sSendNo = Trim$(cboSendNo.text)
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If mBranchBudgetId <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "BRANCH_BUDGET_ID", mBranchBudgetId) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "SEND_NO", sSendNo) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT

'HEADER DATA ------------>

   mBranchBudgetId = SASDGetValue(gSaSc, rcode, "BRANCH_BUDGET_ID")
   If (cboBudgetYear.text = "") Then
      cboBudgetYear.text = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   End If
   
   If (cboSendNo.text = "") Then
      If Not FoundTextInCbo(cboSendNo, SASDGetValue(gSaSc, rcode, "SEND_NO")) Then
         Call cboSendNo.AddItem(SASDGetValue(gSaSc, rcode, "SEND_NO"))
      End If
      
      cboSendNo.text = SASDGetValue(gSaSc, rcode, "SEND_NO")
   End If
   
   txtPeriodNo.text = SASDGetValue(gSaSc, rcode, "PERIOD")
   mskSendDate.text = ThaiDate(SASDGetValue(gSaSc, rcode, "SEND_DATE"))
'   txtStage.text = IIf(SASDGetValue(gSaSc, rcode, "STAGE") = "S", TEXT_STAGE_S, TEXT_STAGE_D)
   
   mDocStage = SASDGetValue(gSaSc, rcode, "STAGE")
   
   txtCreateUser.text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtCreateDate.text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtUpdateDate.text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))

   MColCnt = SASDGetValue(gSaSc, rcode, "MCOL_CNT")
   MRowCnt = SASDGetValue(gSaSc, rcode, "MROW_CNT") 'Counter of EXP_ITEM
   
'Keep Master Data in ClspipeData
   Set clsMas = New clsPipeData
   Call clsMas.init(gSaSc, columnpipe, MRowCnt, MASSEQ.MS_MASTER_COUNT, rcode)
   Call clsMas.SetValue(MASSEQ.MS_EXP_ID, "M_EXP_ID")
   Call clsMas.SetValue(MASSEQ.MS_EXP_CODE, "M_EXP_CODE")
   Call clsMas.SetValue(MASSEQ.MS_EXP_NAME, "M_EXP_NAME")
   Call clsMas.SetValue(MASSEQ.MS_EXP_NAME_ABBR, "M_EXP_NAME_ABBR")
   Call clsMas.SetValue(MASSEQ.MS_BUDGET_TYPE, "M_BUDGET_TYPE")
   Call clsMas.SetValue(MASSEQ.MS_EXP_GROUP_ID, "M_EXP_GROUP_ID")
   Call clsMas.SetValue(MASSEQ.MS_EXP_GROUP_NAME, "M_EXP_GROUP_NAME")
   
'Redraw grid Everytime after LoadBranch Data
   mPipeMExpID = SASDGetValue(gSaSc, rcode, "M_EXP_ID")
   mBudgetTypeInRowPipe = SASDGetValue(gSaSc, rcode, "M_BUDGET_TYPE")
   
   out_exp_code_fr_master = SASDGetValue(gSaSc, rcode, "M_EXP_CODE")
   out_exp_name = SASDGetValue(gSaSc, rcode, "M_EXP_NAME")
   lng_exp_code_fr_master = 1
   
   If Not InitDynamicGrid(out_exp_code_fr_master, out_exp_name, Val(MRowCnt)) Then GoTo BEFORE_EXIT
   
'DETAIL PART ------------>
   DRowCnt = SASDGetValue(gSaSc, rcode, "DROW_CNT")
   DColCnt = SASDGetValue(gSaSc, rcode, "DCOL_CNT")
   
   If DRowCnt = "" Then
      Call GetResMsg(0, GetMsg(Load_Data_Fail, " รายละเอียด ข้อมูลจัดทำโอนขายบิล ครั้งที่ " & cboSendNo.text), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboSendNo.Visible = True And cboSendNo.Enabled = True Then
         cboSendNo.SetFocus
      End If
      
      MainMode = Ready
      Call SetMode(Me, MainMode)
      Call SetLocalMode(MainMode)
      GoTo BEFORE_EXIT
   End If
   
   'Receive Grid Data
   Set clsDtl = New clsPipeData
   Call clsDtl.init(gSaSc, columnpipe, DRowCnt, DTLSEQ.DS_COUNT, rcode)
   
   Call clsDtl.SetValue(DTLSEQ.DS_ORG_ID, "D_ORG_ID")
   Call clsDtl.SetValue(DTLSEQ.DS_ORG_FULLCODE, "D_ORG_FULLCODE")
   Call clsDtl.SetValue(DTLSEQ.DS_ORG_NAME, "D_ORG_NAME")
   Call clsDtl.SetValue(DTLSEQ.DS_SEND_DOC_NO, "D_SEND_DOC_NO")
   Call clsDtl.SetValue(DTLSEQ.DS_SEND_DOC_DATE, "D_SEND_DOC_DATE")
   Call clsDtl.SetValue(DTLSEQ.DS_TOTAL_AMT, "D_TOTAL_AMT")
   Call clsDtl.SetValue(DTLSEQ.DS_BUDGET_TYPE, "D_BUDGET_TYPE")
   Call clsDtl.SetValue(DTLSEQ.DS_EXP_CODE, "D_EXP_CODE")
   Call clsDtl.SetValue(DTLSEQ.DS_EXP_AMT, "D_EXP_AMT")
   Call clsDtl.SetValue(DTLSEQ.DS_SEND_USER, "D_SEND_USER")
   Call clsDtl.SetValue(DTLSEQ.DS_SEND_DATETIME, "D_SEND_DATETIME")
   Call clsDtl.SetValue(DTLSEQ.DS_CANCEL_SEND_USER, "D_CANCEL_SEND_USER")
   Call clsDtl.SetValue(DTLSEQ.DS_CANCEL_SEND_DATETIME, "D_CANCEL_SEND_DATETIME")
   Call clsDtl.SetValue(DTLSEQ.DS_STAGE, "D_STAGE")
   Call clsDtl.SetValue(DTLSEQ.DS_SEND_JOURNAL_ID, "D_SEND_JOURNAL_ID")
   Call clsDtl.SetValue(DTLSEQ.DS_EXP_GROUP_ID, "D_EXP_GROUP_ID")
   Call clsDtl.SetValue(DTLSEQ.DS_EXP_GROUP_NAME, "D_EXP_GROUP_NAME")
   Call clsDtl.SetValue(DTLSEQ.DS_BRANCH_BUDGET_D_ID, "BRANCH_BUDGET_D_ID")
   
   out_budget_type = SASDGetValue(gSaSc, rcode, "D_BUDGET_TYPE") 'เก็บไว้แบบนี้ เอาไว้ตอน Insert หรือ Update
 
   For i = (GRDCOL.C_COUNT + 1) To grdData.Columns.count 'ADD EXP_CODE in Columns Tag
      grdData.Columns(i).tag = clsMas.GetValue(MASSEQ.MS_EXP_CODE)
   Next i
   
   ReDim pTotalAmt(Val(MRowCnt) + 1) As Double '+1 คือ จำนวนเงินรวมแต่ละประเภทค่าใช้จ่าย
   ReDim pDataDetail(GRDCOL.C_COUNT + Val(MRowCnt)) As String

   Dim CurrOrgID As String
   Dim LastOrgID As String
   
   Dim CurrOrgName As String
   Dim CurrOrgCode As String
   Dim CurrTotalAmt As String
   Dim CurrSendDocNo As String
   Dim CurrSendDocDate As String
   Dim dblAllTotalAmt As Double
   Dim CurrDStage As String
   Dim CurrBranchBudgetDId As String
   
   For row = 0 To (Val(DRowCnt) - 1)
      If row = 0 Then
         D_ExpCode = clsDtl.GetValue(DTLSEQ.DS_EXP_CODE)
         pDataDetail(GRDCOL.C_ORG_ID) = clsDtl.GetValue(DTLSEQ.DS_ORG_ID)
         pDataDetail(GRDCOL.C_ORG_CODE_NAME) = Format_OrgAddress(clsDtl.GetValue(DTLSEQ.DS_ORG_FULLCODE)) & _
                                               Space(2) & _
                                               clsDtl.GetValue(DTLSEQ.DS_ORG_NAME)
         pDataDetail(GRDCOL.C_ORG_TOTAL_AMT) = Format_Money(clsDtl.GetValue(DTLSEQ.DS_TOTAL_AMT))
         
         pDataDetail(GRDCOL.C_SEND_DOC_NO) = clsDtl.GetValue(DTLSEQ.DS_SEND_DOC_NO)
         pDataDetail(GRDCOL.C_SEND_DOC_DATE) = ThaiDate(clsDtl.GetValue(DTLSEQ.DS_SEND_DOC_DATE))
         pDataDetail(GRDCOL.C_D_STAGE) = clsDtl.GetValue(DTLSEQ.DS_STAGE)
         pDataDetail(GRDCOL.C_BRANCH_BUDGET_D_ID) = clsDtl.GetValue(DTLSEQ.DS_BRANCH_BUDGET_D_ID)
         
         CurrOrgID = pDataDetail(GRDCOL.C_ORG_ID)
      Else
         pDataDetail(GRDCOL.C_ORG_ID) = CurrOrgID
         pDataDetail(GRDCOL.C_ORG_CODE_NAME) = Format_OrgAddress(CurrOrgCode) & Space(3) & CurrOrgName
         pDataDetail(GRDCOL.C_ORG_TOTAL_AMT) = Format_Money(CurrTotalAmt)
      
         pDataDetail(GRDCOL.C_SEND_DOC_NO) = CurrSendDocNo
         pDataDetail(GRDCOL.C_SEND_DOC_DATE) = ThaiDate(CurrSendDocDate)
         pDataDetail(GRDCOL.C_D_STAGE) = CurrDStage
         pDataDetail(GRDCOL.C_BRANCH_BUDGET_D_ID) = CurrBranchBudgetDId
      End If
      LastOrgID = pDataDetail(GRDCOL.C_ORG_ID)
      
      pTotalAmt(COL_TOTAL_AMT) = pTotalAmt(COL_TOTAL_AMT) + Val(Unformat_Money(pDataDetail(GRDCOL.C_ORG_TOTAL_AMT)))

      DynamicCol = GRDCOL.C_COUNT
      For ExpCol = 0 To (Val(MRowCnt) - 1) ' Continue Count From HeaderGrid
         M_ExpCode = GetParam(out_exp_code_fr_master, lng_exp_code_fr_master, blnEOF)
         
         If M_ExpCode = D_ExpCode And LastOrgID = CurrOrgID Then
            pDataDetail(DynamicCol) = Format_Money(clsDtl.GetValue(DTLSEQ.DS_EXP_AMT))
            
            CurrOrgID = clsDtl.GetValue(DTLSEQ.DS_ORG_ID)
            CurrOrgCode = clsDtl.GetValue(DTLSEQ.DS_ORG_FULLCODE)
            CurrOrgName = clsDtl.GetValue(DTLSEQ.DS_ORG_NAME)
            CurrTotalAmt = clsDtl.GetValue(DTLSEQ.DS_TOTAL_AMT)
            CurrSendDocNo = clsDtl.GetValue(DTLSEQ.DS_SEND_DOC_NO)
            CurrSendDocDate = clsDtl.GetValue(DTLSEQ.DS_SEND_DOC_DATE)
            CurrDStage = clsDtl.GetValue(DTLSEQ.DS_STAGE)
            CurrBranchBudgetDId = clsDtl.GetValue(DTLSEQ.DS_BRANCH_BUDGET_D_ID)
            
            D_ExpCode = clsDtl.GetValue(DTLSEQ.DS_EXP_CODE)
            
            If LastOrgID = CurrOrgID Then
               row = row + 1 'Shift i Loop
            End If
         Else
            pDataDetail(DynamicCol) = Format_Money("0")
         End If
         
         pTotalAmt(DynamicCol - (GRDCOL.C_COUNT - 1)) = pTotalAmt(DynamicCol - (GRDCOL.C_COUNT - 1)) + Val(Unformat_Money(pDataDetail(DynamicCol)))
         DynamicCol = DynamicCol + 1 'Next Column
      Next ExpCol

      lng_exp_code_fr_master = 1 'Reset EXP_ID from Master
            
      mCArray.Add pDataDetail
   Next row
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   dblAllTotalAmt = Val(pTotalAmt(COL_TOTAL_AMT))
   
   ReDim pDataDetail(GRDCOL.C_COUNT + Val(MRowCnt)) As String 'Clear Old Data
   pDataDetail(GRDCOL.C_ORG_CODE_NAME) = SetGridTextAlign("รวม", grdData.Columns(GRDCOL.C_ORG_CODE_NAME + 1).Width, GRID_TEXT_ALIGN_CENTER)
   
   pDataDetail(GRDCOL.C_ORG_TOTAL_AMT) = Format_Money(str(dblAllTotalAmt))
   
   'Loops
   For i = 0 To MRowCnt 'Included Column -> "จำนวนเงินรวม"
      pDataDetail(GRDCOL.C_COUNT + (i - 1)) = Format_Money(str$(pTotalAmt(i)))
   Next i
   
   mCArray.Add pDataDetail ' บรรทัดสุดท้าย "รวม"
   
   For i = 1 To mCArray.ItemCount
      If i Mod 2 = 0 Then
         mCArray(i, GRDCOL.C_ROW_FLAG) = EVEN_ROW
      Else
         mCArray(i, GRDCOL.C_ROW_FLAG) = ODD_ROW
      End If
   Next i
   mCGridEX.Rebind
   
   mOpenSendCmd = False
   mOpenCancelCmd = False
   
   For i = 1 To mCArray.ItemCount
      If mCArray(i, GRDCOL.C_D_STAGE) = "D" Then
         mOpenSendCmd = True
      End If
      If mCArray(i, GRDCOL.C_D_STAGE) = "S" Then
         mOpenCancelCmd = True
      End If
   Next i
   
   Call SetFocusGrid

LoadBranchData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadBranchData")
   Err.Raise gErrhandler.LastErrNo, "LoadBranchData", gErrhandler.LastErrMsg
End Function

Private Function SetGridTextAlign(text As String, ColumnWidth As Integer, AlignStyle As Integer) As String
On Error GoTo ErrHandle
Dim WidthPerLetter As Integer
Dim SpaceTime As Integer
WidthPerLetter = 95 'Twip // Adjusted

   SpaceTime = Round((ColumnWidth - (Len(text) * WidthPerLetter)), 0) / WidthPerLetter
   
   Select Case (AlignStyle)
      Case GRID_TEXT_ALIGN_CENTER: 'Center
         SetGridTextAlign = Space(SpaceTime) + text
      Case GRID_TEXT_ALIGN_LEFT: 'left
         SetGridTextAlign = text
      Case GRID_TEXT_ALIGN_RIGHT: 'Right
         SetGridTextAlign = Space(SpaceTime) + Space(SpaceTime) + text
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetGridRowAlign")
   Err.Raise gErrhandler.LastErrNo, "SetGridRowAlign", gErrhandler.LastErrMsg
End Function

Private Function LoadSendNoData(Optional SilentMsg As Boolean = False) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim pData() As String
Dim i As Long
Dim sBudgetYear As String
Dim sServiceName As String

Dim OutData As clsPipeData
Dim SendNo_Column As Integer
Dim TempCboAdd As String

LoadSendNoData = False

   sServiceName = "A1_LstExpenseMoney"
   sBudgetYear = cboBudgetYear.text
   SendNo_Column = 1
   
   Call cboSendNo.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTIONS", "D") Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode, , , (Not SilentMsg)) Then GoTo BEFORE_EXIT
   
   Rowcount = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   Set OutData = New clsPipeData
   
   Call OutData.init(gSaSc, columnpipe, Rowcount, SEND.C_COUNT, rcode)
   Call OutData.SetValue(SEND.C_NO, "SEND_NO")
   
   For i = 0 To Rowcount - 1
      TempCboAdd = OutData.GetValue(SEND.C_NO)
      cboSendNo.AddItem TempCboAdd
   Next i
   
LoadSendNoData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadSendNoData")
   Err.Raise gErrhandler.LastErrNo, "LoadSendNoData", gErrhandler.LastErrMsg
End Function

Private Function ValidateBranchData() As Boolean
On Error GoTo ErrHandle

ValidateBranchData = False

   If cboBudgetYear.text > gUser.Default_Budget_Year + 1 Then
      Call GetResMsg(0, "ไม่สามารถทำรายการโอนขายบิลได้ เนื่องจากยังไม่ถึงปีงบประมาณ " & cboBudgetYear.text, , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboBudgetYear.Visible = True And cboBudgetYear.Enabled = True Then
         cboBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If MainMode = Add Then
      If grdData.ItemCount <= 0 Then
         Call GetResMsg(0, GetMsg(Require_Data_InGrid, " รายการโอนขายบิล "), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cmdAddDetail.Visible = True And cmdAddDetail.Enabled = True Then
            cmdAddDetail.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   If Not Validate_Date(mskSendDate.text, True, , lblSendDate.Caption) Then
      mLock.UnlockUI
      If mskSendDate.Visible And mskSendDate.Enabled Then mskSendDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   If (mskSendDate.text = gConstMskDate) Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSendDate.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskSendDate.Visible = True And mskSendDate.Enabled = True Then
         mskSendDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

ValidateBranchData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateBranchData")
   Err.Raise gErrhandler.LastErrNo, "ValidateBranchData", gErrhandler.LastErrMsg
End Function

'##################################################################
'#                                                                #
'#                      CONTROL EVENT ZONE                        #
'#                                                                #
'##################################################################

'------------------- TOP CONTROL -------------------

Private Function cboBudgetYearJob(Optional FromImport As Boolean) As Boolean
On Error GoTo ErrHandle

   Call ClearField(True)
   
   MainMode = Initial
   DetailMode = Initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)

   Call clsExpItem.init("", cboBudgetYear.text, Exp_All, "Y")
   Call clsExpItem.LoadData_ExpenseData(clsExpDat)
   
   If Not InitDynamicGrid Then
      cmdAdd.Enabled = False
      cmdEdit.Visible = False
      cboSendNo.Clear
      cboSendNo.Enabled = False
      cmdBudgetAvailable.Enabled = False
      
      MainMode = Initial
      Call SetLocalMode(MainMode)
      
      GoTo BEFORE_EXIT
   Else
      cmdAdd.Visible = True
      'cmdEdit.Visible = True
      cmdBudgetAvailable.Visible = True
      
      If Not FromImport Then
         MainMode = Initial
      End If
      Call SetLocalMode(MainMode)
   End If

   If Not LoadSendNoData Then GoTo BEFORE_EXIT
   cboSendNo.Enabled = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CboBudgetYearJob")
   Err.Raise gErrhandler.LastErrNo, "CboBudgetYearJob", gErrhandler.LastErrMsg
End Function

Private Sub cboBudgetYear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call cboBudgetYearJob

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBudgetYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call cboBudgetYearJob

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSendNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mBranchBudgetId = "" 'For Reset Data
   If Not LoadBranchData Then GoTo BEFORE_EXIT
   
   If grdData.ItemCount > 0 Then
      MainMode = Ready
   Else
      MainMode = Initial
   End If
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboSendNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdBudgetAvailable_Click()
On Error GoTo ErrHandle
   Dim frm As frmACCS133c
   If Not mLock.LockUI Then Exit Sub

   Set frm = New frmACCS133c

   frm.P_BUDGET_YEAR = cboBudgetYear.text

   frm.Show vbModal

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdBudgetAvailable_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalen_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskSendDate)
   
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskSendDate.Enabled Then mskSendDate.SetFocus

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

'------------------ BUTTOM CONTROL ------------------

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   Call ClearField
   
'   cboBudgetYear.text = gUser.Default_Budget_Year

   MainMode = Add
   DetailMode = Add
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)
   
   If Not mBlnFromMis Then
      mskSendDate.SetFocus
   End If
   
   Call SetEnabledEditDataCmd
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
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
   
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate.Enabled Then mskDate.SetFocus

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

Private Sub cmdDeleteDetail_Click()
On Error GoTo ErrHandle

   Dim i As Long
   Dim strAlert As String
   
   If grdData.ItemCount <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   strAlert = " ของหน่วยงาน " & mCArray(grdData.row, GRDCOL.C_ORG_CODE_NAME) & " "
   If MsgBox(GetMsg(Delete_Data_Confirm, strAlert), _
            vbYesNo + vbQuestion + vbDefaultButton2, _
            MSG_TITLE_QUESTION) = vbNo _
            Then GoTo BEFORE_EXIT

   If Not (grdData.row < 0) And Not (grdData.row > grdData.ItemCount - 1) Then
      mCArray.Remove (grdData.row)
   End If
   
   If Trim$(mCArray(1, GRDCOL.C_ORG_CODE_NAME)) = "รวม" Then
      mCArray.Clear
   End If
   
   For i = 1 To mCArray.ItemCount
      If i Mod 2 = 0 Then
         mCArray(i, GRDCOL.C_ROW_FLAG) = EVEN_ROW
      Else
         mCArray(i, GRDCOL.C_ROW_FLAG) = ODD_ROW
      End If
   Next i
   
   Call ReCalculateTotalAmount
   
   If grdData.ItemCount = 0 Then
      DetailMode = Add
   Else
      DetailMode = Ready
   End If
   
   Call SetDetailMode(DetailMode)
   mLock.UnlockUI
   If cmdAddDetail.Visible And cmdAddDetail.Enabled And DetailMode = Add Then cmdAddDetail.SetFocus
   
   Call SetEnabledEditDataCmd

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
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
         frm2.P_DOC_TYPE = "A100"
         frm2.P_DOC_ID = mCArray(grdData.row, GRDCOL.C_BRANCH_BUDGET_D_ID)
         frm2.P_SERVICE_OPTION = frm.ServiceOption
         frm2.P_APP_CODE = "A1"
         Load frm2
         Call Openform_Child(frm2, frmMain.hWnd, True)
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   MainMode = edit
   DetailMode = Ready
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)
   Call SetEnabledEditDataCmd

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditData_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not AccValidate_Lengh(txtGfmisNo.text, lblGfmisNo.Caption, 10, 10) Then
      mLock.UnlockUI
      If txtGfmisNo.Visible And txtGfmisNo.Enabled Then
         txtGfmisNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtGfmisNo.text) <> "" Then
      If Not AccValidate_Date(mskDate.text, lblDate.Caption, True) Then
         mLock.UnlockUI
         If mskDate.Visible And mskDate.Enabled Then
            mskDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskDate.text <> gConstMskDate Then
      If Not AccValidate_Date(mskDate.text, lblDate.Caption, True) Then
         mLock.UnlockUI
         If mskDate.Visible And mskDate.Enabled Then
            mskDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Lengh(txtGfmisNo.text, lblGfmisNo.Caption, 10, 10, True) Then
         mLock.UnlockUI
         If txtGfmisNo.Visible And txtGfmisNo.Enabled Then
            txtGfmisNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   mCArray(grdData.row, GRDCOL.C_SEND_DOC_NO) = Trim$(txtGfmisNo.text)
   If mskDate.text <> gConstMskDate Then
      mCArray(grdData.row, GRDCOL.C_SEND_DOC_DATE) = mskDate.text
   Else
      mCArray(grdData.row, GRDCOL.C_SEND_DOC_DATE) = ""
   End If
   
   Call mCGridEX.RefreshRowIndex(grdData.row)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   Dim frm As frmACCS133a
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS133a
   
   frm.P_ORG_ID = mCArray(grdData.row, GRDCOL.C_ORG_ID)
   frm.P_ORG_CODE = Mid$(mCArray(grdData.row, GRDCOL.C_ORG_CODE_NAME), 1, 6)
   frm.P_FROM_PAGE = SCREEN_ID
   frm.P_BUDGET_YEAR = cboBudgetYear.text
   frm.P_PAGE_MODE = "EDIT"
   frm.P_TITLE_NAME = "ข้อมูลรายการ เงินโอนขายบิล ตามหน่วยงาน"
   frm.SET_PARENT_FORM = Me
   
   frm.Show vbModal
   
   If grdData.ItemCount > 0 Then
      DetailMode = Ready
   Else
      DetailMode = Add
   End If
   
   Call SetDetailMode(DetailMode)
   Call SetEnabledEditDataCmd

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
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

   If Not ValidateBranchData Then GoTo BEFORE_EXIT

   If MainMode = edit Then
      If Not UpdateToDB Then GoTo BEFORE_EXIT
      If mCArray.ItemCount = 0 Then
         Call ClearField
      End If
   ElseIf MainMode = Add Then
      If Not InsertToDB Then GoTo BEFORE_EXIT
   End If
   
   If Not LoadSendNoData(True) Then
      Call ClearField
      MainMode = Initial
   Else
      If mCArray.ItemCount > 0 Then
         If Not LoadBranchData Then GoTo BEFORE_EXIT
         MainMode = Ready
      Else
         MainMode = Initial
      End If
   End If
   
   DetailMode = Initial

   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)

   If mBlnFromMis Then
      mBlnFromMis = False
      mFromMisBudgetYear = ""
      mFromMisPeriodNo = ""
      mCostPlanId = ""
   End If
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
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
Dim sBudgetYear As String

   sBudgetYear = cboBudgetYear.text

   If MainMode = Add Then
      Call ClearField
      MainMode = Initial
      If LoadDataCBO_BudgetYear(cboBudgetYear, B_YEARLY_BUDGET, , False) Then
         cboBudgetYear.text = sBudgetYear
         Call LoadSendNoData(True)
      End If
   ElseIf MainMode = edit Then
      MainMode = Ready
      If Not LoadBranchData Then GoTo BEFORE_EXIT
   End If

   DetailMode = Initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)

   If mBlnFromMis Then
      mBlnFromMis = False
      mFromMisBudgetYear = ""
      mFromMisPeriodNo = ""
      mCostPlanId = ""
   End If
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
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

Private Function LookUpAccJournal(ByRef sJournalDesc As String, Optional bDelete As Boolean) As Boolean
On Error GoTo ErrHandle
Dim sOrgID As String
Dim sBudgetYear As String
Dim sTotalAmt As String
Dim sSendDate As String
Dim sEfType As String

Dim sAccAmt As String
Dim sAccId As String

Dim AccIndex As Integer

Set mCAccJournal = New clsAccJournal

LookUpAccJournal = False

   sBudgetYear = cboBudgetYear.text
   sOrgID = gUser.ORG_ID
   sTotalAmt = Unformat_Money(mTotalAmt)
   sSendDate = DateDMY2YMD(mSendDocDate)
   sJournalDesc = "โอนขายบิล" & " ครั้งที่ " & cboSendNo.text & " จำนวน " & Format_Money(sTotalAmt) & " บาท"
   sEfType = "EF18"
   
   Call mCAccJournal.Initialize
   Call mCAccJournal.AddHeader(sBudgetYear, sOrgID, sSendDate, sJournalDesc, sEfType, mJournalId)
   
   Call mCAccJournal.AddJrDetail("D", sTotalAmt, "", "M280", "", "")
   Call mCAccJournal.AddJrDetail("C", sTotalAmt, "", "M290", "", "")

   If Not bDelete Then
      If Not mCAccJournal.ShowLookUpAccJR Then GoTo BEFORE_EXIT
   End If

LookUpAccJournal = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LookUpAccJournal")
   Err.Raise gErrhandler.LastErrNo, "LookUpAccJournal", gErrhandler.LastErrMsg
End Function

Private Function LookUpGFMIS(pOption As String) As Boolean
On Error GoTo ErrHandle

   LookUpGFMIS = False
   
   Dim frm As frmACCS133b
   Set frm = New frmACCS133b
   
   Dim i As Long
   Dim tmpArray As CgrdArray
   Set tmpArray = New CgrdArray
   
   Call tmpArray.init(1)
   
   frm.P_SERVICE_OPTION = pOption
   frm.P_BRANCH_BUDGET_ID = mBranchBudgetId
   
   frm.Show vbModal
   
   If Not frm.P_SELECT Then
      GoTo BEFORE_EXIT
   End If
   
   mSendDocDate = frm.P_SEND_DOC_DATE
   mTotalAmt = frm.P_TOTAL_AMT
   mJournalId = frm.P_JOURNAL_ID
   
   tmpArray.Clear
   Call CloneCGridArray(frm.P_BRANCH_BUDGET_D_ID, tmpArray)
   ReDim mBranchBudgetDId(tmpArray.ItemCount)
   
   For i = 1 To tmpArray.ItemCount
      mBranchBudgetDId(i - 1) = tmpArray(i, 0)
   Next i
   
   Unload frm
   LookUpGFMIS = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LookUpGFMIS")
   Err.Raise gErrhandler.LastErrNo, "LookUpGFMIS", gErrhandler.LastErrMsg
End Function

'---------------- IN FRAME CONTROL ----------------
Private Sub cmdSendToBranch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sJournalDesc As String

   If Not ValidateBranchData Then GoTo BEFORE_EXIT
   If Not LookUpGFMIS(SEND_OPTION) Then GoTo BEFORE_EXIT
   If Not LookUpAccJournal(sJournalDesc) Then GoTo BEFORE_EXIT
   If Not UpdateBranchBudgetStage("S") Then GoTo BEFORE_EXIT
   
   If Not LoadBranchData Then GoTo BEFORE_EXIT
   
   MsgBox "ส่งข้อมูลเงินโอนขายบิลให้ภูมิภาคเรียบร้อยแล้ว", vbInformation, MSG_TITLE_INFORMATION
   
   MainMode = Ready
   DetailMode = Initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSendToBranch_Click")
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
Dim sJournalDesc As String

   If Not ValidateBranchData Then GoTo BEFORE_EXIT
   If Not LookUpGFMIS(CANCEL_OPTION) Then GoTo BEFORE_EXIT
   If Not LookUpAccJournal(sJournalDesc, True) Then GoTo BEFORE_EXIT
   If Not UpdateBranchBudgetStage("D") Then GoTo BEFORE_EXIT
   
   If Not LoadBranchData Then GoTo BEFORE_EXIT
   
   MsgBox "ยกเลิกการส่งข้อมูลเงินโอนขายบิลให้ภูมิภาคเรียบร้อยแล้ว", vbInformation, MSG_TITLE_INFORMATION
   
   MainMode = Ready
   DetailMode = Initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)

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

Private Sub cmdExportData_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frmExport As frmACCS115Dialog
   Set frmExport = New frmACCS115Dialog
   
   'PrepairData
   Dim sColumnTag() As String
   Dim sColumnCaption() As String
   Dim i As Integer
   Dim sType As String
   
   Dim outArray As CgrdArray
   Set outArray = New CgrdArray
   
   If Not SelectExportType(sType) Then
      GoTo BEFORE_EXIT
   End If

   If sType = ORG_ROW_TYPE Then
      ReDim sColumnTag(grdData.Columns.count - 1) As String
      ReDim sColumnCaption(grdData.Columns.count - 1) As String
      
      For i = 0 To grdData.Columns.count - 1
         sColumnTag(i) = grdData.Columns(i + 1).tag
         sColumnCaption(i) = grdData.Columns(i + 1).Caption
      Next i
      frmExport.P_GRD_DATA = mCArray
   ElseIf sType = ORG_COLUMN_TYPE Then
      ReDim sColumnTag(mCArray.ItemCount) As String
      ReDim sColumnCaption(mCArray.ItemCount) As String

      sColumnCaption(0) = ""
      For i = 1 To mCArray.ItemCount - 1 'minus sum row
         sColumnCaption(i) = mCArray(i, GRDCOL.C_ORG_CODE_NAME)
      Next i
      
      Call ExportOrgColumn(mCArray, outArray)
      frmExport.P_GRD_DATA = outArray
   End If

   frmExport.P_COLUMN_TAG = sColumnTag
   frmExport.P_COLUMN_CAPTION = sColumnCaption
   frmExport.P_EXPORT_TYPE = sType
   
   frmExport.P_BUDGET_YEAR = cboBudgetYear.text
   frmExport.P_PERIOD = cboSendNo.text
   
   frmExport.Show vbModal
   
   If frmExport.isExportSuccess Then
      Call GetResMsg(0, GetMsg(Export_Complete), "", vbInformation, MSG_TITLE_INFORMATION)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExportData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectExportType(ByRef sType As String) As Boolean
On Error GoTo ErrHandle

   Dim frm As frmACCS189
   Set frm = New frmACCS189
   
   SelectExportType = False
   
   frm.P_IMPORT_NAME = cmdImportData.Caption
   
   frm.Show vbModal
   
   If Not frm.P_SELECT Then
      GoTo BEFORE_EXIT
   End If
   
   sType = frm.P_EXPORT_TYPE
   
   Unload frm
   
   SelectExportType = True
   
BEFORE_EXIT:
   Set frm = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectExportType")
   Err.Raise gErrhandler.LastErrNo, "SelectExportType", gErrhandler.LastErrMsg
End Function

Private Sub cmdImportData_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Dim frmImport As frmACCS116Dialog
Set frmImport = New frmACCS116Dialog
Dim i As Long

   frmImport.P_SET_OWNER = Me
   frmImport.Show vbModal
   
   If frmImport.P_IMPORTED Then
'      For i = 1 To mCArray.ItemCount
'         If i Mod 2 = 0 Then
'            mCArray(i, GRDCOL.C_ROW_FLAG) = EVEN_ROW
'         Else
'            mCArray(i, GRDCOL.C_ROW_FLAG) = ODD_ROW
'         End If
'      Next i
'      mCGridEX.Rebind
      
      If grdData.ItemCount > 0 Then
         DetailMode = Ready
      Else
         DetailMode = Add
      End If
      
      Call SetDetailMode(DetailMode)
      Call SetEnabledEditDataCmd
   End If

BEFORE_EXIT:
   If Not frmImport Is Nothing Then Set frmImport = Nothing
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdImportData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

' ---------------- Detail Control Button --------------------

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS133a
   Set frm = New frmACCS133a
   
   frm.P_FROM_PAGE = SCREEN_ID
   frm.P_BUDGET_YEAR = cboBudgetYear.text
   frm.P_PAGE_MODE = "ADD"
   frm.P_TITLE_NAME = "ข้อมูลรายการ เงินโอนขายบิล ตามหน่วยงาน"
   frm.SET_PARENT_FORM = Me

   frm.Show vbModal
   
   If grdData.ItemCount > 0 Then
      DetailMode = Ready
   Else
      DetailMode = Add
   End If
   
   Call SetDetailMode(DetailMode)
   Call SetEnabledEditDataCmd

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'---------- Do EXIT --------------

Private Sub DoExit()
On Error GoTo ErrHandle

   RaiseEvent UnloadForm
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub


'##################################################################
'#                                                                #
'#                       FORM EVENT ZONE                          #
'#                                                                #
'##################################################################

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

   mBlnLoadFirstSuccess = FirstLoadForm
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
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set clsExpItem = New clsExpense
   Set clsExpDat = New clsExpenseData
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = SERVICE_CODE_ADD
   cmdEdit.tag = SERVICE_CODE_EDIT
   
   cmdImportData.tag = "IMPORT"
   cmdExportData.tag = "EXPORT"
   
   cmdSendToBranch.tag = "SEND_TO_BRANCH"
   cmdCancelSend.tag = "CANCEL_SEND"

   Call clsExpDat.Initialize
   
   Call InitForm_Style(Me, True, True)
   Call InitDynamicGrid
   Call InitCtrlProperty

   MainMode = Initial
   DetailMode = Initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)
      
   If mBlnFromMis Then
      mBlnLoadFirstSuccess = FirstLoadForm
   End If
      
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
   Set frmACCS133 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################
'#                                                                #
'#                    FORM TRANSCEIVER ZONE                       #
'#                                                                #
'##################################################################


Public Function Tx_GRID_DATA(OrgID As String, ByRef OUT_ArrLinkData_RowFormat As CgrdArray) As Boolean
On Error GoTo ErrHandle
   
Dim i As Integer
Dim row As Integer
Dim pData() As String

Tx_GRID_DATA = False
   
   If mCArray Is Nothing Then GoTo BEFORE_EXIT
   
   row = mCArray.FindItem(GRDCOL.C_ORG_ID, OrgID)
   
   If row = 0 Then GoTo BEFORE_EXIT
   Call OUT_ArrLinkData_RowFormat.Clear
   ReDim pData(0 To 2) As String
  
   'Change Column Format to Row Format
   For i = GRDCOL.C_COUNT + 1 To mCArray.ColumnCount
      If mCArray(row, i - 1) <> "-" Then
         pData(S133_EXP_DATA.E_EXP_ID) = grdData.Columns(i).tag
         pData(S133_EXP_DATA.E_EXP_NAME) = grdData.Columns(i).Caption
         pData(S133_EXP_DATA.E_EXP_AMT) = mCArray(row, i - 1)
         
         OUT_ArrLinkData_RowFormat.Add pData
      End If
   Next i
      
Tx_GRID_DATA = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Tx_GRID_DATA")
   Err.Raise gErrhandler.LastErrNo, "Tx_GRID_DATA", gErrhandler.LastErrMsg
End Function

Public Function Rx_GRID_DATA(ByVal OrgID As String, _
                             ByVal IN_ArrLinkData_ColFormat As CgrdArray, _
                             Optional ByVal OrgCodeFormated As String, _
                             Optional ByVal OrgName As String) As Boolean
On Error GoTo ErrHandle


Dim RowIndex As Integer
Dim ArrayRowIndex As Integer
Dim GridColIndex As Integer
Dim pData() As String

Dim TotalAmt As Double
Dim i As Long

Rx_GRID_DATA = False

   'Find Data In mCArray
   RowIndex = mCArray.FindItem(GRDCOL.C_ORG_ID, OrgID)
   
   If IN_ArrLinkData_ColFormat.ItemCount > (grdData.Columns.count - GRDCOL.C_COUNT) Then GoTo BEFORE_EXIT
   
   If RowIndex = 0 Then
      ReDim pData(grdData.Columns.count) As String
      
      pData(GRDCOL.C_ORG_ID) = OrgID
      pData(GRDCOL.C_ORG_CODE_NAME) = Trim$(OrgCodeFormated & " " & OrgName)
      
      For ArrayRowIndex = 1 To IN_ArrLinkData_ColFormat.ItemCount
         For GridColIndex = GRDCOL.C_COUNT To mCArray.ColumnCount
            If IN_ArrLinkData_ColFormat(ArrayRowIndex, S133_EXP_DATA.E_EXP_ID) = grdData.Columns(GridColIndex).tag Then
               pData(GridColIndex - 1) = IN_ArrLinkData_ColFormat(ArrayRowIndex, S133_EXP_DATA.E_EXP_AMT)
            End If
         Next GridColIndex
      Next ArrayRowIndex
      
      For GridColIndex = GRDCOL.C_COUNT To grdData.Columns.count
         TotalAmt = Unformat_Money(pData(GridColIndex))
         If pData(GridColIndex) = "" Then pData(GridColIndex) = "-"
      Next GridColIndex
      
      pData(GRDCOL.C_ORG_TOTAL_AMT) = Format_Money(str(TotalAmt))
      
      mCArray.Add pData
      Call mCArray.MoveRow(mCArray.ItemCount, mCArray.ItemCount - 1)
      
      If Trim$(mCArray(mCArray.ItemCount, GRDCOL.C_ORG_CODE_NAME)) <> "รวม" Then
         For GridColIndex = 0 To grdData.Columns.count - 1
            pData(GridColIndex) = ""
            
            If GridColIndex = GRDCOL.C_ORG_CODE_NAME Then
               pData(GridColIndex) = SetGridTextAlign("รวม", grdData.Columns(GRDCOL.C_ORG_CODE_NAME + 1).Width, 0)
            End If
            
         Next GridColIndex
         mCArray.Add pData
      End If
      
      Call ReCalculateTotalAmount
   Else
   
      For GridColIndex = GRDCOL.C_COUNT To grdData.Columns.count - 1
         mCArray(RowIndex, GridColIndex) = "-"
      Next GridColIndex
         
      For ArrayRowIndex = 1 To IN_ArrLinkData_ColFormat.ItemCount
         For GridColIndex = GRDCOL.C_COUNT To mCArray.ColumnCount
            If IN_ArrLinkData_ColFormat(ArrayRowIndex, S133_EXP_DATA.E_EXP_ID) <> grdData.Columns(GridColIndex).tag Then GoTo CONTINUE
            
            mCArray(RowIndex, GridColIndex - 1) = Format_Money(Unformat_Money(IN_ArrLinkData_ColFormat(ArrayRowIndex, S133_EXP_DATA.E_EXP_AMT)))
            GoTo INLOOP_BREAK
            
CONTINUE:
         Next GridColIndex
INLOOP_BREAK:
      Next ArrayRowIndex
   End If
   
   For i = 1 To mCArray.ItemCount
      If i Mod 2 = 0 Then
         mCArray(i, GRDCOL.C_ROW_FLAG) = EVEN_ROW
      Else
         mCArray(i, GRDCOL.C_ROW_FLAG) = ODD_ROW
      End If
   Next i

   If Not ReCalculateTotalAmount Then GoTo BEFORE_EXIT
   
   Rx_GRID_DATA = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Rx_GRID_DATA")
   Err.Raise gErrhandler.LastErrNo, "Rx_GRID_DATA", gErrhandler.LastErrMsg
End Function

Public Function Rx_GRID_DATA_MIS(ByVal misGrdArray As CgrdArray) As Boolean
On Error GoTo ErrHandle

   Dim RowIndex As Integer
   Dim ArrayRowIndex As Integer
   Dim GridColIndex As Integer
   Dim pData() As String
   
   Dim TotalAmt As Double
   Dim i As Long
   Dim j As Long

   Rx_GRID_DATA_MIS = False

   If misGrdArray Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCArray Is Nothing Then
      GoTo BEFORE_EXIT
   ElseIf mCArray.ItemCount > 0 Then
      mCArray.Clear
   End If
   
   For i = 1 To misGrdArray.ItemCount
      ReDim pData(grdData.Columns.count) As String
   
      pData(GRDCOL.C_ORG_ID) = misGrdArray.data(i, GRDCOL.C_ORG_ID)
      pData(GRDCOL.C_ORG_CODE_NAME) = misGrdArray.data(i, GRDCOL.C_ORG_CODE_NAME)
      pData(GRDCOL.C_ORG_TOTAL_AMT) = misGrdArray.data(i, GRDCOL.C_ORG_CODE_NAME + 1)
      
      GridColIndex = GRDCOL.C_COUNT
      For j = GRDCOL.C_ORG_CODE_NAME + 2 To misGrdArray.ColumnCount - 1
         pData(GridColIndex - 1) = misGrdArray(i, j)
         GridColIndex = GridColIndex + 1
      Next j
      
      mCArray.Add pData
   Next i
   
   If Trim$(mCArray(mCArray.ItemCount, GRDCOL.C_ORG_CODE_NAME)) <> "รวม" Then
      For GridColIndex = 0 To grdData.Columns.count - 1
         pData(GridColIndex) = ""
         
         If GridColIndex = GRDCOL.C_ORG_CODE_NAME Then
            pData(GridColIndex) = SetGridTextAlign("รวม", grdData.Columns(GRDCOL.C_ORG_CODE_NAME + 1).Width, 0)
         End If
         
      Next GridColIndex
      mCArray.Add pData
   End If
  
   For i = 1 To mCArray.ItemCount
      If i Mod 2 = 0 Then
         mCArray(i, GRDCOL.C_ROW_FLAG) = EVEN_ROW
      Else
         mCArray(i, GRDCOL.C_ROW_FLAG) = ODD_ROW
      End If
   Next i

   If Not ReCalculateTotalAmount Then GoTo BEFORE_EXIT
   
   Call SetEnabledEditDataCmd
   
   Rx_GRID_DATA_MIS = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Rx_GRID_DATA_MIS")
   Err.Raise gErrhandler.LastErrNo, "Rx_GRID_DATA_MIS", gErrhandler.LastErrMsg
End Function

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If grdData.row = grdData.ItemCount Then
      grdData.row = grdData.ItemCount - 1
   End If
   
   Call SetFocusGrid
   
   If MainMode = edit Then
      Call SetEnabledEditDataCmd
   End If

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

   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   txtGfmisNo.text = mCArray(grdData.row, GRDCOL.C_SEND_DOC_NO)
   If mCArray(grdData.row, GRDCOL.C_SEND_DOC_DATE) <> "" Then
      mskDate.text = mCArray(grdData.row, GRDCOL.C_SEND_DOC_DATE)
   Else
      mskDate.text = gConstMskDate
   End If
   
   If mCArray(grdData.row, GRDCOL.C_D_STAGE) = "S" Then
      txtStage.text = TEXT_STAGE_S
   Else
      txtStage.text = TEXT_STAGE_D
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   Err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnabledEditDataCmd()
On Error GoTo ErrHandle
   
   If Not mCArray.ItemCount > 0 Then
      txtGfmisNo.Locked = True
      mskDate.Enabled = False
      cmdDate.Enabled = False
      cmdEditData.Enabled = False
   End If
   
   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If mCArray(grdData.row, GRDCOL.C_D_STAGE) = "S" Then
      txtGfmisNo.Locked = True
      mskDate.Enabled = False
      cmdDate.Enabled = False
      cmdEditData.Enabled = False
      
      cmdEditDetail.Enabled = False
      cmdDeleteDetail.Enabled = False
   Else
      txtGfmisNo.Locked = False
      mskDate.Enabled = True
      cmdDate.Enabled = True
      cmdEditData.Enabled = True
      
      cmdEditDetail.Enabled = True And (Not mBlnFromMis)
      cmdDeleteDetail.Enabled = True And (Not mBlnFromMis)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnabledEditDataCmd")
   Err.Raise gErrhandler.LastErrNo, "SetEnabledEditDataCmd", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
If mCArray(grdData.row, GRDCOL.C_D_STAGE) = "S" Then
      cmdDetail.Visible = True
      cmdDetail.Enabled = True
   Else
      cmdDetail.Visible = False
      cmdDetail.Enabled = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   Err.Raise gErrhandler.LastErrNo, "grdData_SelectionChange", gErrhandler.LastErrMsg
End Sub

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

Private Sub mskSendDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskSendDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskSendDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'แก้อะไร ให้ไปแก้ที่หน้า ACCS131 ด้วย
Private Sub ExportOrgColumn(ByRef inArray As CgrdArray, outArray As CgrdArray)
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim j As Long
   Dim k As Long
   Dim intSpace As Integer
   Dim tmpBudgetType As String
   Dim tmpExpGroupID As String
   Dim dblTotalBudgetAmt() As Double
   Dim dblTotalGroupAmt() As Double
   Dim pData() As String
   Dim cntFromMis As Integer
   
   Set outArray = New CgrdArray
   Call outArray.init(inArray.ItemCount)
   
   intSpace = 6
   
   ReDim dblTotalBudgetAmt(inArray.ItemCount) As Double
   ReDim dblTotalGroupAmt(inArray.ItemCount) As Double
   ReDim pData(inArray.ItemCount) As String

   
   For i = GRDCOL.C_COUNT + 1 To grdData.Columns.count
      If mBudgetType(i) <> tmpBudgetType Then ' add budget_type row
            If tmpExpGroupID <> "" Then
               cntFromMis = 1
               
               For k = GRDCOL.C_COUNT + 1 To grdData.Columns.count
                  If mExpGroupID(k) = tmpExpGroupID And mFromMisFlag(k) = ACTIVE_CODE Then
                     If cntFromMis = 1 Then
                        ReDim pData(inArray.ItemCount) As String
                        pData(0) = Space$(intSpace * 2) & "ค่าวัสดุเครื่องจักรกล"
                        outArray.Add pData
                     End If
                  
                     ReDim pData(inArray.ItemCount) As String
                     pData(0) = Space$(intSpace * 3) & str(cntFromMis) & ". " & grdData.Columns(k).Caption
                     
                     For j = 1 To inArray.ItemCount
                        pData(j) = inArray(j, k - 1)
                     Next j
                     
                     outArray.Add pData
                     cntFromMis = cntFromMis + 1
                  End If
               Next k
               
               tmpExpGroupID = ""
            End If
      
      
         ReDim pData(inArray.ItemCount) As String
         
         tmpBudgetType = mBudgetType(i)
         If tmpExpGroupID <> "" Then
            tmpExpGroupID = mExpGroupID(i)
         End If
         
         pData(0) = GetBudgetTypeName(mBudgetType(i))
         
         ReDim dblTotalBudgetAmt(inArray.ItemCount) As Double
         
         For j = 1 To inArray.ItemCount
            For k = GRDCOL.C_COUNT + 1 To grdData.Columns.count
               If mBudgetType(k) = tmpBudgetType Then
                  dblTotalBudgetAmt(j) = dblTotalBudgetAmt(j) + CDbl(Unformat_Money(inArray(j, k - 1)))
               End If
            Next k
            pData(j) = Format_Money(str(dblTotalBudgetAmt(j)))
         Next j
         
         outArray.Add pData
      End If
      
      If (mBudgetType(i) = tmpBudgetType) And (mExpGroupID(i) <> tmpExpGroupID) Then ' add budget_type row
         If tmpExpGroupID <> "" Then
            cntFromMis = 1
            
            For k = GRDCOL.C_COUNT + 1 To grdData.Columns.count
               If mExpGroupID(k) = tmpExpGroupID And mFromMisFlag(k) = ACTIVE_CODE Then
                  If cntFromMis = 1 Then
                     ReDim pData(inArray.ItemCount) As String
                     pData(0) = Space$(intSpace * 2) & "ค่าวัสดุเครื่องจักรกล"
                     outArray.Add pData
                  End If
               
                  ReDim pData(inArray.ItemCount) As String
                  pData(0) = Space$(intSpace * 3) & str(cntFromMis) & ". " & grdData.Columns(k).Caption
                  
                  For j = 1 To inArray.ItemCount
                     pData(j) = inArray(j, k - 1)
                  Next j
                  
                  outArray.Add pData
                  cntFromMis = cntFromMis + 1
               End If
            Next k
         End If
      
         ReDim pData(inArray.ItemCount) As String
         
         tmpExpGroupID = mExpGroupID(i)
         
         pData(0) = Space$(intSpace) & mExpGroupName(i)
         
         ReDim dblTotalGroupAmt(inArray.ItemCount) As Double
         
         For j = 1 To inArray.ItemCount
            For k = GRDCOL.C_COUNT + 1 To grdData.Columns.count
               If mExpGroupID(k) = tmpExpGroupID Then
                  dblTotalGroupAmt(j) = dblTotalGroupAmt(j) + CDbl(Unformat_Money(inArray(j, k - 1)))
               End If
            Next k
            pData(j) = Format_Money(str(dblTotalGroupAmt(j)))
         Next j
         
         outArray.Add pData
         
         If mFromMisFlag(i) <> ACTIVE_CODE Then
            ReDim pData(inArray.ItemCount) As String
            
            pData(0) = Space$(intSpace * 2) & grdData.Columns(i).Caption
            For j = 1 To inArray.ItemCount
               pData(j) = inArray(j, i - 1)
            Next j
            outArray.Add pData
         End If
      Else
         If mFromMisFlag(i) <> ACTIVE_CODE Then
            ReDim pData(inArray.ItemCount) As String
            
            pData(0) = Space$(intSpace * 2) & grdData.Columns(i).Caption
            For j = 1 To inArray.ItemCount
               pData(j) = inArray(j, i - 1)
            Next j
            outArray.Add pData
         End If
      End If
   Next i
   
   cntFromMis = 1
   For k = GRDCOL.C_COUNT + 1 To grdData.Columns.count
      If mExpGroupID(k) = tmpExpGroupID And mFromMisFlag(k) = ACTIVE_CODE Then
         If cntFromMis = 1 Then
            ReDim pData(inArray.ItemCount) As String
            pData(0) = Space$(intSpace * 2) & "ค่าวัสดุเครื่องจักรกล"
            outArray.Add pData
         End If
         
         ReDim pData(inArray.ItemCount) As String
         pData(0) = Space$(intSpace * 3) & str(cntFromMis) & ". " & grdData.Columns(k).Caption
         For j = 1 To inArray.ItemCount
            pData(j) = inArray(j, k - 1)
         Next j
         
         outArray.Add pData
         cntFromMis = cntFromMis + 1
      End If
   Next k

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExportOrgColumn")
   Err.Raise gErrhandler.LastErrNo, "ExportOrgColumn", gErrhandler.LastErrMsg
End Sub

Private Function FirstLoadForm() As Boolean
On Error GoTo ErrHandle
   Dim i As Integer

   FirstLoadForm = False
   If Not mFirstLoad Then
      mFirstLoad = True
      mBranchBudgetId = ""
      
      If LoadDataCBO_BudgetYear(cboBudgetYear, B_YEARLY_BUDGET, , False) Then
         If LoadSendNoData(True) Then
            cboSendNo.Enabled = True
         End If
      End If
      
      If mBlnFromMis Then
         If cboBudgetYear.ListCount > 0 Then
            Call cmdAdd_Click
         
            For i = 0 To cboBudgetYear.ListCount - 1
               If cboBudgetYear.List(i) = mFromMisBudgetYear Then
                  cboBudgetYear.listindex = i
                  Exit For
               End If
            Next i
            
            If i = cboBudgetYear.ListCount Then
               Call MsgBox(GetMsg(No_Data_Found, "วงเงินงบประมาณประจำปี " & mFromMisBudgetYear), vbExclamation, MSG_TITLE_EXCLAMATION)
               GoTo BEFORE_EXIT
            End If
            
            txtPeriodNo.text = mFromMisPeriodNo
         Else
            Call MsgBox(GetMsg(No_Data_Found, "วงเงินงบประมาณประจำปี " & mFromMisBudgetYear), vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
      Else
         If cboBudgetYear.ListCount > 0 Then
            cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         Else
            cmdAdd.Enabled = False
         End If
      End If
         
      Call clsExpItem.init("", cboBudgetYear.text, Exp_All, "Y")
      Call clsExpDat.Initialize
      Call clsExpItem.LoadData_ExpenseData(clsExpDat)
      
      If Not InitDynamicGrid Then
         cmdAdd.Enabled = False
      End If
   End If
   
   FirstLoadForm = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FirstLoadForm")
   Err.Raise gErrhandler.LastErrNo, "FirstLoadForm", gErrhandler.LastErrMsg
End Function
