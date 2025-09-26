VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS110 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7095
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11700
   LinkTopic       =   "Form1"
   ScaleHeight     =   7095
   ScaleWidth      =   11700
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   345
      Left            =   6840
      TabIndex        =   44
      Top             =   6735
      Width           =   2025
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   345
      Left            =   9000
      TabIndex        =   22
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   345
      Left            =   4080
      TabIndex        =   19
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   345
      Left            =   1350
      TabIndex        =   17
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   345
      Left            =   -30
      TabIndex        =   16
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   345
      Left            =   2715
      TabIndex        =   18
      Top             =   6735
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   25
      Top             =   -90
      Width           =   11715
      Begin VB.ComboBox cboBudgetYear 
         Height          =   315
         ItemData        =   "frmACCS110.frx":0000
         Left            =   3420
         List            =   "frmACCS110.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   660
         Width           =   1215
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   315
         Left            =   4170
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   270
         Width           =   375
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Left            =   4575
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   1050
         Width           =   375
      End
      Begin GridEX20.GridEX grdData 
         Height          =   2205
         Left            =   210
         TabIndex        =   26
         Top             =   1500
         Width           =   11295
         _ExtentX        =   19923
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
         FormatStyle(1)  =   "frmACCS110.frx":0004
         FormatStyle(2)  =   "frmACCS110.frx":0160
         FormatStyle(3)  =   "frmACCS110.frx":0210
         FormatStyle(4)  =   "frmACCS110.frx":02C4
         FormatStyle(5)  =   "frmACCS110.frx":039C
         FormatStyle(6)  =   "frmACCS110.frx":0454
         ImageCount      =   0
         PrinterProperties=   "frmACCS110.frx":0534
      End
      Begin EMS.SmartTextBox txtStage 
         Height          =   315
         Left            =   9690
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   6060
         Width           =   1815
         _ExtentX        =   3201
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
      Begin EMS.SmartTextBox txtTotalAmt 
         Height          =   315
         Left            =   8820
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   3795
         Width           =   2685
         _ExtentX        =   4736
         _ExtentY        =   556
         Alignment       =   1
         NoChange        =   -1  'True
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   2
         MaxLength       =   16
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   4575
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   285
         Width           =   4320
         _ExtentX        =   7620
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Left            =   3420
         TabIndex        =   0
         Top             =   285
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         Enabled         =   0   'False
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskTransferDate 
         Height          =   315
         Left            =   3420
         TabIndex        =   5
         Top             =   1050
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtTransferRefDocNo 
         Height          =   315
         Left            =   7350
         TabIndex        =   7
         Top             =   1050
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtRemark 
         Height          =   615
         Left            =   1140
         TabIndex        =   11
         Top             =   6060
         Width           =   7275
         _ExtentX        =   13414
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MultiLine       =   -1  'True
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
      Begin EMS.SmartTextBox txtReturnNo 
         Height          =   315
         Left            =   7350
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   660
         Width           =   1545
         _ExtentX        =   2725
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
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   1905
         Left            =   240
         TabIndex        =   36
         Top             =   4080
         Width           =   11295
         Begin EMS.ComboSelect cboExpName 
            Height          =   315
            Left            =   3165
            TabIndex        =   43
            Top             =   240
            Width           =   3915
            _ExtentX        =   6906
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
         End
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   315
            Left            =   9720
            TabIndex        =   12
            Top             =   270
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtBfAmt 
            Height          =   315
            Left            =   3165
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   630
            Width           =   1545
            _ExtentX        =   2725
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   2
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtTransferAmt 
            Height          =   315
            Left            =   3165
            TabIndex        =   9
            Top             =   1020
            Width           =   1545
            _ExtentX        =   2725
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtCfAmt 
            Height          =   315
            Left            =   3165
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   1410
            Width           =   1545
            _ExtentX        =   2725
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   2
            MaxLength       =   16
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
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   9720
            TabIndex        =   41
            Top             =   660
            Width           =   1335
         End
         Begin VB.CommandButton cmdCancelDetail 
            Caption         =   "ยกเลิกรายการ"
            Height          =   315
            Left            =   9720
            TabIndex        =   14
            Top             =   1050
            Width           =   1335
         End
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Height          =   315
            Left            =   9720
            TabIndex        =   42
            Top             =   1050
            Width           =   1335
         End
         Begin VB.CommandButton cmdSaveDetail 
            Caption         =   "บันทึกรายการ"
            Height          =   315
            Left            =   9720
            TabIndex        =   13
            Top             =   660
            Width           =   1335
         End
         Begin VB.Label lblCfAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยอดคงเหลือหลังโอน"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   1350
            TabIndex        =   40
            Top             =   1455
            Width           =   1725
         End
         Begin VB.Label lblTransferAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงิน"
            ForeColor       =   &H00FF0000&
            Height          =   315
            Left            =   1350
            TabIndex        =   39
            Top             =   1065
            Width           =   1725
         End
         Begin VB.Label lblBfAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยอดคงเหลือก่อนโอน"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   1350
            TabIndex        =   38
            Top             =   675
            Width           =   1725
         End
         Begin VB.Label lblExpName 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายการค่าใช้จ่าย "
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   1680
            TabIndex        =   37
            Top             =   270
            Width           =   1395
         End
      End
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   2310
         TabIndex        =   35
         Top             =   690
         Width           =   975
      End
      Begin VB.Label lblBudget 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ครั้งที่ "
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   6150
         TabIndex        =   34
         Top             =   690
         Width           =   1095
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ขั้นตอน"
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   8865
         TabIndex        =   33
         Top             =   6075
         Width           =   735
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวม"
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   8010
         TabIndex        =   32
         Top             =   3810
         Width           =   735
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   330
         Left            =   2565
         TabIndex        =   31
         Top             =   330
         Width           =   720
      End
      Begin VB.Label lblTransferDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่บันทึกโอนเงิน"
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
         Left            =   1980
         TabIndex        =   30
         Top             =   1095
         Width           =   1305
      End
      Begin VB.Label lblTransferRefDocNo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่อ้างอิงตามระบบ GFMIS"
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   5160
         TabIndex        =   29
         Top             =   1095
         Width           =   2085
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   225
         TabIndex        =   28
         Top             =   6075
         Width           =   825
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   345
      Left            =   10380
      TabIndex        =   23
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   345
      Left            =   10380
      TabIndex        =   24
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancelTrans 
      Caption         =   "ยกเลิกการส่ง"
      Height          =   345
      Left            =   5460
      TabIndex        =   21
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdSendToCenter 
      Caption         =   "ส่งให้ส่วนกลาง"
      Height          =   345
      Left            =   5460
      TabIndex        =   20
      Top             =   6735
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS110"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS110"
Private Const SCREEN_ID = "ACCS110"
Private Const TITLE_NAME = "โอนเงินงบประมาณกลับส่วนกลางระหว่างปี"
Private CountAct As Long

Private Const CONST_COL_COUNT = 9
Private Const CONST_DETAIL = 0
Private Const CONST_AMOUNT = 1

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private engine As String
Dim blnEOF As Boolean

Private MainMode As Enum_ScrMode
Private DetailMode As Enum_ScrMode

Private ReturnID As String
Private ReturnNo As String

Private Enum GRD_COL
   C_EXP_NAME = 0
   C_EXP_AMT
   C_EXP_ID
   C_RET_D_ID
   C_COUNT
End Enum

Private dblBfAmt As Double

Private mDocStage As String
Private mJournalId As String

Private CurrentBudgetYear As String
Private mCOrg As clsOrg
Private mCExpItem As clsExpense
Private mCAccJournal As clsAccJournal

Private Sub FillData()
On Error GoTo ErrHandle

   If grdData.row = 0 Then
      grdData.row = 1
   End If
   
   If grdData.ItemCount > 0 Then
      If Not mCArray(grdData.row, GRD_COL.C_EXP_NAME) = "" Then
         cboExpName.text = mCArray(grdData.row, GRD_COL.C_EXP_NAME)
      End If
      
      txtTransferAmt.text = mCArray(grdData.row, GRD_COL.C_EXP_AMT)
      Call SetBeForeAmtByDocStatus
      Call OnTransferAmtChange
      
   ElseIf grdData.ItemCount = 0 Then
   
      cmdDeleteDetail.Enabled = False
      Call ClearDetailField
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim TabIndex As Integer

   Call SetCtrlProperty(mskOrgCode, TabIndex)
   Call SetCtrlProperty(cmdFind, TabIndex)
   Call SetSmartTextBoxProperty(txtOrgName, TabIndex, True)
   
   Call SetCtrlProperty(cboBudgetYear, TabIndex)
   Call SetSmartTextBoxProperty(txtReturnNo, TabIndex, True, , , Align_Center)
   
   Call SetCtrlProperty(mskTransferDate, TabIndex)
   Call SetCtrlProperty(cmdCalen, TabIndex)
   Call SetSmartTextBoxProperty(txtTransferRefDocNo, TabIndex, , eNumberOnly, 10, Align_Left)
   
   Call SetCtrlProperty(grdData, TabIndex)
   Call SetSmartTextBoxProperty(txtTotalAmt, TabIndex, True, eCurrency)
   
   Call SetCtrlProperty(cboExpName, TabIndex)
   
   Call SetSmartTextBoxProperty(txtBfAmt, TabIndex, True, eCurrency)
   Call SetSmartTextBoxProperty(txtTransferAmt, TabIndex, , eCurrency)
   Call SetSmartTextBoxProperty(txtCfAmt, TabIndex, True, eCurrency)
   
   Call SetCtrlProperty(cmdAddDetail, TabIndex)
   Call SetCtrlProperty(cmdEditDetail, TabIndex)
   Call SetCtrlProperty(cmdDeleteDetail, TabIndex)
   Call SetCtrlProperty(cmdSaveDetail, TabIndex)
   Call SetCtrlProperty(cmdCancelDetail, TabIndex)
   
   Call SetSmartTextBoxProperty(txtRemark, TabIndex, , , gMaxLengthRemark250)
   Call SetSmartTextBoxProperty(txtStage, TabIndex, True)
   
   Call SetCtrlProperty(cmdAdd, TabIndex)
   Call SetCtrlProperty(cmdEdit, TabIndex)
   Call SetCtrlProperty(cmdDelete, TabIndex)
   Call SetCtrlProperty(cmdSearch, TabIndex)
   
   Call SetCtrlProperty(cmdSendToCenter, TabIndex)
   Call SetCtrlProperty(cmdCancelTrans, TabIndex)
   
   Call SetCtrlProperty(cmdSave, TabIndex)
   Call SetCtrlProperty(cmdCancel, TabIndex)
   
   Call SetCtrlProperty(cmdExit, TabIndex)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการค่าใช้จ่าย", 13, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 5, jgexAlignRight)
   
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.init(GRD_COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
      
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
Dim sReturnID As String

DeleteData = False

   sServiceName = "A1_DelReturnBudget"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RETURN_ID", ReturnID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Delete_Data_Confirm) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
DeleteData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteRecord")
   Err.Raise gErrhandler.LastErrNo, "DeleteRecord", gErrhandler.LastErrMsg
End Function

Private Function TransactionData() As Boolean
On Error GoTo ErrHandle
'For Insert & Update
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim colCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String

Dim sServiceName As String
Dim sORG_ID As String
Dim sBudgetYear As String
Dim sEndOfYearFlag As String
Dim sTransferDate As String
Dim sTransferRefNo As String
Dim sTransferRemark As String
Dim sTotalAmt As String

Dim sDtlRecordCount As String
Dim sExpId As String
Dim sReturnDetailID As String
Dim sExpAmt As String

Dim lngReturnID As Long
Dim lngReturnNo As Long
Dim outReturnID As String
Dim outReturnNo As String

Dim bEOF As Boolean

   TransactionData = False
   
   If MainMode = Add Then
      sServiceName = "A1_InsReturnBudget"
   ElseIf MainMode = Edit Then
      sServiceName = "A1_UpdReturnBudget"
   End If

   sBudgetYear = cboBudgetYear.text
   sEndOfYearFlag = "N" 'ระหว่างปี
   sTransferDate = IIf(mskTransferDate.text <> gConstMskDate, DateDMY2YMD(mskTransferDate.text), "")
   sTransferRefNo = txtTransferRefDocNo.text
   sTransferRemark = txtRemark.text
   sTotalAmt = UnFormat_Number(txtTotalAmt.text)
   
   sDtlRecordCount = Trim$(str$(grdData.RowCount))
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   CurrentBudgetYear = gUser.Default_Budget_Year
      
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RETURN_ID", ReturnID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "END_OF_YEAR_FLAG", sEndOfYearFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANSFER_DATE", sTransferDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANSFER_REF_NO", sTransferRefNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANSFER_REMARK", sTransferRemark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT", sTotalAmt) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", sDtlRecordCount) Then GoTo BEFORE_EXIT
   
   For i = 0 To grdData.RowCount - 1
      sExpId = mCArray(i + 1, GRD_COL.C_EXP_ID)
      sExpAmt = UnFormat_Number(mCArray(i + 1, GRD_COL.C_EXP_AMT))
      sReturnDetailID = mCArray(i + 1, GRD_COL.C_RET_D_ID)
      If Not SASDAddVar_Array(gSaSc, pSASD, "RETURN_D_ID", sReturnDetailID, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_ID", sExpId, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_AMT", sExpAmt, i) Then GoTo BEFORE_EXIT
   Next i

   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", i) Then GoTo BEFORE_EXIT

   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   If sServiceName = "A1_InsReturnBudget" Then
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   ElseIf sServiceName = "A1_UpdReturnBudget" Then
      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If
   
   ReturnID = IIf(SASDGetValue(gSaSc, rcode, "RETURN_ID") <> "", SASDGetValue(gSaSc, rcode, "RETURN_ID"), ReturnID)
   ReturnNo = SASDGetValue(gSaSc, rcode, "RETURN_NO")
   
   TransactionData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TransactionData")
   Err.Raise gErrhandler.LastErrNo, "TransactionData", gErrhandler.LastErrMsg
End Function

Private Function GetData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long

Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData

Dim sServiceName As String

Dim sReturnID As String
Dim tmpStage As String

   GetData = False
   mCArray.Clear
   
   sReturnID = ReturnID
   sServiceName = "A1_GetReturnBudget"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   CurrentBudgetYear = gUser.Default_Budget_Year
   
   If Not SASDAddVar(gSaSc, pSASD, "RETURN_ID", sReturnID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   ReturnID = SASDGetValue(gSaSc, rcode, "RETURN_ID")
   mskOrgCode.text = Format_OrgAddress(SASDGetValue(gSaSc, rcode, "ORG_FULLCODE"))
   txtOrgName.text = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then GoTo BEFORE_EXIT
   
   If Not LoadDataCBO_BudgetYear(cboBudgetYear, IIf(mCOrg.ORG_CENTER = FLAG_Y, B_CENTER_BUDGET, B_BRANCH_BUDGET), mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   cboBudgetYear.text = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   
   Set mCExpItem = New clsExpense
   Call mCExpItem.init(mCOrg.ORG_ID, cboBudgetYear.text, , CStr(IIf(mCOrg.ORG_CENTER = FLAG_N, FLAG_Y, "")))
   Call mCExpItem.LoadData_CboExpenseName(cboExpName, False)
   
   txtReturnNo.text = SASDGetValue(gSaSc, rcode, "RETURN_NO")
   txtTransferRefDocNo.text = SASDGetValue(gSaSc, rcode, "TRANSFER_REF_NO")
   
   mskTransferDate.text = ThaiDate(SASDGetValue(gSaSc, rcode, "TRANSFER_DATE"))
   txtRemark.text = SASDGetValue(gSaSc, rcode, "TRANSFER_REMARK")
   txtTotalAmt.text = SASDGetValue(gSaSc, rcode, "TOTAL_AMT")
   mDocStage = SASDGetValue(gSaSc, rcode, "STAGE")
   
   Select Case (mDocStage)
      Case CONST_STAGE_DRAFT_DOCUMENT:
         txtStage.text = CONST_TEXT_DOC_STAGE_D
      Case CONST_STAGE_SENT_TO_CENTER:
         txtStage.text = CONST_TEXT_DOC_STAGE_S
      Case CONST_STAGE_CENTER_RECIEVED:
         txtStage.text = CONST_TEXT_DOC_STAGE_R
   End Select
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, RowCount, GRD_COL.C_COUNT, rcode)
   ReDim pData(GRD_COL.C_COUNT) As String

   Call cls.SetValue(GRD_COL.C_RET_D_ID, "RETURN_D_ID")
   Call cls.SetValue(GRD_COL.C_EXP_ID, "EXP_ID")
   Call cls.SetValue(GRD_COL.C_EXP_NAME, "EXP_NAME")
   Call cls.SetValue(GRD_COL.C_EXP_AMT, "EXP_AMT")
      
   For i = 0 To RowCount - 1
      pData(GRD_COL.C_RET_D_ID) = cls.GetValue(GRD_COL.C_RET_D_ID)
      pData(GRD_COL.C_EXP_ID) = cls.GetValue(GRD_COL.C_EXP_ID)
      pData(GRD_COL.C_EXP_NAME) = cls.GetValue(GRD_COL.C_EXP_NAME)
      pData(GRD_COL.C_EXP_AMT) = Format_Number(cls.GetValue(GRD_COL.C_EXP_AMT))
      
      mCArray.Add pData
   Next i
      
   mCGridEX.Rebind
   
   'For Protect BfAmt not show
   dblBfAmt = 0
   If cboExpName.listindex >= 0 Then
      dblBfAmt = val(mCExpItem.EXP_AVAIL_AMT(cboExpName.value))
   End If
   txtBfAmt.text = str$(dblBfAmt)
   Call CalculateAmount
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData(Optional ByVal pBlnSend As Boolean = False) As Boolean
On Error GoTo ErrHandle

ValidateData = False

   If Not Validate_Org(mskOrgCode, True, "หน่วยงาน") Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrg.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrgCode.Visible = True And mskOrgCode.Enabled = True Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskTransferDate.text, True, , lblTransferDate.Caption) Then
      mLock.UnlockUI
      If mskTransferDate.Visible = True And mskTransferDate.Enabled = True Then
         mskTransferDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboBudgetYear.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboBudgetYear.Visible = True And cboBudgetYear.Enabled = True Then
         cboBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtTransferRefDocNo.text, lblTransferRefDocNo.Caption, 10, 10, pBlnSend) Then
      mLock.UnlockUI
      If pBlnSend Then
'         txtTransferRefDocNo.Enabled = True
      End If
      If txtTransferRefDocNo.Visible And txtTransferRefDocNo.Enabled Then
         txtTransferRefDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If grdData.ItemCount = 0 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, TITLE_NAME), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdAddDetail.Visible = True And cmdAddDetail.Enabled = True Then
         cmdAddDetail.SetFocus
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

Private Function ValidateDetail() As Boolean
On Error GoTo ErrHandle

ValidateDetail = False

   If cboExpName.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblExpName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboExpName.Visible = True And cboExpName.Enabled = True Then cboExpName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If UnFormat_Number(txtTransferAmt.text) <= 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblTransferAmt.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtTransferAmt.Visible = True And txtTransferAmt.Enabled = True Then txtTransferAmt.SetFocus
      GoTo BEFORE_EXIT
   End If

ValidateDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDesc")
   Err.Raise gErrhandler.LastErrNo, "ValidateDesc", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode(ByVal ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case (ScrMode)
      Case Initial:
         mskOrgCode.Enabled = False
         txtOrgName.Enabled = False
         cmdFind.Enabled = False

         cboBudgetYear.Enabled = False
         mskTransferDate.Enabled = False
         cmdCalen.Enabled = False
         txtTransferRefDocNo.Enabled = False
         txtRemark.Enabled = False
         
         cmdAddDetail.Enabled = False
         cmdEditDetail.Enabled = False
         cmdDeleteDetail.Enabled = False
         
         cmdSendToCenter.Visible = False
         cmdCancelTrans.Visible = False
         
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         
      Case Ready:
         mskOrgCode.Enabled = False
         txtOrgName.Enabled = False
         cmdFind.Enabled = False
         
         cboBudgetYear.Enabled = False
         mskTransferDate.Enabled = False
         cmdCalen.Enabled = False
         txtTransferRefDocNo.Enabled = False
         txtRemark.Enabled = False
         
         cmdAddDetail.Enabled = False
         cmdEditDetail.Enabled = False
         cmdDeleteDetail.Enabled = False
         
         If mDocStage = "S" Then
            cmdDetail.Visible = True
            cmdDetail.Enabled = True
         Else
            cmdDetail.Visible = False
            cmdDetail.Enabled = False
         End If
         
         Select Case (mDocStage)
            Case CONST_STAGE_SENT_TO_CENTER
               cmdSendToCenter.Enabled = False
               cmdSendToCenter.Visible = False
               cmdCancelTrans.Visible = True
               cmdCancelTrans.Enabled = True
               
               cmdEdit.Enabled = False
               cmdDelete.Enabled = False
               
            Case CONST_STAGE_DRAFT_DOCUMENT
               cmdSendToCenter.Enabled = True
               cmdSendToCenter.Visible = True
               cmdCancelTrans.Enabled = False
               cmdCancelTrans.Visible = False
            Case CONST_STAGE_CENTER_RECIEVED
               cmdSendToCenter.Enabled = False
               cmdSendToCenter.Visible = False
               cmdCancelTrans.Visible = True
               cmdCancelTrans.Enabled = False
               
               cmdEdit.Enabled = False
               cmdDelete.Enabled = False
            Case Else
               cmdSendToCenter.Enabled = False
               cmdCancelTrans.Enabled = False
               
               cmdSendToCenter.Visible = False
               cmdCancelTrans.Visible = False
         End Select
         
      Case Add:
         
         cmdSendToCenter.Enabled = False: cmdCancelTrans.Enabled = False
      
         If gUser.ORG_CENTER = "Y" Then
            mskOrgCode.Enabled = True
            txtOrgName.Enabled = False
            cmdFind.Enabled = True
         Else
            mskOrgCode.Enabled = False
            txtOrgName.Enabled = False
            cmdFind.Enabled = False
         End If
         
         cboBudgetYear.Enabled = True
         mskTransferDate.Enabled = True
         cmdCalen.Enabled = True
         txtTransferRefDocNo.Enabled = True
         txtRemark.Enabled = True
         
         cmdAddDetail.Enabled = True
         cmdEditDetail.Enabled = True
         cmdDeleteDetail.Enabled = True
         
         cmdSendToCenter.Visible = False
         cmdCancelTrans.Visible = False
         
          cmdDetail.Visible = False
         cmdDetail.Enabled = False
      Case Edit:
      
         cmdSendToCenter.Enabled = False: cmdCancelTrans.Enabled = False
      
         If gUser.ORG_CENTER = "Y" Then
            mskOrgCode.Enabled = True
            txtOrgName.Enabled = False
            cmdFind.Enabled = True
         Else
            mskOrgCode.Enabled = False
            txtOrgName.Enabled = False
            cmdFind.Enabled = False
         End If

         mskOrgCode.Enabled = False
         txtOrgName.Enabled = False
         cmdFind.Enabled = False
      
         cboBudgetYear.Enabled = True
         mskTransferDate.Enabled = True
         cmdCalen.Enabled = True
         txtTransferRefDocNo.Enabled = True
         txtRemark.Enabled = True
         
         cmdAddDetail.Enabled = True
         cmdEditDetail.Enabled = True
         cmdDeleteDetail.Enabled = True
         
         cmdSendToCenter.Visible = False
         cmdCancelTrans.Visible = False
         
          cmdDetail.Visible = False
         cmdDetail.Enabled = False
   End Select
      
   If gUser.ORG_CENTER = "Y" Then
      cmdAdd.Enabled = False
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
      
      cmdSendToCenter.Enabled = False
      cmdCancelTrans.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailMode(ByVal Desc_Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case (Desc_Mode)
      Case Initial:
         cboExpName.Enabled = False
         txtTransferAmt.Enabled = False
         
         If MainMode = Initial Or MainMode = Ready Then
            cmdAddDetail.Visible = True: cmdAddDetail.Enabled = False
         ElseIf MainMode = Add Then
            cmdAddDetail.Visible = True: cmdAddDetail.Enabled = cBoolTag(cmdAddDetail.tag)
         End If

         cmdEditDetail.Visible = True: cmdEditDetail.Enabled = False
         cmdDeleteDetail.Visible = True: cmdDeleteDetail.Enabled = False
            
         cmdSaveDetail.Enabled = False: cmdSaveDetail.Visible = False
         cmdCancelDetail.Enabled = False: cmdCancelDetail.Visible = False
         
         grdData.row = 1
         grdData.Enabled = True
      Case Ready:
         cboExpName.Enabled = True
         txtTransferAmt.Enabled = True
         
         cmdAddDetail.Visible = True: cmdAddDetail.Enabled = cBoolTag(cmdAddDetail.tag)
         cmdEditDetail.Visible = True: cmdEditDetail.Enabled = cBoolTag(cmdEditDetail.tag)
         cmdDeleteDetail.Visible = True: cmdDeleteDetail.Enabled = cBoolTag(cmdDeleteDetail.tag)
         
         cmdSaveDetail.Enabled = False: cmdSaveDetail.Visible = False
         cmdCancelDetail.Enabled = False: cmdCancelDetail.Visible = False
         
         grdData.Enabled = True
      Case Add:
         cboExpName.Enabled = True
         txtTransferAmt.Enabled = True
         
         cmdAddDetail.Visible = True: cmdAddDetail.Enabled = False
         cmdEditDetail.Visible = False: cmdEditDetail.Enabled = False
         cmdDeleteDetail.Visible = False: cmdDeleteDetail.Enabled = False
         
         cmdSaveDetail.Visible = True: cmdSaveDetail.Enabled = True
         cmdCancelDetail.Visible = True: cmdCancelDetail.Enabled = True
         
         grdData.Enabled = False
      Case Edit:
         cboExpName.Enabled = True
         txtTransferAmt.Enabled = True
         
         cmdAddDetail.Visible = True: cmdAddDetail.Enabled = False
         cmdEditDetail.Visible = False: cmdEditDetail.Enabled = False
         cmdDeleteDetail.Visible = False: cmdDeleteDetail.Enabled = False
         
         cmdSaveDetail.Visible = True: cmdSaveDetail.Enabled = True
         cmdCancelDetail.Visible = True: cmdCancelDetail.Enabled = True
         
         grdData.Enabled = False
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetBeForeAmtByDocStatus()
On Error GoTo ErrHandle
Dim RealAvailAmt As Double
Dim dblBfAmt As Double

   RealAvailAmt = mCExpItem.EXP_AVAIL_AMT(cboExpName.value)

   If mDocStage = "" Then
      txtBfAmt.text = str$(RealAvailAmt)
      'txtCfAmt.text = str$(RealAvailAmt - val(UnFormat_Number(txtTransferAmt.text)))
   Else
      If ChkDupGridData(mCArray, mCExpItem.EXP_ID(cboExpName.value), _
                                 grdData.row, GRD_COL.C_EXP_ID) _
         And mCArray(grdData.row, GRD_COL.C_RET_D_ID) <> "" _
         Then
         
         dblBfAmt = RealAvailAmt + val(UnFormat_Number(txtTransferAmt.text))
         txtBfAmt.text = str$(dblBfAmt)
         txtCfAmt.text = str$(RealAvailAmt)
      Else
         txtBfAmt.text = str$(RealAvailAmt)
         txtCfAmt.text = str$(RealAvailAmt - val(UnFormat_Number(txtTransferAmt.text)))
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetBeForeAmtByDocStatus")
   Err.Raise gErrhandler.LastErrNo, "SetBeForeAmtByDocStatus", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateAmount()
On Error GoTo ErrHandle
Dim RealAvailAmt As Double
Dim dblBfAmt As Double
   
   RealAvailAmt = 0
   
   If cboExpName.listindex >= 0 Then
      RealAvailAmt = mCExpItem.EXP_AVAIL_AMT(cboExpName.value)
   End If

   If mDocStage = "" Then
      txtBfAmt.text = str$(RealAvailAmt)
      txtCfAmt.text = str$(RealAvailAmt - val(UnFormat_Number(txtTransferAmt.text)))
   Else
      If cboExpName.listindex >= 0 Then
         If ChkDupGridData(mCArray, mCExpItem.EXP_ID(cboExpName.value), _
                                 grdData.row, GRD_COL.C_EXP_ID) _
         And mCArray(grdData.row, GRD_COL.C_RET_D_ID) <> "" _
         Then
      End If
      
         dblBfAmt = RealAvailAmt + val(UnFormat_Number(txtTransferAmt.text))
         txtBfAmt.text = str$(dblBfAmt)
         txtCfAmt.text = str$(RealAvailAmt)
      Else
         txtBfAmt.text = str$(RealAvailAmt)
         txtCfAmt.text = str$(RealAvailAmt - val(UnFormat_Number(txtTransferAmt.text)))
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateAmount")
   Err.Raise gErrhandler.LastErrNo, "CalculateAmount", gErrhandler.LastErrMsg
End Sub


Private Sub ClearField()
On Error GoTo ErrHandle

   If cboBudgetYear.ListCount > 0 Then
      cboBudgetYear.listindex = 0
   End If
   
   txtReturnNo.text = ""
   mskTransferDate.text = gConstMskDate
   txtTransferRefDocNo.text = ""
   txtTotalAmt.text = ""
   txtRemark.text = ""
   txtStage.text = ""
   
   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDetailField()
On Error GoTo ErrHandle
   
   cboExpName.listindex = -1

   txtTransferAmt.text = ""
   
   txtBfAmt.text = ""
   txtCfAmt.text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetailField")
   Err.Raise gErrhandler.LastErrNo, "ClearDetailField", gErrhandler.LastErrMsg
End Sub

Private Function AskChageBudgetYear() As Boolean
On Error GoTo ErrHandle

   If Not MsgBox("ข้อมูลรายการ " & TITLE_NAME & " จะถูกล้าง " & _
                  vbNewLine & _
                  "ต้องการแก้ไขปีงบประมาณหรือไม่", _
                  vbYesNo + vbQuestion + vbDefaultButton2, _
                  MSG_TITLE_QUESTION) = vbNo Then
      AskChageBudgetYear = False
   Else
      AskChageBudgetYear = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AskClearField")
   Err.Raise gErrhandler.LastErrNo, "AskClearField", gErrhandler.LastErrMsg
End Function

Private Sub SumGridAmount()
On Error GoTo ErrHandle

   txtTotalAmt.text = SumNumberlicArrayData(mCArray, GRD_COL.C_EXP_AMT, True)
   
   If val(UnFormat_Number(txtTotalAmt.text)) = 0 Then
      txtTotalAmt.text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SumGridAmount")
   Err.Raise gErrhandler.LastErrNo, "SumGridAmount", gErrhandler.LastErrMsg
End Sub

Private Sub cboBudgetYear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If cboBudgetYear.text = CurrentBudgetYear Then GoTo BEFORE_EXIT
   
   If AskChageBudgetYear Then
      cboBudgetYear.text = CurrentBudgetYear
      GoTo BEFORE_EXIT
   End If
   
   If Not mCExpItem.init(mCOrg.ORG_ID, cboBudgetYear.text, , CStr(IIf(mCOrg.ORG_CENTER = FLAG_N, FLAG_Y, ""))) Then GoTo BEFORE_EXIT
   If Not mCExpItem.LoadData_CboExpenseName(cboExpName, False) Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   mCGridEX.Rebind
   
   Call SumGridAmount
   
   DetailMode = Initial
   Call ClearDetailField
   Call SetDetailMode(DetailMode)
   
   CurrentBudgetYear = cboBudgetYear.text

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'################################################################
'#                                                              #
'#                          EVENT ZONE                          #
'#                                                              #
'################################################################

Private Sub cboExpName_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim AvailAmt As Double
Dim cboListIndex As Long
      
   Call CalculateAmount

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboExpName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   MainMode = Add
   DetailMode = Initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)
   
   Call ClearField
   Call ClearDetailField
   Call cboBudgetYear.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle

   DetailMode = Add

   Call SetDetailMode(DetailMode)
   Call ClearDetailField
   
   If cboExpName.Visible And cboExpName.Enabled Then
      cboExpName.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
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
   
   Call ClickCalendar(mskTransferDate)
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskTransferDate.Enabled Then mskTransferDate.SetFocus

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MainMode = Add Then
      MainMode = Initial
      Call ClearField
         
      DetailMode = Initial
      Call ClearDetailField
   
   ElseIf MainMode = Edit Then
      MainMode = Ready
      
      DetailMode = Initial
      Call ClearDetailField
      
      If Not GetData Then GoTo BEFORE_EXIT
      
      Call FillData
   End If

   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)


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

Private Sub cmdCancelDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If grdData.ItemCount > 0 Then
      grdData.row = 1
      DetailMode = Ready
      Call FillData
   Else
      Call ClearDetailField
      DetailMode = Initial
   End If
   
   Call SetDetailMode(DetailMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelDetail_Click")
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

   If MsgBox(GetMsg(Delete_Data_Confirm, " เอกสารโอนเงินกลับส่วนกลาง "), _
            vbYesNo + vbQuestion + vbDefaultButton2, _
            MSG_TITLE_QUESTION) = vbNo _
            Then GoTo BEFORE_EXIT
            
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call ClearField
   Call ClearDetailField
   
   MainMode = Initial
   DetailMode = Initial
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDeleteDetail_Click()
On Error GoTo ErrHandle

   If MsgBox(GetMsg(Delete_Data_Confirm, " รายการโอนเงินงบประมาณกลับส่วนกลาง "), _
         vbYesNo + vbQuestion + vbDefaultButton2, _
         MSG_TITLE_QUESTION) = vbNo _
         Then GoTo BEFORE_EXIT

   If Not mCArray.Remove(grdData.row) Then GoTo BEFORE_EXIT
   If mCArray.ItemCount <= 0 Then
      DetailMode = Initial
      Call SetDetailMode(DetailMode)
   End If
   mCGridEX.Rebind
   
   txtTotalAmt.text = SumNumberlicArrayData(mCArray, GRD_COL.C_EXP_AMT, True)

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
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set frm2 = New frmJournalTracking
  If Not frm2.SelectCancel Then
      
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         frm2.P_DOC_TYPE = "A102"
         frm2.P_DOC_ID = ReturnID
         frm2.P_SERVICE_OPTION = "T"
         frm2.P_APP_CODE = "A1"
         Load frm2
         Call Openform_Child(frm2, frmMain.hWnd, True)
   End If
 
BEFORE_EXIT:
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

   MainMode = Edit
   
   If grdData.ItemCount > 0 Then
      DetailMode = Ready
   Else
      DetailMode = Initial
   End If
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
Dim grdDataRow As Long
Dim cboListIndex As Long

   grdDataRow = grdData.row
   cboListIndex = cboExpName.listindex
   
   If Not modUtil_acc.ChkDupGridData(mCArray, mCExpItem.EXP_ID(cboListIndex), grdDataRow, GRD_COL.C_EXP_ID, lblExpName.Caption) Then
      GoTo BEFORE_EXIT
   End If
   
   If val(UnFormat_Number(txtTransferAmt.text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblTransferAmt.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtTransferAmt.Visible = True And txtTransferAmt.Enabled = True Then
         txtTransferAmt.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mCArray(grdDataRow, GRD_COL.C_EXP_ID) = mCExpItem.EXP_ID(cboExpName.listindex)
   mCArray(grdDataRow, GRD_COL.C_EXP_AMT) = txtTransferAmt.text
   mCArray(grdDataRow, GRD_COL.C_EXP_NAME) = cboExpName.text
   
   mCGridEX.Rebind
   grdData.row = grdDataRow
   
   txtTotalAmt.text = Format_Number(SumNumberlicArrayData(mCArray, GRD_COL.C_EXP_AMT, True))

BEFORE_EXIT:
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

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not OnCmdOrgClick(mskOrgCode, txtOrgName, mCOrg) Then GoTo BEFORE_EXIT
   txtOrgName.text = mCOrg.Org_Name
   
   If mCOrg.ORG_CENTER = "Y" Then
      If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   Else
      If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   End If
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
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
   If Not TransactionData Then GoTo BEFORE_EXIT
   
   If Not GetData Then GoTo BEFORE_EXIT
   
   MainMode = Ready
   DetailMode = Initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)
   
   Call FillData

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

Private Sub cmdSaveDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim pData() As String
Dim cboListIndex As Long

   If Not ValidateDetail Then GoTo BEFORE_EXIT
   
   ReDim pData(GRD_COL.C_COUNT) As String
   cboListIndex = cboExpName.listindex

   pData(GRD_COL.C_RET_D_ID) = "" 'Auto Generate in Service
   pData(GRD_COL.C_EXP_ID) = mCExpItem.EXP_ID(cboListIndex)
   pData(GRD_COL.C_EXP_AMT) = txtTransferAmt.text
   pData(GRD_COL.C_EXP_NAME) = mCExpItem.EXP_NAME(cboListIndex)
      
   If Not ChkDupGridData(mCArray, pData(GRD_COL.C_EXP_ID), mCArray.ItemCount + 1, GRD_COL.C_EXP_ID, lblExpName.Caption) Then
      GoTo BEFORE_EXIT
   End If
         
   Call mCArray.Add(pData)
   Call mCGridEX.Rebind
   
   grdData.row = mCArray.ItemCount
   
   Call SumGridAmount
   Call ClearDetailField
   
   mLock.UnlockUI
   If cboExpName.Visible And cboExpName.Enabled Then
      cboExpName.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveDetail_Click")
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
Dim frm As frmACCS110s

   Call ClearField
   Call ClearDetailField
   
   MainMode = Initial
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
   Set frm = New frmACCS110s
   
   frm.Show vbModal
   If frm.P_SELECTED Then
   
      ReturnID = frm.P_RETURN_ID
      If Not GetData Then GoTo BEFORE_EXIT
      Call FillData
      
      If grdData.ItemCount > 0 Then
         MainMode = Ready
         DetailMode = Initial
      End If
            
      Call SetMode(Me, MainMode)
      Call SetLocalMode(MainMode)
      Call SetDetailMode(DetailMode)

   End If
   
   Set frm = Nothing
   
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
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mCExpItem = New clsExpense
   Set mCOrg = New clsOrg
   
   MainMode = Initial
   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdSendToCenter.tag = "APPR_RET"
   cmdCancelTrans.tag = "C_APPR_RET"

   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call InitCtrlProperty
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(MainMode)
   Call LoadP2PicCalen(cmdCalen)
   
   mskOrgCode.text = Format_OrgAddress(gUser.ORG_FULLCODE)
   Call GetOrg_Acc(mCOrg, mskOrgCode, IIf(gUser.ORG_CENTER = FLAG_Y, ONLY_CENTER_ORG, ONLY_NOT_CENTER_ORG))
   txtOrgName.text = mCOrg.Org_Name

   If mCOrg.ORG_CENTER = "Y" Then
      If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   Else
      If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   End If
   
   cboBudgetYear.listindex = 0
   If Not mCExpItem.init(mCOrg.ORG_ID, cboBudgetYear.text, , CStr(IIf(mCOrg.ORG_CENTER = FLAG_N, FLAG_Y, ""))) Then GoTo BEFORE_EXIT
   If Not mCExpItem.LoadData_CboExpenseName(cboExpName, False) Then GoTo BEFORE_EXIT
   
   CurrentBudgetYear = cboBudgetYear.text
   
'ส่วนกลาง
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set mCExpItem = Nothing
   Set frmACCS110 = Nothing
   Set mCOrg = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SumNumberlicArrayData(mCArr As CgrdArray, ColIndex As Integer, Optional UnFormatNumber As Boolean = True) As Double
On Error GoTo ErrHandle
Dim i As Integer
Dim sum As Double

   sum = 0#

   For i = 0 To mCArr.ItemCount
      sum = sum + CDbl(IIf(UnFormatNumber, UnFormat_Number(mCArr(i, ColIndex)), mCArr(i, ColIndex)))
   Next i
   
   SumNumberlicArrayData = sum

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SumNumberlicArrayData")
   Err.Raise gErrhandler.LastErrNo, "SumNumberlicArrayData", gErrhandler.LastErrMsg
End Function

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call FillData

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

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not Trim$(mskOrgCode.text) = gConstOrgFormat Then
      If Not GetOrg_Acc(mCOrg, mskOrgCode, IIf(gUser.ORG_CENTER = FLAG_Y, ONLY_CENTER_ORG, ONLY_NOT_CENTER_ORG)) Then
         GoTo BEFORE_EXIT
      End If
   End If

   mskOrgCode.text = mCOrg.ORG_FULLCODE
   txtOrgName.text = mCOrg.Org_Name
   
   If mCOrg.ORG_CENTER = "Y" Then
      If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   Else
      If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   Err.Raise gErrhandler.LastErrNo, "mskOrgCode_KeyPress", gErrhandler.LastErrMsg
End Sub

Private Sub OnTransferAmtChange()
On Error GoTo ErrHandle

   txtCfAmt.text = val(UnFormat_Number(txtBfAmt.text)) - val(UnFormat_Number(txtTransferAmt.text))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnTransferAmtChange")
   Err.Raise gErrhandler.LastErrNo, "OnTransferAmtChange", gErrhandler.LastErrMsg
End Sub

Private Sub txtTransferAmt_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnTransferAmtChange

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTransferAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###################################################################
'#                    APPROVE & CANCEL_APPROVE ZONE                #
'###################################################################

Private Sub cmdSendToCenter_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sJournalDesc As String

   If Not ValidateData(True) Then GoTo BEFORE_EXIT
   If Not LookUpAccJournal(sJournalDesc) Then GoTo BEFORE_EXIT
   If Not ApprReturn(CONST_STAGE_SENT_TO_CENTER) Then GoTo BEFORE_EXIT
   
   If Not GetData Then GoTo BEFORE_EXIT
   Call FillData
   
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdSendToCenter_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelTrans_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sJournalDesc As String

   If MsgBox("ต้องการ" & "ยกเลิกส่งให้ส่วนกลาง" & "ใช่หรือไม่", _
            vbYesNo + vbQuestion + vbDefaultButton2, _
            MSG_TITLE_QUESTION) = vbNo _
            Then GoTo BEFORE_EXIT

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LookUpAccJournal(sJournalDesc, True) Then GoTo BEFORE_EXIT
   If Not ApprReturn(CONST_STAGE_DRAFT_DOCUMENT) Then GoTo BEFORE_EXIT
      
   If Not GetData Then GoTo BEFORE_EXIT
   
   Call FillData
   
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelTrans_Click")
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
Dim sReceiveDate As String
Dim sEfType As String

Set mCAccJournal = New clsAccJournal
LookUpAccJournal = False

   sBudgetYear = cboBudgetYear.text
   sOrgID = gUser.ORG_ID
   sTotalAmt = UnFormat_Number(txtTotalAmt.text)
   sReceiveDate = DateDMY2YMD(mskTransferDate.text)
   sJournalDesc = "โอนเงินงบประมาณกลับส่วนกลางระหว่างปี " & _
                  mCOrg.ORG_FULLCODE & " - " & mCOrg.Org_Name & _
                  " จำนวน " & Format_Number(sTotalAmt) & " บาท"
   sEfType = "EF18"
   
   Call mCAccJournal.Initialize
   Call mCAccJournal.AddHeader(sBudgetYear, sOrgID, sReceiveDate, sJournalDesc, sEfType, mJournalId)
   
   Call mCAccJournal.AddJrDetail("D", sTotalAmt, "", "M160", "", "")
   Call mCAccJournal.AddJrDetail("C", sTotalAmt, "", "M295", "", "")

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

Private Function ApprReturn(ToStage As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long

Dim sServiceName As String

ApprReturn = False

   sServiceName = "A1_UpdReturnBudgetStage"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "RETURN_ID", ReturnID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_STAGE", ToStage) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANSFER_DATE", DateDMY2YMD(mskTransferDate.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANSFER_REF_NO", Trim$(txtTransferRefDocNo.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANSFER_REMARK", Trim$(txtRemark.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   
   If Not mCAccJournal.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

ApprReturn = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CancelReturn")
   Err.Raise gErrhandler.LastErrNo, "CancelReturn", gErrhandler.LastErrMsg
End Function
