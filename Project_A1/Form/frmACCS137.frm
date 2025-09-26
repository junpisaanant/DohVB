VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS137 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7155
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12060
   LinkTopic       =   "Form1"
   ScaleHeight     =   7155
   ScaleWidth      =   12060
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   2730
      TabIndex        =   33
      Top             =   6675
      Width           =   1875
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10350
      TabIndex        =   31
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1350
      TabIndex        =   21
      Top             =   6675
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8970
      TabIndex        =   3
      Top             =   6675
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   2
      Top             =   6675
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6735
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   11715
      Begin VB.CheckBox chkReceived 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ได้รับเงินโอน"
         Height          =   345
         Left            =   3045
         TabIndex        =   14
         Top             =   5040
         Width           =   2505
      End
      Begin VB.CommandButton cmdCalen 
         Enabled         =   0   'False
         Height          =   315
         Left            =   4230
         Style           =   1  'Graphical
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   5400
         Width           =   375
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1875
         Left            =   90
         TabIndex        =   4
         Top             =   120
         Width           =   11535
         Begin VB.OptionButton optCrossYear 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ข้ามปีงบประมาณ"
            Height          =   255
            Left            =   5750
            TabIndex        =   32
            Top             =   1170
            Width           =   1515
         End
         Begin VB.OptionButton optMidYear 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ระหว่างปี"
            Height          =   255
            Left            =   2850
            TabIndex        =   28
            Top             =   1170
            Width           =   1395
         End
         Begin VB.OptionButton optEndYear 
            BackColor       =   &H00FFFFFF&
            Caption         =   "สิ้นปีงบประมาณ"
            Height          =   255
            Left            =   4260
            TabIndex        =   27
            Top             =   1170
            Width           =   1395
         End
         Begin VB.OptionButton optAll 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ทั้งหมด"
            Height          =   255
            Index           =   0
            Left            =   7320
            TabIndex        =   26
            Top             =   1170
            Value           =   -1  'True
            Width           =   1395
         End
         Begin VB.Frame Frame3 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Caption         =   "Frame3"
            Height          =   285
            Left            =   2850
            TabIndex        =   22
            Top             =   1500
            Width           =   4845
            Begin VB.OptionButton optNotReceived 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ยังไม่รับเงิน"
               Height          =   255
               Left            =   0
               TabIndex        =   25
               Top             =   0
               Width           =   1185
            End
            Begin VB.OptionButton optReceived 
               BackColor       =   &H00FFFFFF&
               Caption         =   "รับเงินแล้ว"
               Height          =   255
               Left            =   1410
               TabIndex        =   24
               Top             =   0
               Width           =   1155
            End
            Begin VB.OptionButton optAll 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ทั้งหมด"
               Height          =   255
               Index           =   1
               Left            =   2910
               TabIndex        =   23
               Top             =   0
               Value           =   -1  'True
               Width           =   855
            End
         End
         Begin VB.ComboBox cboBudgetYear 
            Height          =   315
            Left            =   2850
            Style           =   2  'Dropdown List
            TabIndex        =   8
            Top             =   330
            Width           =   1215
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   3615
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   735
            Width           =   375
         End
         Begin VB.CommandButton cmdClearCon 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   300
            Left            =   9900
            TabIndex        =   6
            Top             =   705
            Width           =   1335
         End
         Begin VB.CommandButton cmdSearchReturn 
            Caption         =   "ค้นหา"
            Height          =   300
            Left            =   9900
            TabIndex        =   5
            Top             =   330
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   4035
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   735
            Width           =   3900
            _ExtentX        =   6879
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
            Left            =   2850
            TabIndex        =   10
            Top             =   735
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ขั้นตอน"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2025
            TabIndex        =   30
            Top             =   1500
            Width           =   720
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภท"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2040
            TabIndex        =   29
            Top             =   1170
            Width           =   720
         End
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   1770
            TabIndex        =   12
            Top             =   390
            Width           =   975
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   2025
            TabIndex        =   11
            Top             =   780
            Width           =   720
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   2925
         Left            =   90
         TabIndex        =   1
         Top             =   2070
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   5159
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
         FormatStyle(1)  =   "frmACCS137.frx":0000
         FormatStyle(2)  =   "frmACCS137.frx":015C
         FormatStyle(3)  =   "frmACCS137.frx":020C
         FormatStyle(4)  =   "frmACCS137.frx":02C0
         FormatStyle(5)  =   "frmACCS137.frx":0398
         FormatStyle(6)  =   "frmACCS137.frx":0450
         FormatStyle(7)  =   "frmACCS137.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS137.frx":0550
      End
      Begin MSMask.MaskEdBox mskReceiveDate 
         Height          =   315
         Left            =   3045
         TabIndex        =   15
         Top             =   5400
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         Enabled         =   0   'False
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtGFMISNo 
         Height          =   315
         Left            =   6810
         TabIndex        =   16
         Top             =   5400
         Width           =   2175
         _ExtentX        =   3836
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
         Height          =   795
         Left            =   3045
         TabIndex        =   17
         Top             =   5760
         Width           =   5955
         _ExtentX        =   10504
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   250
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
      Begin VB.Label lblReceiveDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่รับเงินโอน"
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
         Left            =   1890
         TabIndex        =   20
         Top             =   5445
         Width           =   1065
      End
      Begin VB.Label lblGFMISNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่อ้างอิงตามระบบ GFMIS"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4785
         TabIndex        =   19
         Top             =   5445
         Width           =   1965
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2280
         TabIndex        =   18
         Top             =   5805
         Width           =   675
      End
   End
End
Attribute VB_Name = "frmACCS137"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS137"
Private Const SCREEN_ID = gA1_FORM_RECV_RETURN_BUDGET_CODE
Private Const TITLE_NAME = "บันทึกรับเงินโอนจากศูนย์เครื่องจักรกล"

Private Const END_OF_YEAR = "สิ้นปี"
Private Const MID_OF_YEAR = "ระหว่างปี"
Private Const CROSS_OF_YEAR = "ข้ามปี"

Public Event UnloadForm()

Private Enum MASSEQ
   C_EXP_ID
   C_EXP_NAME
   C_COUNT
End Enum

Private Enum DTLSEQ
   C_RETURN_ID = 0
   C_ORG_ID
   C_RECEIVE_FLAG
   C_RECEIVE_REMARK
   C_ORG_FULLCODE
   C_ORG_NAME
   C_EOY_FLAG
   C_TRANSFER_DATE
   C_RECEIVE_DATE
   C_RECEIVE_REF_NO
   C_TOTAL_AMT
   C_EXP_ID
   C_BUDGET_TYPE
   C_EXP_NAME
   C_EXP_AMT
   C_COUNT
End Enum

Private Enum GCOL
   C_RETURN_ID = 0
   C_ORG_ID
   C_RECEIVE_FLAG
   C_RECEIVE_REMARK
   C_ORG_CODE_NAME
   C_EOY_FLAG
   C_TRANSFER_DATE
   C_RECEIVE_DATE
   C_RECEIVE_REF_NO
   C_TOTAL_AMT
   C_COUNT
End Enum

Private Const COL_TOTAL_AMT = 0
Private Const CONST_EXP_COL_LIMIT = 2
Private Const CONST_WIDTH_PER_COL = 3

Private MainMode As Enum_ScrMode
Private mSBudgetType As String

Private bSameCondition As Boolean

Private mJournalId As String

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCOrg As clsOrg
Private mCAccJournal As clsAccJournal
Private mCExpense As clsExpense
Private mCExpenseData As clsExpenseData

Private blnEOF As Boolean

Public Function LoadReturnBudget_EX(pBudgetYear As String) As Boolean
On Error GoTo ErrHandle

LoadReturnBudget_EX = False

   cboBudgetYear.text = pBudgetYear
   optNotReceived.value = True
   
   If Not LoadData(False) Then
      GoTo BEFORE_EXIT
   Else
      MainMode = Ready
   End If
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
   grdData.row = 1
   Call FillData

LoadReturnBudget_EX = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadReturnBudget_EX")
   Err.Raise gErrhandler.LastErrNo, "LoadReturnBudget_EX", gErrhandler.LastErrMsg
End Function

'##################################################################
'#                                                                #
'#                        FUNCTION ZONE                           #
'#                                                                #
'##################################################################

Private Sub InitDynamicGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

Dim DynColCount As Integer
Dim lExpId As Integer

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RID", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OID", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RXF", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RXM", 1, jgexAlignLeft, , , False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่โอนเงิน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับเงินโอน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่อ้างอิง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินรวม", 3, jgexAlignRight)

   For DynColCount = 0 To mCExpenseData.DataCount - 1
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, mCExpenseData.EXP_NAME(DynColCount), 3, jgexAlignRight)
   Next DynColCount

   m_TotalWidth = 21 + IIf(mCExpenseData.DataCount > CONST_EXP_COL_LIMIT, _
                           (CONST_EXP_COL_LIMIT * CONST_WIDTH_PER_COL), _
                           mCExpenseData.DataCount * CONST_WIDTH_PER_COL)
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(GCOL.C_COUNT + mCExpenseData.DataCount)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   lExpId = 0
   For DynColCount = GCOL.C_COUNT + 1 To grdData.Columns.count
      grdData.Columns(DynColCount).tag = mCExpenseData.EXP_ID(CInt(lExpId))
      lExpId = lExpId + 1
   Next DynColCount
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitDynamicGrid")
   Err.Raise gErrhandler.LastErrNo, "InitDynamicGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(Optional ShowDataNotFoundMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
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

Dim M_ExpID As String
Dim D_ExpID As String

Dim DynamicCol As Integer

Dim clsDtl As clsPipeData
Dim clsMas As clsPipeData

'Variable of Master EXP_DATA by Budget_year
Dim out_exp_id_fr_master As String
Dim lng_exp_id_fr_master As Long

'Variable of Detail EXP_DATA by ORG_ID
Dim out_budget_type As String

Dim out_exp_name As String

Dim pTotalAmt() As Double

   LoadData = False
   
   mCArray.Clear
   mCGridEX.Rebind
   
   Call ClearDetailField
   
   sServiceName = "A1_LstReturnBudgetDtl"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   
   If Not mCOrg.ORG_ID = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   End If
   
   If optReceived.value Then
      If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_FLAG", "Y") Then GoTo BEFORE_EXIT
   ElseIf optNotReceived.value Then
      If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_FLAG", "N") Then GoTo BEFORE_EXIT
   ElseIf optAll(0).value Then
   End If
   
   
   If optMidYear.value Then
      If Not SASDAddVar(gSaSc, pSASD, "END_OF_YEAR_FLAG", CONST_MID_OF_YEAR_FLAG) Then GoTo BEFORE_EXIT
   ElseIf optEndYear.value Then
      If Not SASDAddVar(gSaSc, pSASD, "END_OF_YEAR_FLAG", CONST_END_OF_YEAR_FLAG) Then GoTo BEFORE_EXIT
   ElseIf optCrossYear.value Then
      If Not SASDAddVar(gSaSc, pSASD, "END_OF_YEAR_FLAG", CONST_CROSS_YEAR_FLAG) Then GoTo BEFORE_EXIT
   ElseIf optAll(1).value Then
   End If
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , ShowDataNotFoundMsg) Then GoTo BEFORE_EXIT
   
' Receive Data Part ---------------------------------------------- >

   If (cboBudgetYear.text = "") Then
      cboBudgetYear.text = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   End If
   
   MColCnt = SASDGetValue(gSaSc, rcode, "MCOL_CNT")
   MRowCnt = SASDGetValue(gSaSc, rcode, "MROW_CNT") 'Counter of EXP_ITEM
   
'Keep Master Data in ClspipeData
   Set clsMas = New clsPipeData
   Call clsMas.init(gSaSc, ColumnPipe, MRowCnt, MASSEQ.C_COUNT, rcode)
   Call clsMas.SetValue(MASSEQ.C_EXP_ID, "M_EXP_ID")
   Call clsMas.SetValue(MASSEQ.C_EXP_NAME, "M_EXP_NAME")

'Redraw grid Everytime after LoadBranch Data
   out_exp_id_fr_master = SASDGetValue(gSaSc, rcode, "M_EXP_ID")
   out_exp_name = SASDGetValue(gSaSc, rcode, "M_EXP_NAME")
   lng_exp_id_fr_master = 1
   
'DETAIL PART ------------>
   DRowCnt = SASDGetValue(gSaSc, rcode, "DROW_CNT")
   DColCnt = SASDGetValue(gSaSc, rcode, "DCOL_CNT")
   
   
'Receive Grid Data
   Set clsDtl = New clsPipeData
   Call clsDtl.init(gSaSc, ColumnPipe, DRowCnt, DTLSEQ.C_COUNT, rcode)
   
   Call clsDtl.SetValue(DTLSEQ.C_RETURN_ID, "RETURN_ID")
   
   Call clsDtl.SetValue(DTLSEQ.C_ORG_ID, "ORG_ID")
   Call clsDtl.SetValue(DTLSEQ.C_ORG_FULLCODE, "ORG_FULLCODE")
   Call clsDtl.SetValue(DTLSEQ.C_RECEIVE_FLAG, "RECEIVE_FLAG")
   Call clsDtl.SetValue(DTLSEQ.C_RECEIVE_REMARK, "RECEIVE_REMARK")
   
   Call clsDtl.SetValue(DTLSEQ.C_EOY_FLAG, "END_OF_YEAR_FLAG")
   Call clsDtl.SetValue(DTLSEQ.C_TRANSFER_DATE, "TRANSFER_DATE")
   Call clsDtl.SetValue(DTLSEQ.C_RECEIVE_DATE, "RECEIVE_DATE")
   Call clsDtl.SetValue(DTLSEQ.C_RECEIVE_REF_NO, "RECEIVE_REF_NO")
   
   Call clsDtl.SetValue(DTLSEQ.C_ORG_NAME, "ORG_NAME")
   Call clsDtl.SetValue(DTLSEQ.C_TOTAL_AMT, "TOTAL_AMT")
   Call clsDtl.SetValue(DTLSEQ.C_BUDGET_TYPE, "BUDGET_TYPE")
   Call clsDtl.SetValue(DTLSEQ.C_EXP_ID, "EXP_ID")
   Call clsDtl.SetValue(DTLSEQ.C_EXP_AMT, "EXP_AMT")
   
   out_budget_type = SASDGetValue(gSaSc, rcode, "D_BUDGET_TYPE") 'เก็บไว้แบบนี้ เอาไว้ตอน Insert หรือ Update
 
   For i = (GCOL.C_COUNT + 1) To grdData.Columns.count 'ADD EXP_ID in Columns Tag
      grdData.Columns(i).tag = clsMas.GetValue(MASSEQ.C_EXP_ID)
   Next i
   
   ReDim pTotalAmt(val(MRowCnt) + 1) As Double '+1 คือ จำนวนเงินรวมแต่ละประเภทค่าใช้จ่าย
   ReDim pDataDetail(GCOL.C_COUNT + val(MRowCnt)) As String

   Dim CurrReturnID As String
   Dim CurrOrgID As String
   Dim LastReturnID As String
   Dim CurrRxFlag As String
   Dim CurrRxRemark As String
   
   Dim CurrOrgName As String
   Dim CurrOrgCode As String
   Dim CurrTotalAmt As String
   
   Dim CurrEOYFlag As String
   Dim CurrTxDate As String
   Dim CurrRxDate As String
   Dim CurrRefNo As String
   
   For row = 0 To (val(DRowCnt) - 1)
      If row = 0 Then
         D_ExpID = clsDtl.GetValue(DTLSEQ.C_EXP_ID)
         pDataDetail(GCOL.C_RETURN_ID) = clsDtl.GetValue(DTLSEQ.C_RETURN_ID)
         pDataDetail(GCOL.C_ORG_ID) = clsDtl.GetValue(DTLSEQ.C_ORG_ID)
         pDataDetail(GCOL.C_ORG_CODE_NAME) = Format_OrgAddress(clsDtl.GetValue(DTLSEQ.C_ORG_FULLCODE)) & _
                                               Space(2) & _
                                               clsDtl.GetValue(DTLSEQ.C_ORG_NAME)
         pDataDetail(GCOL.C_TOTAL_AMT) = Format_Money(clsDtl.GetValue(DTLSEQ.C_TOTAL_AMT))
         
         pDataDetail(GCOL.C_EOY_FLAG) = DecodeEOYFlag(clsDtl.GetValue(DTLSEQ.C_EOY_FLAG))
                                                                                 
         pDataDetail(GCOL.C_TRANSFER_DATE) = ThaiDate(clsDtl.GetValue(DTLSEQ.C_TRANSFER_DATE))
         pDataDetail(GCOL.C_RECEIVE_DATE) = ThaiDate(clsDtl.GetValue(DTLSEQ.C_RECEIVE_DATE))
         pDataDetail(GCOL.C_RECEIVE_REF_NO) = clsDtl.GetValue(DTLSEQ.C_RECEIVE_REF_NO)
         
         pDataDetail(GCOL.C_RECEIVE_FLAG) = clsDtl.GetValue(DTLSEQ.C_RECEIVE_FLAG)
         pDataDetail(GCOL.C_RECEIVE_REMARK) = clsDtl.GetValue(DTLSEQ.C_RECEIVE_REMARK)

         CurrReturnID = pDataDetail(GCOL.C_RETURN_ID)
      Else
         pDataDetail(GCOL.C_RETURN_ID) = CurrReturnID
         pDataDetail(GCOL.C_ORG_ID) = CurrOrgID
         pDataDetail(GCOL.C_RECEIVE_FLAG) = CurrRxFlag
         pDataDetail(GCOL.C_RECEIVE_REMARK) = CurrRxRemark
         
         pDataDetail(GCOL.C_ORG_CODE_NAME) = Format_OrgAddress(CurrOrgCode) & Space(3) & CurrOrgName
         pDataDetail(GCOL.C_TOTAL_AMT) = Format_Money(CurrTotalAmt)
         
         pDataDetail(GCOL.C_EOY_FLAG) = CurrEOYFlag
         pDataDetail(GCOL.C_TRANSFER_DATE) = CurrTxDate
         pDataDetail(GCOL.C_RECEIVE_DATE) = CurrRxDate
         pDataDetail(GCOL.C_RECEIVE_REF_NO) = CurrRefNo
      End If
      
      LastReturnID = pDataDetail(GCOL.C_RETURN_ID)
      pTotalAmt(COL_TOTAL_AMT) = pTotalAmt(COL_TOTAL_AMT) + val(UnFormat_Number(pDataDetail(GCOL.C_TOTAL_AMT)))

      DynamicCol = GCOL.C_COUNT
      For ExpCol = 0 To (val(MRowCnt) - 1) ' Continue Count From HeaderGrid
         M_ExpID = GetParam(out_exp_id_fr_master, lng_exp_id_fr_master, blnEOF)
         
         If M_ExpID = D_ExpID And LastReturnID = CurrReturnID Then
            pDataDetail(DynamicCol) = Format_Number(clsDtl.GetValue(DTLSEQ.C_EXP_AMT))
            
            CurrReturnID = clsDtl.GetValue(DTLSEQ.C_RETURN_ID)
            CurrOrgID = clsDtl.GetValue(DTLSEQ.C_ORG_ID)
            CurrOrgCode = clsDtl.GetValue(DTLSEQ.C_ORG_FULLCODE)
            CurrOrgName = clsDtl.GetValue(DTLSEQ.C_ORG_NAME)
            CurrTotalAmt = clsDtl.GetValue(DTLSEQ.C_TOTAL_AMT)
            
            CurrRxFlag = clsDtl.GetValue(DTLSEQ.C_RECEIVE_FLAG)
            CurrRxRemark = clsDtl.GetValue(DTLSEQ.C_RECEIVE_REMARK)
            
            CurrEOYFlag = DecodeEOYFlag(clsDtl.GetValue(DTLSEQ.C_EOY_FLAG))
            CurrTxDate = ThaiDate(clsDtl.GetValue(DTLSEQ.C_TRANSFER_DATE))
            CurrRxDate = ThaiDate(clsDtl.GetValue(DTLSEQ.C_RECEIVE_DATE))
            CurrRefNo = clsDtl.GetValue(DTLSEQ.C_RECEIVE_REF_NO)
            
            D_ExpID = clsDtl.GetValue(DTLSEQ.C_EXP_ID)
            
            If LastReturnID = CurrReturnID Then
               row = row + 1 'Shift i Loop
            End If
         Else
            pDataDetail(DynamicCol) = Format_Money("0")
         End If
         
         pTotalAmt(DynamicCol - (GCOL.C_COUNT - 1)) = pTotalAmt(DynamicCol - (GCOL.C_COUNT - 1)) + val(UnFormat_Number(pDataDetail(DynamicCol)))
         DynamicCol = DynamicCol + 1 'Next Column
      Next ExpCol

      lng_exp_id_fr_master = 1 'Reset EXP_ID from Master
      
      mCArray.Add pDataDetail
   Next row
   
'   Just For Debug
'   ReDim pDataDetail(grdData.Columns.count) As String
'
'   For i = 1 To grdData.Columns.count
'      pDataDetail(i - 1) = grdData.Columns(i).Tag
'   Next i
'
'   mCArray.Add pDataDetail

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

Private Function DecodeEOYFlag(ByRef flag As String) As String
On Error GoTo ErrHandle

   DecodeEOYFlag = ""

   Select Case flag
      Case CONST_END_OF_YEAR_FLAG
         DecodeEOYFlag = CONST_END_OF_YEAR_TEXT
      Case CONST_MID_OF_YEAR_FLAG
         DecodeEOYFlag = CONST_MID_OF_YEAR_TEXT
      Case CONST_CROSS_YEAR_FLAG
         DecodeEOYFlag = CONST_CROSS_YEAR_TEXT
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeEOYFlag")
   Err.Raise gErrhandler.LastErrNo, "DecodeEOYFlag", gErrhandler.LastErrMsg
End Function

Private Function EncodeEOYFlag(ByRef text As String) As String
On Error GoTo ErrHandle

   EncodeEOYFlag = ""

   Select Case text
      Case CONST_END_OF_YEAR_TEXT
         EncodeEOYFlag = CONST_END_OF_YEAR_FLAG
      Case CONST_MID_OF_YEAR_TEXT
         EncodeEOYFlag = CONST_MID_OF_YEAR_FLAG
      Case CONST_CROSS_YEAR_TEXT
         EncodeEOYFlag = CONST_CROSS_YEAR_FLAG
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeEOYFlag")
   Err.Raise gErrhandler.LastErrNo, "DecodeEOYFlag", gErrhandler.LastErrMsg
End Function

Private Function UpdateToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String

Dim sReturnID As String
Dim sToStage As String
Dim sReceiveDate As String
Dim sTransferDate As String
Dim sReceiveRefNo As String
Dim sReceiveRemark As String
Dim sEOYFlag As String
Dim sOrgID As String

UpdateToDB = False

   sServiceName = "A1_UpdReturnBudgetStage"
   
   sReturnID = mCArray(grdData.row, GCOL.C_RETURN_ID)
   sToStage = IIf(chkReceived.value, CONST_STAGE_CENTER_RECIEVED, CONST_STAGE_SENT_TO_CENTER)
   sTransferDate = DateDMY2YMD(mCArray(grdData.row, GCOL.C_TRANSFER_DATE))
   sReceiveDate = DateDMY2YMD(mskReceiveDate.text)
   sReceiveRefNo = Trim$(txtGFMISNo.text)
   sReceiveRemark = Trim$(txtRemark.text)
   '-------------------------------------------------------
   sEOYFlag = EncodeEOYFlag(mCArray(grdData.row, GCOL.C_EOY_FLAG))
   '-------------------------------------------------------
   
   sOrgID = gUser.ORG_ID
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "RETURN_ID", sReturnID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_STAGE", sToStage) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_DATE", sReceiveDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_REF_NO", sReceiveRefNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_REMARK", sReceiveRemark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "END_OF_YEAR_FLAG", sEOYFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "TRANSFER_DATE", sTransferDate) Then GoTo BEFORE_EXIT
   
   If Not mCAccJournal.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

UpdateToDB = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateToDB")
   Err.Raise gErrhandler.LastErrNo, "UpdateToDB", gErrhandler.LastErrMsg
End Function

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim TabIndex As Integer

   Call SetCtrlProperty(cboBudgetYear, TabIndex)
   
   Call SetCtrlProperty(mskOrgCode, TabIndex)
   Call SetCtrlProperty(cmdFind, TabIndex)
   Call SetSmartTextBoxProperty(txtOrgName, TabIndex, True)
   
   Call SetCtrlProperty(optMidYear, TabIndex)
   Call SetCtrlProperty(optEndYear, TabIndex)
   Call SetCtrlProperty(optCrossYear, TabIndex)
   Call SetCtrlProperty(optAll(0), TabIndex)
   
   Call SetCtrlProperty(optNotReceived, TabIndex)
   Call SetCtrlProperty(optReceived, TabIndex)
   Call SetCtrlProperty(optAll(1), TabIndex)
   
   Call SetCtrlProperty(cmdSearchReturn, TabIndex)
   Call SetCtrlProperty(cmdClearCon, TabIndex)
   
   Call SetCtrlProperty(grdData, TabIndex)
   
   Call SetCtrlProperty(chkReceived, TabIndex)
   Call SetCtrlProperty(mskReceiveDate, TabIndex)
   Call SetCtrlProperty(cmdCalen, TabIndex)
   
   Call SetSmartTextBoxProperty(txtGFMISNo, TabIndex, , eNumberOnly, 10, Align_Left)
   Call SetSmartTextBoxProperty(txtRemark, TabIndex)
   
   Call SetCtrlProperty(cmdEdit, TabIndex)
   Call SetCtrlProperty(cmdSave, TabIndex)
   Call SetCtrlProperty(cmdCancel, TabIndex)
   
   Call SetCtrlProperty(cmdExit, TabIndex)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Function LookUpAccJournal(ByRef sJournalDesc As String, Optional bDeleteJournal As Boolean) As Boolean
On Error GoTo ErrHandle
Dim sOrgID As String
Dim sBudgetYear As String
Dim sTotalAmt As String
Dim sSendDate As String
Dim sEfType As String
Dim sAccAmt As String
Dim sAccId As String
Dim sSameCondition As Boolean

Dim gRow As Long

Dim AccIndex As Integer

Set mCAccJournal = New clsAccJournal

LookUpAccJournal = False

   gRow = grdData.row

   bSameCondition = ChkSameCondition(chkReceived.value, 1, 0, mCArray(gRow, GCOL.C_RECEIVE_FLAG), "Y", "N")
   sBudgetYear = cboBudgetYear.text
   sOrgID = gUser.ORG_ID
   sTotalAmt = UnFormat_Number(mCArray(gRow, GCOL.C_TOTAL_AMT))
   sSendDate = DateDMY2YMD(mskReceiveDate.text)
   If Not sSameCondition Then
      sJournalDesc = IIf((chkReceived.value), "รับ", "ยกเลิกรับ") & "เงินโอน " & mCArray(gRow, GCOL.C_EOY_FLAG) & " จากศูนย์เครื่องจักรกล" & _
                     " ( " & mCArray(gRow, GCOL.C_ORG_CODE_NAME) & " ) " & _
                     " จำนวน " & Format_Number(sTotalAmt) & " บาท"
   Else
      sJournalDesc = ""
   End If
   
   sEfType = "EF18"
      
   Call mCAccJournal.Initialize
   Call mCAccJournal.AddHeader(sBudgetYear, sOrgID, sSendDate, sJournalDesc, sEfType, mJournalId)
   
   Call mCAccJournal.AddJrDetail("D", sTotalAmt, "", "M290", "", "")
   Call mCAccJournal.AddJrDetail("C", sTotalAmt, "", "M280", "", "")
   
   If Not bSameCondition And _
      (CBool(chkReceived.value) = True) _
      Then
      If Not mCAccJournal.ShowLookUpAccJR Then GoTo BEFORE_EXIT
   End If

LookUpAccJournal = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LookUpAccJournal")
   Err.Raise gErrhandler.LastErrNo, "LookUpAccJournal", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False

   If cboBudgetYear.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboBudgetYear.Visible = True And cboBudgetYear.Enabled = True Then
         cboBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not mskOrgCode.text = gConstOrgAddressFormat Then
      If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then
         mLock.UnlockUI
         If mskOrgCode.Visible And mskOrgCode.Enabled Then
            mskOrgCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      txtOrgName.text = mCOrg.Org_Name
   End If

ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetailData() As Boolean
On Error GoTo ErrHandle
ValidateDetailData = False

   If chkReceived.value = 0 Then
      ValidateDetailData = True
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskReceiveDate.text, lblReceiveDate.Caption, True, True) Then
      mLock.UnlockUI
      If mskReceiveDate.Visible And mskReceiveDate.Enabled Then
         mskReceiveDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_Compare(mskReceiveDate.text, mCArray(grdData.row, GCOL.C_TRANSFER_DATE) _
                                  , lblReceiveDate.Caption, mCGridEX.ColumnCaption(GCOL.C_RECEIVE_DATE) _
                                  , DATECMP_LESSER) Then
                                  
      mLock.UnlockUI
      If mskReceiveDate.Visible And mskReceiveDate.Enabled Then
         mskReceiveDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtGFMISNo.text, lblGFMISNo.Caption, 10, 10, True) Then
      mLock.UnlockUI
      If txtGFMISNo.Visible And txtGFMISNo.Enabled Then
         txtGFMISNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtRemark.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "หมายเหตุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtRemark.Visible = True And txtRemark.Enabled = True Then
         Call SetHighLightTextBox(txtRemark)
      End If
      GoTo BEFORE_EXIT
   End If

ValidateDetailData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetailData")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetailData", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case (ScrMode)
      Case Initial
         grdData.Enabled = False
         
         chkReceived.Enabled = False
         
         lblGFMISNo.Enabled = False
         lblReceiveDate.Enabled = False
         
         cmdCalen.Enabled = False
         
         mskReceiveDate.Enabled = False
         txtGFMISNo.Enabled = False
         
         lblRemark.Enabled = False
         txtRemark.Enabled = False
         
         cmdSearchReturn.Enabled = True
         
         cmdClearCon.Enabled = True
         
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
      Case Ready
         grdData.Enabled = True
         
         chkReceived.Enabled = False
         
         lblGFMISNo.Enabled = False
         lblReceiveDate.Enabled = False
         
         cmdCalen.Enabled = False
         
         mskReceiveDate.Enabled = False
         txtGFMISNo.Enabled = False
         
         lblRemark.Enabled = False
         txtRemark.Enabled = False
         
         cmdSearchReturn.Enabled = True
         
         cmdClearCon.Enabled = True
         
          If mCArray(grdData.row, GCOL.C_RECEIVE_FLAG) = "Y" Then
              cmdDetail.Visible = True
              cmdDetail.Enabled = True
          Else
             cmdDetail.Visible = False
             cmdDetail.Enabled = False
          End If
    
      Case Edit
         grdData.Enabled = False
         
         chkReceived.Enabled = True
         
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         
         If chkReceived.value And Not (mCArray(grdData.row, GCOL.C_RECEIVE_FLAG) = "Y") Then
            lblGFMISNo.Enabled = True
            lblReceiveDate.Enabled = True
            
            cmdCalen.Enabled = True
            
            mskReceiveDate.Enabled = True
            txtGFMISNo.Enabled = True
            
            lblRemark.Enabled = True
            txtRemark.Enabled = True
            
         ElseIf chkReceived.value And (mCArray(grdData.row, GCOL.C_RECEIVE_FLAG) = "Y") Then
            lblRemark.Enabled = True
            txtRemark.Enabled = True
            
         End If
         
         cmdSearchReturn.Enabled = False
         
         cmdClearCon.Enabled = False
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDetailField()
On Error GoTo ErrHandle

   chkReceived.value = False
   mskReceiveDate.text = gConstMskDate
   
   txtGFMISNo.text = ""
   txtRemark.text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetailField")
   Err.Raise gErrhandler.LastErrNo, "ClearDetailField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField(Optional ClearOrg As Boolean = True)
On Error GoTo ErrHandle

   If cboBudgetYear.ListCount > 0 Then
      cboBudgetYear.listindex = 0
   Else
      cboBudgetYear.listindex = -1
   End If
   
   If ClearOrg Then
      mskOrgCode.text = gConstOrgAddressFormat
      txtOrgName.text = ""
      Set mCOrg = New clsOrg
   End If
   
   optAll(0).value = True
   optAll(1).value = True
   
   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub FillData()
On Error GoTo ErrHandle
Dim sReceiveDate As String

   sReceiveDate = mCArray(grdData.row, GCOL.C_RECEIVE_DATE)

   Select Case mCArray(grdData.row, GCOL.C_RECEIVE_FLAG)
      Case "Y"
         chkReceived.value = 1
      Case "N"
         chkReceived.value = 0
   End Select

   mskReceiveDate.text = IIf(sReceiveDate = "", gConstMskDate, sReceiveDate)
   txtGFMISNo.text = mCArray(grdData.row, GCOL.C_RECEIVE_REF_NO)
   
   txtRemark.text = mCArray(grdData.row, GCOL.C_RECEIVE_REMARK)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub chkReceived_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkReceived.value Then
      If mCArray(grdData.row, GCOL.C_RECEIVE_FLAG) = "N" Then
         lblGFMISNo.Enabled = True
         lblReceiveDate.Enabled = True
         
         cmdCalen.Enabled = True
         
         txtGFMISNo.Enabled = True
         mskReceiveDate.Enabled = True
      End If
      
      lblRemark.Enabled = True
      txtRemark.Enabled = True
      
   Else
      lblGFMISNo.Enabled = False
      lblReceiveDate.Enabled = False
      
      cmdCalen.Enabled = False
      
      txtGFMISNo.Enabled = False
      mskReceiveDate.Enabled = False
      
      lblRemark.Enabled = False
      txtRemark.Enabled = False

   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkReceived_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClearCon_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearField
   Call ClearDetailField
   
   MainMode = Initial
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClearCon_Click")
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
         If EncodeEOYFlag(mCArray(grdData.row, GCOL.C_EOY_FLAG)) = "C" Then
            frm2.P_DOC_TYPE = "A112"
         Else
            frm2.P_DOC_TYPE = "A103"
         End If
         
         frm2.P_DOC_ID = mCArray(grdData.row, GCOL.C_RETURN_ID)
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



'##################################################################
'#                                                                #
'#                 MAIN TRANSACTION BUTTON ZONE                   #
'#                                                                #
'##################################################################

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sJournalDesc As String
Dim grdColReturnID As String

   grdColReturnID = mCArray(grdData.row, GCOL.C_RETURN_ID)

   If Not ValidateDetailData Then GoTo BEFORE_EXIT
   If Not LookUpAccJournal(sJournalDesc) Then GoTo BEFORE_EXIT
   If Not UpdateToDB Then GoTo BEFORE_EXIT
   
   Call ClearDetailField
   
   If Not LoadData(False) Then
      MainMode = Initial
   Else
      MainMode = Ready
   End If
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
   If grdData.ItemCount > 0 Then
      grdData.row = mCArray.FindPattern(GCOL.C_RETURN_ID, grdColReturnID)
      
      Call FillData
   End If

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

'##################################################################
'#                                                                #
'#                      CONTROL EVENT ZONE                        #
'#                                                                #
'##################################################################

Private Sub cboBudgetYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   MainMode = Initial
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
   Call ClearDetailField
   Call ClearGrid
   
   Call mCExpense.init("", cboBudgetYear.text, Exp_All, FLAG_Y)
   Call mCExpense.LoadData_ExpenseData(mCExpenseData)
   Call InitDynamicGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBudgetYear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   MainMode = Initial
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
   Call ClearDetailField
   Call ClearGrid
   
   Call mCExpense.init("", cboBudgetYear.text, Exp_All, FLAG_Y)
   Call mCExpense.LoadData_ExpenseData(mCExpenseData)
   Call InitDynamicGrid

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If grdData.ItemCount > 0 Then
      Call ClearDetailField
      If Not LoadData Then
         MainMode = Initial
         GoTo BEFORE_EXIT
      End If
      MainMode = Ready
   Else
      Call ClearField
      Call ClearDetailField
      MainMode = Initial
   End If
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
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
   
   Call ClickCalendar(mskReceiveDate)
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskReceiveDate.Enabled Then mskReceiveDate.SetFocus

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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   MainMode = Edit
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not OnCmdOrgClick(mskOrgCode, txtOrgName, mCOrg, ALL_ORG) Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   mCGridEX.Rebind
   
   Call ClearDetailField
   
   MainMode = Initial
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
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

Private Sub cmdSearchReturn_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then
      MainMode = Initial
   Else
      MainMode = Ready
   End If
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
   grdData.row = 1
   Call FillData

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

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray(grdData.row, GCOL.C_RECEIVE_FLAG) = "Y" Then
      cmdDetail.Visible = True
      cmdDetail.Enabled = True
   Else
    cmdDetail.Visible = False
      cmdDetail.Enabled = False
   End If
   

   If grdData.ItemCount <= 0 Then GoTo BEFORE_EXIT

   Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCOrg = New clsOrg

   mCArray.Clear
   mCGridEX.Rebind
   
   txtOrgName.text = ""
   
   Call ClearDetailField
   
   MainMode = Initial
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then GoTo BEFORE_EXIT
   txtOrgName.text = mCOrg.Org_Name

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

Private Sub mskReceiveDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskReceiveDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskReceiveDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtGFMISNo_Click()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtGFMISNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtGFMISNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'-------------------------------- CLEAR STAGE --------------------------------

Private Sub InitialForm()
On Error GoTo ErrHandle
   Call ClearDetailField
   Call ClearGrid
   
   MainMode = Initial
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialForm")
   Err.Raise gErrhandler.LastErrNo, "InitialForm", gErrhandler.LastErrMsg
End Sub

Private Sub optAll_Click(Index As Integer)
On Error GoTo ErrHandle

   Call InitialForm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optEndYear_Click()
On Error GoTo ErrHandle

   Call InitialForm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optEndYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optMidYear_Click()
On Error GoTo ErrHandle

   Call InitialForm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optMidYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optCrossYear_Click()
On Error GoTo ErrHandle

   Call InitialForm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optCrossYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optNotReceived_Click()
On Error GoTo ErrHandle

   Call InitialForm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optNotReceived_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optReceived_Click()
On Error GoTo ErrHandle

   Call InitialForm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optReceived_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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
   Set mCOrg = New clsOrg
   Set mCExpense = New clsExpense
   Set mCExpenseData = New clsExpenseData
   
   Me.tag = SCREEN_ID
   cmdEdit.tag = SERVICE_CODE_EDIT
   cmdSearchReturn.tag = SERVICE_CODE_SEARCH
   cmdSave.tag = SERVICE_CODE_SAVE

   Call LoadP2PicCalen(cmdCalen)
   Call LoadDataCBO_BudgetYear(cboBudgetYear, B_YEARLY_BUDGET, mCOrg.ORG_ID)
   
   Call mCExpense.init("", cboBudgetYear.text, Exp_All, FLAG_Y)
   Call mCExpense.LoadData_ExpenseData(mCExpenseData)

   Call InitForm_Style(Me, True, True)
   Call InitDynamicGrid
   Call InitCtrlProperty
   
   MainMode = Initial
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
   optAll(0).value = True
   optAll(1).value = True
   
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
   Set frmACCS137 = Nothing
   
   Set mCOrg = Nothing
   Set mCExpense = Nothing
   Set mCExpenseData = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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
