VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS132_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7200
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11850
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7200
   ScaleWidth      =   11850
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdTransfer 
      Caption         =   "ดึงข้อมูลเพื่อจัดทำเงินโอนขายบิล"
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   6740
      Width           =   2445
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   3
      Top             =   -90
      Width           =   11715
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   1950
         TabIndex        =   4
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
            TabIndex        =   5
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
            TabIndex        =   6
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
            TabIndex        =   7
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
            TabIndex        =   8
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
            TabIndex        =   12
            Top             =   60
            Width           =   735
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   11
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   10
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   9
            Top             =   60
            Width           =   555
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   5445
         Left            =   90
         TabIndex        =   0
         Top             =   720
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   9604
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
         FormatStyle(1)  =   "frmACCS132_1.frx":0000
         FormatStyle(2)  =   "frmACCS132_1.frx":015C
         FormatStyle(3)  =   "frmACCS132_1.frx":020C
         FormatStyle(4)  =   "frmACCS132_1.frx":02C0
         FormatStyle(5)  =   "frmACCS132_1.frx":0398
         FormatStyle(6)  =   "frmACCS132_1.frx":0450
         FormatStyle(7)  =   "frmACCS132_1.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS132_1.frx":0550
      End
      Begin EMS.SmartTextBox txtPeriodNo 
         Height          =   315
         Left            =   3960
         TabIndex        =   17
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
      Begin EMS.SmartTextBox txtGetDate 
         Height          =   315
         Left            =   9300
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   270
         Width           =   1215
         _ExtentX        =   2143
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
      Begin EMS.SmartTextBox txtCrDate 
         Height          =   315
         Left            =   6315
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   270
         Width           =   1215
         _ExtentX        =   2143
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
      Begin VB.Label lblCrDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5520
         TabIndex        =   20
         Top             =   330
         Width           =   690
      End
      Begin VB.Label lblGetDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่ดึงข้อมูล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8325
         TabIndex        =   15
         Top             =   330
         Width           =   870
      End
      Begin VB.Label lblPeriodNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "งวดที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3480
         TabIndex        =   14
         Top             =   330
         Width           =   375
      End
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   975
         TabIndex        =   13
         Top             =   330
         Width           =   870
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   2
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS132_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS132_1"
Private Const SCREEN_ID = "ACCS132_1"
Private Const TITLE_NAME = "รายละเอียดค่าซ่อมโอนขายบิล"
Private Const COST_PLAN_STATUS_S = "S"

Public Event UnloadForm()
Private WithEvents mFrm133 As frmACCS133
Attribute mFrm133.VB_VarHelpID = -1

Private Const GRID_TEXT_ALIGN_CENTER = 0
Private Const GRID_TEXT_ALIGN_LEFT = 1
Private Const GRID_TEXT_ALIGN_RIGHT = 2

Private Const COL_TOTAL_AMT = 0
Private Const ODD_ROW As String = "O"
Private Const EVEN_ROW As String = "E"

Private mBudgetType() As String
Private mExpGroupID() As String
Private mExpGroupName() As String
Private mFromMisFlag() As String

Private Enum DTLSEQ
   DS_ORG_ID = 0
   DS_ORG_CODE
   DS_ORG_SUBCODE
   DS_ORG_NAME
   DS_ORG_CENTER_BUDGET
   DS_ORG_TYPE_CODE
   DS_ORG_TYPE_NAME
   DS_EXP_ID
   DS_EXP_CODE
   DS_EXP_NAME
   DS_COST_AMT
   DS_COST_TRANS_AMT
   DS_COUNT
End Enum

Private Enum GRDCOL
   C_ORG_ID = 0
   C_ORG_CENTER_BUDGET
   C_ORG_CODE_NAME
   C_ORG_TOTAL_AMT
   C_ROW_FLAG
   C_COUNT
End Enum

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private clsExpItem As clsExpense
Private clsExpDat As clsExpenseData

Private mCostPlanId As String
Private mFirstLoad As Boolean
Private mCanTransfer As Boolean

Private MainMode As Enum_ScrMode
Private blnEOF As Boolean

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
   Dim TabIndex As Integer

   Call SetCtrlProperty(txtBudgetYear, TabIndex)
   Call SetCtrlProperty(txtPeriodNo, TabIndex)
   Call SetCtrlProperty(txtCrDate, TabIndex)
   Call SetCtrlProperty(txtGetDate, TabIndex)
   Call SetCtrlProperty(grdData, TabIndex)
   Call SetCtrlProperty(cmdTransfer, TabIndex)
   Call SetCtrlProperty(cmdExit, TabIndex)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(LocalMode As Enum_ScrMode)
On Error GoTo ErrHandle
   Select Case LocalMode
      Case Initial
         txtBudgetYear.Enabled = False
         txtPeriodNo.Enabled = False
         txtCrDate.Enabled = False
         txtGetDate.Enabled = False
         grdData.Enabled = False
         cmdTransfer.Enabled = False
      Case Ready
         txtBudgetYear.Enabled = False
         txtPeriodNo.Enabled = False
         txtCrDate.Enabled = False
         txtGetDate.Enabled = False
         grdData.Enabled = True
         cmdTransfer.Enabled = HaveData And cBoolTag(cmdTransfer.tag) And mCanTransfer
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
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

   InitDynamicGrid = False
   
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Dim bNoExpData As Boolean

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_CENTER_BUDGET", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 9, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินรวม", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ROW_FLAG", 0, jgexAlignLeft, , , False)

   If clsExpDat.DataCount = 0 Then
      bNoExpData = True
      If Not mFirstLoad Then GoTo NOT_CREATE_EXP_COLUMN
      MsgBox "ไม่พบรายการค่าใช้จ่ายของปีงบประมาณ " & txtBudgetYear.text & " กรุณาจัดทำ รายการค่าใช้จ่ายก่อน", _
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
   
   m_TotalWidth = 13
   
   If clsExpDat.DataCount > 6 Then
      m_TotalWidth = m_TotalWidth + 18
   ElseIf clsExpDat.DataCount > 0 Then
      m_TotalWidth = m_TotalWidth + (clsExpDat.DataCount * 3)
   Else
      
   End If
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.Init(GRDCOL.C_COUNT + (IIf(ExpItemCnt = 0, clsExpDat.DataCount, ExpItemCnt)))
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

Private Function GetCostPlanData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim pDataDetail() As String
   Dim i As Long

   Dim row As Integer
   Dim ExpCol As Integer
   Dim MColCnt As String
   Dim MRowCnt As String
   Dim DRowCnt As String
   Dim DColCnt As String
   
   Dim sServiceName As String
   
   Dim M_ExpCode As String
   Dim D_ExpCode As String
   Dim DynamicCol As Integer
   
   Dim clsDtl As clsPipeData
   
   Dim pTotalAmt() As Double

   GetCostPlanData = False

   mCArray.Clear
   mCGridEX.Rebind

   sServiceName = "M1_GetCostPlan"
   
   If mCostPlanId = "" Then
      GoTo BEFORE_EXIT
   End If
      
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "COST_PLAN_ID", mCostPlanId) Then GoTo BEFORE_EXIT
''   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER_BUDGET", FLAG_N) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT

   mCostPlanId = SASDGetValue(gSaSc, rcode, "COST_PLAN_ID")
   txtBudgetYear.text = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   txtPeriodNo.text = SASDGetValue(gSaSc, rcode, "PERIOD_NO")
   txtCrDate.text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"), True)
   txtGetDate.text = ThaiDate(SASDGetValue(gSaSc, rcode, "BRANCH_BUDGET_DATE"), True)
   
   If SASDGetValue(gSaSc, rcode, "DOC_STATUS") <> COST_PLAN_STATUS_S Then
      cmdTransfer.Enabled = False
      mCanTransfer = False
   Else
      cmdTransfer.Enabled = True
      mCanTransfer = True
   End If
   
   txtCreateUser.text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtCreateDate.text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtUpdateDate.text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
   
   Call clsExpItem.Init("", txtBudgetYear.text, Exp_All, "Y")
   Call clsExpDat.Initialize
   Call clsExpItem.LoadData_ExpenseData(clsExpDat)
   
   If Not InitDynamicGrid Then
      cmdTransfer.Enabled = False
      GoTo BEFORE_EXIT
   End If
   
   DRowCnt = SASDGetValue(gSaSc, rcode, "ROW_COUNT_D")
   DColCnt = SASDGetValue(gSaSc, rcode, "COL_COUNT_D")
   
   If Val(DRowCnt) = 0 Then
      Call GetResMsg(0, GetMsg(Load_Data_Fail, " ไม่พบข้อมูลรายละเอียดค่าซ่อมโอนขายบิล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
            
      MainMode = Ready
      Call SetMode(Me, MainMode)
      Call SetLocalMode(MainMode)
      GoTo BEFORE_EXIT
   End If
   
   'Receive Grid Data
   Set clsDtl = New clsPipeData
   Call clsDtl.Init(gSaSc, columnpipe, DRowCnt, DTLSEQ.DS_COUNT, rcode)
   
   Call clsDtl.SetValue(DTLSEQ.DS_ORG_ID, "ORG_ID_D")
   Call clsDtl.SetValue(DTLSEQ.DS_ORG_CODE, "ORG_CODE_D")
   Call clsDtl.SetValue(DTLSEQ.DS_ORG_SUBCODE, "ORG_SUBCODE_D")
   Call clsDtl.SetValue(DTLSEQ.DS_ORG_NAME, "ORG_NAME_D")
   Call clsDtl.SetValue(DTLSEQ.DS_ORG_CENTER_BUDGET, "ORG_CENTER_BUDGET_D")
   Call clsDtl.SetValue(DTLSEQ.DS_ORG_TYPE_CODE, "ORG_TYPE_CODE_D")
   Call clsDtl.SetValue(DTLSEQ.DS_ORG_TYPE_NAME, "ORG_TYPE_NAME_D")
   Call clsDtl.SetValue(DTLSEQ.DS_EXP_ID, "EXP_ID_D")
   Call clsDtl.SetValue(DTLSEQ.DS_EXP_CODE, "EXP_CODE_D")
   Call clsDtl.SetValue(DTLSEQ.DS_EXP_NAME, "EXP_NAME_D")
   Call clsDtl.SetValue(DTLSEQ.DS_COST_AMT, "COST_AMT_D")
   Call clsDtl.SetValue(DTLSEQ.DS_COST_TRANS_AMT, "COST_TRANS_AMT_D")
   
   MRowCnt = clsExpDat.DataCount
   ReDim pTotalAmt(Val(MRowCnt + 1)) As Double '+1 คือ จำนวนเงินรวมแต่ละประเภทค่าใช้จ่าย
   ReDim pDataDetail(GRDCOL.C_COUNT + Val(MRowCnt)) As String

   Dim CurrOrgID As String
   Dim LastOrgID As String
   
   Dim CurrOrgCenterBudget As String
   Dim CurrOrgName As String
   Dim CurrOrgCode As String
   Dim CurrTotalAmt As String
   Dim CurrSendDocNo As String
   Dim CurrSendDocDate As String
   Dim dblAllTotalAmt As Double
   Dim CurrDStage As String
   
   For row = 0 To (Val(DRowCnt) - 1)
      If row = 0 Then
         D_ExpCode = clsDtl.GetValue(DTLSEQ.DS_EXP_CODE)
         pDataDetail(GRDCOL.C_ORG_ID) = clsDtl.GetValue(DTLSEQ.DS_ORG_ID)
         pDataDetail(GRDCOL.C_ORG_CENTER_BUDGET) = clsDtl.GetValue(DTLSEQ.DS_ORG_CENTER_BUDGET)
         pDataDetail(GRDCOL.C_ORG_CODE_NAME) = Format_OrgAddress(clsDtl.GetValue(DTLSEQ.DS_ORG_CODE) & clsDtl.GetValue(DTLSEQ.DS_ORG_SUBCODE)) & _
                                               Space(2) & _
                                               clsDtl.GetValue(DTLSEQ.DS_ORG_NAME)
         pDataDetail(GRDCOL.C_ORG_TOTAL_AMT) = Format_Money(clsDtl.GetValue(DTLSEQ.DS_COST_TRANS_AMT))
         
         CurrOrgID = pDataDetail(GRDCOL.C_ORG_ID)
      Else
         pDataDetail(GRDCOL.C_ORG_ID) = CurrOrgID
         pDataDetail(GRDCOL.C_ORG_CENTER_BUDGET) = CurrOrgCenterBudget
         pDataDetail(GRDCOL.C_ORG_CODE_NAME) = Format_OrgAddress(CurrOrgCode) & Space(3) & CurrOrgName
         pDataDetail(GRDCOL.C_ORG_TOTAL_AMT) = Format_Money(CurrTotalAmt)
      End If
      LastOrgID = pDataDetail(GRDCOL.C_ORG_ID)
      
      pTotalAmt(COL_TOTAL_AMT) = pTotalAmt(COL_TOTAL_AMT) + Val(Unformat_Money(pDataDetail(GRDCOL.C_ORG_TOTAL_AMT)))

      DynamicCol = GRDCOL.C_COUNT
      For ExpCol = 0 To (Val(MRowCnt) - 1) ' Continue Count From HeaderGrid
         M_ExpCode = clsExpDat.EXP_CODE(ExpCol)
         
         If M_ExpCode = D_ExpCode And LastOrgID = CurrOrgID Then
            pDataDetail(DynamicCol) = Format_Money(clsDtl.GetValue(DTLSEQ.DS_COST_AMT))
            
            CurrOrgID = clsDtl.GetValue(DTLSEQ.DS_ORG_ID)
            CurrOrgCenterBudget = clsDtl.GetValue(DTLSEQ.DS_ORG_CENTER_BUDGET)
            CurrOrgCode = clsDtl.GetValue(DTLSEQ.DS_ORG_CODE) & clsDtl.GetValue(DTLSEQ.DS_ORG_SUBCODE)
            CurrOrgName = clsDtl.GetValue(DTLSEQ.DS_ORG_NAME)
            CurrTotalAmt = clsDtl.GetValue(DTLSEQ.DS_COST_TRANS_AMT)
            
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
   
   GetCostPlanData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadBranchData")
   Err.Raise gErrhandler.LastErrNo, "LoadBranchData", gErrhandler.LastErrMsg
End Function

Private Function HaveData() As Boolean
On Error GoTo ErrHandle
   HaveData = False
   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
         HaveData = True
      End If
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HaveData")
   Err.Raise gErrhandler.LastErrNo, "HaveData", gErrhandler.LastErrMsg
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
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set clsExpItem = New clsExpense
   Set clsExpDat = New clsExpenseData
   
   Me.tag = SCREEN_ID
   cmdTransfer.tag = "TRANSFER"
   
   Call clsExpDat.Initialize
   
   Call InitForm_Style(Me, True, True)
   Call InitDynamicGrid
   Call InitCtrlProperty

   If Not GetCostPlanData() Then
      MainMode = Initial
   Else
      MainMode = Ready
   End If
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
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
   Set frmACCS132_1 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdTransfer_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not HaveData Then
      GoTo BEFORE_EXIT
   End If
   If mCostPlanId = "" Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckScreenPermission(gA1_FORM_MENU_TAB2_CODE, gA1_FORM_BRANCH_BUDGET_CODE) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckScreenPermission(gA1_FORM_BRANCH_BUDGET_CODE, SERVICE_CODE_ADD, "เพิ่ม") Then
      GoTo BEFORE_EXIT
   End If
   
   Dim i As Integer
   Dim j As Integer
   Dim Index As Integer
   
   Dim blnHaveBranch As Boolean
   Dim pDataDetail() As String
   Dim newMArray As CgrdArray
   Set newMArray = New CgrdArray
   blnHaveBranch = False
   i = 0
   j = 0
   Call newMArray.Init(mCArray.ColumnCount - 1)
   ReDim pDataDetail(mCArray.ColumnCount - 1) As String
   For i = 1 To mCArray.ItemCount
      If mCArray.DATA(i, GRDCOL.C_ORG_CENTER_BUDGET) = FLAG_N Then
         Index = 0
         For j = 0 To mCArray.ColumnCount - 1
            If j <> GRDCOL.C_ORG_CENTER_BUDGET Then
               pDataDetail(Index) = mCArray.DATA(i, j)
               Index = Index + 1
            End If
         Next j
         newMArray.Add pDataDetail
         blnHaveBranch = True
      End If
   Next i
   If Not blnHaveBranch Then
      Call GetResMsg(0, GetMsg(No_Data_Found, "หน่วยงานภูมิภาค"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   Set mFrm133 = New frmACCS133
   
   mFrm133.FROM_MIS = True
   mFrm133.FROM_MIS_BUDGET_YEAR = txtBudgetYear.text
   mFrm133.FROM_MIS_PERIOD_NO = txtPeriodNo.text
   mFrm133.CostPlanId = mCostPlanId
   
   Load mFrm133
   
   If Not mFrm133.LoadFirstSuccess Then
      If Not mFrm133 Is Nothing Then Set mFrm133 = Nothing
      GoTo BEFORE_EXIT
   End If
   If Not mFrm133.Rx_GRID_DATA_MIS(newMArray) Then
      If Not mFrm133 Is Nothing Then Set mFrm133 = Nothing
      GoTo BEFORE_EXIT
   End If
   
   Call Openform_Child(mFrm133, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not newMArray Is Nothing Then Set newMArray = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTransfer_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If grdData.row = grdData.ItemCount Then
      grdData.row = grdData.ItemCount - 1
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

Private Sub mFrm133_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not GetCostPlanData() Then GoTo BEFORE_EXIT
BEFORE_EXIT:
   If Not mFrm133 Is Nothing Then Set mFrm133 = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mFrm133_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
