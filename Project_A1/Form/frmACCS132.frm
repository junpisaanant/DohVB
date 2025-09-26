VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS132 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7365
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11940
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7365
   ScaleWidth      =   11940
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   5
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียด"
      Height          =   375
      Left            =   0
      TabIndex        =   4
      Top             =   6740
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   11715
      Begin VB.ComboBox cboBudgetYear 
         Height          =   315
         Left            =   5595
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   240
         Width           =   1215
      End
      Begin GridEX20.GridEX grdData 
         Height          =   6015
         Left            =   120
         TabIndex        =   3
         Top             =   660
         Width           =   11460
         _ExtentX        =   20214
         _ExtentY        =   10610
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
         FormatStyle(1)  =   "frmACCS132.frx":0000
         FormatStyle(2)  =   "frmACCS132.frx":015C
         FormatStyle(3)  =   "frmACCS132.frx":020C
         FormatStyle(4)  =   "frmACCS132.frx":02C0
         FormatStyle(5)  =   "frmACCS132.frx":0398
         FormatStyle(6)  =   "frmACCS132.frx":0450
         FormatStyle(7)  =   "frmACCS132.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS132.frx":0550
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4650
         TabIndex        =   1
         Top             =   300
         Width           =   870
      End
   End
End
Attribute VB_Name = "frmACCS132"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS132"
Private Const SCREEN_ID = gA1_FORM_SEARCH_COST_PLAN_CODE
Private Const TITLE_NAME = "สืบค้นข้อมูลค่าซ่อมโอนขายบิล"
Private Const COST_PLAN_STATUS_S = "S"
Private Const COST_PLAN_STATUS_A = "A"

Public Event UnloadForm()
Private WithEvents mFrm132_1 As frmACCS132_1
Attribute mFrm132_1.VB_VarHelpID = -1

Private Enum DTLSEQ
   C_COST_PLAN_ID = 0
   C_DOC_NO
   C_BUDGET_YEAR
   C_PERIOD_NO
   C_CREATE_DATE
   C_UPDATE_DATE
   C_TRANSFER_AMT
   C_BB_DATE
   C_COUNT
End Enum

Private Enum GRDCOL
   C_COST_PLAN_ID = 0
   C_DOC_NO
   C_BUDGET_YEAR
   C_PERIOD_NO
   C_CREATE_DATE
   C_UPDATE_DATE
   C_TRANSFER_AMT
   C_BB_DATE
   C_COUNT
End Enum

Private mbFirstLoad As Boolean

Private mBudgetYear As String
Private MainMode As Enum_ScrMode

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private bMachineDo As Boolean

Public Property Let P_BUDGET_YEAR(pVal As String)
   mBudgetYear = pVal
End Property

Public Sub SetCboBudgetYear(pBudgetYear As String)
On Error GoTo ErrHandle
bMachineDo = True
   cboBudgetYear.text = pBudgetYear
bMachineDo = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCboBudgetYear")
   Err.Raise gErrhandler.LastErrNo, "SetCboBudgetYear", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "COST_PLAN_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOC_NO", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งวดที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ส่งงานงบประมาณ", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ดึงข้อมูล", 2, jgexAlignCenter)
   
   m_TotalWidth = 11
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.Init(GRDCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
      
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(Optional ShowMsgErr As Boolean = True) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim pData() As String
   Dim i As Long
   Dim sServiceName As String
   Dim sBudgetYear As String
   Dim cls As clsPipeData
   
   Dim sStage As String
   Dim sRecieveFlag As String

   LoadData = False
   mCArray.Clear
   mCGridEX.Rebind
   
   sServiceName = "M1_LstCostPlan"
   
   If Not mBudgetYear = "" Then
      sBudgetYear = mBudgetYear
   Else
      sBudgetYear = IIf(cboBudgetYear.text = "", gUser.Default_Budget_Year, cboBudgetYear.text)
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR_FR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_STATUS_IN", "'" & COST_PLAN_STATUS_S & "', '" & COST_PLAN_STATUS_A & "'") Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , ShowMsgErr) Then GoTo BEFORE_EXIT
   
   Rowcount = Val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))

   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, DTLSEQ.C_COUNT, rcode)
   
   Call cls.SetValue(DTLSEQ.C_COST_PLAN_ID, "COST_PLAN_ID")
   Call cls.SetValue(DTLSEQ.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(DTLSEQ.C_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(DTLSEQ.C_PERIOD_NO, "PERIOD_NO")
   Call cls.SetValue(DTLSEQ.C_CREATE_DATE, "CREATE_DATETIME")
   Call cls.SetValue(DTLSEQ.C_UPDATE_DATE, "UPDATE_DATETIME")
   Call cls.SetValue(DTLSEQ.C_TRANSFER_AMT, "TRANSFER_AMT")
   Call cls.SetValue(DTLSEQ.C_BB_DATE, "BRANCH_BUDGET_DATE")

   ReDim pData(GRDCOL.C_COUNT - 1) As String
   For i = 0 To Rowcount - 1
      pData(GRDCOL.C_COST_PLAN_ID) = cls.GetValue(DTLSEQ.C_COST_PLAN_ID)
      pData(GRDCOL.C_DOC_NO) = cls.GetValue(DTLSEQ.C_DOC_NO)
      pData(GRDCOL.C_BUDGET_YEAR) = cls.GetValue(DTLSEQ.C_BUDGET_YEAR)
      pData(GRDCOL.C_PERIOD_NO) = cls.GetValue(DTLSEQ.C_PERIOD_NO)
      pData(GRDCOL.C_CREATE_DATE) = ThaiDate(cls.GetValue(DTLSEQ.C_CREATE_DATE), True)
      pData(GRDCOL.C_UPDATE_DATE) = ThaiDate(cls.GetValue(DTLSEQ.C_UPDATE_DATE), True)
      pData(GRDCOL.C_TRANSFER_AMT) = Format_Number(cls.GetValue(DTLSEQ.C_TRANSFER_AMT))
      pData(GRDCOL.C_BB_DATE) = ThaiDate(cls.GetValue(DTLSEQ.C_BB_DATE), True)
               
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False

      If cboBudgetYear.text = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, " " & "ปีงบประมาณ" & " "), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cboBudgetYear.Visible = True And cboBudgetYear.Enabled = True Then
            cboBudgetYear.SetFocus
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

Private Sub SetLocalMode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case (Mode)
      Case Initial
         cmdDetail.Enabled = False
         grdData.Enabled = False
      Case Ready
         cmdDetail.Enabled = HaveData And cBoolTag(cmdDetail.tag)
         grdData.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function InitCtrlProperty()
On Error GoTo ErrHandle
Dim TabIndex As Integer
TabIndex = 0
   
   Call SetCtrlProperty(cboBudgetYear, TabIndex)
   Call SetCtrlProperty(grdData, TabIndex)
   Call SetCtrlProperty(cmdDetail, TabIndex)
   Call SetCtrlProperty(cmdExit, TabIndex)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCtrl_TabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetCtrl_TabIndex", gErrhandler.LastErrMsg
End Function

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mFrm132_1 = New frmACCS132_1
      
   mFrm132_1.CostPlanId = mCArray(grdData.row, GRDCOL.C_COST_PLAN_ID)
   
   Call Openform_Child(mFrm132_1, frmMain.hwnd, True)
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail_Click")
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

Private Sub cboBudgetYear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If bMachineDo Then GoTo BEFORE_EXIT

   If Not LoadData(False) Then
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
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
     
   If mbFirstLoad Then
      If cboBudgetYear.Enabled Then
         cboBudgetYear.SetFocus
      End If
      mbFirstLoad = False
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
   cmdDetail.tag = "DETAIL"
   
   MainMode = Initial
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call InitCtrlProperty
   
   mbFirstLoad = True
   
   'Default Value
   If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_EXPENSE, "") Then GoTo BEFORE_EXIT
   
   cboBudgetYear.listindex = 0
      
   If LoadData(False) Then
      MainMode = Ready
      Call SetLocalMode(MainMode)
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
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

   RaiseEvent UnloadForm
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
   Set frmACCS132 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mFrm132_1_UnloadForm()
On Error GoTo ErrHandle
   If Not LoadData(False) Then GoTo BEFORE_EXIT
BEFORE_EXIT:
   If Not mFrm132_1 Is Nothing Then Set mFrm132_1 = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mFrm132_1_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
