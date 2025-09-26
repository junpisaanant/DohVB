VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS134s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลการคำนวณต้นทุนผลผลิตและจัดทำประมาณการรายจ่าย [frmACCS134s]"
   ClientHeight    =   6270
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10035
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6270
   ScaleWidth      =   10035
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6285
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9975
      Begin VB.ComboBox cboArrange 
         Height          =   315
         Left            =   1020
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   240
         Width           =   1785
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   8535
         TabIndex        =   2
         Top             =   5790
         Width           =   1335
      End
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   120
         TabIndex        =   1
         Top             =   5790
         Width           =   1215
      End
      Begin GridEX20.GridEX grdData 
         Height          =   5055
         Left            =   120
         TabIndex        =   4
         Top             =   630
         Width           =   9750
         _ExtentX        =   17198
         _ExtentY        =   8916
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
         FormatStyle(1)  =   "frmACCS134s.frx":0000
         FormatStyle(2)  =   "frmACCS134s.frx":015C
         FormatStyle(3)  =   "frmACCS134s.frx":020C
         FormatStyle(4)  =   "frmACCS134s.frx":02C0
         FormatStyle(5)  =   "frmACCS134s.frx":0398
         FormatStyle(6)  =   "frmACCS134s.frx":0450
         FormatStyle(7)  =   "frmACCS134s.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS134s.frx":0550
      End
      Begin VB.Label lblArrange 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เรียงข้อมูล "
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   90
         TabIndex        =   5
         Top             =   285
         Width           =   825
      End
   End
End
Attribute VB_Name = "frmACCS134s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS134s"
Private Const SCREEN_ID = "ACCS134s"
Private Const TITLE_NAME = "ข้อมูล คำนวณต้นทุนผลผลิตและจัดทำประมาณการรายจ่าย"
Private Const Arge_ASC = 0
Private Const Arge_DSC = 1
Private Const Option_ASC = "A"
Private Const Option_DSC = "B"

Private Enum COL
   C_BUDGET_YEAR = 0
   C_EST_DESC
   C_EST_INCOME
   C_EST_PER_EXP
   C_EST_OPR_EXP
   C_EST_INV_EXP
   C_EST_OTH_INV_EXP
   C_EST_OTH_EXP
   C_ESTIMATE_ID
   C_ESTIMATE_NO
   C_YEARLY_FLAG
   C_COUNT
End Enum

Private gBudgetYear As String
Private gLetBudgetYear As String
Private gEstimateID As String

Private iMode As Enum_ScrMode

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private m_Cancel As Boolean
Dim blnEOF As Boolean

Public Property Get P_ESTIMATE_ID() As String
   P_ESTIMATE_ID = gEstimateID
End Property

Public Property Let L_BUDGET_YEAR(pBudget_year As String)
      gLetBudgetYear = pBudget_year
End Property

Public Property Get P_BUDGET_YEAR() As String
       P_BUDGET_YEAR = gBudgetYear
End Property

Public Property Get SelectCancel() As Boolean
      SelectCancel = m_Cancel
End Property


Private Sub cboArrange_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call LoadData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboArrange_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   m_Cancel = True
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

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   gEstimateID = mCArray(grdData.row, COL.C_ESTIMATE_ID)
   gBudgetYear = mCArray(grdData.row, COL.C_BUDGET_YEAR)
   m_Cancel = False
   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   Select Case ScrMode
      Case initial
         grdData.Enabled = False
         cmdSelect.Enabled = False
      Case Ready
         grdData.Enabled = True
         cmdSelect.Enabled = True
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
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
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)

   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call LoadComboData
   
   m_Cancel = True
   
   iMode = initial
   Call SetLocalMode(iMode)
   
   If Not LoadData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetLocalMode(iMode)
   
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 8, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งบประมาณ", 10, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประมาณการรายได้", 16, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประมาณการฯ งบบุคลากร", 16, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประมาณการฯ งบดำเนินงาน", 16, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประมาณการฯ งบลงทุน", 16, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประมาณการฯ งบลงทุนอื่น", 16, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประมาณการฯ งบรายจ่ายอื่น", 16, jgexAlignRight)
   m_TotalWidth = 100
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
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
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
Dim sEstimateNo As String
Dim sYearlyFlag As String
   LoadData = False
   mCArray.Clear
   mCGridEX.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If cboArrange.listindex = Arge_ASC Then
      If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", Option_ASC) Then GoTo BEFORE_EXIT
   ElseIf cboArrange.listindex = Arge_DSC Then
      If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", Option_DSC) Then GoTo BEFORE_EXIT
   End If
   If gLetBudgetYear <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", gLetBudgetYear) Then GoTo BEFORE_EXIT
   End If
   If Not modUtil.CallService(gSaSc, "A1_LstEstimate", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
  
   RowCount = Val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, RowCount, COL.C_COUNT, rcode)
   Call cls.SetValue(COL.C_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL.C_EST_INCOME, "EST_INCOME")
   Call cls.SetValue(COL.C_EST_PER_EXP, "EST_PER_EXP")
   Call cls.SetValue(COL.C_EST_OPR_EXP, "EST_OPR_EXP")
   Call cls.SetValue(COL.C_EST_INV_EXP, "EST_INV_EXP")
   Call cls.SetValue(COL.C_EST_OTH_INV_EXP, "EST_OTH_INV_EXP")
   Call cls.SetValue(COL.C_EST_OTH_EXP, "EST_OTH_EXP")
   Call cls.SetValue(COL.C_ESTIMATE_ID, "ESTIMATE_ID")
   Call cls.SetValue(COL.C_ESTIMATE_NO, "ESTIMATE_NO")
   Call cls.SetValue(COL.C_YEARLY_FLAG, "YEARLY_FLAG")
   mCArray.Clear
   ReDim pData(COL.C_COUNT) As String
   For i = 0 To RowCount - 1

      pData(COL.C_BUDGET_YEAR) = cls.GetValue(COL.C_BUDGET_YEAR)
      sYearlyFlag = cls.GetValue(COL.C_YEARLY_FLAG)
      sEstimateNo = cls.GetValue(COL.C_ESTIMATE_NO)
      pData(COL.C_EST_DESC) = IIf(sYearlyFlag = "Y", "ประจำปี", "ระหว่างปีครั้งที่ " & sEstimateNo)
      pData(COL.C_EST_INCOME) = Format_Money(cls.GetValue(COL.C_EST_INCOME))
      pData(COL.C_EST_PER_EXP) = Format_Money(cls.GetValue(COL.C_EST_PER_EXP))
      pData(COL.C_EST_OPR_EXP) = Format_Money(cls.GetValue(COL.C_EST_OPR_EXP))
      pData(COL.C_EST_INV_EXP) = Format_Money(cls.GetValue(COL.C_EST_INV_EXP))
      pData(COL.C_EST_OTH_INV_EXP) = Format_Money(cls.GetValue(COL.C_EST_OTH_INV_EXP))
      pData(COL.C_EST_OTH_EXP) = Format_Money(cls.GetValue(COL.C_EST_OTH_EXP))
      pData(COL.C_ESTIMATE_ID) = cls.GetValue(COL.C_ESTIMATE_ID)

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

Private Sub LoadComboData()
On Error GoTo ErrHandle
   Call cboArrange.AddItem("จากน้อยไปมาก", Arge_ASC)
   Call cboArrange.AddItem("จากมากไปน้อย", Arge_DSC)
   cboArrange.listindex = Arge_ASC
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboData")
   Err.Raise gErrhandler.LastErrNo, "LoadComboData", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS134s = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   gEstimateID = mCArray(grdData.row, COL.C_ESTIMATE_ID)
   gBudgetYear = mCArray(grdData.row, COL.C_BUDGET_YEAR)
   m_Cancel = False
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
