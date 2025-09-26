VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS135s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "สืบค้นแผนการใช้จ่ายเงิน [ACCS135s]"
   ClientHeight    =   5985
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7260
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5985
   ScaleWidth      =   7260
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6105
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   7275
      Begin VB.ComboBox cboSort 
         Height          =   315
         Left            =   1020
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   210
         Width           =   2685
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   5775
         TabIndex        =   2
         Top             =   5580
         Width           =   1335
      End
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   150
         TabIndex        =   1
         Top             =   5580
         Width           =   1215
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4815
         Left            =   150
         TabIndex        =   4
         Top             =   660
         Width           =   6960
         _ExtentX        =   12277
         _ExtentY        =   8493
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
         FormatStyle(1)  =   "frmACCS135s.frx":0000
         FormatStyle(2)  =   "frmACCS135s.frx":015C
         FormatStyle(3)  =   "frmACCS135s.frx":020C
         FormatStyle(4)  =   "frmACCS135s.frx":02C0
         FormatStyle(5)  =   "frmACCS135s.frx":0398
         FormatStyle(6)  =   "frmACCS135s.frx":0450
         FormatStyle(7)  =   "frmACCS135s.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS135s.frx":0550
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เรียงข้อมูล "
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   150
         TabIndex        =   5
         Top             =   255
         Width           =   765
      End
   End
End
Attribute VB_Name = "frmACCS135s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS135s"
Private Const SCREEN_ID = "ACCS135s"
Private Const TITLE_NAME = "สืบค้นแผนการใช้จ่ายเงิน (หน้าสืบค้น)"

Private Const PLAN_TYPE = "E"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private m_Cancel As Boolean
Private m_YEARLY_PLAN_ID As String
Private m_BUDGET_YEAR As String

Private Enum COL
   C_BUDGET_YEAR = 0
   C_TOTAL_AMT
   C_YEARLY_PLAN_ID
   C_COUNT
End Enum

Public Property Get P_SELECT_CANCEL() As Boolean
   P_SELECT_CANCEL = m_Cancel
End Property

Public Property Get P_YEARLY_PLAN_ID() As String
   P_YEARLY_PLAN_ID = m_YEARLY_PLAN_ID
End Property

Public Property Get P_BUDGET_YEAR() As String
   P_BUDGET_YEAR = m_BUDGET_YEAR
End Property

Private Sub cboSort_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cboSort_Click")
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

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   If Not grdData.Rowcount > 0 Then GoTo BEFORE_EXIT
   m_YEARLY_PLAN_ID = mCArray(grdData.row, COL.C_YEARLY_PLAN_ID)
   m_BUDGET_YEAR = mCArray(grdData.row, COL.C_BUDGET_YEAR)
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

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
  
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
   
   Me.tag = SCREEN_ID

   Call InitForm_Style(Me, True, True)
   Call initGrid
   
   cboSort.Clear
   cboSort.AddItem "เรียงจากมากไปน้อย"
   cboSort.AddItem "เรียงจากน้อยไปมาก"
   
   cboSort.listindex = 0
   m_Cancel = True

   If Not LoadData Then
      cmdSelect.Enabled = False
   Else
      cmdSelect.Enabled = True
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 5, jgexAlignRight)
   m_TotalWidth = 9
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(COL.C_COUNT)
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
   Dim Rowcount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim sORDER_BY As String
   Dim cls As clsPipeData

   LoadData = False

   mCArray.Clear
   
   If cboSort.listindex = 0 Then
      sORDER_BY = "A"
   Else
      sORDER_BY = "B"
   End If

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "PLAN_TYPE", PLAN_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_BY", sORDER_BY) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_SrhYearlyPlan", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, rcode)
   
   Call cls.SetValue(COL.C_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL.C_TOTAL_AMT, "TOTAL_AMT")
   Call cls.SetValue(COL.C_YEARLY_PLAN_ID, "YEARLY_PLAN_ID")
   
   For i = 0 To Rowcount - 1
      pData(COL.C_BUDGET_YEAR) = cls.GetValue(COL.C_BUDGET_YEAR)
      pData(COL.C_TOTAL_AMT) = Format_Number(cls.GetValue(COL.C_TOTAL_AMT))
      pData(COL.C_YEARLY_PLAN_ID) = cls.GetValue(COL.C_YEARLY_PLAN_ID)
                 
      mCArray.Add pData
   Next i
   
   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   
   If Not grdData.Rowcount > 0 Then GoTo BEFORE_EXIT
   m_YEARLY_PLAN_ID = mCArray(grdData.row, COL.C_YEARLY_PLAN_ID)
   m_BUDGET_YEAR = mCArray(grdData.row, COL.C_BUDGET_YEAR)
   m_Cancel = False
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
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
   Set frmACCS135s = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

