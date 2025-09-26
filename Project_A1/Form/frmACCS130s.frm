VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS130s 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ข้อมูลวงเงินงบประมาณประจำปี [ACCS130s]"
   ClientHeight    =   6165
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10080
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6165
   ScaleWidth      =   10080
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6285
      Left            =   30
      TabIndex        =   0
      Top             =   -90
      Width           =   10035
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   120
         TabIndex        =   5
         Top             =   5790
         Width           =   1215
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   8565
         TabIndex        =   4
         Top             =   5790
         Width           =   1335
      End
      Begin VB.ComboBox cboSort 
         Height          =   315
         ItemData        =   "frmACCS130s.frx":0000
         Left            =   1020
         List            =   "frmACCS130s.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   240
         Width           =   2565
      End
      Begin GridEX20.GridEX grdData 
         Height          =   5055
         Left            =   120
         TabIndex        =   2
         Top             =   630
         Width           =   9780
         _ExtentX        =   17251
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
         FormatStyle(1)  =   "frmACCS130s.frx":0004
         FormatStyle(2)  =   "frmACCS130s.frx":0160
         FormatStyle(3)  =   "frmACCS130s.frx":0210
         FormatStyle(4)  =   "frmACCS130s.frx":02C4
         FormatStyle(5)  =   "frmACCS130s.frx":039C
         FormatStyle(6)  =   "frmACCS130s.frx":0454
         FormatStyle(7)  =   "frmACCS130s.frx":0534
         ImageCount      =   0
         PrinterProperties=   "frmACCS130s.frx":0554
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เรียงข้อมูล "
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   90
         TabIndex        =   3
         Top             =   285
         Width           =   825
      End
   End
End
Attribute VB_Name = "frmACCS130s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS130s"
Private Const SCREEN_ID = "ACCS130s"
Private Const TITLE_NAME = "ข้อมูลวงเงินงบประมาณประจำปี (หน้าสืบค้น)"
Private mLock As clsLockUI

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private m_cancel As Boolean
Private m_BUDGET_YEAR As String
Private m_RECEIVE_NO As String

Private Enum COL
   C_BUDGET_YEAR = 0
   C_RECEIVE_NAME
   C_TOTAL_AMT
   C_APPROVE_DATE
   C_DOC_NO
   C_DOC_DATE
   C_RECEIVE_NO
   C_COUNT
End Enum

Public Property Get P_SELECT_CANCEL() As Boolean
   P_SELECT_CANCEL = m_cancel
End Property

Public Property Get P_BUDGET_YEAR() As String
   P_BUDGET_YEAR = m_BUDGET_YEAR
End Property

Public Property Get P_RECEIVE_NO() As String
   P_RECEIVE_NO = m_RECEIVE_NO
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

   m_cancel = True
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
   m_BUDGET_YEAR = mCArray(grdData.row, COL.C_BUDGET_YEAR)
   m_RECEIVE_NO = mCArray(grdData.row, COL.C_RECEIVE_NO)
   m_cancel = False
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
   Call mLock.init(Me)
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
   m_cancel = True
   
   Call LoadData
   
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งบประมาณ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วงเงินงบประมาณที่ได้รับอนุมัติ", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ได้รับอนุมัติ", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อนุมัติประมาณการรายจ่ายเลขที่", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลงวันที่", 2, jgexAlignCenter)
   m_TotalWidth = 16
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(COL.C_COUNT)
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
   Dim sSERVICE_OPTION As String
   Dim cls As clsPipeData

   LoadData = False

   mCArray.Clear
   
   If cboSort.listindex = 0 Then
      sSERVICE_OPTION = "A"
   Else
      sSERVICE_OPTION = "B"
   End If

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sSERVICE_OPTION) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_LstYearlyBudget", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, Rowcount, COL.C_COUNT, rcode)
   
   Call cls.SetValue(COL.C_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL.C_TOTAL_AMT, "TOTAL_AMT")
   Call cls.SetValue(COL.C_APPROVE_DATE, "APPROVE_DATE")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_RECEIVE_NO, "RECEIVE_NO")
   
   For i = 0 To Rowcount - 1
      pData(COL.C_BUDGET_YEAR) = cls.GetValue(COL.C_BUDGET_YEAR)
      pData(COL.C_TOTAL_AMT) = Format_Money(cls.GetValue(COL.C_TOTAL_AMT))
      pData(COL.C_APPROVE_DATE) = ThaiDate(cls.GetValue(COL.C_APPROVE_DATE))
      pData(COL.C_DOC_NO) = cls.GetValue(COL.C_DOC_NO)
      pData(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_DATE))
      pData(COL.C_RECEIVE_NO) = cls.GetValue(COL.C_RECEIVE_NO)
      
      If pData(COL.C_RECEIVE_NO) = "0" Then
         pData(COL.C_RECEIVE_NAME) = "ประจำปี"
      Else
         pData(COL.C_RECEIVE_NAME) = "เพิ่มเติมครั้งที่ " & pData(COL.C_RECEIVE_NO)
      End If
                 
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


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS130s = Nothing
   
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

   
   If Not grdData.Rowcount > 0 Then GoTo BEFORE_EXIT
   m_BUDGET_YEAR = mCArray(grdData.row, COL.C_BUDGET_YEAR)
   m_RECEIVE_NO = mCArray(grdData.row, COL.C_RECEIVE_NO)
   m_cancel = False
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
