VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS133c 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลเงินงบประมาณคงเหลือของแต่ละประเภทงบ"
   ClientHeight    =   4005
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5460
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4005
   ScaleWidth      =   5460
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   345
      Left            =   4088
      TabIndex        =   0
      Top             =   3630
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3585
      Left            =   38
      TabIndex        =   1
      Top             =   0
      Width           =   5385
      _ExtentX        =   9499
      _ExtentY        =   6324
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
      FormatStyle(1)  =   "frmACCS133c.frx":0000
      FormatStyle(2)  =   "frmACCS133c.frx":015C
      FormatStyle(3)  =   "frmACCS133c.frx":020C
      FormatStyle(4)  =   "frmACCS133c.frx":02C0
      FormatStyle(5)  =   "frmACCS133c.frx":0398
      FormatStyle(6)  =   "frmACCS133c.frx":0450
      FormatStyle(7)  =   "frmACCS133c.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS133c.frx":0550
   End
End
Attribute VB_Name = "frmACCS133c"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI

Private Const MODULE_NAME = "frmACCS133c"
Private Const SCREEN_ID = "ACCS133c"
Private Const TITLE_NAME = "ข้อมูลเงินงบประมาณคงเหลือ"

Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private mBudgetYear As String
Private mTotalAmt As String

Private Enum COL
   C_BUDGET_TYPE_DESC = 0
   C_AVAILABLE_AMT
   C_COUNT
End Enum

'##################################################################
'#                                                                #
'#                        PROPERTIES ZONE                         #
'#                                                                #
'##################################################################

Public Property Let P_BUDGET_YEAR(BUDGET_YEAR As String)
   mBudgetYear = BUDGET_YEAR
End Property


'##################################################################
'#                                                                #
'#                         FUNCTION ZONE                          #
'#                                                                #
'##################################################################

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Dim i As String

Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทงบ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินคงเหลือ", 2, jgexAlignRight)

   m_TotalWidth = 15
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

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
   Dim cls As clsPipeData

   LoadData = False

   mCArray.Clear

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_LstBalanceBudgetYear", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))

   Set cls = New clsPipeData
   If Not cls.init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If

   Call cls.SetValue(COL.C_BUDGET_TYPE_DESC, "BUDGET_TYPE_NAME")
   Call cls.SetValue(COL.C_AVAILABLE_AMT, "AVAILABLE_AMT")

   For i = 1 To Rowcount
      pData(COL.C_BUDGET_TYPE_DESC) = cls.GetValue(COL.C_BUDGET_TYPE_DESC)
      pData(COL.C_AVAILABLE_AMT) = Format_Money(cls.GetValue(COL.C_AVAILABLE_AMT))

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

'##################################################################
'#                                                                #
'#                        BUTTON EVENT ZONE                       #
'#                                                                #
'##################################################################

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call DoExit

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################
'#                                                                #
'#                       CONTROL EVEN ZONE                        #
'#                                                                #
'##################################################################

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   
   If Not mLock.LockUI Then Exit Sub

   Call InitForm_Style(Me, True, True)
   Call initGrid

   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)

   If Not LoadData Then
      mLock.UnlockUI
      GoTo BEFORE_EXIT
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

