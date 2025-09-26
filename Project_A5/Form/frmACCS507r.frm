VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS507r 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   3540
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   7095
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3540
   ScaleWidth      =   7095
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSelece 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   2
      Top             =   3090
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ออก"
      Height          =   375
      Left            =   5640
      TabIndex        =   1
      Top             =   3090
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   2895
      Left            =   90
      TabIndex        =   0
      Top             =   90
      Width           =   6885
      _ExtentX        =   12144
      _ExtentY        =   5106
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      TabKeyBehavior  =   1
      HeaderStyle     =   2
      MethodHoldFields=   -1  'True
      SelectionStyle  =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ItemCount       =   1
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmACCS507r.frx":0000
      FormatStyle(2)  =   "frmACCS507r.frx":015C
      FormatStyle(3)  =   "frmACCS507r.frx":020C
      FormatStyle(4)  =   "frmACCS507r.frx":02C0
      FormatStyle(5)  =   "frmACCS507r.frx":0398
      FormatStyle(6)  =   "frmACCS507r.frx":0450
      FormatStyle(7)  =   "frmACCS507r.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS507r.frx":0550
   End
End
Attribute VB_Name = "frmACCS507r"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmACCS507r"
Private Const SCREEN_ID As String = "ACCS507r"
Private Const TITLE_NAME As String = "ข้อมูลประเภทรายงาน"
Private mCancel As Boolean

Private Enum COL
   REPORT_CODE = 0
   REPORT_NAME
   PRINT_FORMAT_CODE
   count
End Enum

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mReportCode As String
Private mReportname As String
Private mPrintFormat As String

Public Property Get Cancel() As Boolean
Cancel = mCancel
End Property

Public Property Get REP_CODE() As String
REP_CODE = mReportCode
End Property
Public Property Get REP_NAME() As String
REP_NAME = mReportname
End Property
Public Property Get PRINT_FORMAT() As String
PRINT_FORMAT = mPrintFormat
End Property
Private Sub SelectData()
On Error GoTo ErrHandle
   mCancel = False
   mReportCode = mCArray(grdData.row, COL.REPORT_CODE)
   mReportname = mCArray(grdData.row, COL.REPORT_NAME)
   mPrintFormat = mCArray(grdData.row, COL.PRINT_FORMAT_CODE)
   
   Me.Hide
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancel_Click()
   Me.Hide
End Sub

Private Sub cmdSelece_Click()
On Error GoTo ErrHandle
   Call SelectData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelece_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.Init(Me)

   If Not mLock.lockUI Then
      Exit Sub
   End If

   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   mCancel = True

   Call InitForm_Style(Me, blnSetGrid:=True)
   Call initGrid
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

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสรายงาน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรายงาน", 8, jgexAlignLeft)

   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.count)
      
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   grdData.Columns(COL.REPORT_CODE + 1).Width = 1470
   grdData.Columns(COL.REPORT_NAME + 1).Width = 5115



   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Function LoadData(Optional retCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim pData() As String
Dim cls As clsPipeData
LoadData = False
   cmdSelece.Enabled = False
  pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A5_LstFinancialReport", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   retCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   Rowcount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   
   
   If Not cls.Init(gSaSc, ColumnPipe, Rowcount, COL.count, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.REPORT_CODE, "REPORT_CODE")
   Call cls.SetValue(COL.REPORT_NAME, "REPORT_NAME")
   Call cls.SetValue(COL.PRINT_FORMAT_CODE, "PRINT_FORMAT")

   mCArray.Clear

   For i = 0 To Rowcount - 1
      ReDim pData(COL.count) As String
      pData(COL.REPORT_CODE) = cls.GetValue(COL.REPORT_CODE)
      pData(COL.REPORT_NAME) = cls.GetValue(COL.REPORT_NAME)
      pData(COL.PRINT_FORMAT_CODE) = cls.GetValue(COL.PRINT_FORMAT_CODE)
      mCArray.Add pData
   Next i
   mCGridEX.Rebind
   LoadData = True
   cmdSelece.Enabled = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   
   Call SelectData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   
   If KeyCode <> 13 Then GoTo BEFORE_EXIT
      
   Call SelectData
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


