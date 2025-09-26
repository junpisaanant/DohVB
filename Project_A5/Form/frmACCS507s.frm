VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS507s 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   4290
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   7095
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4290
   ScaleWidth      =   7095
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdReport 
      Caption         =   "..."
      Height          =   320
      Left            =   2625
      TabIndex        =   3
      Top             =   90
      Width           =   375
   End
   Begin VB.CommandButton cmdSelece 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   2
      Top             =   3840
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ออก"
      Height          =   375
      Left            =   5640
      TabIndex        =   1
      Top             =   3840
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3315
      Left            =   90
      TabIndex        =   0
      Top             =   450
      Width           =   6885
      _ExtentX        =   12144
      _ExtentY        =   5847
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
      FormatStyle(1)  =   "frmACCS507s.frx":0000
      FormatStyle(2)  =   "frmACCS507s.frx":015C
      FormatStyle(3)  =   "frmACCS507s.frx":020C
      FormatStyle(4)  =   "frmACCS507s.frx":02C0
      FormatStyle(5)  =   "frmACCS507s.frx":0398
      FormatStyle(6)  =   "frmACCS507s.frx":0450
      FormatStyle(7)  =   "frmACCS507s.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS507s.frx":0550
   End
   Begin EMS.SmartTextBox txtReportName 
      Height          =   315
      Left            =   3045
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   90
      Width           =   3825
      _ExtentX        =   6747
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      Enabled         =   0   'False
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
   Begin EMS.SmartTextBox txtReportCode 
      Height          =   315
      Left            =   1635
      TabIndex        =   5
      Top             =   90
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   556
      Alignment       =   2
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   16777215
      MaxValue        =   9999
      MaxLength       =   7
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
   Begin VB.Label lblRepoerCode 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "อ้างอิงจากรายงาน"
      ForeColor       =   &H000000FF&
      Height          =   195
      Left            =   360
      TabIndex        =   6
      Top             =   105
      Width           =   1215
   End
End
Attribute VB_Name = "frmACCS507s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmACCS507s"
Private Const SCREEN_ID As String = "ACCS507s"
Private Const TITLE_NAME As String = "ข้อมูลรายการหลักที่ใช้ในการแสดงงบ"
Private mCancel As Boolean

Private Enum col

   FNC_BUDGET_CODE = 0
   FNC_BUDGET_NAME
   FNC_BUDGET_ID
   count
End Enum

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mBudgetYear As String
Private mReportCode As String
Private mReportName As String
Private mFncBudgetCode As String
Private mFncBudgetName As String
Private mFncBudgetId As String

Public Property Get pReportCode() As String
   pReportCode = mReportCode
End Property
Public Property Get pReportName() As String
   pReportName = mReportName
End Property

Public Property Get FNC_CODE() As String
   FNC_CODE = mFncBudgetCode
End Property
Public Property Get FNC_NAME() As String
   FNC_NAME = mFncBudgetName
End Property
Public Property Get FNC_ID() As String
   FNC_ID = mFncBudgetId
End Property

Public Property Get Cancel() As Boolean
   Cancel = mCancel
End Property
Public Property Let REP_CODE(val As String)
   mReportCode = val
End Property
Public Property Let BUDGET_YEAR(val As String)
   mBudgetYear = val
End Property
Public Property Let pReportName(sVal As String)
   mReportName = sVal
End Property
Private Sub SelectData()
On Error GoTo ErrHandle
   mCancel = False
   mFncBudgetCode = mCArray(grdData.row, col.FNC_BUDGET_CODE)
   mFncBudgetName = mCArray(grdData.row, col.FNC_BUDGET_NAME)
   mFncBudgetId = mCArray(grdData.row, col.FNC_BUDGET_ID)
   mReportCode = txtReportCode.Text
   mReportName = txtReportName.Text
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
Private Sub GetData()
On Error GoTo ErrHandle
   
   cmdSelece.Enabled = False
   If Not LoadData Then GoTo BEFORE_EXIT
   cmdSelece.Enabled = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub
Private Sub cmdReport_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If


   If Not OnCmdReportClick(txtReportCode, txtReportName) Then GoTo BEFORE_EXIT
   
   Call ClearGrid
   Call GetData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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
   Call InitForm_Style(Me)
   Call initGrid
   txtReportCode.Text = mReportCode
   txtReportName.Text = mReportName
   
   
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   mCancel = True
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

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทรายการหลัก", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทรายการหลัก", 8, jgexAlignLeft)

   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(col.count)
      
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   grdData.Columns(col.FNC_BUDGET_CODE + 1).Width = 1980
   grdData.Columns(col.FNC_BUDGET_NAME + 1).Width = 4245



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
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REPORT_CODE", txtReportCode.Text) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A5_LstFBForSum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   retCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   Rowcount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   
   
   If Not cls.Init(gSaSc, ColumnPipe, Rowcount, col.count, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(col.FNC_BUDGET_CODE, "FNC_BUDGET_CODE")
   Call cls.SetValue(col.FNC_BUDGET_ID, "FNC_BUDGET_ID")
   Call cls.SetValue(col.FNC_BUDGET_NAME, "FNC_BUDGET_NAME")

   mCArray.Clear

   For i = 0 To Rowcount - 1
      ReDim pData(col.count) As String
      pData(col.FNC_BUDGET_NAME) = cls.GetValue(col.FNC_BUDGET_NAME)
      pData(col.FNC_BUDGET_ID) = cls.GetValue(col.FNC_BUDGET_ID)
      pData(col.FNC_BUDGET_CODE) = cls.GetValue(col.FNC_BUDGET_CODE)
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

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   cmdSelece.Enabled = False
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub
Private Sub txtReportCode_Change()
On Error GoTo ErrHandle
   
   txtReportName.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReportCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReportCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Len(txtReportCode.Text) <> 7 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblRepoerCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtReportCode.Enabled Then txtReportName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call LoadDataReport(txtReportCode, txtReportName)
   Call ClearGrid
   Call GetData
   
   mLock.UnlockUI
   txtReportCode.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtReportCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
