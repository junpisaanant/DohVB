VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS211_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "เลขที่ใบแจ้งหนี้ [frmACCS207_1]"
   ClientHeight    =   5820
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10335
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5820
   ScaleWidth      =   10335
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   8970
      TabIndex        =   8
      Top             =   5400
      Width           =   1335
   End
   Begin VB.CommandButton cmdConfirm 
      Caption         =   "ยืนยัน"
      Height          =   375
      Left            =   30
      TabIndex        =   7
      Top             =   5400
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   5355
      Left            =   30
      TabIndex        =   9
      Top             =   0
      Width           =   10275
      Begin VB.CommandButton cmdToLeft 
         Caption         =   "<"
         Enabled         =   0   'False
         Height          =   375
         Left            =   4800
         TabIndex        =   5
         Top             =   3900
         Width           =   705
      End
      Begin VB.CommandButton cmdToLeftAll 
         Caption         =   "<<"
         Enabled         =   0   'False
         Height          =   375
         Left            =   4800
         TabIndex        =   4
         Top             =   3450
         Width           =   705
      End
      Begin VB.CommandButton cmdToRight 
         Caption         =   ">"
         Height          =   375
         Left            =   4800
         TabIndex        =   3
         Top             =   2370
         Width           =   705
      End
      Begin VB.CommandButton cmdToRightAll 
         Caption         =   ">>"
         Height          =   375
         Left            =   4800
         TabIndex        =   2
         Top             =   1950
         Width           =   705
      End
      Begin EMS.SmartTextBox txtDocNO 
         Height          =   315
         Left            =   2940
         TabIndex        =   0
         Top             =   240
         Width           =   2655
         _extentx        =   4683
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   16777215
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmACCS211_1.frx":0000
         textfont        =   "frmACCS211_1.frx":002C
      End
      Begin GridEX20.GridEX grdData_Left 
         Height          =   4005
         Left            =   90
         TabIndex        =   1
         Top             =   1140
         Width           =   4605
         _ExtentX        =   8123
         _ExtentY        =   7064
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HideSelection   =   2
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         ContScroll      =   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS211_1.frx":0058
         FormatStyle(2)  =   "frmACCS211_1.frx":01B4
         FormatStyle(3)  =   "frmACCS211_1.frx":0264
         FormatStyle(4)  =   "frmACCS211_1.frx":0318
         FormatStyle(5)  =   "frmACCS211_1.frx":03F0
         FormatStyle(6)  =   "frmACCS211_1.frx":04A8
         FormatStyle(7)  =   "frmACCS211_1.frx":0588
         ImageCount      =   0
         PrinterProperties=   "frmACCS211_1.frx":05A8
      End
      Begin GridEX20.GridEX grdData_Right 
         Height          =   4005
         Left            =   5580
         TabIndex        =   6
         Top             =   1140
         Width           =   4575
         _ExtentX        =   8070
         _ExtentY        =   7064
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
         FormatStyle(1)  =   "frmACCS211_1.frx":0780
         FormatStyle(2)  =   "frmACCS211_1.frx":08DC
         FormatStyle(3)  =   "frmACCS211_1.frx":098C
         FormatStyle(4)  =   "frmACCS211_1.frx":0A40
         FormatStyle(5)  =   "frmACCS211_1.frx":0B18
         FormatStyle(6)  =   "frmACCS211_1.frx":0BD0
         FormatStyle(7)  =   "frmACCS211_1.frx":0CB0
         ImageCount      =   0
         PrinterProperties=   "frmACCS211_1.frx":0CD0
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เอกสารในการจัดทำใบแจ้งเตือน"
         Height          =   195
         Left            =   6772
         TabIndex        =   12
         Top             =   840
         Width           =   2250
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เอกสารการแจ้งหนี้ / เพิ่มหนี้ค่าเช่า"
         Height          =   195
         Left            =   135
         TabIndex        =   11
         Top             =   810
         Width           =   4470
      End
      Begin VB.Label lblNo 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ค้นหาเลขที่ใบแจ้งหนี้ / เพิ่มหนี้ค่าเช่า"
         Height          =   195
         Left            =   240
         TabIndex        =   10
         Top             =   300
         Width           =   2595
      End
   End
End
Attribute VB_Name = "frmACCS211_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit



Private Const TITLE_NAME As String = "เลขที่ใบแจ้งหนี้ / เพิ่มหนี้ค่าเช่า"
Private Const MODULE_NAME As String = "frmACCS211_1"

Private Const SCREEN_ID As String = "ACCS211_1"

Private Enum COL
   seq
   RENT_YEAR_MONTH
   REF_DOC_NO
   doc_no
   doc_date
   DUE_DATE
   inv_amt
   SEND_AMT
   W_REMAIN_AMT
   C_REMAIN_AMT
   V_REMAIN_AMT
   O_REMAIN_AMT
   S_REMAIN_AMT
   VAT_REMAIN_AMT
   TOT_REMAIN_AMT
   REF_DOC_TYPE
   REF_DOC_ID
   count
   
End Enum

Private mLock As ClsLockUI
Private mCancel As Boolean
Private mLoadComplete As Boolean
Private mRenterID As String
Private mBudgetYear As String
Private mRentOrgId As String

Private moldCGridArray As CgrdArray
Private mCGridEx_left As CGridEX
Private mcArray_left As CgrdArray
Private mCGridEx_right As CGridEX
Private mCArray_right As CgrdArray

Public Property Get pLoadComplete() As Boolean
   pLoadComplete = mLoadComplete
End Property

Public Property Get pRightArray() As CgrdArray
   Set pRightArray = mCArray_right
End Property

Public Property Set pOldCGridArray(val As CgrdArray)
   Set moldCGridArray = val
End Property
Public Property Let pBudgetYear(val As String)
   mBudgetYear = val
End Property
Public Property Let pRenterId(val As String)
   mRenterID = val
End Property

Public Property Let pRentOrgId(val As String)
   mRentOrgId = val
End Property

Public Property Get pCancel() As Boolean
  pCancel = mCancel
End Property



Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount_1 As Long
Dim m_GXColumns_1() As GXColumn
Dim m_ColCount_2 As Long
Dim m_GXColumns_2() As GXColumn
Dim m_TotalWidth As Long

Set mCGridEx_left = New CGridEX
Set mcArray_left = New CgrdArray
Set mCGridEx_right = New CGridEX
Set mCArray_right = New CgrdArray

   Call Grid_Init_Default(grdData_Left, True, True, True)

   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "ลำดับที่", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "ค่าเช่าประจำเดือน/ปี", 4, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "เลขที่ใบแจ้งหนี้", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "เลขที่หนังสือ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "วันที่หนังสือ", 2, jgexAlignCenter)
      
   m_TotalWidth = 6
   Call CrateGrid(grdData_Left, m_GXColumns_1, m_TotalWidth, 300)
   
   Call mcArray_left.Init(COL.count)
   Call mCGridEx_left.InitObject(grdData_Left, mcArray_left, , False)

   Call Grid_Init_Default(grdData_Right, True, True, True)
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "ลำดับที่", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "ค่าเช่าประจำเดือน/ปี", 4, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "เลขที่ใบแจ้งหนี้", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "เลขที่หนังสือ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "วันที่หนังสือ", 2, jgexAlignCenter)
      
   m_TotalWidth = 6
   Call CrateGrid(grdData_Right, m_GXColumns_2, m_TotalWidth, 300)
   
   Call mCArray_right.Init(COL.count)
   Call mCGridEx_right.InitObject(grdData_Right, mCArray_right, , False)
   
   mCGridEx_left.AutoSortColumn = False
   mCGridEx_left.NotColumnResize = True
   
   mCGridEx_right.AutoSortColumn = False
   mCGridEx_right.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdConfirm_Click()
On Error GoTo ErrHandle
   
   mCancel = False
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfirm_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

     Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdToLeft_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ToLeft(grdData_Right.row)
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToLeft_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdToLeftAll_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   
   Call ToLeft(1, mCArray_right.ItemCount)
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToLeftAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdToRight_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call ToRight(grdData_Left.row)
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToRight_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdToRightAll_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ToRight(1, mcArray_left.ItemCount)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToRightAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCGridEx_left = New CGridEX
   Set mcArray_left = New CgrdArray
   Set mCGridEx_right = New CGridEX
   Set mCArray_right = New CgrdArray
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Me.tag = MODULE_NAME

   Call InitForm_Style(Me, True, True)
   Call CenterForm(Me)
   Call initGrid
   Call FillOld
   mCancel = True
   mLoadComplete = A2_LstArrearsInvDn
   Call OnMoveData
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

Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sSendRentId As String
Dim count As Long

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_ID", mRentOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_ID", mRenterID) Then GoTo BEFORE_EXIT
   count = 0
   
   For i = 0 To moldCGridArray.ItemCount - 1
      If Not SASDAddVar_Array(gSaSc, pSASD, "REF_DOC_TYPE", moldCGridArray(i + 1, COL.REF_DOC_TYPE), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "REF_DOC_ID", moldCGridArray(i + 1, COL.REF_DOC_ID), count) Then GoTo BEFORE_EXIT
      count = count + 1
   Next i
   
   If Not SASDAddVar(gSaSc, pSASD, "REC_COUNT", count) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT_P", count) Then GoTo BEFORE_EXIT
   
   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Function FillOld() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim j As Long
   Dim pData() As String
   For i = 1 To moldCGridArray.ItemCount
      ReDim pData(0 To COL.count) As String
      For j = 0 To COL.count - 1
         pData(j) = moldCGridArray(i, j)
      Next j
      mCArray_right.Add pData
   Next i
   mCGridEx_right.Rebind
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillOld")
   err.Raise gErrhandler.LastErrNo, "FillOld", gErrhandler.LastErrMsg
End Function


Private Function A2_LstArrearsInvDn() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim pData() As String
   
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_LstArrearsInvDn", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   mcArray_left.Clear
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, rcode)
   Call cls.SetValue(COL.REF_DOC_TYPE, "REF_DOC_TYPE")
   Call cls.SetValue(COL.REF_DOC_ID, "REF_DOC_ID")
   Call cls.SetValue(COL.REF_DOC_NO, "REF_DOC_NO")
   Call cls.SetValue(COL.doc_no, "DOC_NO")
   Call cls.SetValue(COL.doc_date, "DOC_DATE")
   Call cls.SetValue(COL.DUE_DATE, "DUE_DATE")
   Call cls.SetValue(COL.inv_amt, "INV_AMT")
   Call cls.SetValue(COL.SEND_AMT, "SEND_AMT")
   Call cls.SetValue(COL.TOT_REMAIN_AMT, "TOT_REMAIN_AMT")
   Call cls.SetValue(COL.W_REMAIN_AMT, "W_REMAIN_AMT")
   Call cls.SetValue(COL.C_REMAIN_AMT, "C_REMAIN_AMT")
   Call cls.SetValue(COL.V_REMAIN_AMT, "V_REMAIN_AMT")
   Call cls.SetValue(COL.O_REMAIN_AMT, "O_REMAIN_AMT")
   Call cls.SetValue(COL.S_REMAIN_AMT, "S_REMAIN_AMT")
   Call cls.SetValue(COL.VAT_REMAIN_AMT, "VAT_REMAIN_AMT")
   Call cls.SetValue(COL.RENT_YEAR_MONTH, "RENT_YEAR_MONTH")
   
   For i = 0 To RowCount - 1
      ReDim pData(0 To COL.count) As String
      pData(COL.REF_DOC_TYPE) = cls.GetValue(COL.REF_DOC_TYPE)
      pData(COL.REF_DOC_ID) = cls.GetValue(COL.REF_DOC_ID)
      pData(COL.REF_DOC_NO) = cls.GetValue(COL.REF_DOC_NO)
      pData(COL.doc_no) = cls.GetValue(COL.doc_no)
      pData(COL.doc_date) = ThaiDate(cls.GetValue(COL.doc_date))
      pData(COL.DUE_DATE) = ThaiDate(cls.GetValue(COL.DUE_DATE))
      pData(COL.inv_amt) = Format_Money(cls.GetValue(COL.inv_amt))
      pData(COL.SEND_AMT) = Format_Money(cls.GetValue(COL.SEND_AMT))
      pData(COL.TOT_REMAIN_AMT) = Format_Money(cls.GetValue(COL.TOT_REMAIN_AMT))
      pData(COL.W_REMAIN_AMT) = Format_Money(cls.GetValue(COL.W_REMAIN_AMT))
      pData(COL.C_REMAIN_AMT) = Format_Money(cls.GetValue(COL.C_REMAIN_AMT))
      pData(COL.V_REMAIN_AMT) = Format_Money(cls.GetValue(COL.V_REMAIN_AMT))
      pData(COL.O_REMAIN_AMT) = Format_Money(cls.GetValue(COL.O_REMAIN_AMT))
      pData(COL.S_REMAIN_AMT) = Format_Money(cls.GetValue(COL.S_REMAIN_AMT))
      pData(COL.VAT_REMAIN_AMT) = Format_Money(cls.GetValue(COL.VAT_REMAIN_AMT))
      pData(COL.RENT_YEAR_MONTH) = cls.GetValue(COL.RENT_YEAR_MONTH)
      mcArray_left.Add pData
   Next i
   
   A2_LstArrearsInvDn = True
BEFORE_EXIT:
   mCGridEx_left.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstArrearsInvDn")
   err.Raise gErrhandler.LastErrNo, "A2_LstArrearsInvDn", gErrhandler.LastErrMsg
End Function

Private Sub ToRight(row As Long, Optional RowCount As Long = 1)
On Error GoTo ErrHandle
   
   If row <= 0 Then GoTo BEFORE_EXIT
   Call MoveData(mcArray_left, mCArray_right, row, RowCount)
   mCGridEx_left.Rebind
   mCGridEx_right.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ToRight")
   err.Raise gErrhandler.LastErrNo, "ToRight", gErrhandler.LastErrMsg
End Sub

Private Sub ToLeft(row As Long, Optional RowCount As Long = 1)
On Error GoTo ErrHandle

   Call MoveData(mCArray_right, mcArray_left, row, RowCount)
   mCGridEx_left.Rebind
   mCGridEx_right.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ToLeft")
   err.Raise gErrhandler.LastErrNo, "ToLeft", gErrhandler.LastErrMsg
End Sub

Private Sub MoveData(marrayFr As CgrdArray, marrayTo As CgrdArray, row As Long, Optional rowMove As Long = 1)
On Error GoTo ErrHandle
   
   Dim pData() As String
   Dim j As Long
   Dim i As Long
   If row = 0 Then GoTo BEFORE_EXIT
   For i = row To row + rowMove - 1
      ReDim pData(0 To COL.count) As String
      For j = 0 To COL.count - 1
         pData(j) = marrayFr(i, j)
      Next j
      marrayTo.Add pData
      
   Next i
   
   For i = row To row + rowMove - 1
      marrayFr.Remove row
   Next i
   
   Call OnMoveData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MoveData")
   err.Raise gErrhandler.LastErrNo, "MoveData", gErrhandler.LastErrMsg
End Sub

Private Sub OnMoveData()
On Error GoTo ErrHandle
   
   
   cmdToRight.Enabled = mcArray_left.ItemCount > 0
   cmdToRightAll.Enabled = mcArray_left.ItemCount > 0
   
   cmdToLeft.Enabled = mCArray_right.ItemCount > 0
   cmdToLeftAll.Enabled = mCArray_right.ItemCount > 0
   cmdConfirm.Enabled = mCArray_right.ItemCount > 0
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnMoveData")
   err.Raise gErrhandler.LastErrNo, "OnMoveData", gErrhandler.LastErrMsg
End Sub



Private Sub FindData()
On Error GoTo ErrHandle
Dim i As Long
Dim docNo As String

   docNo = Trim$(txtDocNO.Text)
   
   For i = 1 To mcArray_left.ItemCount
      
      If InStr(1, mcArray_left(i, COL.REF_DOC_NO), docNo) > 0 Then
         mLock.UnlockUI
         grdData_Left.row = i
         grdData_Left.SetFocus
         GoTo BEFORE_EXIT
      End If
      
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FindData")
   err.Raise gErrhandler.LastErrNo, "FindData", gErrhandler.LastErrMsg
End Sub



Private Sub txtDocNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   Call FindData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNO_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
