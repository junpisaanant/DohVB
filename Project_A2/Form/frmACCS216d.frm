VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS216d 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   4425
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   7095
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4425
   ScaleWidth      =   7095
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSelece 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   2
      Top             =   3960
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ออก"
      Height          =   375
      Left            =   5640
      TabIndex        =   1
      Top             =   3960
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3765
      Left            =   90
      TabIndex        =   0
      Top             =   90
      Width           =   6885
      _ExtentX        =   12144
      _ExtentY        =   6641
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
      FormatStyle(1)  =   "frmACCS216d.frx":0000
      FormatStyle(2)  =   "frmACCS216d.frx":015C
      FormatStyle(3)  =   "frmACCS216d.frx":020C
      FormatStyle(4)  =   "frmACCS216d.frx":02C0
      FormatStyle(5)  =   "frmACCS216d.frx":0398
      FormatStyle(6)  =   "frmACCS216d.frx":0450
      FormatStyle(7)  =   "frmACCS216d.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS216d.frx":0550
   End
End
Attribute VB_Name = "frmACCS216d"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME As String = "frmACCS216d"
Private Const SCREEN_ID As String = "ACCS216d"
Private Const TITLE_NAME As String = "ข้อมูลประเภทรายรับที่ขอถอนคืน"
Private mCancel As Boolean

Private Enum COL
   seq = 0
   DOC_NAME
   DOC_TYPE
   REF_DOC_TYPE
   count
End Enum

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mDocTypeCode As String
Private mDocTypeName As String
Private mRefDocType As String
Private mRevenueTypeId As String

Public Property Get Cancel() As Boolean
Cancel = mCancel
End Property

Public Property Get pRevenueTypeId() As String
   pRevenueTypeId = mRevenueTypeId
End Property

Public Property Get pRefDocType() As String
   pRefDocType = mRefDocType
End Property

Public Property Get pDocTypeName() As String
   pDocTypeName = mDocTypeName
End Property

Public Property Get pDocTypeCode() As String
   pDocTypeCode = mDocTypeCode
End Property

Private Sub SelectData()
On Error GoTo ErrHandle
   mCancel = False
   mDocTypeCode = mCArray(grdData.Row, COL.DOC_TYPE)
   mDocTypeName = mCArray(grdData.Row, COL.DOC_NAME)
   mRefDocType = mCArray(grdData.Row, COL.REF_DOC_TYPE)
   If val(mCArray(grdData.Row, COL.seq)) > 1 Then
      mRevenueTypeId = val(mCArray(grdData.Row, COL.seq)) + 1
   Else
      mRevenueTypeId = mCArray(grdData.Row, COL.seq)
   End If
   If mDocTypeCode = "6" Then mRevenueTypeId = "14"
   Me.Hide
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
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

   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call InitForm_Style(Me)
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   mCancel = True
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
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรายงาน", 8, jgexAlignLeft)

   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.count)
      
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   grdData.Columns(COL.seq + 1).Width = 1470
   grdData.Columns(COL.DOC_NAME + 1).Width = 5115

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim pData() As String
LoadData = False
   
   ReDim pData(COL.count) As String
   
   cmdSelece.Enabled = False
   i = 1
   pData(COL.seq) = i
   pData(COL.DOC_NAME) = "ค่าเช่าเครื่องจักรกล"
   pData(COL.DOC_TYPE) = "1"
   pData(COL.REF_DOC_TYPE) = ""
   mCArray.Add pData
   i = i + 1
   
   pData(COL.seq) = i
   pData(COL.DOC_NAME) = "ค่าขายทอดตลาดเครื่องจักรกล"
   pData(COL.DOC_TYPE) = "2"
   pData(COL.REF_DOC_TYPE) = "EQ"
   mCArray.Add pData
   i = i + 1
   
   pData(COL.seq) = i
   pData(COL.DOC_NAME) = "ค่าขายทอดตลาดพัสดุชำรุด"
   pData(COL.DOC_TYPE) = "2"
   pData(COL.REF_DOC_TYPE) = "PT"
   mCArray.Add pData
   i = i + 1
   
   pData(COL.seq) = i
   pData(COL.DOC_NAME) = "ค่าอุบัติเหตุ (ชดใช้ค่าเสียหาย)"
   pData(COL.DOC_TYPE) = "5"
   pData(COL.REF_DOC_TYPE) = "AT"
   mCArray.Add pData
   i = i + 1
   
   pData(COL.seq) = i
   pData(COL.DOC_NAME) = "ค่าปรับผิดสัญญา"
   pData(COL.DOC_TYPE) = "5"
   pData(COL.REF_DOC_TYPE) = "AT"
   mCArray.Add pData
   i = i + 1
   
   pData(COL.seq) = i
   pData(COL.DOC_NAME) = "รายรับอื่นๆ"
   pData(COL.DOC_TYPE) = "5"
   pData(COL.REF_DOC_TYPE) = "AT"
   mCArray.Add pData
   i = i + 1
   
'   pData(COL.seq) = i
'   pData(COL.DOC_NAME) = "เงินประกันสัญญาขายทอดตลาดเครื่องจักรกลที่ยึดได้"
'   pData(COL.DOC_TYPE) = "3"
'   pData(COL.REF_DOC_TYPE) = "CB"
'   mCArray.Add pData
'   i = i + 1
'
'   pData(COL.seq) = i
'   pData(COL.DOC_NAME) = "เงินประกันสัญญาขายทอดตลาดพัสดุชำรุดที่ยึดได้"
'   pData(COL.DOC_TYPE) = "3"
'   pData(COL.REF_DOC_TYPE) = "CB"
'   mCArray.Add pData
'   i = i + 1
'
'   pData(COL.seq) = i
'   pData(COL.DOC_NAME) = "เงินประกันสัญญาอื่นๆที่ยึดได้"
'   pData(COL.DOC_TYPE) = "3"
'   pData(COL.REF_DOC_TYPE) = "CB"
'   mCArray.Add pData
'   i = i + 1
   
   pData(COL.seq) = i
   pData(COL.DOC_NAME) = "เงินประกันสัญญาที่ยึดได้"
   pData(COL.DOC_TYPE) = "3"
   pData(COL.REF_DOC_TYPE) = "CB"
   mCArray.Add pData
   i = i + 1

   pData(COL.seq) = i
   pData(COL.DOC_NAME) = "เงินประกันตัวลูกจ้างที่ยึดได้"
   pData(COL.DOC_TYPE) = "4"
   pData(COL.REF_DOC_TYPE) = "EB"
   mCArray.Add pData
   i = i + 1
   
   pData(COL.seq) = i
   pData(COL.DOC_NAME) = "ดอกเบี้ยเงินฝากธนาคาร"
   pData(COL.DOC_TYPE) = "6"
   pData(COL.REF_DOC_TYPE) = "DI"
   mCArray.Add pData
   i = i + 1
     
   
   mCGridEx.Rebind
   LoadData = True
   cmdSelece.Enabled = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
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


