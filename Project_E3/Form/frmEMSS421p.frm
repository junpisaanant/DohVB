VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS421p 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลใบเบิกอะไหล่เข้าโรงงาน"
   ClientHeight    =   4740
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9630
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4740
   ScaleWidth      =   9630
   StartUpPosition =   2  'CenterScreen
   Begin EMS.SmartTextBox txtUseExpense 
      Height          =   315
      Left            =   6480
      TabIndex        =   1
      Top             =   1890
      Width           =   1905
      _ExtentX        =   3360
      _ExtentY        =   556
      Alignment       =   1
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   16777215
      InputStyle      =   2
      MaxLength       =   16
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
   Begin VB.CommandButton btnEdit 
      Caption         =   "แก้ไข"
      Height          =   300
      Left            =   8460
      TabIndex        =   2
      Top             =   1890
      Width           =   1095
   End
   Begin VB.CommandButton btnSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   90
      TabIndex        =   4
      Top             =   4350
      Width           =   1100
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   8460
      TabIndex        =   5
      Top             =   4350
      Width           =   1095
   End
   Begin GridEX20.GridEX grdData_Header 
      Height          =   1725
      Left            =   60
      TabIndex        =   0
      Top             =   90
      Width           =   9495
      _ExtentX        =   16748
      _ExtentY        =   3043
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp7        =   0
      ColumnsCount    =   5
      Column(1)       =   "frmEMSS421p.frx":0000
      Column(2)       =   "frmEMSS421p.frx":012C
      Column(3)       =   "frmEMSS421p.frx":0234
      Column(4)       =   "frmEMSS421p.frx":033C
      Column(5)       =   "frmEMSS421p.frx":044C
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS421p.frx":0558
      FormatStyle(2)  =   "frmEMSS421p.frx":06B4
      FormatStyle(3)  =   "frmEMSS421p.frx":0764
      FormatStyle(4)  =   "frmEMSS421p.frx":0818
      FormatStyle(5)  =   "frmEMSS421p.frx":08F0
      FormatStyle(6)  =   "frmEMSS421p.frx":09A8
      ImageCount      =   0
      PrinterProperties=   "frmEMSS421p.frx":0A88
   End
   Begin GridEX20.GridEX grdData_Detail 
      Height          =   1995
      Left            =   60
      TabIndex        =   3
      Top             =   2280
      Width           =   9495
      _ExtentX        =   16748
      _ExtentY        =   3519
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   5
      Column(1)       =   "frmEMSS421p.frx":0C60
      Column(2)       =   "frmEMSS421p.frx":0D8C
      Column(3)       =   "frmEMSS421p.frx":0E94
      Column(4)       =   "frmEMSS421p.frx":0F9C
      Column(5)       =   "frmEMSS421p.frx":10AC
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS421p.frx":11B8
      FormatStyle(2)  =   "frmEMSS421p.frx":1314
      FormatStyle(3)  =   "frmEMSS421p.frx":13C4
      FormatStyle(4)  =   "frmEMSS421p.frx":1478
      FormatStyle(5)  =   "frmEMSS421p.frx":1550
      FormatStyle(6)  =   "frmEMSS421p.frx":1608
      ImageCount      =   0
      PrinterProperties=   "frmEMSS421p.frx":16E8
   End
   Begin VB.Label lblUseExpense 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Caption         =   "จำนวนเงินที่ใช้"
      Height          =   285
      Left            =   4650
      TabIndex        =   6
      Top             =   1920
      Width           =   1755
   End
End
Attribute VB_Name = "frmEMSS421p"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private dataColl As Collection

Private formEditMode As Boolean

Private mCArray As CGrdArray
Private mCArrayD As CGrdArray

Private mCGridEx As CGridEX
Private mCGridExD As CGridEX

Private Const TITLE_NAME As String = "ข้อมูลใบเบิกอะไหล่เข้าโรงงาน"
Private Const MODULE_NAME As String = "frmEMSS421p"
Private Const SCREEN_ID = "EMSS421p"
Private mLock As clsLockUI

Private mRepairReqID As String

' Header Column Name
Private Const REPAIR_REQ_ID As String = "REPAIR_REQ_ID"
Private Const COL_COUNT As String = "COL_COUNT"
Private Const ROW_COUNT As String = "ROW_COUNT"
Private Const PART_REQ_ID As String = "PART_REQ_ID"
Private Const DOC_DATE As String = "DOC_DATE"
Private Const DOC_NO As String = "DOC_NO"
Private Const SUM_EXPENSE As String = "SUM_EXPENSE"
Private Const REMAIN_EXPENSE As String = "REMAIN_EXPENSE"
Private Const USE_EXPENSE As String = "USE_EXPENSE"

' Detail Column Name
Private Const COL_DTL_COUNT As String = "COL_DTL_COUNT"
Private Const ROW_DTL_COUNT As String = "ROW_DTL_COUNT"
Private Const PART_ID As String = "PART_ID"
Private Const PART_CODE As String = "PART_CODE"
Private Const PART_NAME As String = "PART_NAME"
Private Const UNIT_ID As String = "UNIT_ID"
Private Const UNIT_CODE As String = "UNIT_CODE"
Private Const UNIT_SHORT_NAME As String = "UNIT_SHORT_NAME"
Private Const Quantity As String = "QUANTITY"
Private Const UNIT_PRICE As String = "UNIT_PRICE"
Private Const PRICE As String = "PRICE"

Private Enum ColHeader
    CH_PART_REQ_ID = 0
    CH_DOC_DATE
    CH_DOC_NO
    CH_SUM_EXPENSE
    CH_REMAIN_EXPENSE
    CH_USE_EXPENSE
    CH_COUNT
End Enum

Private Enum ColDetail
    CD_PART_ID = 0
    CD_PART_CODE
    CD_PART_NAME
    CD_UNIT_ID
    CD_UNIT_CODE
    CD_UNIT_SHORT_NAME
    CD_QUANTITY
    CD_UNIT_PRICE
    CD_PRICE
    CD_COUNT
End Enum

Public Property Let sRepairReqID(val As String)
   mRepairReqID = val
End Property

Public Property Let FormEdit(ByVal val As Boolean)
   formEditMode = val
End Property

Public Property Set DataCollection(ByVal val As Collection)
   Set dataColl = val
End Property

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"

   Call InitForm_Style(Me, True, True, True)
   Call CenterForm(Me)
   Set mCGridEx = New CGridEX
   Set mCGridExD = New CGridEX
   Set mCArray = New CGrdArray
   Set mCArrayD = New CGrdArray
   Call InitGridHeader
   Call InitGridDetail
   Call LoadGrdHeader
   Call GrdDataHeaderChange
   Call SetUI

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

Private Sub SetUI()
On Error GoTo ErrHandle

   Dim blnEnableUI As Boolean
   Dim blnShowUI As Boolean
   
   blnEnableUI = False
   blnShowUI = False
   
   If dataColl.count > 0 Then blnEnableUI = True
   If formEditMode Then blnShowUI = True
   
   txtUseExpense.Enabled = blnEnableUI
   btnEdit.Enabled = blnEnableUI
   btnSave.Enabled = blnEnableUI
   
   txtUseExpense.Visible = blnShowUI
   btnEdit.Visible = blnShowUI
   btnSave.Visible = blnShowUI
   lblUseExpense.Visible = blnShowUI
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub LoadGrdHeader()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim pData(CH_COUNT) As String
   Dim data As clsRepairReqPartStock
   mCArray.Clear
   
   For i = 1 To dataColl.count
        Set data = dataColl.Item(i)
        pData(CH_PART_REQ_ID) = data.PartReqID
        pData(CH_DOC_DATE) = ThaiDate(data.DocDate)
        pData(CH_DOC_NO) = data.DocNo
        pData(CH_SUM_EXPENSE) = Format_Number(data.SumExpense)
        pData(CH_REMAIN_EXPENSE) = Format_Number(data.RemainExpense)
        pData(CH_USE_EXPENSE) = Format_Number(data.UseExpense)
        If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
        End If
   Next
   
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadGrdHeader")
   err.Raise gErrhandler.LastErrNo, "LoadGrdHeader", gErrhandler.LastErrMsg
End Sub

Private Sub GrdDataHeaderChange()
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim j As Long
   Dim pData(CD_COUNT) As String
   Dim data As clsRepairReqPartStock
   
   mCArrayD.Clear
   mCGridExD.Rebind
   
   If grdData_Header.row > 0 Then
        Set data = dataColl.Item(grdData_Header.row)
        
        For i = 1 To data.DetailCArray.ItemCount
            For j = 0 To CD_COUNT - 1
                If j >= CD_QUANTITY Then
                    pData(j) = Format_Number(data.DetailCArray.data(i, j))
                Else
                    pData(j) = data.DetailCArray.data(i, j)
                End If
            Next
            If Not mCArrayD.Add(pData) Then
                GoTo BEFORE_EXIT
            End If
        Next
        
        txtUseExpense.Text = Format_Number(data.UseExpense)
        mCGridExD.Rebind
   End If
   
   
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GrdDataHeaderChange")
   err.Raise gErrhandler.LastErrNo, "GrdDataHeaderChange", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridHeader()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData_Header, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-04", 12, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-04", 25, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินรวม", 21, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่เหลือ", 21, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ใช้", 21, jgexAlignRight)
   
   m_TotalWidth = 100

   Call CrateGrid(grdData_Header, m_GXColumns, m_TotalWidth, 315)
   Call mCArray.init(CH_COUNT)
   Call mCGridEx.InitObject(grdData_Header, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGridHeader")
   err.Raise gErrhandler.LastErrNo, "initGridHeader", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridDetail()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData_Detail, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 18, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 18, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 10, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 19, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 20, jgexAlignRight)

   m_TotalWidth = 100

   Call CrateGrid(grdData_Detail, m_GXColumns, m_TotalWidth, 300)
   Call mCArrayD.init(CD_COUNT)
   Call mCGridExD.InitObject(grdData_Detail, mCArrayD, , False)

   mCGridExD.AutoSortColumn = False
   mCGridExD.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGridDetail")
   err.Raise gErrhandler.LastErrNo, "initGridDetail", gErrhandler.LastErrMsg
End Sub

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
   
   Dim serviceName As String
   Dim retMsg As String
   
   Dim i As Long
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
     
   Dim data As clsRepairReqPartStock
    
   Dim repairReqID As String
   Dim recCount As String
   Dim PartReqID As String
   Dim UseExpense As String
    
   InsertData = False
   
   serviceName = "E4_InsRepairReqPartStock"
   
   repairReqID = mRepairReqID
   recCount = CStr(dataColl.count)
   
   For i = 1 To dataColl.count
        Set data = dataColl.Item(i)
        PartReqID = PartReqID & data.PartReqID & "|"
        UseExpense = UseExpense & data.UseExpense & "|"
   Next
   
   sIn = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, sIn) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, sIn, "REPAIR_REQ_ID", repairReqID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, sIn, "REC_COUNT", recCount) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, sIn, "PART_REQ_ID", PartReqID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, sIn, "USE_EXPENSE", UseExpense) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, serviceName, sIn, sOut) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSASc, sOut, retCode, retMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   InsertData = True
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Sub grdData_Header_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
        
   Call GrdDataHeaderChange
        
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

Private Function Validate() As Boolean
On Error GoTo ErrHandle
   Validate = False
   
   If grdData_Header.ItemCount = 0 Then GoTo BEFORE_EXIT
   If grdData_Header.row = 0 Then GoTo BEFORE_EXIT
   If Trim(txtUseExpense.Text) = "" Or Len(Trim(txtUseExpense.Text)) = 0 Then
        MsgBox GetMsg(Missing_Data, "จำนวนเงินที่ใช้"), vbExclamation, MSG_TITLE_EXCLAMATION
        If txtUseExpense.Enabled Then txtUseExpense.SetFocus
   End If
   
   Validate = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function

Private Function EditRow() As Boolean
On Error GoTo ErrHandle
   
   Dim data As clsRepairReqPartStock
   Dim headerRow As Integer
   Dim remExp As String
   Dim useExp As String
   
   EditRow = False
   
   headerRow = grdData_Header.row
   
   useExp = UnFormat_Number(txtUseExpense.Text)
   Set data = dataColl.Item(headerRow)
   
   If CompareDouble(val(UnFormat_Number(useExp)), (val(UnFormat_Number(data.RemainExpense)) + val(UnFormat_Number(data.UseExpense))), GREATER) Then
        MsgBox GetMsg(Invalid_Higher, "จำนวนเงินที่ใช้", "จำนวนเงินที่เหลืออยู่"), vbExclamation, MSG_TITLE_EXCLAMATION
        If txtUseExpense.Enabled Then txtUseExpense.SetFocus
        GoTo BEFORE_EXIT
   End If
   
   remExp = CStr((val(UnFormat_Number(data.RemainExpense)) + val(UnFormat_Number(data.UseExpense))) - val(UnFormat_Number(useExp)))
   
   data.RemainExpense = remExp
   data.UseExpense = useExp
   
   'dataColl.Item(headerRow) = data
   
   EditRow = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function

Private Sub btnEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
        
   If Not Validate Then GoTo BEFORE_EXIT
   If Not EditRow Then GoTo BEFORE_EXIT
   Dim headerRow As Integer
   headerRow = grdData_Header.row
   Call LoadGrdHeader
   grdData_Header.row = headerRow
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
        
   If Not InsertData Then GoTo BEFORE_EXIT
        
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call Unload(Me)
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnClose_Click()
   Call Unload(Me)
End Sub
