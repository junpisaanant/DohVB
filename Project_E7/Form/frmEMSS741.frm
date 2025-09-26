VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS741 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ระบุจำนวนการจ่าย"
   ClientHeight    =   5925
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   8400
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   8400
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "รายการพัสดุ"
      Height          =   5235
      Left            =   70
      TabIndex        =   0
      Top             =   60
      Width           =   8235
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   4785
         TabIndex        =   4
         Top             =   4680
         Width           =   975
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4170
         Left            =   120
         TabIndex        =   1
         Top             =   360
         Width           =   8010
         _ExtentX        =   14129
         _ExtentY        =   7355
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HideSelection   =   2
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
         AllowEdit       =   0   'False
         BorderStyle     =   2
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS741.frx":0000
         FormatStyle(2)  =   "frmEMSS741.frx":015C
         FormatStyle(3)  =   "frmEMSS741.frx":020C
         FormatStyle(4)  =   "frmEMSS741.frx":02C0
         FormatStyle(5)  =   "frmEMSS741.frx":0398
         FormatStyle(6)  =   "frmEMSS741.frx":0450
         FormatStyle(7)  =   "frmEMSS741.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS741.frx":0550
      End
      Begin EMS.SmartTextBox txtPAY_QUANTITY 
         Height          =   315
         Left            =   3285
         TabIndex        =   3
         Top             =   4710
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   999999
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนที่จ่าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2355
         TabIndex        =   2
         Top             =   4770
         Width           =   870
      End
   End
   Begin VB.CommandButton cmdConfirm 
      Caption         =   "ยืนยัน"
      Height          =   375
      Left            =   60
      TabIndex        =   5
      Top             =   5445
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7065
      TabIndex        =   6
      Top             =   5445
      Width           =   1230
   End
End
Attribute VB_Name = "frmEMSS741"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS741"
Private Const TITLE_NAME = "ระบุจำนวนการจ่าย"
Private Const SCREEN_ID = "EMSS741"

Private Const CONST_PART_ORDER = 0
Private Const CONST_PART_CODE = 1
Private Const CONST_PART_NAME = 2
Private Const CONST_UNIT_SHORT_NAME = 3
Private Const CONST_REMAIN_QUANTITY = 4
Private Const CONST_QUANTITY = 5
Private Const CONST_PAY_REMAIN = 6 'ค้างจ่าย
Private Const CONST_PAY_QUANTITY = 7 'จำนวนที่ขอเบิก
Private Const CONST_PART_ID = 8
Private Const CONST_MAKE_ID = 9
Private Const CONST_MAKE_CODE = 10
Private Const CONST_MAKE_NAME = 11
Private Const CONST_UNIT_ID = 12
Private Const CONST_UNIT_CODE = 13
Private Const CONST_COL_COUNT = 14

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mF104_ID As String
Private mF020_ID As String
Private mORG_ID As String
Private mBUDGET_TYPE As String
Private mPAY_DATE As String
Private mblnConfirmSuccess As Boolean
Private mblnConfirmAgain As Boolean


Public Property Get IsConfirmSuccess() As Boolean
   IsConfirmSuccess = mblnConfirmSuccess
End Property

Public Property Let ConfirmAgain(pData As Boolean)
   mblnConfirmAgain = pData
End Property

Public Function Init(pF104_ID As String, pF020_ID As String, pORG_ID As String, pBUDGET_TYPE As String, pPAY_DATE As String) As Boolean
On Error GoTo ErrHandle

   mF104_ID = pF104_ID
   mF020_ID = pF020_ID
   mORG_ID = pORG_ID
   mBUDGET_TYPE = pBUDGET_TYPE
   mPAY_DATE = pPAY_DATE
   
   If Not GetPartForPay() Then
      Exit Function
   End If

   Screen.MousePointer = vbDefault
   Init = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function GetPartForPay() As Boolean
On Error GoTo ErrHandle
Dim pSASD_IN As Long
Dim pSASD_OUT As Long
Dim pRET_CODE As String
Dim blnFlagOverLimitRows As Boolean
Dim lngRowCount As Long
Dim lngColCount As Long
Dim pDataReturn() As String
Dim pData() As String
Dim i As Long

   pSASD_IN = gSASc.SASDAlloc
   If Not modUtil.SASDClear(gSASc, pSASD_IN) Then
      GoTo BEFORE_EXIT
   End If
   
   If mF104_ID <> "" Then
      If Not modUtil.SASDAddVar(gSASc, pSASD_IN, "SERVICE_OPTION", "A") Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSASc, pSASD_IN, "F104_ID", mF104_ID) Then GoTo BEFORE_EXIT
   ElseIf mF020_ID <> "" Then
      If Not modUtil.SASDAddVar(gSASc, pSASD_IN, "SERVICE_OPTION", "B") Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSASc, pSASD_IN, "F020_ID", mF020_ID) Then GoTo BEFORE_EXIT
   End If
   If Not modUtil.SASDAddVar(gSASc, pSASD_IN, "ORG_ID", mORG_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_IN, "BUDGET_TYPE", mBUDGET_TYPE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_IN, "PAY_DATE", mPAY_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSASc, "E7_GetPartForPay", pSASD_IN, pSASD_OUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, pSASD_OUT) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(SASDGetValue(gSASc, pSASD_OUT, ROW_COUNT))
   lngColCount = val(SASDGetValue(gSASc, pSASD_OUT, COL_COUNT))
   ReDim pDataReturn(lngColCount - 1)
   ReDim pData(CONST_COL_COUNT - 1)
   
   For i = 0 To lngRowCount - 1
      Call GetData_Record_Array(gSASc, pSASD_OUT, pDataReturn, i)
      pData(CONST_PART_ORDER) = pDataReturn(0)
      pData(CONST_PART_ID) = pDataReturn(1)
      pData(CONST_PART_CODE) = pDataReturn(2)
      pData(CONST_PART_NAME) = pDataReturn(3)
      pData(CONST_MAKE_ID) = pDataReturn(4)
      pData(CONST_MAKE_CODE) = pDataReturn(5)
      pData(CONST_MAKE_NAME) = pDataReturn(6)
      pData(CONST_UNIT_ID) = pDataReturn(7)
      pData(CONST_UNIT_CODE) = pDataReturn(8)
      pData(CONST_UNIT_SHORT_NAME) = pDataReturn(9)
      pData(CONST_QUANTITY) = pDataReturn(10)
      pData(CONST_REMAIN_QUANTITY) = pDataReturn(11)
      pData(CONST_PAY_QUANTITY) = pDataReturn(13)
      pData(CONST_PAY_REMAIN) = pDataReturn(13)
      mCArray.Add pData
   Next
   
   mCGridEx.Rebind
   If grdData.ItemCount > 0 Then
      grdData.row = 1
      cmdConfirm.enabled = True
   End If
   
   GetPartForPay = True

BEFORE_EXIT:
   On Error Resume Next
   If pSASD_IN <> 0 Then Call gSASc.SASDFree(pSASD_IN)
   If pSASD_OUT <> 0 Then Call gSASc.SASDFree(pSASD_OUT)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadF140")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Function E7_InsPay(p104_ID As String, pPAY_DATE As String, bCHECK_REMAIN As Boolean) As Boolean
On Error GoTo ErrHandle
Dim pSASD_IN As Long
Dim pSASD_OUT As Long
Dim lngRET_CODE As Long
Dim pPART_ID As String
Dim pQuantity As String
Dim i As Long

   pSASD_IN = gSASc.SASDAlloc
   
   If Not SASDAddVar(gSASc, pSASD_IN, "SERVICE_OPTION", "E") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_IN, "F104_ID", p104_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_IN, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_IN, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_IN, "PAY_DATE", pPAY_DATE) Then GoTo BEFORE_EXIT
   If bCHECK_REMAIN Then
      If Not SASDAddVar(gSASc, pSASD_IN, "CHECK_REMAIN", "Y") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD_IN, "CHECK_REMAIN", "N") Then GoTo BEFORE_EXIT
   End If
   
   For i = 0 To mCArray.ItemCount - 1
      pPART_ID = mCArray.data(i + 1, CONST_PART_ID)
      pQuantity = mCArray.data(i + 1, CONST_PAY_QUANTITY)
      If Not SASDAddVar_Array(gSASc, pSASD_IN, "PART_ID", pPART_ID, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_IN, "QUANTITY", pQuantity, i) Then GoTo BEFORE_EXIT
   Next
   If Not SASDAddVar(gSASc, pSASD_IN, "REC_COUNT", mCArray.ItemCount) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E7_InsPay", pSASD_IN, pSASD_OUT, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   lngRET_CODE = val(gSASc.SASDGetValue(pSASD_OUT, "RET_CODE"))
   If lngRET_CODE = RET_STOCK_NOT_ENOUGH Then
      frmEMSS752.ParentName = SCREEN_ID
      frmEMSS752.ParentForm = Me
      frmEMSS752.ConfirmApprove = True
      Load frmEMSS752
      Call frmEMSS752.Init(pSASD_OUT)
      frmEMSS752.show vbModal
      
      If mblnConfirmAgain Then
         If Not E7_InsPay(mF104_ID, mPAY_DATE, False) Then
            GoTo BEFORE_EXIT
         End If
      
         E7_InsPay = True
         
         GoTo BEFORE_EXIT
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SASDShow_Return_Get(gSASc, pSASD_OUT) Then GoTo BEFORE_EXIT
   
   E7_InsPay = True
   
BEFORE_EXIT:
   If pSASD_IN <> 0 Then Call SASDFree(gSASc, pSASD_IN)
   If pSASD_OUT <> 0 Then Call SASDFree(gSASc, pSASD_OUT)
   Exit Function
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "E7_InsPay")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
    Resume BEFORE_EXIT
End Function

Private Function E7_InsF020Pay(pF020_ID As String, pPAY_DATE As String, bCHECK_REMAIN As Boolean) As Boolean
On Error GoTo ErrHandle
Dim pSASD_IN As Long
Dim pSASD_OUT As Long
Dim lngRET_CODE As Long
Dim pPART_ID As String
Dim pQuantity As String
Dim i As Long

   pSASD_IN = gSASc.SASDAlloc
   
   If Not SASDAddVar(gSASc, pSASD_IN, "SERVICE_OPTION", "E") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_IN, "F020_ID", pF020_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_IN, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_IN, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_IN, "PAY_DATE", pPAY_DATE) Then GoTo BEFORE_EXIT
   If bCHECK_REMAIN Then
      If Not SASDAddVar(gSASc, pSASD_IN, "CHECK_REMAIN", "Y") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD_IN, "CHECK_REMAIN", "N") Then GoTo BEFORE_EXIT
   End If
   
   For i = 0 To mCArray.ItemCount - 1
      pPART_ID = mCArray.data(i + 1, CONST_PART_ID)
      pQuantity = mCArray.data(i + 1, CONST_PAY_QUANTITY)
      If Not SASDAddVar_Array(gSASc, pSASD_IN, "PART_ID", pPART_ID, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_IN, "QUANTITY", pQuantity, i) Then GoTo BEFORE_EXIT
   Next
   If Not SASDAddVar(gSASc, pSASD_IN, "REC_COUNT", mCArray.ItemCount) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E7_InsF020Pay", pSASD_IN, pSASD_OUT, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   lngRET_CODE = val(gSASc.SASDGetValue(pSASD_OUT, "RET_CODE"))
   If lngRET_CODE = RET_STOCK_NOT_ENOUGH Then
      frmEMSS752.ParentName = SCREEN_ID
      frmEMSS752.ParentForm = Me
      frmEMSS752.ConfirmApprove = True
      Load frmEMSS752
      Call frmEMSS752.Init(pSASD_OUT)
      frmEMSS752.show vbModal
      
      If mblnConfirmAgain Then
         If Not E7_InsF020Pay(mF020_ID, mPAY_DATE, False) Then
            GoTo BEFORE_EXIT
         End If
      
         E7_InsF020Pay = True
         
         GoTo BEFORE_EXIT
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SASDShow_Return_Insert(gSASc, pSASD_OUT) Then GoTo BEFORE_EXIT
   
   E7_InsF020Pay = True
   
BEFORE_EXIT:
   If pSASD_IN <> 0 Then Call SASDFree(gSASc, pSASD_IN)
   If pSASD_OUT <> 0 Then Call SASDFree(gSASc, pSASD_OUT)
   Exit Function
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "E7_InsF020Pay")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
    Resume BEFORE_EXIT
End Function





Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   
   cmdConfirm.enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set frmEMSS741 = Nothing
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_GXColumns() As GXColumn
Dim m_ColCount As Long
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่ขอเบิก", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค้างจ่าย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่จ่าย", 3, jgexAlignRight)
   m_TotalWidth = 100
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray
   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
  
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub












Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   
   Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
Dim k As Long
   k = grdData.RowIndex(grdData.row)
   If k >= 0 Then
      txtPAY_QUANTITY.Text = mCArray.data(k, CONST_PAY_QUANTITY)
      txtPAY_QUANTITY.enabled = True
      cmdUpdate.enabled = True
   Else
      txtPAY_QUANTITY.Text = ""
      txtPAY_QUANTITY.enabled = False
      cmdUpdate.enabled = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo ErrHandle
Dim lngQUANTITY As Long
Dim sPAY_QUANTITY As String
Dim lngPAY_QUANTITY As Long
Dim k As Long
   k = grdData.RowIndex(grdData.row)
   If k >= 0 Then
      lngQUANTITY = val(mCArray.data(k, CONST_QUANTITY))
      
      sPAY_QUANTITY = Trim$(txtPAY_QUANTITY.Text)
      If sPAY_QUANTITY = "" Then
         Call MsgBox(GetMsg(Missing_Data, lblData.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         txtPAY_QUANTITY.SetFocus
         GoTo BEFORE_EXIT
      End If
      lngPAY_QUANTITY = val(sPAY_QUANTITY)
      If lngPAY_QUANTITY > lngQUANTITY Then
         Call MsgBox(GetMsg(Invalid_Data, lblData.Caption, " (ค่าต้องน้อยกว่าหรือเท่ากับ " & lngQUANTITY & ")"), vbExclamation, MSG_TITLE_EXCLAMATION)
         txtPAY_QUANTITY.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      mCArray.data(k, CONST_PAY_QUANTITY) = lngPAY_QUANTITY
      Call mCGridEx.RefreshRowIndex(k)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox("ยืนยันการจ่าย หรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   mblnConfirmAgain = False
   If mF104_ID <> "" Then
      If Not E7_InsPay(mF104_ID, mPAY_DATE, True) Then
         GoTo BEFORE_EXIT
      End If
   
   ElseIf mF020_ID <> "" Then
      If Not E7_InsF020Pay(mF020_ID, mPAY_DATE, True) Then
         GoTo BEFORE_EXIT
      End If
      
   Else
      GoTo BEFORE_EXIT
   End If
   
   mblnConfirmSuccess = True
   Me.Hide
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfirm_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

