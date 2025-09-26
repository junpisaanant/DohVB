VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS832 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาจน.6"
   ClientHeight    =   5385
   ClientLeft      =   2670
   ClientTop       =   1155
   ClientWidth     =   8385
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5385
   ScaleWidth      =   8385
   Begin VB.CheckBox ChkSelect 
      Height          =   225
      Left            =   120
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   1170
      Width           =   225
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1005
      Left            =   60
      TabIndex        =   7
      Top             =   120
      Width           =   8235
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6780
         TabIndex        =   2
         Top             =   180
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6780
         TabIndex        =   3
         Top             =   585
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   5085
         TabIndex        =   1
         Top             =   405
         Width           =   1425
         _extentx        =   2514
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   40
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS832.frx":0000
         textfont        =   "frmEMSS832.frx":002C
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   2025
         TabIndex        =   0
         Top             =   375
         Width           =   705
         _extentx        =   1244
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS832.frx":0058
         textfont        =   "frmEMSS832.frx":0084
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   645
         TabIndex        =   9
         Top             =   420
         Width           =   1350
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างถึงเลขที่บันทึก จน.5 "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3345
         TabIndex        =   8
         Top             =   450
         Width           =   1650
      End
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   5
      Top             =   4950
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7080
      TabIndex        =   6
      Top             =   4950
      Width           =   1230
   End
   Begin GridEX20.GridEX grdEX 
      Height          =   3465
      Left            =   60
      TabIndex        =   4
      Top             =   1425
      Width           =   8205
      _ExtentX        =   14473
      _ExtentY        =   6112
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   4
      Column(1)       =   "frmEMSS832.frx":00B0
      Column(2)       =   "frmEMSS832.frx":0210
      Column(3)       =   "frmEMSS832.frx":02E8
      Column(4)       =   "frmEMSS832.frx":042C
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS832.frx":055C
      FormatStyle(2)  =   "frmEMSS832.frx":06B8
      FormatStyle(3)  =   "frmEMSS832.frx":0768
      FormatStyle(4)  =   "frmEMSS832.frx":081C
      FormatStyle(5)  =   "frmEMSS832.frx":08F4
      FormatStyle(6)  =   "frmEMSS832.frx":09AC
      ImageCount      =   0
      PrinterProperties=   "frmEMSS832.frx":0A8C
   End
   Begin VB.Label lblSelect 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "เลือกทั้งหมด "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   1
      Left            =   420
      MouseIcon       =   "frmEMSS832.frx":0C64
      MousePointer    =   99  'Custom
      TabIndex        =   11
      Top             =   1170
      Width           =   900
   End
End
Attribute VB_Name = "frmEMSS832"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS832"
Private Const TITLE_NAME = "ค้นหาเลขที่บันทึกข้อความ จน.5"
Private Const SCREEN_ID = "EMSS832"

Private mORG_ID As String
Private mServiceOption As String
Private mCase As String

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mCArAction As CgrdArray

Private Const CONST_COL_COUNT = 13
Private Const CONST_SELECT = 0
Private Const CONST_BUDGET_YEAR = 1
Private Const CONST_DOC_NO = 2
Private Const CONST_DOC_DATE = 3
Private Const CONST_MAKE_CODE = 4
Private Const CONST_MAKE_NAME = 5
Private Const CONST_PART_CODE = 6
Private Const CONST_PART_NAME = 7
Private Const CONST_QUANTITY = 8
Private Const CONST_CURRENT_PRICE = 9
Private Const CONST_LAST_SALES_PRICE = 10
Private Const CONST_JN5_D_ID = 11
Private Const CONST_FLAG_HAVE_DIS = 12

Private Const ACT_CONST_COL_COUNT = 15
Private Const ACT_CONST_NO = 0
Private Const ACT_CONST_DOC_NO = 1   ' เลขที่ จ.น. 5
Private Const ACT_CONST_MAKE_CODE = 2 '   ยี่ห้อ
Private Const ACT_CONST_MAKE_NAME = 3 '   ชื่อยี่ห้อ
Private Const ACT_CONST_PART_CODE = 4 '   หมายเลขพัสดุ
Private Const ACT_CONST_PART_NAME = 5 '   ชื่อพัสดุ
Private Const ACT_CONST_QUANTITY = 6  ' จำนวน
Private Const ACT_CONST_CURRENT_PRICE = 7 '  ราคาปัจจุบัน
Private Const ACT_CONST_LAST_SALES_PRICE = 8 '  ราคาขายทอดตลาดครั้งหลังสุด
Private Const ACT_CONST_PRICE_MIN = 9 '   ประเมินราคาขั้นต่ำ
Private Const ACT_CONST_PRICE_SALES = 10 ' ราคาขาย
Private Const ACT_CONST_PART_DISPOSAL_D_ID = 11 '   Id ของ DISPOSAL_D
Private Const ACT_CONST_PART_DISPOSAL_ID = 12 '  Id ของ DISPOSAL
Private Const ACT_CONST_JN5_D_ID = 13 '  ID JN5_D_ID
Private Const ACT_CONST_MAKE_ID = 14 '  ID ยี่ห้อ

Private Const CONST_DISPOSAL_METHOD_STATUS_1 = "1"
Private mServiceName As String
Private mDisposalMethod As String
Private mblnCmdOK As Boolean

Public Property Set gArrayAction(pArray As CgrdArray)
   Set mCArAction = pArray
End Property

Public Property Set gArrayResult(pArray As CgrdArray)
   Set mCArray = pArray
End Property

Public Property Let gORG_ID(pData As String)
   mORG_ID = pData
End Property

Public Property Let gService_Option(pData As String)
   mServiceOption = pData
End Property

Public Property Let gDisposalMethod_Option(pData As String)
   mDisposalMethod = pData
End Property

Public Property Let gCase(pData As String)
   mCase = pData
End Property

Public Property Get gConfirm() As Boolean
   gConfirm = mblnCmdOK
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearTextBox
   mCArray.Clear
   mCGridEx.DataClear
   mCGridEx.Rebind
   cmdOk.enabled = False
   ChkSelect.enabled = False
   mLock.UnlockUI
   If txtYear.enabled Then txtYear.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   mblnCmdOK = False
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

ValidateData = False

If Trim$(txtYear.Text) = "" And Trim$(txtDocNo.Text) = "" Then
   Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtYear.SetFocus
   GoTo BEFORE_EXIT
End If

'If Trim$(txtYear.Text) <> "" Then
'   If Not IsNumeric(txtYear.Text) Or Len(txtYear.Text) <> 4 Or val(txtYear.Text) < 2500 Then
'        Call GetResMsg(0, GetMsg(Invalid_Data, "ประจำปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'        mLock.UnlockUI
'        txtYear.SetFocus
'        GoTo BEFORE_EXIT
'   End If
'End If
If Not Validate_Year(txtYear, False) Then
   mLock.UnlockUI
   txtYear.SetFocus
   GoTo BEFORE_EXIT
End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData_JN5(ByRef ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long, ColCount As Long
Dim sData As String
Dim pData() As String
Dim pDataReturn() As String
Dim i As Long
Dim sYear As String
Dim mLike_Doc_No As String
Dim mDoc_No As String
Dim sOut_Data As String
Dim blnFlagOverLimitRows As Boolean
Dim lngResult As Long

LoadData_JN5 = False
mCArray.Clear
mCGridEx.DataClear
sYear = Trim$(txtYear.Text)
If Trim(txtDocNo.Text) <> "" Then
   mDoc_No = ReplaceStarWithPercent(txtDocNo.Text, mLike_Doc_No)
Else
   mLike_Doc_No = "N"
End If

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", mORG_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mServiceOption) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "LIKE_DOC_NO", mLike_Doc_No) Then GoTo BEFORE_EXIT
If mDisposalMethod = "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", CONST_DISPOSAL_METHOD_STATUS_1) Then GoTo BEFORE_EXIT
Else
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", mDisposalMethod) Then GoTo BEFORE_EXIT
End If
If sYear <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
End If
If Trim$(txtDocNo.Text) <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", mDoc_No) Then GoTo BEFORE_EXIT
End If

mServiceName = "E8_SrhJN5"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   mCGridEx.Rebind
   LoadData_JN5 = True
   Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_OVER_MAX_LIMIT_ROW Then
   blnFlagOverLimitRows = True
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
Rowcount = val(sData)
ColCount = gSaSc.SASDGetValue(rcode, COL_COUNT)
ReDim pDataReturn(ColCount - 1) As String
ReDim pData(CONST_COL_COUNT - 1) As String

For i = 0 To Rowcount - 1

   Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
   pData(CONST_SELECT) = "0"
   pData(CONST_BUDGET_YEAR) = pDataReturn(0)
   pData(CONST_DOC_NO) = pDataReturn(1)
   pData(CONST_DOC_DATE) = pDataReturn(2)
   pData(CONST_MAKE_CODE) = pDataReturn(3)
   pData(CONST_MAKE_NAME) = pDataReturn(4)
   pData(CONST_PART_CODE) = pDataReturn(5)
   pData(CONST_PART_NAME) = pDataReturn(6)
   pData(CONST_QUANTITY) = Format_Number(pDataReturn(7), 0, True)
   pData(CONST_CURRENT_PRICE) = Format_Number(pDataReturn(8), 2, True)
   pData(CONST_LAST_SALES_PRICE) = Format_Number(pDataReturn(9), 2, True)
   pData(CONST_JN5_D_ID) = pDataReturn(10)
   pData(CONST_DOC_DATE) = ThaiDate(pData(CONST_DOC_DATE), True)
   pData(CONST_FLAG_HAVE_DIS) = pDataReturn(12)
   lngResult = mCArAction.FindItem(ACT_CONST_JN5_D_ID, Trim$(pData(CONST_JN5_D_ID)))
   If lngResult = 0 Then
      mCArray.Add pData
   End If
   
Next

mCGridEx.Rebind
If blnFlagOverLimitRows Then
   'Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & Rowcount & " Record]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
   Call ShowMsgOverLimitRows(gSaSc, Rowcount)
End If
LoadData_JN5 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_JN5")
   Err.Raise gErrhandler.LastErrNo, "LoadData_JN5", gErrhandler.LastErrMsg
End Function

Private Sub ChkSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If ChkSelect.value Then
   Call ListCheckBox(-1)
Else
   Call ListCheckBox(0)
End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ChkSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ListCheckBox(ByVal mCase As Integer)
On Error GoTo ErrHandle
Dim i As Long
  For i = 1 To mCArray.ItemCount
     mCArray.data(i, 0) = mCase
  Next
  
  mCGridEx.Rebind
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListCheckBox")
   Err.Raise gErrhandler.LastErrNo, "ListCheckBox", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOK_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateFillData Then GoTo BEFORE_EXIT
   If mCArray.ItemCount > 0 Then
      If Not FillData Then GoTo BEFORE_EXIT
      mblnCmdOK = True
      Unload Me
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOk_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateFillData() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim blnNotFlag As Boolean

ValidateFillData = False

blnNotFlag = False
For i = 1 To mCArray.ItemCount
   If val(mCArray.data(i, CONST_SELECT)) <> 0 Then
      blnNotFlag = True
      Exit For
   End If
Next

If Not blnNotFlag Then
   Call GetResMsg(0, GetMsg(Require_Check_InGrid, "พัสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If grdEX.enabled Then grdEX.SetFocus
   GoTo BEFORE_EXIT
End If

ValidateFillData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateFillData")
   Err.Raise gErrhandler.LastErrNo, "ValidateFillData", gErrhandler.LastErrMsg
End Function


Private Function FillData() As Boolean
On Error GoTo ErrHandle

FillData = False

If mCase = gConstCasePART Then

'   s_JN5_ID = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN5_ID))
'   s_BUDGET_YEAR = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_BUDGET_YEAR))
'   s_DOC_NO = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOC_NO))
'   s_DOC_DATE = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOC_DATE))
'   s_CREATE_USER = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CREATE_USER))
'   s_CREATE_DATETIME = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CREATE_DATETIME))
'   s_UPDATE_USER = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_UPDATE_USER))
'   s_UPDATE_DATETIME = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_UPDATE_DATETIME))

End If

FillData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Function



Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim ErrCode As Long
If Not ValidateData Then GoTo BEFORE_EXIT
If mCase = gConstCasePART Then
   If Not LoadData_JN5(ErrCode) Then Call CHECK_ENABLED_UI(Me, False, cmdExit.Name): GoTo BEFORE_EXIT
End If
If grdEX.enabled Then
   mLock.UnlockUI
   If grdEX.ItemCount > 0 Then
      grdEX.SetFocus
      grdEX.Row = 1
      cmdOk.enabled = True
      ChkSelect.enabled = True
   Else
      cmdOk.enabled = False
      ChkSelect.enabled = False
      If Trim$(txtYear.Text) <> "" Then
         txtYear.SetFocus
      ElseIf Trim$(txtDocNo.Text) <> "" Then
         txtDocNo.SetFocus
      End If
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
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

  Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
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

Call InitForm_Style(Me, True, True, True)
Call SET_UI
If mCase = gConstCasePART Then
   Call InitGridJN5
End If

Call ClearTextBox
cmdOk.enabled = False
ChkSelect.enabled = False
mblnCmdOK = False
   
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

Private Sub SET_UI()
On Error GoTo ErrHandle

Call CenterForm(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub


Private Sub InitGridJN5()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "เลือก", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บันทึกข้อความ จน.5", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "พัสดุ", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่เหลือในปัจจุบัน", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาขายทอดตลาดครั้งสุดท้าย", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN5_D_ID", 0, jgexAlignLeft, , , False)

m_TotalWidth = 15
   
Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)
Call mCGridEx.Prompt_Add(CONST_SELECT + 1)
grdEX.AllowEdit = True
mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridJN5")
   Err.Raise gErrhandler.LastErrNo, "InitGridJN5", gErrhandler.LastErrMsg
End Sub

Private Sub ClearTextBox()
On Error GoTo ErrHandle
Dim Obj As control
            
   For Each Obj In Controls
      If TypeOf Obj Is SmartTextBox Then
         Obj.Text = ""
      End If
   Next

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearTextBox")
   Err.Raise gErrhandler.LastErrNo, "ClearTextBox", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

If Not mCArray Is Nothing Then Set mCArray = Nothing
If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
If Not mLock Is Nothing Then Set mLock = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub grdEX_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call CheckGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CheckGrid()
On Error GoTo ErrHandle
  Dim i As Long
   Dim lSum As Long
   
   For i = 1 To grdEX.ItemCount
     If i = grdEX.RowIndex(grdEX.Row) Then
          If val(grdEX.value(CONST_SELECT + 1)) <> 0 Then
             lSum = lSum + 1
          End If
     Else
         If val(mCArray.data(i, CONST_SELECT)) <> 0 Then
            lSum = lSum + 1
         End If
     End If
   Next

     
   
   If lSum = grdEX.ItemCount Then
      ChkSelect.value = 1
   Else
      ChkSelect.value = 0
   End If
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckGrid")
   Err.Raise gErrhandler.LastErrNo, "CheckGrid", gErrhandler.LastErrMsg
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtDocNo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtDocNo_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtYear_GotFocus", gErrhandler.LastErrMsg
End Sub

