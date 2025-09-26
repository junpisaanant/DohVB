VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS730 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเลขที่ประกาศ"
   ClientHeight    =   5340
   ClientLeft      =   3390
   ClientTop       =   2355
   ClientWidth     =   8385
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5340
   ScaleWidth      =   8385
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1155
      Left            =   60
      TabIndex        =   7
      Top             =   120
      Width           =   8235
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6720
         TabIndex        =   2
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6720
         TabIndex        =   3
         Top             =   645
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   4920
         TabIndex        =   1
         Top             =   435
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   40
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   2025
         TabIndex        =   0
         Top             =   450
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   4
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   585
         TabIndex        =   9
         Top             =   495
         Width           =   1350
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ประกาศ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3855
         TabIndex        =   8
         Top             =   480
         Width           =   975
      End
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   5
      Top             =   4860
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7080
      TabIndex        =   6
      Top             =   4860
      Width           =   1230
   End
   Begin GridEX20.GridEX grdEX 
      Height          =   3465
      Left            =   60
      TabIndex        =   4
      Top             =   1335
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
      ColumnsCount    =   3
      Column(1)       =   "frmEMSS730.frx":0000
      Column(2)       =   "frmEMSS730.frx":0148
      Column(3)       =   "frmEMSS730.frx":0274
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS730.frx":03A8
      FormatStyle(2)  =   "frmEMSS730.frx":0504
      FormatStyle(3)  =   "frmEMSS730.frx":05B4
      FormatStyle(4)  =   "frmEMSS730.frx":0668
      FormatStyle(5)  =   "frmEMSS730.frx":0740
      FormatStyle(6)  =   "frmEMSS730.frx":07F8
      ImageCount      =   0
      PrinterProperties=   "frmEMSS730.frx":08D8
   End
End
Attribute VB_Name = "frmEMSS730"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS730"
Private Const TITLE_NAME = "ค้นหาเลขที่ประกาศ"
Private Const SCREEN_ID = "EMSS730"

Private mLike_Doc_No As String
Private mDOC_NO As String
Private mDisPosalMethodID As String
Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mCase As String  '  เฉพาะ case ที่เป็น พัสดุ

Private Const CONST_COL_COUNT = 12
Private Const CONST_BUDGET_YEAR = 0
Private Const CONST_DOC_NO = 1
Private Const CONST_DOC_DATE = 2
Private Const CONST_P126_DOC_NO = 3
Private Const CONST_P126_DOC_DATE = 4
Private Const CONST_DISPOSAL_DATE = 5
Private Const CONST_CREATE_USER = 6
Private Const CONST_CREATE_DATETIME = 7
Private Const CONST_UPDATE_USER = 8
Private Const CONST_UPDATE_DATETIME = 9
Private Const CONST_DISPOSAL_ID = 10
Private Const CONST_PART_P126_ID = 11

Private mServiceName As String
Private mblnCmdOK As Boolean

Private s_BUDGET_YEAR As String
Private s_DOC_NO As String
Private s_DOC_DATE As String
Private s_DISPOSAL_ID As String
Private s_CREATE_USER As String
Private s_CREATE_DATETIME As String
Private s_UPDATE_USER As String
Private s_UPDATE_DATETIME As String
Private s_PART_P126_ID As String

Public Property Let gCase(pData As String)
   mCase = pData
End Property

Public Property Let gDISPOSAL_METHOD_ID(pData As String)
   mDisPosalMethodID = pData
End Property

Public Property Get gUPDATE_DATETIME() As String
   gUPDATE_DATETIME = s_UPDATE_DATETIME
End Property

Public Property Get gUPDATE_USER() As String
   gUPDATE_USER = s_UPDATE_USER
End Property

Public Property Get gCREATE_DATETIME() As String
   gCREATE_DATETIME = s_CREATE_DATETIME
End Property

Public Property Get gCREATE_USER() As String
   gCREATE_USER = s_CREATE_USER
End Property

Public Property Get gBUDGET_YEAR() As String
   gBUDGET_YEAR = s_BUDGET_YEAR
End Property

Public Property Get gDOC_NO() As String
   gDOC_NO = s_DOC_NO
End Property

Public Property Get gDOC_DATE() As String
   gDOC_DATE = s_DOC_DATE
End Property

Public Property Get gDISPOSAL_ID() As String
   gDISPOSAL_ID = s_DISPOSAL_ID
End Property

Public Property Get gPART_P126_ID() As String
   gPART_P126_ID = s_PART_P126_ID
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
cmdOk.Enabled = False
mLock.UnlockUI
txtYear.SetFocus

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

If Trim(txtDocNo.Text) <> "" Then
   mDOC_NO = ReplaceStarWithPercent(txtDocNo.Text, mLike_Doc_No)
Else
   mLike_Doc_No = "N"
End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData_Part(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long, colCount As Long
   Dim sData As String, sColCount As String
   Dim pData() As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim cls As clsPipeData

   Dim i As Long
   Dim sYear As String
   LoadData_Part = False
   mCArray.Clear
   sYear = Trim$(txtYear.Text)
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DISPOSAL_METHOD_ID", mDisPosalMethodID) Then GoTo BEFORE_EXIT
   
   If sYear <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", Trim$(txtDocNo.Text)) Then GoTo BEFORE_EXIT
   
   mServiceName = "E7_SrhPartDisposalAct"
    If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then
      GoTo BEFORE_EXIT
    End If
   
   If Not SASDShow_Return_List(gSASc, rcode, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK And lngRetCode <> RET_OVER_MAX_LIMIT_ROW Then
      GoTo BEFORE_EXIT
   End If
   
   sData = gSASc.SASDGetValue(rcode, row_count)
   Rowcount = val(sData)
   sColCount = gSASc.SASDGetValue(rcode, COL_COUNT)
   colCount = val(sColCount)
   
   ReDim pData(CONST_COL_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      
      If Not .Init(gSASc, ColumnPipe, Rowcount, CONST_COL_COUNT, rcode) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_BUDGET_YEAR, "BUDGET_YEAR")
      Call .SetValue(CONST_DOC_NO, "DOC_NO")
      Call .SetValue(CONST_DOC_DATE, "DOC_DATE")
      Call .SetValue(CONST_P126_DOC_NO, "P126_DOC_NO")
      Call .SetValue(CONST_P126_DOC_DATE, "P126_DOC_DATE")
      Call .SetValue(CONST_DISPOSAL_DATE, "DISPOSAL_DATE")
      Call .SetValue(CONST_CREATE_USER, "CREATE_USER")
      Call .SetValue(CONST_CREATE_DATETIME, "CREATE_DATETIME")
      Call .SetValue(CONST_UPDATE_USER, "UPDATE_USER")
      Call .SetValue(CONST_UPDATE_DATETIME, "UPDATE_DATETIME")
      Call .SetValue(CONST_DISPOSAL_ID, "PART_DISPOSAL_ID")
      Call .SetValue(CONST_PART_P126_ID, "PART_P126_ID")
      
      For i = 0 To Rowcount - 1
         
         pData(CONST_BUDGET_YEAR) = .GetValue(CONST_BUDGET_YEAR)
         pData(CONST_DOC_NO) = .GetValue(CONST_DOC_NO)
         pData(CONST_DOC_DATE) = ThaiDate(.GetValue(CONST_DOC_DATE))
         pData(CONST_P126_DOC_NO) = .GetValue(CONST_P126_DOC_NO)
         pData(CONST_P126_DOC_DATE) = ThaiDate(.GetValue(CONST_P126_DOC_DATE))
         pData(CONST_DISPOSAL_DATE) = ThaiDate(.GetValue(CONST_DISPOSAL_DATE))
         pData(CONST_CREATE_USER) = .GetValue(CONST_CREATE_USER)
         pData(CONST_CREATE_DATETIME) = ThaiDate(.GetValue(CONST_CREATE_DATETIME))
         pData(CONST_UPDATE_USER) = .GetValue(CONST_UPDATE_USER)
         pData(CONST_UPDATE_DATETIME) = ThaiDate(.GetValue(CONST_UPDATE_DATETIME))
         pData(CONST_DISPOSAL_ID) = .GetValue(CONST_DISPOSAL_ID)
         pData(CONST_PART_P126_ID) = .GetValue(CONST_PART_P126_ID)
      
         mCArray.Add pData
      Next
      
   End With
   
   mCGridEx.Rebind
   
   LoadData_Part = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_Part")
   Err.Raise gErrhandler.LastErrNo, "LoadData_Part", gErrhandler.LastErrMsg
End Function



Private Function LoadData(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim sYear As String
LoadData = False
mCArray.Clear
sYear = Trim$(txtYear.Text)

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DISPOSAL_METHOD_ID", mDisPosalMethodID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
If sYear <> "" Then
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
End If
If Trim$(txtDocNo.Text) <> "" Then
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", mDOC_NO) Then GoTo BEFORE_EXIT
End If

mServiceName = "E7_SrhEQDisposal"
rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT)

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   mCGridEx.Rebind
   LoadData = True
   Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, row_count)
Rowcount = val(sData)
ReDim pData(CONST_COL_COUNT - 1) As String

For i = 0 To Rowcount - 1
 
   pData(CONST_BUDGET_YEAR) = SASDGetValue_Array(gSASc, rcode, "BUDGET_YEAR", i)
   pData(CONST_DOC_NO) = SASDGetValue_Array(gSASc, rcode, "DOC_NO", i)
   pData(CONST_DOC_DATE) = SASDGetValue_Array(gSASc, rcode, "DOC_DATE", i)
   pData(CONST_CREATE_USER) = SASDGetValue_Array(gSASc, rcode, "CREATE_USER", i)
   pData(CONST_CREATE_DATETIME) = SASDGetValue_Array(gSASc, rcode, "CREATE_DATETIME", i)
   pData(CONST_UPDATE_USER) = SASDGetValue_Array(gSASc, rcode, "UPDATE_USER", i)
   pData(CONST_UPDATE_DATETIME) = SASDGetValue_Array(gSASc, rcode, "UPDATE_DATETIME", i)
   pData(CONST_DISPOSAL_ID) = SASDGetValue_Array(gSASc, rcode, "DISPOSAL_ID", i)

   pData(CONST_UPDATE_DATETIME) = ThaiDate(pData(CONST_UPDATE_DATETIME))
   pData(CONST_CREATE_DATETIME) = ThaiDate(pData(CONST_CREATE_DATETIME))

   pData(CONST_DOC_DATE) = ThaiDate(pData(CONST_DOC_DATE), True)
   mCArray.Add pData
  
Next

mCGridEx.Rebind
LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cmdOK_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount > 0 Then
      Call FillData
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

Private Sub FillData()
On Error GoTo ErrHandle
Dim iRow As Long

iRow = grdEX.RowIndex(grdEX.row)
s_BUDGET_YEAR = Trim$(mCArray.data(iRow, CONST_BUDGET_YEAR))
s_DOC_NO = Trim$(mCArray.data(iRow, CONST_DOC_NO))
s_DOC_DATE = Trim$(mCArray.data(iRow, CONST_DOC_DATE))
s_DISPOSAL_ID = Trim$(mCArray.data(iRow, CONST_DISPOSAL_ID))
s_CREATE_USER = Trim$(mCArray.data(iRow, CONST_CREATE_USER))
s_CREATE_DATETIME = Trim$(mCArray.data(iRow, CONST_CREATE_DATETIME))
s_UPDATE_USER = Trim$(mCArray.data(iRow, CONST_UPDATE_USER))
s_UPDATE_DATETIME = Trim$(mCArray.data(iRow, CONST_UPDATE_DATETIME))
s_PART_P126_ID = Trim$(mCArray(iRow, CONST_PART_P126_ID))


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub


Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim Errcode As Long
If Not ValidateData Then GoTo BEFORE_EXIT
'If mCase = "PART" Then ' case ขายทอดตลาดพัสดุ
' Call CHECK_ENABLED_UI(Me, False, cmdExit.name)
   If Not LoadData_Part(Errcode) Then GoTo BEFORE_EXIT
'Else  ' case ขายทอดตลาดเครื่องจักรกล
'   If Not LoadData(Errcode) Then Call CHECK_ENABLED_UI(Me, False, cmdExit.Name): GoTo BEFORE_EXIT
'End If
If grdEX.Enabled Then
   mLock.UnlockUI
   If grdEX.ItemCount > 0 Then
      grdEX.SetFocus
      grdEX.row = 1
      cmdOk.Enabled = True
   Else
      cmdOk.Enabled = False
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
Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call InitForm_Style(Me, True, True, True)
Call SET_UI
Call InitGrid
Call ClearTextBox
cmdOk.Enabled = False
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

Private Sub InitGrid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ประกาศ", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-26", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-26", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จำหน่าย", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 4, jgexAlignCenter)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DISPOSAL_ID", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_P126_ID", 0, jgexAlignLeft, , , False)

m_TotalWidth = 18
   
Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CGrdArray
Call mCArray.Init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True

  

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearTextBox()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Controls
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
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
'If Not frmEMSS730 Is Nothing Then Set frmEMSS730 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub grdEX_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
mLock.UnlockUI
Call cmdOK_Click

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdEX_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   KeyCode = 0
   mLock.UnlockUI
   Call cmdOK_Click
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_KeyDown")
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

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtYear_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Year(txtYear As SmartTextBox, Optional ByVal blnRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle

Validate_Year = False
If Not blnRequire Then
   If Trim$(txtYear.Text) = "" Then Validate_Year = True: GoTo BEFORE_EXIT
End If

If Trim$(txtYear.Text) = "" Then
   Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ประจำปีงบประมาณ", , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
Else
   If Not IsNumeric(txtYear.Text) Or Len(txtYear.Text) <> 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ประจำปีงบประมาณ", " [ตัวเลข 4 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If val(Trim$(txtYear.Text)) < val(gConstYearLimit) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ประจำปีงบประมาณ", " [YYYY ไม่น้อยกว่า " & gConstYearLimit & "]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
End If

Validate_Year = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Year")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub CHECK_ENABLED_UI(ByVal Frm As Form, ByVal pBlnEnabled As Boolean, Optional ByVal pNameNotEnabled As String)
On Error GoTo ErrHandle

Dim UI As control

If Frm Is Nothing Then GoTo BEFORE_EXIT

For Each UI In Frm.Controls
   If TypeOf UI Is SmartTextBox Then
      UI.Enabled = pBlnEnabled
      'UI.Locked = pBlnEnabled
      UI.TabStop = False
   ElseIf TypeOf UI Is CommandButton Then
      If Trim$(pNameNotEnabled) = UI.name Then
         UI.Enabled = Not pBlnEnabled
      Else
         UI.Enabled = pBlnEnabled
      End If
   ElseIf TypeOf UI Is CheckBox Then
      UI.Enabled = pBlnEnabled
   ElseIf TypeOf UI Is OptionButton Then
      UI.Enabled = pBlnEnabled
   ElseIf TypeOf UI Is GridEX Then
      UI.Enabled = pBlnEnabled
   ElseIf TypeOf UI Is MaskEdBox Then
      UI.Enabled = pBlnEnabled
   End If
Next


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CHECK_ENABLED_UI")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
