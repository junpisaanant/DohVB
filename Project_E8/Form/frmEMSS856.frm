VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS856 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "เลือกเครื่องจักร"
   ClientHeight    =   4245
   ClientLeft      =   3390
   ClientTop       =   2355
   ClientWidth     =   10485
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4245
   ScaleWidth      =   10485
   Begin VB.CheckBox ChkSelect 
      Height          =   225
      Left            =   180
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   150
      Width           =   225
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9120
      TabIndex        =   2
      Top             =   3690
      Width           =   1230
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   3690
      Width           =   1230
   End
   Begin GridEX20.GridEX grdEX 
      Height          =   3180
      Left            =   120
      TabIndex        =   0
      Top             =   420
      Width           =   10215
      _ExtentX        =   18018
      _ExtentY        =   5609
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      BorderStyle     =   3
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS856.frx":0000
      FormatStyle(2)  =   "frmEMSS856.frx":015C
      FormatStyle(3)  =   "frmEMSS856.frx":020C
      FormatStyle(4)  =   "frmEMSS856.frx":02C0
      FormatStyle(5)  =   "frmEMSS856.frx":0398
      FormatStyle(6)  =   "frmEMSS856.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS856.frx":0530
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
      Left            =   480
      MouseIcon       =   "frmEMSS856.frx":0708
      MousePointer    =   99  'Custom
      TabIndex        =   4
      Top             =   150
      Width           =   900
   End
End
Attribute VB_Name = "frmEMSS856"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS856"
Private Const SCREEN_ID = "EMSS856"
Private Const TITLE_NAME = "เลือกเครื่องจักร"

Private Const CONST_COL_COUNT = 21
Private Const CONST_CHKBOX = 0
Private Const CONST_NO = 1
Private Const CONST_TIMES_YEAR = 2 '  ครั้งที่ / ปี
Private Const CONST_DOH_NO = 3 '   หมายเลขเครื่องจักรกล
Private Const CONST_DOH_NAME = 4 ' รายละเอียดเครื่องจักรกล
Private Const CONST_ESTIMATE_VALUE = 5 ' ราคาประเมินตามสภาพที่เป็นจริง
Private Const CONST_PRESENT_VALUE = 6 ' ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ
Private Const CONST_PRICE_MIN = 7 '   ประเมินราคาขั้นต่ำ
Private Const CONST_PRICE_SALES = 8 ' ราคาขาย
Private Const CONST_CANCEL_ANNOUNCE_FLAG_DIS = 9 'สถานะยกเลิกประกาศขายทอดตลาดรายคัน
Private Const CONST_REMARK = 10 ' หมายเหตุ
Private Const CONST_DISPOSAL_D_ID = 11 ' Id ของ DISPOSAL_D
Private Const CONST_DISPOSAL_ID = 12 ' Id ของ DISPOSAL
Private Const CONST_APPROVE_ID = 13 '  Id ของ APPROVE_ID
Private Const CONST_DOH_ID = 14 '   ID เครื่องจักรกล
Private Const CONST_JN2_ID = 15 '   ID ของ จน.2
Private Const CONST_P126_ID = 16
Private Const CONST_FIX = 17
Private Const CONST_DENY = 18
Private Const CONST_CANCEL_ANNOUNCE_FLAG = 19 'สถานะยกเลิกประกาศขายทอดตลาดรายคัน
Private Const CONST_BUDGET_YEAR = 20

Private Const CONST_N = "N"
Private Const CONST_ANN_FLAG_N_DIS = "ใช้งาน"
Private Const CONST_Y = "Y"
Private Const CONST_ANN_FLAG_Y_DIS = "ยกเลิกประกาศ"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mDialogResult As VbMsgBoxResult

Private Sub ChkSelect_Click()
   On Error Resume Next
   If ChkSelect.tag = "*" Then Exit Sub
   If ChkSelect.value Then
      Call ListCheckBox(-1)
   Else
      Call ListCheckBox(0)
   End If
   Call CheckGrid
End Sub

Private Sub cmdOk_Click()
On Error GoTo ErrHandle
   mDialogResult = vbOK
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Initialize()
   Set mLock = New clsLockUI
   mDialogResult = vbCancel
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

Private Sub Form_Unload(Cancel As Integer)
    Set frmEMSS856 = Nothing
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Call InitForm_Style(Me, True, True, True)
   Call SET_UI
   Call InitialGrid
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

Private Sub InitialGrid()
On Error GoTo ErrHandle
Dim aCols() As GXColumn
Dim nCols As Long

   Call Grid_Init_Default(grdEX, False, True, True)

   Call AddGridColumn(aCols, nCols, jgexCheckBox, jgexEditCheckBox, "เลือก", 1, jgexAlignCenter)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ครั้งที่/ปี", 1, jgexAlignCenter)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ชื่อเครื่องจักรกล", 4, jgexAlignCenter)
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
      Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ", 2, jgexAlignRight)
   Else
      Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ", 0, jgexAlignRight, , , False)
   End If
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ", 2, jgexAlignRight)
   Else
      Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ", 0, jgexAlignRight, , , False)
   End If
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ราคาประเมินขั้นต่ำ", 2, jgexAlignRight)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ราคาขาย", 2, jgexAlignRight)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "สถานะขายทอดตลาด", 3, jgexAlignCenter)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "หมายเหตุ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "DISPOSAL_D_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "DISPOSAL_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "APPROVE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "JN2_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "P126_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "FIX", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "DENY", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "CANCEL_ANNOUNCE_FLAG", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "BUDGET_YEAR", 0, jgexAlignCenter, , , False)
   Call CrateGrid(grdEX, aCols, 16)

   Set mCArray = New CgrdArray
   Call mCArray.init(CONST_COL_COUNT)

   Set mCGridEx = New CGridEX
   Call mCGridEx.InitObject(grdEX, mCArray, , False)
   grdEX.AllowEdit = True
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Public Function LoadData(ByVal sServiceType As String, ByVal sCode As String) As Boolean
On Error GoTo ErrHandle
Dim pInSASD As Long
Dim pOutSASD As Long
Dim mServiceName As String
Dim s As String
Dim r As Long
Dim i As Long
Dim k As Long
Dim n As Long
Dim tempBudgetYear As String
   pInSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, pInSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "SERVICE_OPTION", sServiceType) Then GoTo BEFORE_EXIT
   If sServiceType = "S" Then
      If Not SASDAddVar(gSaSc, pInSASD, "DISPOSAL_ID", sCode) Then GoTo BEFORE_EXIT
   Else
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "DISPOSAL_METHOD_ID", gConstDISPOSAL_METHOD_ID_1) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pInSASD, "OPTION", "D") Then GoTo BEFORE_EXIT
   mServiceName = "E8_GetEQBefDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pInSASD, pOutSASD, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If pOutSASD <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   
   s = gSaSc.SASDGetValue(pOutSASD, RET_CODE)
   r = val(s)
   If r = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่ประกาศ"), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
   If r >= RET_INVALID_NOT_NULL Then
      s = gSaSc.SASDGetValue(pOutSASD, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , s, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   
   tempBudgetYear = SASDGetValue(gSaSc, pOutSASD, "BUDGET_YEAR")
   
   
   mCArray.Clear
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   n = val(gSaSc.SASDGetValue(pOutSASD, "ROW_COUNT"))
   If n = 0 Then
      Call GetResMsg(0, "ไม่พบรายการเครื่องจักรกล", , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   k = 0
   For i = 0 To n - 1
      s = SASDGetValue_Array(gSaSc, pOutSASD, "P126_ID", i)
     ' If Len(s) = 0 Then
         k = k + 1
         pData(CONST_NO) = k
         pData(CONST_DISPOSAL_D_ID) = SASDGetValue_Array(gSaSc, pOutSASD, "DISPOSAL_D_ID", i)
         pData(CONST_DISPOSAL_ID) = SASDGetValue_Array(gSaSc, pOutSASD, "DISPOSAL_ID", i)
         pData(CONST_APPROVE_ID) = SASDGetValue_Array(gSaSc, pOutSASD, "APPROVE_ID", i)
         pData(CONST_TIMES_YEAR) = SASDGetValue_Array(gSaSc, pOutSASD, "TIMES_YEAR", i)
         pData(CONST_DOH_ID) = SASDGetValue_Array(gSaSc, pOutSASD, "DOH_ID", i)
         pData(CONST_DOH_NO) = Format_Machine(SASDGetValue_Array(gSaSc, pOutSASD, "DOH_NO", i))
         pData(CONST_DOH_NAME) = SASDGetValue_Array(gSaSc, pOutSASD, "DOH_NAME", i)
         pData(CONST_JN2_ID) = SASDGetValue_Array(gSaSc, pOutSASD, "JN2_ID", i)
         pData(CONST_ESTIMATE_VALUE) = Format_Number(SASDGetValue_Array(gSaSc, pOutSASD, "ESTIMATE_VALUE", i), 2, True)
         pData(CONST_PRESENT_VALUE) = Format_Number(SASDGetValue_Array(gSaSc, pOutSASD, "PRESENT_VALUE", i), 2, True)
         pData(CONST_PRICE_MIN) = Format_Number(SASDGetValue_Array(gSaSc, pOutSASD, "PRICE_MIN", i), 2, True)
         pData(CONST_PRICE_SALES) = Format_Number(SASDGetValue_Array(gSaSc, pOutSASD, "PRICE_SALES", i), 2, True)
         pData(CONST_REMARK) = SASDGetValue_Array(gSaSc, pOutSASD, "REMARK", i)
         pData(CONST_CANCEL_ANNOUNCE_FLAG) = Trim(SASDGetValue_Array(gSaSc, pOutSASD, "CANCEL_ANN_FLAG", i))
         pData(CONST_BUDGET_YEAR) = tempBudgetYear
         
         If pData(CONST_CANCEL_ANNOUNCE_FLAG) = CONST_Y Then
            pData(CONST_CANCEL_ANNOUNCE_FLAG_DIS) = CONST_ANN_FLAG_Y_DIS
         End If
         
         If pData(CONST_CANCEL_ANNOUNCE_FLAG) = CONST_N Then
            pData(CONST_CANCEL_ANNOUNCE_FLAG_DIS) = CONST_ANN_FLAG_N_DIS
         End If
         
         If SASDGetValue_Array(gSaSc, pOutSASD, "FIX_PRICE_FLAG", i) = "" Then
            pData(CONST_FIX) = CONST_N
         Else
            pData(CONST_FIX) = Trim(SASDGetValue_Array(gSaSc, pOutSASD, "FIX_PRICE_FLAG", i))
         End If

         If SASDGetValue_Array(gSaSc, pOutSASD, "DENY_FLAG", i) = "" Then
            pData(CONST_DENY) = CONST_N
         Else
            pData(CONST_DENY) = Trim(SASDGetValue_Array(gSaSc, pOutSASD, "DENY_FLAG", i))
         End If
'
         mCArray.Add pData
      'End If
   Next
   mCGridEx.Rebind
   
   LoadData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pInSASD, pOutSASD)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pInSASD, pOutSASD)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Public Property Get DialogResult() As VbMsgBoxResult
   DialogResult = mDialogResult
End Property

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   mDialogResult = vbCancel
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub SET_UI()
On Error GoTo ErrHandle

   cmdOK.enabled = False
   Call CenterForm(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub ListCheckBox(ByVal mCase As Integer)
On Error Resume Next
Dim i As Long
  For i = 1 To mCArray.ItemCount
     mCArray.data(i, CONST_CHKBOX) = mCase
  Next
  mCGridEx.Rebind
End Sub

Private Sub grdEX_Change()
   On Error Resume Next
   Call CheckGrid
End Sub

Private Sub CheckGrid()
On Error Resume Next
Dim i As Long
Dim nSelected As Long
   
   For i = 1 To grdEX.ItemCount
     If i = grdEX.RowIndex(grdEX.Row) Then
          If val(grdEX.value(CONST_CHKBOX + 1)) <> 0 Then
             nSelected = nSelected + 1
          End If
     Else
         If val(mCArray.data(i, CONST_CHKBOX)) <> 0 Then
            nSelected = nSelected + 1
         End If
     End If
   Next
   If nSelected > 0 Then
      cmdOK.enabled = True
   Else
      cmdOK.enabled = False
   End If
   
   ChkSelect.tag = "*"
   If nSelected = grdEX.ItemCount Then
      If ChkSelect.value = vbUnchecked Then
         ChkSelect.value = vbChecked
      End If
   Else
      If ChkSelect.value = vbChecked Then
         ChkSelect.value = vbUnchecked
      End If
   End If
   ChkSelect.tag = ""
End Sub

Public Property Get ItemCount() As Long
   ItemCount = mCArray.ItemCount
End Property

Public Property Get IsChecked(ByVal Index As Long) As Boolean
   IsChecked = val(mCArray.data(Index + 1, CONST_CHKBOX)) <> 0
End Property

Public Property Get TIMES_YEAR(ByVal Index As Long) As String
   TIMES_YEAR = mCArray.data(Index + 1, CONST_TIMES_YEAR)
End Property

Public Property Get DOH_NO(ByVal Index As Long) As String
   DOH_NO = mCArray.data(Index + 1, CONST_DOH_NO)
End Property

Public Property Get DOH_NAME(ByVal Index As Long) As String
   DOH_NAME = mCArray.data(Index + 1, CONST_DOH_NAME)
End Property

Public Property Get ESTIMATE_VALUE(ByVal Index As Long) As String
   ESTIMATE_VALUE = mCArray.data(Index + 1, CONST_ESTIMATE_VALUE)
End Property

Public Property Get PRESENT_VALUE(ByVal Index As Long) As String
   PRESENT_VALUE = mCArray.data(Index + 1, CONST_PRESENT_VALUE)
End Property

Public Property Get PRICE_MIN(ByVal Index As Long) As String
   PRICE_MIN = mCArray.data(Index + 1, CONST_PRICE_MIN)
End Property

Public Property Get PRICE_SALES(ByVal Index As Long) As String
   PRICE_SALES = mCArray.data(Index + 1, CONST_PRICE_SALES)
End Property

Public Property Get REMARK(ByVal Index As Long) As String
   REMARK = mCArray.data(Index + 1, CONST_REMARK)
End Property

Public Property Get FIX_PRICE_FLAG(ByVal Index As Long) As String
   FIX_PRICE_FLAG = mCArray.data(Index + 1, CONST_FIX)
End Property

Public Property Get DENY_FLAG(ByVal Index As Long) As String
   DENY_FLAG = mCArray.data(Index + 1, CONST_DENY)
End Property

Public Property Get DISPOSAL_D_ID(ByVal Index As Long) As String
   DISPOSAL_D_ID = mCArray.data(Index + 1, CONST_DISPOSAL_D_ID)
End Property

Public Property Get DISPOSAL_ID(ByVal Index As Long) As String
   DISPOSAL_ID = mCArray.data(Index + 1, CONST_DISPOSAL_ID)
End Property

Public Property Get APPROVE_ID(ByVal Index As Long) As String
   APPROVE_ID = mCArray.data(Index + 1, CONST_APPROVE_ID)
End Property

Public Property Get DOH_ID(ByVal Index As Long) As String
   DOH_ID = mCArray.data(Index + 1, CONST_DOH_ID)
End Property

Public Property Get JN2_ID(ByVal Index As Long) As String
   JN2_ID = mCArray.data(Index + 1, CONST_JN2_ID)
End Property

Public Property Get P126_ID(ByVal Index As Long) As String
   P126_ID = mCArray.data(Index + 1, CONST_P126_ID)
End Property

Public Property Get gBUDGET_YEAR(ByVal Index As Long) As String
   gBUDGET_YEAR = mCArray.data(Index + 1, CONST_BUDGET_YEAR)
End Property
