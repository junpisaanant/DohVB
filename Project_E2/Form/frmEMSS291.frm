VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS291 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6450
   ClientLeft      =   105
   ClientTop       =   2925
   ClientWidth     =   8415
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6450
   ScaleWidth      =   8415
   Begin VB.ComboBox cboOption 
      Height          =   315
      ItemData        =   "frmEMSS291.frx":0000
      Left            =   450
      List            =   "frmEMSS291.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   60
      Width           =   2460
   End
   Begin VB.TextBox txtRemark 
      Height          =   315
      Left            =   2910
      MaxLength       =   50
      TabIndex        =   3
      Top             =   60
      Width           =   5415
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7110
      TabIndex        =   2
      Top             =   6000
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   75
      TabIndex        =   1
      Top             =   6000
      Width           =   1230
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5490
      Left            =   75
      TabIndex        =   0
      Top             =   450
      Width           =   8265
      _ExtentX        =   14579
      _ExtentY        =   9684
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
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
      ColumnsCount    =   5
      Column(1)       =   "frmEMSS291.frx":002E
      Column(2)       =   "frmEMSS291.frx":0172
      Column(3)       =   "frmEMSS291.frx":02BE
      Column(4)       =   "frmEMSS291.frx":0406
      Column(5)       =   "frmEMSS291.frx":0576
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS291.frx":0666
      FormatStyle(2)  =   "frmEMSS291.frx":07C2
      FormatStyle(3)  =   "frmEMSS291.frx":0872
      FormatStyle(4)  =   "frmEMSS291.frx":0926
      FormatStyle(5)  =   "frmEMSS291.frx":09FE
      FormatStyle(6)  =   "frmEMSS291.frx":0AB6
      ImageCount      =   0
      PrinterProperties=   "frmEMSS291.frx":0B96
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   60
      TabIndex        =   5
      Top             =   120
      Width           =   345
   End
End
Attribute VB_Name = "frmEMSS291"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS291"
Private Const SCREEN_ID = "EMSS291"
Private Const TITLE_NAME = "ค้นหาบัญชีอัตราพนักงานขับ/ควบคุม"

Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mArrayRentGroupDrive As CgrdArray
Private mArrayChecked As CgrdArray
Private BUDGET_EQUIP_TYPE As String
Private mFromLoad As Boolean

Private Const Check_True As String = -1
Private Const Check_False As String = 0

Private Const CONST_COL_COUNT = 5

Private Const CONST_CHECK_BOX = 0
Private Const CONST_SEQ_NUMBER = 1
Private Const CONST_DRV_POS_CODE = 2
Private Const CONST_DRV_POS_NAME = 3
Private Const CONST_STATUS = 4

Private mOrderBy As String

Private bFromLoad As Boolean
Private m_Cancel As Boolean

Private mDrvPosCode As String
Private mDrvPosName As String
Private mStatus As String
Private mData() As String


'Private mdoh_no As String
'Private mDOH_ID As String
'Private mEFF_DATE As String
'Private mEXP_DATE As String
'Private mEND_DATE As String
'Private mRENT_ID As String
Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property
Public Property Get gDRV_POS_CODE() As String
   gDRV_POS_CODE = mDrvPosCode
End Property
Public Property Get gDRV_POS_NAME() As String
   gDRV_POS_NAME = mDrvPosName
End Property
Public Property Get gSTATUS() As String
   gSTATUS = mStatus
End Property

Public Property Get gARRAY_RENT_GROUP_DRIVE() As CgrdArray
     Set gARRAY_RENT_GROUP_DRIVE = mArrayRentGroupDrive
End Property

Public Property Set gARRAY_DATA_IN_GRID(data As CgrdArray)
     Set mArrayChecked = New CgrdArray
     Call mArrayChecked.Init(1)
     mArrayChecked.Clear
     Set mArrayChecked = data
End Property


'Public Property Get gDOH_NO() As String
'   gDOH_NO = mdoh_no
'End Property
'Public Property Get gDOH_ID() As String
'   gDOH_ID = mDOH_ID
'End Property
'Public Property Get gEFF_DATE() As String
'   gEFF_DATE = mEFF_DATE
'End Property
'Public Property Get gEXP_DATE() As String
'   gEXP_DATE = mEXP_DATE
'End Property
'Public Property Get gEND_DATE() As String
'   gEND_DATE = mEND_DATE
'End Property
'Public Property Let lRENT_ID(pData As String)
'   mRENT_ID = pData
'End Property
Private Sub cmdCancel_Click()

On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   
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


Private Sub cboOption_Change()

On Error GoTo ErrHandle
Dim errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboOption_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If


End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   Call MyChooseClick
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdEnd_Click()
On Error GoTo ErrHandle

   Unload Me
   m_Cancel = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdEnd_Click", gErrhandler.LastErrMsg
End Sub


Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
'
'   If Not ValidateData Then GoTo BEFORE_EXIT
'                                         'Taweewat comment 05/08/2004
'   If Not LoadData Then GoTo BEFORE_EXIT 'Call ClearField: GoTo BEFORE_EXIT
   cmdChoose.enabled = True
   Call LoadData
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Set mArrayRentGroupDrive = New CgrdArray
   Call mArrayRentGroupDrive.Init(CONST_COL_COUNT)

   Call SetCombo
   Call initGrid
   m_Cancel = True
   cmdChoose.enabled = True
   'BUDGET_EQUIP_TYPE = gSelectBudget
   'Call CenterForm(Me)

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

Private Sub SetCombo()
On Error GoTo ErrHandle
   
   cboOption.Clear
   
   With cboOption
      .AddItem "ตามรหัสพนักงาน"
      .AddItem "ตามชื่อพนักงาน"
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCombo")
   Err.Raise gErrhandler.LastErrNo, "SetCombo", gErrhandler.LastErrMsg
End Sub

Private Sub cboOption_Click()
On Error GoTo ErrHandle
Dim errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not mFromLoad Then
      If Not LoadData() Then
         txtRemark.Text = ""
         mArray.Clear
         mGridEX.Rebind
         mLock.UnlockUI
         txtRemark.SetFocus
      Else
         txtRemark.Text = ""
         mLock.UnlockUI
         txtRemark.SetFocus
         cmdChoose.enabled = True
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboOption_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim j As Long
Dim pCode As String
Dim pMsg As String
Dim frm As frmEMSS237
Dim data(CONST_COL_COUNT) As String

Dim pTmp1 As String

'Dim sOption As String
 
 
'C = เรียงตามรหัสพนักงานขับ/ควบคุม
'N = เรียงตามชื่อพนักงานขับ/ควบคุม


   If cboOption.listindex = 0 Then
      mOrderBy = "C"
   ElseIf cboOption.listindex = 1 Then
      mOrderBy = "N"
   Else
      mOrderBy = "C"
   End If


   pTmp1 = ""
   LoadData = False



   Set frm = New frmEMSS237
   'Load FrmDataGrid
   'Frm.Show vbModal
   If Not frm.SelectCancelInGrid Then
      mArrayRentGroupDrive.Clear
      
      'For i = 0 To pArray.ItemCount - 1
      If Not mArrayChecked Is Nothing Then
         For i = 0 To mArrayChecked.ItemCount - 1
            data(CONST_DRV_POS_CODE) = mArrayChecked(i + 1, 0)
            data(CONST_DRV_POS_NAME) = mArrayChecked(i + 1, 1)
            mArrayRentGroupDrive.Add data
         Next i
      End If
      'mGridEX.Rebind
   
   End If





   mArray.Clear
   mGridEX.Rebind
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_LstEngineType", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_LstEngineType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ORDER_BY", mOrderBy) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "STATUS", ACTIVE_CODE) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, "E2_LstDrivePosition", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")

   If pCode <> 0 Then
      If pCode = RET_DATA_NOT_FOUND Then
         If bFromLoad = True Then GoTo BEFORE_EXIT
         gDetail = pMsg
         MsgBox GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION
      Else
         gDetail = pMsg
         MsgBox GetMsg(Load_Data_Fail), vbExclamation
      End If
      GoTo BEFORE_EXIT
   End If

   sData = gSASc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To RowCount - 1
      'If gSASc.SASDGetValue(rcode, "EN_TYPE_CODE" & "[" & i & "]") = "6" Then
      
        If mArrayRentGroupDrive.ItemCount <> 0 Then
           For j = 1 To mArrayRentGroupDrive.ItemCount
              If gSASc.SASDGetValue(rcode, "DRV_POS_CODE" & "[" & i & "]") = mArrayRentGroupDrive(j, CONST_DRV_POS_CODE) Then
                 pData(CONST_CHECK_BOX) = Check_True
                 Exit For
               Else
                 pData(CONST_CHECK_BOX) = Check_False
              End If
           Next j
        End If
         
         pData(CONST_SEQ_NUMBER) = i + 1
         pData(CONST_DRV_POS_CODE) = gSASc.SASDGetValue(rcode, "DRV_POS_CODE" & "[" & i & "]")
         pData(CONST_DRV_POS_NAME) = gSASc.SASDGetValue(rcode, "DRV_POS_NAME" & "[" & i & "]")
         'pData(CONST_REMARK) = gSASc.SASDGetValue(rcode, "REMARK" & "[" & i & "]")
         'pData(CONST_STATUS) = gSASc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
         pTmp1 = gSASc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
         If pTmp1 = ACTIVE_CODE Then
            pData(CONST_STATUS) = ACTIVE_NAME
         Else
            pData(CONST_STATUS) = CANCEL_NAME
         End If
         'pData(CONST_STATUS_TMP) = gSASc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
         
         'pData(CONST_CREATE_USER) = gSASc.SASDGetValue(rcode, "CREATE_USER" & "[" & i & "]")
         'pData(CONST_CREATE_DATE) = UserDateToThai(gSASc.SASDGetValue(rcode, "CREATE_DATETIME" & "[" & i & "]"))
         'pData(CONST_UPDATE_USER) = gSASc.SASDGetValue(rcode, "UPDATE_USER" & "[" & i & "]")
         'pData(CONST_UPDATE_DATE) = UserDateToThai(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME" & "[" & i & "]"))
         
         
         mArray.Add pData
      'End If
   Next i

   mGridEX.Rebind
   LoadData = True
   
   
   
   
   
'      Set Frm = New frmEMSS291
'   Load Frm
'   Frm.Show vbModal
'   If Not Frm.SelectCancel Then
'      mArray.Clear
'
'      'For i = 0 To pArray.ItemCount - 1
'      For i = 0 To Frm.gARRAY_RENT_GROUP_DRIVE.ItemCount - 1
'         Data(CONST_DRV_POS_CODE) = Frm.gARRAY_RENT_GROUP_DRIVE(i + 1, 2)
'         Data(CONST_DRV_POS_NAME) = Frm.gARRAY_RENT_GROUP_DRIVE(i + 1, 3)
'         mArray.Add Data
'      Next i
'
'      mGridEX.Rebind
'
'   End If
   
   
   

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function






Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next
   
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.enabled = False
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set mArrayRentGroupDrive = Nothing
   Set frmEMSS239 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub
Private Sub GridEX1_DblClick()
On Error GoTo ErrHandle
 
  'If Not MyChooseClick Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEX1_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub GridEX1_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode = 13 Then
      If Not MyChooseClick Then GoTo BEFORE_EXIT
   End If
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEX1_KeyDown")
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

Call Grid_Init_Default(GridEX1, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 15, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 15, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสตำแหน่งพนักงานขับ / ควบคุม", 30, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อตำแหน่งพนักงานขับ / ควบคุม", 40, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 15, jgexAlignCenter)
m_TotalWidth = 100
   
Call CrateGrid(GridEX1, m_GXColumns, m_TotalWidth)

Call mArray.Init(CONST_COL_COUNT)
Call mGridEX.InitObject(GridEX1, mArray, , False)
mGridEX.Prompt_Add (1)

GridEX1.Columns(1).Width = 645
GridEX1.Columns(2).Width = 1350
GridEX1.Columns(3).Width = 4515
GridEX1.Columns(4).Width = 3615
GridEX1.Columns(5).Width = 3615


mGridEX.AutoSortColumn = False
mGridEX.NotColumnResize = True
GridEX1.AllowEdit = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

'Private Function LoadData() As Boolean
'On Error GoTo ErrHandle
'Dim pSASD As Long
'Dim rcode As Long
'Dim sData As String
'Dim pData() As String
'Dim pDataReturn() As String
'Dim lngRowCount As Long, lngColCount As Long
'Dim sEQ_TYPE_CODE As String: Dim sEQ_MAKE_CODE As String
'Dim sEQ_CAP_CODE As String: Dim sEQ_NUM As String
'Dim sEQ_YY As String: Dim sLICENSE_NUM As String
'Dim sLICENSE_NUM_LIKE As String
'
'Dim i As Long
'
'   LoadData = False
'
'
'      ReDim pData(CONST_COL_COUNT - 1) As String
'
'      pData(0) = "0"
'      pData(1) = "01"
'      pData(2) = "พนักงานขับ/ควบคุมเครื่องจักรขนาดเล็ก"
'      pData(3) = ""
'      mArray.Add pData
'
'      pData(0) = "0"
'      pData(1) = "02"
'      pData(2) = "พนักงานขับ/ควบคุมเครื่องจักรขนาดกลาง"
'      pData(3) = ""
'      mArray.Add pData
'
'
'      pData(0) = "0"
'      pData(1) = "03"
'      pData(2) = "พนักงานขับ/ควบคุมเครื่องจักรขนาดใหญ่"
'      pData(3) = ""
'      mArray.Add pData
'
'
'   mGridEX.Rebind
'   LoadData = True
'
'BEFORE_EXIT:
'   Call CallSASDFree(gSASc, pSASD, rcode)
'   Exit Function
'ErrHandle:
'   Call CallSASDFree(gSASc, pSASD, rcode)
'   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
'   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
'End Function

Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   MyChooseClick = False
   
   mArrayRentGroupDrive.Clear
   ReDim mData(CONST_COL_COUNT - 1) As String
   
   If mArray.ItemCount <> 0 Then
      
   For i = 1 To mArray.ItemCount
      If mArray.data(i, CONST_CHECK_BOX) = Check_True Then
          mData(CONST_DRV_POS_CODE) = mArray.data(i, CONST_DRV_POS_CODE)
         mData(CONST_DRV_POS_NAME) = mArray.data(i, CONST_DRV_POS_NAME)
         mArrayRentGroupDrive.Add (mData)
      End If
   Next i
      
      m_Cancel = False
      
   End If

   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

Private Function LoadDataMake_id(ByRef sModel As String, ByRef sLabel As String, ByRef sName As String) As Boolean
'On Error GoTo ErrHandle
'Dim pSASD As Long
'Dim rcode As Long
'Dim Rowcount As Long
'Dim sData As String
'Dim sChek As String
'Dim sBrandId As String
'
'   LoadDataMake_id = False
'
'   sBrandId = Trim$(sModel)
'
'   pSASD = gSASc.SASDAlloc
'
'   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
'
'   'input Data
'   If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE", sBrandId) Then GoTo BEFORE_EXIT
'   If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
''   rcode = gSASc.CallService("E1_GetEquipMake", pSASD, 60)
''
''   If rcode <= 0 Then
''      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetEquipMake" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
''      GoTo BEFORE_EXIT
''   End If
'
'   If Not CallService(gSASc, "E1_GetEquipMake", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
'
'   'Check data
'   If Not SASDShow_Return_Get(gSASc, rcode, , , , sLabel) Then GoTo BEFORE_EXIT
'
'   'Output Data
''   If gSASc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
''      Call GetResMsg(0, "ข้อมูล" & sLabel & "ไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูล" & sLabel & "เป็นสถานะยกเลิกใช้งาน" _
''                      , vbExclamation, MSG_TITLE_EXCLAMATION)
''      GoTo BEFORE_EXIT
''   Else
'      sName = gSASc.SASDGetValue(rcode, "EQ_MAKE_NAME")
''   End If
'
'   LoadDataMake_id = True
'
'BEFORE_EXIT:
'   Call CallSASDFree(gSASc, pSASD, rcode)
'   Exit Function
'ErrHandle:
'   Call CallSASDFree(gSASc, pSASD, rcode)
'   Call gErrhandler.LogError(MODULE_NAME, "LoadDataMake_id")
'   Err.Raise gErrhandler.LastErrNo, "LoadDataMake_id", gErrhandler.LastErrMsg
End Function
