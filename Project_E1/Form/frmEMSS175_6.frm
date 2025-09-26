VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS175_6 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   4830
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   9225
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4830
   ScaleWidth      =   9225
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkAll 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ทั้งหมด"
      Height          =   285
      Left            =   135
      TabIndex        =   3
      Top             =   45
      Width           =   2580
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   4380
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7860
      TabIndex        =   2
      Top             =   4380
      Width           =   1230
   End
   Begin GridEX20.GridEX GridData 
      Height          =   3960
      Left            =   120
      TabIndex        =   0
      Top             =   330
      Width           =   8985
      _ExtentX        =   15849
      _ExtentY        =   6985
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
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   4
      Column(1)       =   "frmEMSS175_6.frx":0000
      Column(2)       =   "frmEMSS175_6.frx":013C
      Column(3)       =   "frmEMSS175_6.frx":0288
      Column(4)       =   "frmEMSS175_6.frx":03B4
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS175_6.frx":04D4
      FormatStyle(2)  =   "frmEMSS175_6.frx":0630
      FormatStyle(3)  =   "frmEMSS175_6.frx":06E0
      FormatStyle(4)  =   "frmEMSS175_6.frx":0794
      FormatStyle(5)  =   "frmEMSS175_6.frx":086C
      FormatStyle(6)  =   "frmEMSS175_6.frx":0924
      ImageCount      =   0
      PrinterProperties=   "frmEMSS175_6.frx":0A04
   End
End
Attribute VB_Name = "frmEMSS175_6"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS185"
Private Const SCREEN_ID = "EMSS185"
Private Const TITLE_NAME = "ค้นหารหัส-กลุ่มเครื่องจักรกล"

Private mData() As String

Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mArrayRentGroup As CgrdArray
Private mCodeForCheckbox As CgrdArray

Private mDataCheck() As String ' สำหรับเก็บค่าไว้ Checkว่า มีข้อมูลไหนที่ คลิกเลือกไว้บาง

Private m_Cancel As Boolean
Private m_FRMCancel As Boolean
Private mFromLoad As Boolean
Private mEQ_TYPE_CODE As String
Private mRENT_GROUP_CODE As String
Private mRENT_GROUP_NAME As String
Private mCOLUMN_COUNT_CODE As Long
Private mFlagMode As Boolean

Private Const Check_True = "-1"
Private Const Check_False = "0"

Private Const CONST_CHOOSE_DATA = "Y"


Private Const CONST_COL_COUNT = 5
Private Const CONST_SEQ_NUMBER = 0
Private Const CONST_EQ_TYPE_CODE = 1
Private Const CONST_RENT_GROUP_CODE = 2
Private Const CONST_RENT_GROUP_NAME = 3

Private m_OPTION_STATUS As Boolean

Public Property Get gARRAY_RENT_GROUP() As CgrdArray
     Set gARRAY_RENT_GROUP = mArrayRentGroup
End Property

Public Property Let gCOLUMN_COUNT_CODE(ByVal pdata As Long)
   mCOLUMN_COUNT_CODE = pdata
   Set mCodeForCheckbox = New CgrdArray
End Property

Public Property Let gCODE_FOR_CHECKBOX(ByVal pdata As CgrdArray)
     Call mCodeForCheckbox.init(mCOLUMN_COUNT_CODE)
     Set mCodeForCheckbox = pdata
End Property

Public Property Let gOPTION_STATUS(pdata As Boolean)
   m_OPTION_STATUS = pdata
End Property
Public Property Let EQ_TYPE_CODE(ByVal pdata As String)
   mEQ_TYPE_CODE = pdata
End Property
Public Property Get LoadFormCancel() As Boolean
      LoadFormCancel = m_FRMCancel
End Property
Public Property Get SelectCancel() As Boolean
      SelectCancel = m_Cancel
End Property
Public Property Get RENT_GROUP_CODE() As String
      RENT_GROUP_CODE = mRENT_GROUP_CODE
End Property
Public Property Get RENT_GROUP_NAME() As String
      RENT_GROUP_NAME = mRENT_GROUP_NAME
End Property

Private Sub chkAll_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim row As Integer
   row = GridData.row
   
   Dim i As Integer
   For i = 0 To GridData.RowCount
      GridData.row = i
      If chkAll.value Then
         GridData.value(1) = chkAll.value
         mDataCheck(i + 1) = CONST_CHOOSE_DATA
      Else
         GridData.value(1) = Check_False
         mDataCheck(i + 1) = ""
      End If
   Next i
   GridData.row = row
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub GridData_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   chkAll.value = Unchecked
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridData_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub GridData_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim i As Long
   Dim pTmpData As String

      
      
      For i = 1 To GridData.ItemCount
         pTmpData = mArray(i, 0)
         If pTmpData = Check_True Then
            mDataCheck(i) = CONST_CHOOSE_DATA
         Else
            mDataCheck(i) = ""
         End If
      Next i
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridData_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not MyChooseClick Then GoTo BEFORE_EXIT
   'm_Cancel = False
   Me.Hide
   'Unload Me
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   
   MyChooseClick = False

   mArrayRentGroup.Clear
   ReDim mData(CONST_COL_COUNT - 1) As String
   
   If mArray.ItemCount <> 0 Then
      
   For i = 1 To mArray.ItemCount
      'If mArray.data(i, 0) = Check_True Then
      If mDataCheck(i) = CONST_CHOOSE_DATA Then
         mData(CONST_EQ_TYPE_CODE) = mArray.data(i, CONST_EQ_TYPE_CODE + 1)
         mData(CONST_RENT_GROUP_CODE) = mArray.data(i, CONST_RENT_GROUP_CODE + 1)
         mData(CONST_RENT_GROUP_NAME) = mArray.data(i, CONST_RENT_GROUP_NAME + 1)
         mArrayRentGroup.Add (mData)
      Else
         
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


Private Sub Form_Load()
On Error GoTo ErrHandle
Dim errCode As Long
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim pTmpData As String
   Dim i As Long
   
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True, True)
   mFromLoad = True
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   
   Set mArrayRentGroup = New CgrdArray

   Call initGrid
   Call LoadData(1)
   
   chkAll.value = Checked
   
   ' *** Check Box ว่า Check หรือไม่
   ' ถ้าเลือกหมดให้ Check แต่ถ้าไม่หมด ให้ Uncheck
   For i = 1 To GridData.ItemCount
      pTmpData = mArray(i, 0)
      If pTmpData <> Check_True Then
         chkAll.value = Unchecked
         Exit For
      End If
   Next
      
   ReDim mDataCheck(mArray.ItemCount + 1) As String
   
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

   Call Grid_Init_Default(GridData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสเครื่องจักรกล", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสกลุ่มเครื่องจักรกล", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 6, jgexAlignLeft)

   m_TotalWidth = 12

   Call CrateGrid(GridData, m_GXColumns, m_TotalWidth, 450)

   Call mArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(GridData, mArray, , False)
   
   Call mArrayRentGroup.init(CONST_COL_COUNT)

   mGridEX.ColumnFormat(CONST_SEQ_NUMBER + 1) = cfNone
   mGridEX.ColumnFormat(CONST_EQ_TYPE_CODE + 1) = cfNone
   mGridEX.ColumnFormat(CONST_RENT_GROUP_CODE + 1) = cfNone
   mGridEX.ColumnFormat(CONST_RENT_GROUP_NAME + 1) = cfNone
   GridData.Columns(5).Width = 4395
   GridData.AllowEdit = True
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   mGridEX.Prompt_Add (1)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS139 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub
Private Sub cmdEnd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   m_Cancel = True
   Unload Me ' ค้นหาสัญญา
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub




Private Sub GridData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
  ' If Not MyChooseClick Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub GridData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If Not MyChooseClick Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRemark_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim lCol As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyCode = 13 Then
      If mArray.ItemCount = 0 Then KeyCode = 0: GoTo BEFORE_EXIT
      SendKeys "{TAB}"
      KeyCode = 0
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function LoadData(ByRef errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim pCode As String
Dim sData As String
Dim pdata() As String
Dim sEQ_TYPE_CODE As String
Dim sSERVICE_OPTION As String
Dim sOPTION_STATUS As String
Dim pTmpEqTypeCode As String
Dim pTmpRentGroupCode As String

Dim pTmpCode1 As String
Dim pTmpEqTypCodeFromArray As String
Dim pTmpRentGroupCodeFromArray As String
'Dim pFlagChkAll As Boolean

Dim i As Long
Dim j As Long
Dim cls As clsPipeData

   LoadData = False

   mArray.Clear
   pSASD = gSaSc.SASDAlloc

   ' Call Service
   If Not CallService(gSaSc, "E1_LstRentGroupForFramePattern", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   pCode = SASDGetValue(gSaSc, rcode, "RET_CODE")

   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "กลุ่ม-ประเภทเครื่องจักร") Then GoTo BEFORE_EXIT
   

   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   
   RowCount = val(sData)
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, RowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(CONST_EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(CONST_RENT_GROUP_CODE, "RENT_GROUP_CODE")
   Call cls.SetValue(CONST_RENT_GROUP_NAME, "RENT_GROUP_NAME")
   
   If RowCount < 1 Then GoTo BEFORE_EXIT
   

   ReDim pdata(CONST_COL_COUNT - 1) As String
   
  ' pFlagChkAll = False
   
   For i = 1 To RowCount

      pTmpEqTypeCode = cls.GetValue(CONST_EQ_TYPE_CODE)
      pTmpRentGroupCode = cls.GetValue(CONST_RENT_GROUP_CODE)
      
      For j = 1 To mCodeForCheckbox.ItemCount
         pTmpCode1 = mCodeForCheckbox(j, 1)
         pTmpEqTypCodeFromArray = Mid$(pTmpCode1, 1, 2)
         pTmpRentGroupCodeFromArray = Mid$(pTmpCode1, 4, 2)
          
         If pTmpEqTypeCode = pTmpEqTypCodeFromArray And pTmpRentGroupCode = pTmpRentGroupCodeFromArray Then
            pdata(0) = Check_True
            Exit For
         Else
            pdata(0) = Check_False
            'pFlagChkAll = True
         End If
         
      Next j

      pdata(CONST_SEQ_NUMBER + 1) = i
      pdata(CONST_EQ_TYPE_CODE + 1) = pTmpEqTypeCode
      pdata(CONST_RENT_GROUP_CODE + 1) = pTmpRentGroupCode
      pdata(CONST_RENT_GROUP_NAME + 1) = cls.GetValue(CONST_RENT_GROUP_NAME)
           
      mArray.Add pdata
   Next i
   
   mGridEX.Rebind
   cmdChoose.enabled = True
   

   
   LoadData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function




