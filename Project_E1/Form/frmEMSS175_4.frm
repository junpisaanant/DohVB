VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS175_4 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6420
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10485
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6420
   ScaleWidth      =   10485
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9120
      TabIndex        =   2
      Top             =   6000
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   1
      Top             =   6000
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5835
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   10335
      _ExtentX        =   18230
      _ExtentY        =   10292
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
      ColumnsCount    =   3
      Column(1)       =   "frmEMSS175_4.frx":0000
      Column(2)       =   "frmEMSS175_4.frx":017C
      Column(3)       =   "frmEMSS175_4.frx":0298
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS175_4.frx":03BC
      FormatStyle(2)  =   "frmEMSS175_4.frx":0518
      FormatStyle(3)  =   "frmEMSS175_4.frx":05C8
      FormatStyle(4)  =   "frmEMSS175_4.frx":067C
      FormatStyle(5)  =   "frmEMSS175_4.frx":0754
      FormatStyle(6)  =   "frmEMSS175_4.frx":080C
      ImageCount      =   0
      PrinterProperties=   "frmEMSS175_4.frx":08EC
   End
End
Attribute VB_Name = "frmEMSS175_4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS175_4"
Private Const SCREEN_ID = "EMSS175_4"
Private Const TITLE_NAME = "เลือกกลุ่มกรอบอัตรากำลังเครื่องจักรกล"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String

Private Enum COL
   CHK = 0
   seq
   EQ_FRAME_GRP_NAME
   EQ_FRAME_GRP_DESC
   EQ_FRAME_GRP_ID
   count
End Enum

Private mNotChkBox As Boolean
Private mCOLUMN_COUNT_CODE As Long
Private mArrayRentGroup As CgrdArray
Private mCodeForCheckbox As CgrdArray
Private m_Cancel As Boolean
Private mEqFrameID As String
Private mGrpName As String
Private mGrpDesc As String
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
Public Property Get GRP_NAME() As String
   GRP_NAME = mGrpName
End Property
Public Property Get GRP_DESC() As String
   GRP_DESC = mGrpDesc
End Property
Public Property Get Cancel() As Boolean
   Cancel = m_Cancel
End Property
Public Property Let gEQ_FRAME_ID(val As String)
   mEqFrameID = val
End Property

Public Property Let NOT_CHKBOX(val As Boolean)
   mNotChkBox = val
End Property



Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   If Not MyChooseClick Then GoTo BEFORE_EXIT

   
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


Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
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



Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS175_2 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub




Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdData, False, True, True)
If Not mNotChkBox Then
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
End If
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสกลุ่มกรอบ", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อกลุ่มกรอบอัตรากำลัง", 3, jgexAlignLeft)

m_TotalWidth = 6
   
Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

Call mArray.init(COL.count)
Call mGridEX.InitObject(grdData, mArray, , False)

mGridEX.AutoSortColumn = False
mGridEX.NotColumnResize = True
If Not mNotChkBox Then
   grdData.AllowEdit = True
End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pCode As String
Dim pdata() As String
Dim RowCount As Long
Dim tmpName As String
Dim cls As clsPipeData
Dim i As Long
Dim j As Long
Dim adjIndex As Long
   LoadData = False

   mArray.Clear
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_ID", mEqFrameID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_LstFrameGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT


   pCode = SASDGetValue(gSaSc, rcode, "RET_CODE")

   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "กรอบอัตรากำลังเครื่องจักรกล") Then GoTo BEFORE_EXIT
   

   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   
   RowCount = val(sData)
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, RowPipe, RowCount, COL.count, rcode) Then GoTo BEFORE_EXIT

   adjIndex = 0
   If mNotChkBox Then adjIndex = 1
   
   If RowCount < 1 Then GoTo BEFORE_EXIT
      
   For i = 0 To RowCount - 1
      ReDim pdata(COL.count) As String
      Call cls.SetValue(i, "RECORD")
         
      
      
      pdata(COL.seq - adjIndex) = i + 1
      pdata(COL.EQ_FRAME_GRP_ID - adjIndex) = cls.GetValue(i)
      pdata(COL.EQ_FRAME_GRP_NAME - adjIndex) = cls.GetValue(i)
      pdata(COL.EQ_FRAME_GRP_DESC - adjIndex) = cls.GetValue(i)

           
      For j = 1 To mCodeForCheckbox.ItemCount
         tmpName = mCodeForCheckbox(j, 0)
         If tmpName = pdata(COL.EQ_FRAME_GRP_NAME) Then
            pdata(COL.CHK) = vbChecked
            Exit For
         Else
            pdata(COL.CHK) = vbUnchecked
         End If
      Next j
      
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


Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle
Dim mData() As String
Dim i As Long
Dim adjIndex As Long
   MyChooseClick = False
   
   
   adjIndex = 0
   If mNotChkBox Then adjIndex = 1
   
   If mArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   Set mArrayRentGroup = New CgrdArray
   Call mArrayRentGroup.init(COL.count)
   
   m_Cancel = False
   MyChooseClick = True
   
   For i = 1 To mArray.ItemCount
      'If mArray.data(i, 0) = Check_True Then
      ReDim mData(COL.count) As String
      
      If mNotChkBox Then
         i = grdData.row
         mData(COL.EQ_FRAME_GRP_DESC) = mArray.data(i, COL.EQ_FRAME_GRP_DESC - adjIndex)
         mData(COL.EQ_FRAME_GRP_NAME) = mArray.data(i, COL.EQ_FRAME_GRP_NAME - adjIndex)
         mData(COL.EQ_FRAME_GRP_ID) = mArray.data(i, COL.EQ_FRAME_GRP_ID - adjIndex)
         mArrayRentGroup.Add (mData)
         Exit For
      Else
         If val(mArray(i, COL.CHK)) <> 0 Then
            mData(COL.EQ_FRAME_GRP_DESC) = mArray.data(i, COL.EQ_FRAME_GRP_DESC)
            mData(COL.EQ_FRAME_GRP_NAME) = mArray.data(i, COL.EQ_FRAME_GRP_NAME)
            mData(COL.EQ_FRAME_GRP_ID) = mArray.data(i, COL.EQ_FRAME_GRP_ID)
            mArrayRentGroup.Add (mData)
         End If
      End If
   Next i
   
   Me.Hide
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function


Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   
   If Not mNotChkBox Then GoTo BEFORE_EXIT
   
   If Not MyChooseClick Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
