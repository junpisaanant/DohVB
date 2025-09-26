VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS175_2 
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
      Column(1)       =   "frmEMSS175_2.frx":0000
      Column(2)       =   "frmEMSS175_2.frx":017C
      Column(3)       =   "frmEMSS175_2.frx":0298
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS175_2.frx":03BC
      FormatStyle(2)  =   "frmEMSS175_2.frx":0518
      FormatStyle(3)  =   "frmEMSS175_2.frx":05C8
      FormatStyle(4)  =   "frmEMSS175_2.frx":067C
      FormatStyle(5)  =   "frmEMSS175_2.frx":0754
      FormatStyle(6)  =   "frmEMSS175_2.frx":080C
      ImageCount      =   0
      PrinterProperties=   "frmEMSS175_2.frx":08EC
   End
End
Attribute VB_Name = "frmEMSS175_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS175_2"
Private Const SCREEN_ID = "EMSS175_2"
Private Const TITLE_NAME = "ค้นหากลุ่มกรอบอัตรากำลังเครื่องจักรกล"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String
Private Enum COL
   seq = 0
   GRP_NAME
   EQ_DESCRIPTION
   RENT_GROUP_NAME
   EQ_FRAME_GRP_ID
   EQ_FRAME_GRP_NAME
   EQ_FRAME_GRP_DESC
   EQ_TYPE_CODE
   RENT_GROUP_CODE
   count
End Enum
Private sGrpName  As String
Private mEqFrameID  As String
Private mEqFrameGrpID  As String
Private m_Cancel As Boolean

Public Property Get pEQ_FRAME_GRP_ID() As String
   pEQ_FRAME_GRP_ID = mEqFrameGrpID
End Property

Public Property Get mGRP_NAME() As String
   mGRP_NAME = sGrpName
End Property
Public Property Get Cancel() As Boolean
   Cancel = m_Cancel
End Property
Public Property Let mEQ_FRAME_ID(val As String)
   mEqFrameID = val
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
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
Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   If Not MyChooseClick Then GoTo BEFORE_EXIT
   Unload Me
   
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
   cmdChoose.enabled = LoadData
   m_Cancel = True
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
   Set frmEMSS175_2 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub


Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If Not MyChooseClick Then GoTo BEFORE_EXIT
   Me.Hide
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

   If KeyCode = 13 Then
      If Not MyChooseClick Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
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

Call Grid_Init_Default(grdData, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสกลุ่มกรอบ", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสกลุ่มเครื่องจักรกล", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อกลุ่มเครื่องจักรกล", 3, jgexAlignLeft)

m_TotalWidth = 8
   
Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

Call mArray.init(COL.count)
Call mGridEX.InitObject(grdData, mArray, , False)

mGridEX.AutoSortColumn = False
mGridEX.NotColumnResize = True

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
Dim pCode As String
Dim pdata() As String
Dim RowCount As Long
Dim oldGrpName As String
Dim cls As clsPipeData
Dim count As Long
Dim i As Long

   LoadData = False
   
   mArray.Clear
   pSASD = gSaSc.SASDAlloc

   'input Data
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_ID", mEqFrameID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_LstFrameRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
    
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, RowPipe, RowCount, COL.count, rcode) Then GoTo BEFORE_EXIT
   count = 1
   For i = 0 To RowCount - 1
      ReDim pdata(COL.count) As String
      Call cls.SetValue(i, "RECORD")
      
      pdata(COL.EQ_FRAME_GRP_ID) = cls.GetValue(i)
      pdata(COL.EQ_FRAME_GRP_NAME) = cls.GetValue(i)
      pdata(COL.EQ_FRAME_GRP_DESC) = cls.GetValue(i)
      pdata(COL.EQ_TYPE_CODE) = cls.GetValue(i)
      pdata(COL.RENT_GROUP_CODE) = cls.GetValue(i)
      pdata(COL.RENT_GROUP_NAME) = cls.GetValue(i)
      pdata(COL.EQ_DESCRIPTION) = pdata(COL.EQ_TYPE_CODE) & "-" & pdata(COL.RENT_GROUP_CODE)
      
      
      If oldGrpName <> pdata(COL.EQ_FRAME_GRP_NAME) Then
         
         pdata(COL.GRP_NAME) = pdata(COL.EQ_FRAME_GRP_NAME)
         pdata(COL.seq) = count
         oldGrpName = pdata(COL.EQ_FRAME_GRP_NAME)
         count = count + 1
      Else
         pdata(COL.GRP_NAME) = ""
         pdata(COL.seq) = ""
      End If
      
      
      
      mArray.Add pdata
      
   Next i

   LoadData = True
   
BEFORE_EXIT:
   mGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function



Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle

   MyChooseClick = False
   mEqFrameGrpID = mArray(grdData.row, COL.EQ_FRAME_GRP_ID)
   sGrpName = mArray(grdData.row, COL.EQ_FRAME_GRP_NAME)
   m_Cancel = False

   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function


