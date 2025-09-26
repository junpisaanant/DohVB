VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS738 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลรหัสสมรรถนะ"
   ClientHeight    =   6300
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10710
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6300
   ScaleWidth      =   10710
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cboEng_id 
      Height          =   315
      ItemData        =   "frmEMSS738.frx":0000
      Left            =   780
      List            =   "frmEMSS738.frx":0002
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   120
      Width           =   2640
   End
   Begin VB.TextBox txtChar 
      Height          =   330
      Left            =   3540
      MaxLength       =   50
      TabIndex        =   1
      Top             =   120
      Width           =   7005
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   3
      Top             =   5820
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9360
      TabIndex        =   4
      Top             =   5820
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5175
      Left            =   120
      TabIndex        =   2
      Top             =   600
      Width           =   10425
      _ExtentX        =   18389
      _ExtentY        =   9128
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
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
      ColumnsCount    =   5
      Column(1)       =   "frmEMSS738.frx":0004
      Column(2)       =   "frmEMSS738.frx":0164
      Column(3)       =   "frmEMSS738.frx":02B4
      Column(4)       =   "frmEMSS738.frx":03FC
      Column(5)       =   "frmEMSS738.frx":0524
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS738.frx":0644
      FormatStyle(2)  =   "frmEMSS738.frx":07A0
      FormatStyle(3)  =   "frmEMSS738.frx":0850
      FormatStyle(4)  =   "frmEMSS738.frx":0904
      FormatStyle(5)  =   "frmEMSS738.frx":09DC
      FormatStyle(6)  =   "frmEMSS738.frx":0A94
      ImageCount      =   0
      PrinterProperties=   "frmEMSS738.frx":0B74
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   300
      TabIndex        =   5
      Top             =   150
      Width           =   345
   End
End
Attribute VB_Name = "frmEMSS738"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS738"
Private Const SCREEN_ID = "EMSS738"
Private Const TITLE_NAME = "ข้อมูลรหัสสมรรถนะ"
Private mlRowCount As Long
Private msData() As String

Private mGridEX As CGridEX
Private mArray As CgrdArray

Private mFromLoad As Boolean
Private mEQ_CAP_CODE As String
Private mEQ_TYPE_CODE As String
Private mEQ_CAP_NAME As String
Private mSTATUS As String
Private m_Cancel As Boolean
Private m_FRMCancel As Boolean
Private m_OPTION_STATUS As Boolean
Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property
Public Property Get LoadFormCancel() As Boolean
        LoadFormCancel = m_FRMCancel
End Property
Public Property Get SelectCancel() As Boolean
On Error GoTo ErrHandle

        SelectCancel = m_Cancel
        
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SelectCancel")
   Err.Raise gErrhandler.LastErrNo, "PropGet_SelectCancel", gErrhandler.LastErrMsg
End Property

Public Property Get EQ_CAP_CODE() As String
On Error GoTo ErrHandle

   EQ_CAP_CODE = mEQ_CAP_CODE
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EQ_CAP_CODE")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EQ_CAP_CODE", gErrhandler.LastErrMsg
End Property

Public Property Let EQ_CAP_CODE(ByVal pData As String)
On Error GoTo ErrHandle

   mEQ_CAP_CODE = pData
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_EQ_CAP_CODE")
   Err.Raise gErrhandler.LastErrNo, "PropLet_EQ_CAP_CODE", gErrhandler.LastErrMsg
End Property

Public Property Get EQ_TYPE_CODE() As String
On Error GoTo ErrHandle

   EQ_TYPE_CODE = mEQ_TYPE_CODE
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EQ_TYPE_CODE")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EQ_TYPE_CODE", gErrhandler.LastErrMsg
End Property

Public Property Let EQ_TYPE_CODE(ByVal pData As String)
On Error GoTo ErrHandle

   mEQ_TYPE_CODE = pData
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_EQ_TYPE_CODE")
   Err.Raise gErrhandler.LastErrNo, "PropLet_EQ_TYPE_CODE", gErrhandler.LastErrMsg
End Property

Public Property Get EQ_CAP_NAME() As String
On Error GoTo ErrHandle

   EQ_CAP_NAME = mEQ_CAP_NAME
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EQ_CAP_NAME")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EQ_CAP_NAME", gErrhandler.LastErrMsg
End Property

Public Property Let EQ_CAP_NAME(ByVal pData As String)
On Error GoTo ErrHandle

   mEQ_CAP_NAME = pData
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_EQ_CAP_NAME")
   Err.Raise gErrhandler.LastErrNo, "PropLet_EQ_CAP_NAME", gErrhandler.LastErrMsg
End Property

Public Property Get STATUS() As String
On Error GoTo ErrHandle

   STATUS = mSTATUS
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_STATUS")
   Err.Raise gErrhandler.LastErrNo, "PropGet_STATUS", gErrhandler.LastErrMsg
End Property

Public Property Let STATUS(ByVal pData As String)
On Error GoTo ErrHandle

   mSTATUS = pData
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_STATUS")
   Err.Raise gErrhandler.LastErrNo, "PropLet_STATUS", gErrhandler.LastErrMsg
End Property

Private Sub cboEng_id_Click()
On Error GoTo ErrHandle

   If Not mFromLoad Then
      If Not LoadData() Then
         txtChar.Text = ""
         mArray.Clear
         mGridEX.Rebind
         txtChar.SetFocus
      Else
         txtChar.Text = ""
         txtChar.SetFocus
         cmdChoose.Enabled = True
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboEng_id_Click")
   Err.Raise gErrhandler.LastErrNo, "cboEng_id_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle


   If mArray.ItemCount <> 0 Then
      mEQ_TYPE_CODE = mArray.Data(grdData.RowIndex(grdData.Row), 1)
      mEQ_CAP_CODE = mArray.Data(grdData.RowIndex(grdData.Row), 2)
      mEQ_CAP_NAME = mArray.Data(grdData.RowIndex(grdData.Row), 4)
      m_Cancel = False
      Unload Me
   Else
      Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboEng_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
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

   m_Cancel = True
'   Unload Me
   Call DoEnd
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   mLock.UnlockUI
   txtChar.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   Err.Raise gErrhandler.LastErrNo, "Form_Activate", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   m_Cancel = True
   mFromLoad = True
   Call ShowList_Combo
   Call InitGrid
   If mFromLoad Then
      cboEng_id.ListIndex = 0
      If Not LoadData() Then
         txtChar.Text = ""
         mArray.Clear
         mGridEX.Rebind
         m_FRMCancel = True
         cmdChoose.Enabled = True
         GoTo BEFORE_EXIT
      Else
         m_FRMCancel = False
         mFromLoad = False
         cmdChoose.Enabled = True
      End If
   End If
   Screen.MousePointer = vbDefault
   Call CenterForm(Me)
   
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
Private Sub ShowList_Combo()
On Error GoTo ErrHandle
   With cboEng_id
   
      .AddItem "ตามรหัสสมรรถนะ"
      .AddItem "ตามชื่อสมรรถนะ"
      .ListIndex = 1
      
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowList_Combo")
   Err.Raise gErrhandler.LastErrNo, "ShowList_Combo", gErrhandler.LastErrMsg
End Sub

Private Sub GridMake1_UnboundReadData(ByVal RowIndex As Long, ByVal Bookmark As Variant, ByVal Values As GridEX20.JSRowData)
Dim lX As Long

   For lX = 1 To 4
      Values(lX) = msData(lX, RowIndex)
   Next
End Sub

Private Sub DoEnd()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoEnd")
   Err.Raise gErrhandler.LastErrNo, "DoEnd", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdData, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสเครื่องจักรกล", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสสมรรถนะ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกล", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อสมรรถนะ", 6, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้งาน", 1, jgexAlignCenter)
m_TotalWidth = 16

Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 450)

Call mArray.Init(7)
Call mGridEX.InitObject(grdData, mArray, , False)

mGridEX.ColumnFormat(1) = cfNone
mGridEX.ColumnFormat(2) = cfNone
mGridEX.ColumnFormat(3) = cfNone
mGridEX.ColumnFormat(4) = cfNone
mGridEX.ColumnFormat(5) = cfNone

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
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim pData(7) As String
Dim i As Long
Dim sOption As String

If cboEng_id.ListIndex = 0 Then
   sOption = 2
ElseIf cboEng_id.ListIndex = 1 Then
   sOption = 1
End If

LoadData = False

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", sOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", mEQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   If mSTATUS <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "STATUS", mSTATUS) Then GoTo BEFORE_EXIT
   End If

'   rcode = gSASc.CallService("E1_LstEquipCap", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E1_LstEquipCap", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "รหัสสมรรถนะ") Then GoTo BEFORE_EXIT


   'Output Data
   mArray.Clear
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   Rowcount = val(sData)
   For i = 0 To Rowcount - 1
      pData(0) = val(i) + 1
      pData(1) = SASDGetValue_Array(gSASc, rcode, "EQ_TYPE_CODE", i)
      pData(2) = SASDGetValue_Array(gSASc, rcode, "EQ_CAP_CODE", i)
      pData(3) = SASDGetValue_Array(gSASc, rcode, "EQ_TYPE_NAME", i)
      pData(4) = SASDGetValue_Array(gSASc, rcode, "EQ_CAP_NAME", i)
      Select Case SASDGetValue_Array(gSASc, rcode, "STATUS", i)
      Case "Y"
         pData(5) = "ใช้"
      Case "N"
         pData(5) = "ยกเลิก"
      End Select
      If m_OPTION_STATUS Then
         If pData(5) = "ใช้" Then mArray.Add pData
      Else
         mArray.Add pData
      End If
   Next i
   mGridEX.Rebind
   
   If mArray.ItemCount = 0 Then
      Call MsgBox(GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION)
      cmdChoose.Enabled = False
      GoTo BEFORE_EXIT
   End If

   LoadData = True

   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS738 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If mArray.ItemCount <> 0 Then
      mEQ_TYPE_CODE = mArray.Data(grdData.RowIndex(grdData.Row), 1)
      mEQ_CAP_CODE = mArray.Data(grdData.RowIndex(grdData.Row), 2)
      mEQ_CAP_NAME = mArray.Data(grdData.RowIndex(grdData.Row), 4)
      m_Cancel = False
      Unload Me
   Else
      Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboEng_id.SetFocus
      GoTo BEFORE_EXIT
   End If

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
      If mArray.ItemCount <> 0 Then
         mEQ_TYPE_CODE = mArray.Data(grdData.RowIndex(grdData.Row), 1)
         mEQ_CAP_CODE = mArray.Data(grdData.RowIndex(grdData.Row), 2)
         mEQ_CAP_NAME = mArray.Data(grdData.RowIndex(grdData.Row), 4)
         m_Cancel = False
         Unload Me
      Else
         Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         cboEng_id.SetFocus
         GoTo BEFORE_EXIT
      End If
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

Private Sub txtChar_GotFocus()
On Error GoTo ErrHandle
'   Call SetHighLightTextBox(txtChar)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChar_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtChar_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtChar_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim lCol As Long
Dim sDatasearch As String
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
   Call gErrhandler.LogError(MODULE_NAME, "txtChar_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChar_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim lCol As Long
Dim sDatasearch As String

   If mArray.ItemCount = 0 Then GoTo BEFORE_EXIT

   If KeyCode <> 13 Then
      sDatasearch = txtChar.Text
      If cboEng_id.ListIndex = 0 Then
         lCol = 2
      ElseIf cboEng_id.ListIndex = 1 Then
         lCol = 4
      End If
      grdData.Row = mArray.FindPattern(lCol, sDatasearch)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChar_KeyUp")
   Err.Raise gErrhandler.LastErrNo, "txtChar_KeyUp", gErrhandler.LastErrMsg
End Sub
