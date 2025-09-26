VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS174 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6300
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   8820
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6300
   ScaleWidth      =   8820
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cboEng_id 
      Height          =   315
      ItemData        =   "frmEMSS174.frx":0000
      Left            =   780
      List            =   "frmEMSS174.frx":0002
      TabIndex        =   0
      Top             =   120
      Width           =   2145
   End
   Begin VB.TextBox txtChar 
      Height          =   330
      Left            =   3045
      MaxLength       =   50
      TabIndex        =   1
      Top             =   120
      Width           =   5655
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
      Left            =   7470
      TabIndex        =   4
      Top             =   5820
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5175
      Left            =   120
      TabIndex        =   2
      Top             =   600
      Width           =   8580
      _ExtentX        =   15134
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
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS174.frx":0004
      FormatStyle(2)  =   "frmEMSS174.frx":0160
      FormatStyle(3)  =   "frmEMSS174.frx":0210
      FormatStyle(4)  =   "frmEMSS174.frx":02C4
      FormatStyle(5)  =   "frmEMSS174.frx":039C
      FormatStyle(6)  =   "frmEMSS174.frx":0454
      ImageCount      =   0
      PrinterProperties=   "frmEMSS174.frx":0534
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
Attribute VB_Name = "frmEMSS174"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS174"
Private Const SCREEN_ID = "EMSS174"
Private Const TITLE_NAME = "ข้อมูลบริษัทประกันภัย"

Private Const CONST_COL_COUNT = 4
Private Const CONST_SEQ_NO = 0
Private Const CONST_COMPANY_CODE = 1
Private Const CONST_COMPANY_NAME = 2
Private Const CONST_STATUS = 3

Private mlRowCount As Long
Private msData() As String

Private mGridEX As CGridEX
Private mArray As CgrdArray

Private mFromLoad As Boolean
Private mEQ_CAP_CODE As String
Private mCOMPANY_CODE As String
Private mCOMPANY_NAME As String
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

Public Property Get COMPANY_CODE() As String
On Error GoTo ErrHandle

   COMPANY_CODE = mCOMPANY_CODE
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EQ_CAP_CODE")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EQ_CAP_CODE", gErrhandler.LastErrMsg
End Property

Public Property Let COMPANY_CODE(ByVal pData As String)
On Error GoTo ErrHandle

   mCOMPANY_CODE = pData
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_COMPANY_CODE")
   Err.Raise gErrhandler.LastErrNo, "PropLet_COMPANY_CODEE", gErrhandler.LastErrMsg
End Property

Public Property Get COMPANY_NAME() As String
On Error GoTo ErrHandle

   COMPANY_NAME = mCOMPANY_NAME
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_COMPANY_NAME")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EQ_COMPANY_NAME", gErrhandler.LastErrMsg
End Property

Public Property Let COMPANY_NAME(ByVal pData As String)
On Error GoTo ErrHandle

   mCOMPANY_NAME = pData
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_COMPANY_NAME")
   Err.Raise gErrhandler.LastErrNo, "PropLet_COMPANY_NAME", gErrhandler.LastErrMsg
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
         cmdChoose.enabled = True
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
      mCOMPANY_CODE = mArray.Data(grdData.RowIndex(grdData.row), 1)
      mCOMPANY_NAME = mArray.Data(grdData.RowIndex(grdData.row), 2)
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
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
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
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   m_Cancel = True
   mFromLoad = True
   Call ShowList_Combo
   Call initGrid
   If mFromLoad Then
      cboEng_id.listindex = 0
      If Not LoadData() Then
         txtChar.Text = ""
         mArray.Clear
         mGridEX.Rebind
         m_FRMCancel = True
         cmdChoose.enabled = True
         GoTo BEFORE_EXIT
      Else
         m_FRMCancel = False
         mFromLoad = False
         cmdChoose.enabled = True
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
   
      .AddItem "ตามรหัสประกันภัย"
      .AddItem "ตามชื่อประกันภัย"
      .listindex = 1
      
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

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdData, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบริษัทประกันภัย", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อบริษัทประกันภัย", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้งาน", 1, jgexAlignCenter)
m_TotalWidth = 16

Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 450)


Call mArray.init(CONST_COL_COUNT)
Call mGridEX.InitObject(grdData, mArray, , False)

grdData.Columns(CONST_SEQ_NO + 1).Width = 555
grdData.Columns(CONST_COMPANY_CODE + 1).Width = 1770
grdData.Columns(CONST_COMPANY_NAME + 1).Width = 5235
grdData.Columns(CONST_STATUS + 1).Width = 705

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
   Dim pData() As String
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim i As Long

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_CompanyCode As String
   Dim out_CompanyName As String
   Dim out_Status As String
   

   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_CompanyCode As Long
   Dim lng_CompanyName As Long
   Dim lng_Status As Long

   Dim blnEOF As Boolean

   LoadData = False

   mArray.Clear
   mGridEX.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, "E1_LstInsurCompany", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_CompanyCode = SASDGetValue(gSaSc, rcode, "INSUR_COP_CODE")
   out_CompanyName = SASDGetValue(gSaSc, rcode, "INSUR_COP_NAME")
   out_Status = SASDGetValue(gSaSc, rcode, "STATUS")

   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   lng_CompanyCode = 1
   lng_CompanyName = 1
   lng_Status = 1

   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To Rowcount - 1
      pData(CONST_COMPANY_CODE) = Trim$(GetParam(out_CompanyCode, lng_CompanyCode, blnEOF))
      pData(CONST_COMPANY_NAME) = Trim$(GetParam(out_CompanyName, lng_CompanyName, blnEOF))
      pData(CONST_STATUS) = Trim$(GetParam(out_Status, lng_Status, blnEOF))

      If pData(CONST_STATUS) = "Y" Then
         pData(CONST_SEQ_NO) = mArray.ItemCount + 1
         pData(CONST_STATUS) = "ใช้งาน"
         mArray.Add pData
      End If
   Next i

   mGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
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
   Set frmEMSS131 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

 
   If Not mArray Is Nothing Then
      If mArray.ItemCount > 0 Then
         mCOMPANY_CODE = mArray.Data(grdData.RowIndex(grdData.row), 1)
         mCOMPANY_NAME = mArray.Data(grdData.RowIndex(grdData.row), 2)
         m_Cancel = False
      Else
         m_Cancel = True
      End If
   End If

   Unload Me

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
         mCOMPANY_CODE = mArray.Data(grdData.RowIndex(grdData.row), 1)
         mEQ_CAP_CODE = mArray.Data(grdData.RowIndex(grdData.row), 2)
         mCOMPANY_NAME = mArray.Data(grdData.RowIndex(grdData.row), 4)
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
      If cboEng_id.listindex = 0 Then
         lCol = 2
      ElseIf cboEng_id.listindex = 1 Then
         lCol = 4
      End If
      grdData.row = mArray.FindPattern(lCol, sDatasearch)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChar_KeyUp")
   Err.Raise gErrhandler.LastErrNo, "txtChar_KeyUp", gErrhandler.LastErrMsg
End Sub
