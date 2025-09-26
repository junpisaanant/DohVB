VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS230 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5625
   ClientLeft      =   4110
   ClientTop       =   3390
   ClientWidth     =   9315
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5625
   ScaleWidth      =   9315
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cboEng_id 
      Height          =   315
      ItemData        =   "frmEMSS230.frx":0000
      Left            =   645
      List            =   "frmEMSS230.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   120
      Width           =   1920
   End
   Begin VB.TextBox txtChar 
      Height          =   330
      Left            =   2625
      TabIndex        =   0
      Top             =   120
      Width           =   6570
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   5205
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7950
      TabIndex        =   2
      Top             =   5205
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4635
      Left            =   120
      TabIndex        =   5
      Top             =   480
      Width           =   9060
      _ExtentX        =   15981
      _ExtentY        =   8176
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
      Column(1)       =   "frmEMSS230.frx":002B
      Column(2)       =   "frmEMSS230.frx":0183
      Column(3)       =   "frmEMSS230.frx":02FB
      Column(4)       =   "frmEMSS230.frx":044B
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS230.frx":056B
      FormatStyle(2)  =   "frmEMSS230.frx":06C7
      FormatStyle(3)  =   "frmEMSS230.frx":0777
      FormatStyle(4)  =   "frmEMSS230.frx":082B
      FormatStyle(5)  =   "frmEMSS230.frx":0903
      FormatStyle(6)  =   "frmEMSS230.frx":09BB
      ImageCount      =   0
      PrinterProperties=   "frmEMSS230.frx":0A9B
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   165
      TabIndex        =   3
      Top             =   150
      Width           =   345
   End
End
Attribute VB_Name = "frmEMSS230"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS230"
Private Const SCREEN_ID = "EMSS230"
Private mAgrd As CgrdArray
Private mGrdData As CGridEX
Private Const C_COLUMN = 4
Private Const C_SEQ = 0
Private Const C_EQ_TYPE_CODE = 1
Private Const C_EQ_GROUP_CODE = 2
Private Const C_EQ_GROUP_DESC = 3
Private Const TITLE_NAME = "ค้นหากลุ่มประเภทเครื่องจักรกลเอกชน"
Private mDataNotFound As Boolean
Private mCancel As Boolean
Private mFromLoad As Boolean
Private mEqTypeCode As String
Private mCode As String
Private mDesc As String
Private mStatus As String

Public Property Let Status(pValue As String)
   mStatus = pValue
End Property

Public Property Get DataNotFound() As Boolean
   DataNotFound = mDataNotFound
End Property
Public Property Let EqTypeCode(pValue As String)
   mEqTypeCode = pValue
   If Not E2_LstPrivateEqTypeNum Then
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
End Property

Public Property Get EqTypeCode() As String
   EqTypeCode = mEqTypeCode
End Property

Public Property Get Code() As String
   Code = mCode
End Property

Public Property Get Desc() As String
   Desc = mDesc
End Property

Public Property Get Cancel() As Boolean
   Cancel = mCancel
End Property

Private Sub cboEng_id_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not mFromLoad Then
      If Not E2_LstPrivateEqTypeNum Then
         txtChar.Text = ""
         mAgrd.Clear
         mGrdData.Rebind
         mLock.UnlockUI
         txtChar.SetFocus
         cmdChoose.enabled = False
      Else
         If txtChar.enabled = False Then txtChar.enabled = True
         txtChar.Text = ""
         mLock.UnlockUI
         txtChar.SetFocus
         cmdChoose.enabled = True
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboEng_id_Click")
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
   mEqTypeCode = mAgrd.Data(grdData.Row, C_EQ_TYPE_CODE)
   mCode = mAgrd.Data(grdData.Row, C_EQ_GROUP_CODE)
   mDesc = mAgrd.Data(grdData.Row, C_EQ_GROUP_DESC)
   mCancel = False
   Unload Me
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

Private Sub cmdEnd_Click()
On Error GoTo ErrHandle
   mCancel = True
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function E2_LstPrivateEqTypeNum() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sCode As String
Dim sOutput As String
Dim pRecord As Long
Dim i As Long
Dim pData() As String
   mDataNotFound = True
   E2_LstPrivateEqTypeNum = False
   pSASD = gSASc.SASDAlloc
         
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sCode = Trim$(txtChar.Text)
   'input Data
   
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", cboEng_id.listindex + 1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", mEqTypeCode) Then GoTo BEFORE_EXIT
   If Len(mStatus) > 0 Then
      If mStatus <> "A" Then
         If Not SASDAddVar(gSASc, pSASD, "STATUS", mStatus) Then GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDAddVar(gSASc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT
   End If
   
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

'   rcode = gSASc.CallService("E2_LstPrivateEqTypeNum", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbExclamation, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_LstPrivateEqTypeNum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = val(gSASc.SASDGetValue(rcode, "RET_CODE"))
   pRecord = val(gSASc.SASDGetValue(rcode, "ROW_COUNT"))
   
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   
   mAgrd.Clear
   If pRecord > 0 Then
      mDataNotFound = False
   End If
   For i = 0 To pRecord - 1
      pData = Split(i + 1 & "|" & gSASc.SASDGetValue(rcode, "RECORD[" & i & "]"), "|")
      Call mAgrd.Add(pData())
   Next i
   mGrdData.Rebind
   E2_LstPrivateEqTypeNum = True
   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_LstPrivateEqTypeNum")
   Err.Raise gErrhandler.LastErrNo, "E2_LstPrivateEqTypeNum", gErrhandler.LastErrMsg
   Resume
End Function

Private Sub Form_Load()
   mFromLoad = True
   Set mLock = New clsLockUI
   Set mAgrd = New CgrdArray
   Set mGrdData = New CGridEX
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True)
   Call mAgrd.Init(C_COLUMN)
   Call mGrdData.InitObject(grdData, mAgrd, , False)
   If mFromLoad Then
      cboEng_id.listindex = 1
      mFromLoad = False
   End If
End Sub

Private Sub cmdAdd_Click()
   Call SetButton(Add, frmEMSS230)
End Sub

Private Sub cmdCancel_Click()
   Call SetButton(Initial, frmEMSS230)
End Sub

Private Sub cmdEdit_Click()
   Call SetButton(Edit, frmEMSS230)
End Sub

Private Sub cmdExit_Click()
  Unload Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mAgrd = Nothing
   Set mGrdData = Nothing
   Set frmEMSS230 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_DblClick()
   mEqTypeCode = mAgrd.Data(grdData.Row, C_EQ_TYPE_CODE)
   mCode = mAgrd.Data(grdData.Row, C_EQ_GROUP_CODE)
   mDesc = mAgrd.Data(grdData.Row, C_EQ_GROUP_DESC)
   mCancel = False
   Unload Me
End Sub

Private Sub txtChar_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim lCol As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = vbKeyReturn Then
      If mAgrd.ItemCount = 0 Then
         KeyCode = 0
         GoTo BEFORE_EXIT
      End If
      KeyCode = 0
      mCode = mAgrd.Data(grdData.Row, C_EQ_GROUP_CODE)
      mDesc = mAgrd.Data(grdData.Row, C_EQ_GROUP_DESC)
      mCancel = False
      Unload Me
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mAgrd.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   If KeyCode <> vbKeyReturn Then
      sDatasearch = Trim$(txtChar.Text)
      If cboEng_id.listindex = 0 Then
         lCol = 2
      ElseIf cboEng_id.listindex = 1 Then
         lCol = 3
      End If
      grdData.Row = mAgrd.FindPattern(lCol, Trim$(sDatasearch))
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtChar_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
