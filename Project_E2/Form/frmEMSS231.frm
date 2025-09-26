VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS231 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5625
   ClientLeft      =   105
   ClientTop       =   675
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
      ItemData        =   "frmEMSS231.frx":0000
      Left            =   630
      List            =   "frmEMSS231.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   120
      Width           =   1920
   End
   Begin VB.TextBox txtChar 
      Height          =   330
      Left            =   2580
      TabIndex        =   0
      Top             =   120
      Width           =   6615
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
      Left            =   7920
      TabIndex        =   2
      Top             =   5205
      Width           =   1275
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4635
      Left            =   120
      TabIndex        =   5
      Top             =   480
      Width           =   9090
      _ExtentX        =   16034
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
      ColumnsCount    =   5
      Column(1)       =   "frmEMSS231.frx":0029
      Column(2)       =   "frmEMSS231.frx":0181
      Column(3)       =   "frmEMSS231.frx":02F9
      Column(4)       =   "frmEMSS231.frx":0449
      Column(5)       =   "frmEMSS231.frx":0595
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS231.frx":06B5
      FormatStyle(2)  =   "frmEMSS231.frx":0811
      FormatStyle(3)  =   "frmEMSS231.frx":08C1
      FormatStyle(4)  =   "frmEMSS231.frx":0975
      FormatStyle(5)  =   "frmEMSS231.frx":0A4D
      FormatStyle(6)  =   "frmEMSS231.frx":0B05
      ImageCount      =   0
      PrinterProperties=   "frmEMSS231.frx":0BE5
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   120
      TabIndex        =   3
      Top             =   150
      Width           =   345
   End
End
Attribute VB_Name = "frmEMSS231"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS231"
Private Const SCREEN_ID = "EMSS231"
Private Const TITLE_NAME = "ค้นหากลุ่มสภาพเครื่องจักรกลเอกชน"


Private mAgrd As CgrdArray
Private mGrdData As CGridEX
Private Const C_COLUMN = 5
Private Const C_SEQ = 0
Private Const C_EQ_TYPE_CODE = 1
Private Const C_PR_EQ_TYPE_CODE = 2
Private Const C_PR_EQ_IND_CODE = 3
Private Const C_PR_EQ_IND_NAME = 4
                     
Private mCancel As Boolean
Private mFromLoad As Boolean
Private mCode As String
Private mDesc As String
Private mEqTypeCode As String
Private mPrEqTypeCode As String
Private mNotFound As Boolean
Private mStatus As String

Public Property Let Status(pValue As String)
   mStatus = pValue
End Property

Public Property Get NotFound() As Boolean
   NotFound = mNotFound
End Property
Public Property Let EqTypeCode(pValue As String)
   mEqTypeCode = pValue
   If Len(Trim$(mEqTypeCode)) = 0 Then
      GoTo BEFORE_EXIT
   End If
   If Not E2_LstPrivateEqIndNum Then
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
End Property

Public Property Let PrEqTypeCode(pValue As String)
   mPrEqTypeCode = pValue
End Property

Public Property Get PrEqTypeCode() As String
   PrEqTypeCode = mPrEqTypeCode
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
      If Not E2_LstPrivateEqIndNum Then
         txtChar.Text = ""
         txtChar.SetFocus
         mAgrd.Clear
         mGrdData.Rebind
         mLock.UnlockUI
         txtChar.SetFocus
         cmdChoose.enabled = False
      Else
         If txtChar.enabled = False Then txtChar.enabled = True
         mLock.UnlockUI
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
   mPrEqTypeCode = mAgrd.Data(grdData.Row, C_PR_EQ_TYPE_CODE)
   mCode = mAgrd.Data(grdData.Row, C_PR_EQ_IND_CODE)
   mDesc = mAgrd.Data(grdData.Row, C_PR_EQ_IND_NAME)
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mCancel = True
   Unload Me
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

Private Function E2_LstPrivateEqIndNum() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sCode As String
Dim sOutput As String
Dim pRecord As Long
Dim i As Long
Dim pData() As String
   E2_LstPrivateEqIndNum = False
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
   If Len(mPrEqTypeCode) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "PR_EQ_TYPE_CODE", mPrEqTypeCode) Then GoTo BEFORE_EXIT
   End If
   
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E2_LstPrivateEqIndNum", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbExclamation, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_LstPrivateEqIndNum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = val(gSASc.SASDGetValue(rcode, "RET_CODE"))
   pRecord = val(gSASc.SASDGetValue(rcode, "ROW_COUNT"))
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   'Output Data
   
   Call mAgrd.Clear
   For i = 0 To pRecord - 1
      pData = Split(i + 1 & "|" & gSASc.SASDGetValue(rcode, "RECORD[" & i & "]"), "|")
      Call mAgrd.Add(pData())
   Next i
   mGrdData.Rebind
   mNotFound = False
   E2_LstPrivateEqIndNum = True
   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_LstPrivateEqIndNum")
   Err.Raise gErrhandler.LastErrNo, "E2_LstPrivateEqIndNum", gErrhandler.LastErrMsg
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
   Call SetButton(Add, frmEMSS231)
End Sub

Private Sub cmdCancel_Click()
   Call SetButton(Initial, frmEMSS231)
End Sub

Private Sub cmdEdit_Click()
   Call SetButton(Edit, frmEMSS231)
End Sub

Private Sub cmdExit_Click()
  Unload Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mAgrd = Nothing
   Set mGrdData = Nothing
   Set frmEMSS231 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_DblClick()
   mPrEqTypeCode = mAgrd.Data(grdData.Row, C_PR_EQ_TYPE_CODE)
   mCode = mAgrd.Data(grdData.Row, C_PR_EQ_IND_CODE)
   mDesc = mAgrd.Data(grdData.Row, C_PR_EQ_IND_NAME)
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
      mCode = mAgrd.Data(grdData.Row, C_PR_EQ_IND_CODE)
      mDesc = mAgrd.Data(grdData.Row, C_PR_EQ_IND_NAME)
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
         lCol = C_PR_EQ_IND_CODE
      ElseIf cboEng_id.listindex = 1 Then
         lCol = C_PR_EQ_IND_NAME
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
