VERSION 5.00
Begin VB.Form frmEMSS184_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "สำเนาอัตรากำลัง"
   ClientHeight    =   1545
   ClientLeft      =   4005
   ClientTop       =   2205
   ClientWidth     =   5490
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1545
   ScaleWidth      =   5490
   Begin VB.Frame fraAdd 
      BackColor       =   &H00FFFFFF&
      Height          =   1035
      Left            =   30
      TabIndex        =   0
      Top             =   45
      Width           =   5370
      Begin VB.ComboBox cboFramePattern 
         Height          =   315
         Left            =   2040
         TabIndex        =   1
         Top             =   400
         Width           =   1815
      End
      Begin VB.Label lblFramePattern 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "จากอัตรากำลัง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   960
         TabIndex        =   4
         Top             =   450
         Width           =   975
      End
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "สำเนา"
      Height          =   375
      Left            =   30
      TabIndex        =   2
      Top             =   1095
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   4170
      TabIndex        =   3
      Top             =   1095
      Width           =   1230
   End
End
Attribute VB_Name = "frmEMSS184_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS184_1"
Private Const SCREEN_ID = "EMSS184_1"
Private Const TITLE_NAME = "สำเนาอัตรากำลัง"

Private Enum sTypeCommand
   command_Select = 1  'แสดงข้อมูล
   command_Clear = 2   'เปลี่ยนเงื่อนไข
End Enum

Private mConfirmOK As Boolean
Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private mFramePattern() As String

Private mEQ_FRAME_ID As String
Private mPatternID As String
Private mPatternName As String
Private mCountFramePattern As Long

Private m_Cancel As String

Private Const CONST_COL_COUNT = 4 ' [n]
Private Const CONST_SELECT = 0 ' [n]
Private Const CONST_ORG_CODE_SCODE = 1 ' [n]
Private Const CONST_Org_Name = 2 ' [n]
Private Const CONST_ORG_ID = 3 ' [n]

Public Property Let gEQ_FRAME_ID(pData As String)
   mEQ_FRAME_ID = pData
End Property

Public Property Get gPATTERN_ID() As String
   gPATTERN_ID = mPatternID
End Property
Public Property Get gPATTERN_NAME() As String
   gPATTERN_NAME = mPatternName
End Property

Public Property Get gConfirmOK() As Boolean
   gConfirmOK = mConfirmOK
End Property

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property

Private Sub InitCombo()
On Error GoTo ErrHandle
   
   If Not LoadDataCboFramePattern(cboFramePattern, mFramePattern(), mEQ_FRAME_ID, True, mCountFramePattern) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initCombo")
   Err.Raise gErrhandler.LastErrNo, "initCombo", gErrhandler.LastErrMsg
End Sub

Private Sub ChkSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ChkSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ListCheckBox(ByVal mCase As Integer)
On Error GoTo ErrHandle
Dim i As Long
  For i = 1 To mCArray.ItemCount
     mCArray.data(i, 0) = mCase
  Next
  
  mCGridEx.Rebind
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListCheckBox")
   Err.Raise gErrhandler.LastErrNo, "ListCheckBox", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOk_Click()
On Error GoTo ErrHandle
   Dim pComboIndex As Integer
   
   Dim i As Long

   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   pComboIndex = cboFramePattern.listindex
   If pComboIndex < 0 Then
      Call GetResMsg(0, GetMsg(Require_Data_Combo, lblFramePattern.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboFramePattern.enabled Then cboFramePattern.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   For i = 0 To mCountFramePattern - 1
      If i = pComboIndex Then
         mPatternID = mFramePattern(i, 0)
         mPatternName = mFramePattern(i, 1)
         Exit For
      End If
   Next i

m_Cancel = False
Unload Me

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

Private Function Insert_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String, sDataThai As String
Dim in_BUDGET_YEAR As String, in_ORG_ID As String
Dim in_BUDGET_YEAR_CLONE As String
Dim i As Long, lngRowCount As Long
Dim mServiceName As String
Dim sCaption As String
Insert_ToDB = False

sCaption = "ไม่สามารถสำเนาอัตรากำลังได้"


pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR_CLONE", in_BUDGET_YEAR_CLONE) Then GoTo BEFORE_EXIT

'ROW_COUNT

lngRowCount = 0
For i = 1 To mCArray.ItemCount
  If val(Trim$(mCArray.data(i, CONST_SELECT))) <> 0 Then
      in_ORG_ID = Trim$(mCArray.data(i, CONST_ORG_ID))
      If Not SASDAddVar_Array(gSaSc, pSASD, "ORG_ID", in_ORG_ID, lngRowCount) Then GoTo BEFORE_EXIT
      lngRowCount = lngRowCount + 1
  End If
Next

If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
If Not AddEXtra_Var(gSaSc, pSASD) Then GoTo BEFORE_EXIT

mServiceName = "E9_CloneEQFrame"
rcode = gSaSc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT_TRANSECTION)

If rcode <= 0 Then
   Call GetResMsg(0, sCaption, mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DUPLICATE_DATA Then

   sDataThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   If sDataThai <> "" Then
      sCaption = sCaption & " เนื่องจาก " & sDataThai
   End If
   Call GetResMsg(0, sCaption, sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
   
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then

   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, sCaption, sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
   
End If

Insert_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function


Private Function ValidateData_Before_Copy() As Boolean
On Error GoTo ErrHandle
Dim blnNotFlag As Boolean
Dim i As Long
ValidateData_Before_Copy = False

blnNotFlag = False
For i = 1 To mCArray.ItemCount
   If val(mCArray.data(i, CONST_SELECT)) <> 0 Then
      blnNotFlag = True
      Exit For
   End If
Next

If Not blnNotFlag Then
   Call GetResMsg(0, GetMsg(Require_Check_InGrid, "ศูนย์เครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   GoTo BEFORE_EXIT
End If

ValidateData_Before_Copy = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Before_Copy")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_Before_Copy", gErrhandler.LastErrMsg
End Function


Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim Errcode As Long


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadData(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngRowCount As Long, lngColCount As Long
Dim sData As String
Dim pData() As String, pDataReturn() As String
Dim i As Long
Dim out_RECORD As String
Dim mServiceName As String
Dim blnEOF As Boolean
Dim in_SERVICE_OPTION As String, in_BUDGET_YEAR As String
Dim in_EQ_TYPE_CODE_FROM As String
Dim in_EQ_TYPE_CODE_TO As String
Dim blnFlagOverLimitRows As Boolean

LoadData = False
mCArray.Clear
'
'in_SERVICE_OPTION = "2"
'in_BUDGET_YEAR = Trim$(txtYear.Text)
'
'pSASD = gSASc.SASDAlloc
'If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", in_SERVICE_OPTION) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
'
'mServiceName = "E9_SrhEquipFrame"
'If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
'sData = gSASc.SASDGetValue(rcode, RET_CODE)
'If val(sData) = RET_DATA_NOT_FOUND Then
'   Errcode = RET_DATA_NOT_FOUND
'   mCGridEx.Rebind
'   Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
'   GoTo BEFORE_EXIT
'ElseIf val(sData) = RET_OVER_MAX_LIMIT_ROW Then
'   blnFlagOverLimitRows = True
'ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
'   sData = gSASc.SASDGetValue(rcode, RET_MSG)
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If
'
''lngRowCount = SASDGetValue(gSASc, rcode, ROW_COUNT)
''lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
''ReDim pDataReturn(lngColCount - 1) As String
''ReDim pData(CONST_COL_COUNT - 1) As String
'
''For i = 0 To lngRowCount - 1
''
''   Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
''   pData(CONST_SELECT) = "0"
''   pData(CONST_ORG_CODE_SCODE) = Format_OrgAddress(pDataReturn(1), True)
''   pData(CONST_ORG_NAME) = pDataReturn(2)
''   pData(CONST_ORG_ID) = pDataReturn(0)
''   mCArray.Add pData
''
''Next
ReDim pData(CONST_COL_COUNT - 1) As String
   pData(CONST_SELECT) = "0"
   pData(CONST_ORG_CODE_SCODE) = "000-00"
   pData(CONST_Org_Name) = "กรมทางหลวง"
   pData(CONST_ORG_ID) = ""
   mCArray.Add pData
   
   pData(CONST_SELECT) = "0"
   pData(CONST_ORG_CODE_SCODE) = "110-00"
   pData(CONST_Org_Name) = "สำนักก่อสร้างทางที่ 1"
   pData(CONST_ORG_ID) = ""
   mCArray.Add pData
   
   pData(CONST_SELECT) = "0"
   pData(CONST_ORG_CODE_SCODE) = "240-00"
   pData(CONST_Org_Name) = "สำนักเครื่องกลและสื่อสาร"
   pData(CONST_ORG_ID) = ""
   mCArray.Add pData

mCGridEx.Rebind

LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData_Before_Search() As Boolean
On Error GoTo ErrHandle

ValidateData_Before_Search = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Before_Search")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_Before_Search", gErrhandler.LastErrMsg
End Function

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
Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

m_Cancel = True
Call InitForm_Style(Me, True, True)
Call CenterForm(Me)
'Call Change_CmdSelect(command_Select)
'Call LockScreenDisPlay(False)
'Call Enbled_Command(RET_DATA_NOT_FOUND)

Call InitCombo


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

Private Sub LockScreenDisPlay(ByVal blnLock As Boolean)
'On Error GoTo ErrHandle
'
'' txtYear.Enabled = Not blnLock
'txtYear.TabStop = Not blnLock
'
'' txtCopyYear.Enabled  = blnLock
'txtCopyYear.TabStop = blnLock
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "LockScreenDisPlay")
'   Err.Raise gErrhandler.LastErrNo, "LockScreenDisPlay", gErrhandler.LastErrMsg
End Sub

Private Sub Enbled_Command(ByVal Errcode As Long)
On Error GoTo ErrHandle

If Errcode = RET_DATA_NOT_FOUND Or Errcode = ERR_CODE_NO_DATA Then
   ' cmdOk.Enabled = False
Else
   cmdOk.enabled = True
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Enbled_Command")
   Err.Raise gErrhandler.LastErrNo, "Enbled_Command", gErrhandler.LastErrMsg
End Sub

Private Sub Change_CmdSelect(ByVal sType As sTypeCommand)
On Error GoTo ErrHandle



BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Change_CmdSelect")
   Err.Raise gErrhandler.LastErrNo, "Change_CmdSelect", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

  mConfirmOK = False
  Unload Me
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   Set frmEMSS184_1 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub




Private Sub txtCopyYear_GotFocus()
On Error GoTo ErrHandle

'Call SetHighLightTextBox(txtCopyYear)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCopyYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle

'Call SetHighLightTextBox(txtYear)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
