VERSION 5.00
Begin VB.Form frmEMSS175_5 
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   2430
         TabIndex        =   1
         Top             =   180
         Width           =   795
         _extentx        =   1402
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS175_5.frx":0000
         textfont        =   "frmEMSS175_5.frx":002C
         alignment       =   2
         alignment       =   2
      End
      Begin EMS.SmartTextBox txtCopyYear 
         Height          =   315
         Left            =   2430
         TabIndex        =   3
         Top             =   585
         Width           =   795
         _extentx        =   1402
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS175_5.frx":0058
         textfont        =   "frmEMSS175_5.frx":0084
         alignment       =   2
         alignment       =   2
      End
      Begin EMS.SmartTextBox txtNo1 
         Height          =   315
         Left            =   3750
         TabIndex        =   2
         Top             =   180
         Width           =   400
         _extentx        =   714
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   1
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS175_5.frx":00B0
         textfont        =   "frmEMSS175_5.frx":00DC
         alignment       =   1
         alignment       =   1
      End
      Begin EMS.SmartTextBox txtNo2 
         Height          =   315
         Left            =   3750
         TabIndex        =   4
         Top             =   600
         Width           =   405
         _extentx        =   714
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   1
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS175_5.frx":0108
         textfont        =   "frmEMSS175_5.frx":0134
         alignment       =   1
         alignment       =   1
      End
      Begin VB.Label lblNo1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ครั้งที่ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3300
         TabIndex        =   10
         Top             =   220
         Width           =   420
      End
      Begin VB.Label lblNo2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ครั้งที่ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3300
         TabIndex        =   9
         Top             =   625
         Width           =   420
      End
      Begin VB.Label lblCopyYear 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "สำเนาอัตรากำลังประจำปี "
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   630
         TabIndex        =   8
         Top             =   625
         Width           =   1755
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "จากอัตรากำลังประจำปี "
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   825
         TabIndex        =   7
         Top             =   220
         Width           =   1560
      End
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "สำเนา"
      Height          =   375
      Left            =   30
      TabIndex        =   5
      Top             =   1095
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   4170
      TabIndex        =   6
      Top             =   1095
      Width           =   1230
   End
End
Attribute VB_Name = "frmEMSS175_5"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS175_5"
Private Const SCREEN_ID = "EMSS175_5"
Private Const TITLE_NAME = "สำเนาอัตรากำลัง"

Private Enum sTypeCommand
   command_Select = 1  'แสดงข้อมูล
   command_Clear = 2   'เปลี่ยนเงื่อนไข
End Enum

Private mConfirmOK As Boolean
Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private m_Cancel As Boolean

Private Const CONST_COL_COUNT = 4 ' [n]
Private Const CONST_SELECT = 0 ' [n]
Private Const CONST_ORG_CODE_SCODE = 1 ' [n]
Private Const CONST_ORG_NAME = 2 ' [n]
Private Const CONST_ORG_ID = 3 ' [n]

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property

Public Property Get gConfirmOK() As Boolean
   gConfirmOK = mConfirmOK
End Property

Private Sub ChkSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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
  
  mCGridEX.Rebind
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListCheckBox")
   Err.Raise gErrhandler.LastErrNo, "ListCheckBox", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOk_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

If Not ValidateData_Before_Copy Then GoTo BEFORE_EXIT

If Not CopyEquipFrame Then GoTo BEFORE_EXIT

Call MsgBox("สำเนาเรียบร้อยแล้ว", vbInformation, MSG_TITLE_INFORMATION)
'mConfirmOK = True
'Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   cmdExit.SetFocus
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOk_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function CopyEquipFrame() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String, sDataThai As String
   Dim pYear As String, pCopyYear As String
   Dim pNo1 As String, pNo2 As String
   'Dim in_ORG_ID As String
   'Dim in_BUDGET_YEAR_CLONE As String
   Dim i As Long, lngRowCount As Long
   Dim mServiceName As String
   Dim sCaption As String

   CopyEquipFrame = False

   sCaption = "ไม่สามารถสำเนาอัตรากำลังได้"

   pYear = Trim$(txtYear.Text)
   pNo1 = Trim$(txtNo1.Text)
   pCopyYear = Trim$(txtCopyYear.Text)
   pNo2 = Trim$(txtNo2.Text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_BUDGET_YEAR", pYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_BUDGET_YEAR", pCopyYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_ORDER_NO", pNo1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_ORDER_NO", pNo2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT

   'Call Service
   If Not CallService(gSaSc, "E1_DupEquipFrame", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check Data Return
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   'Call Message Show Add Data Complete
   'Call GetResMsg(0, GetMsg(Add_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)


'ROW_COUNT

'lngRowCount = 0
'For i = 1 To mCArray.ItemCount
'  If val(Trim$(mCArray.Data(i, CONST_SELECT))) <> 0 Then
'      in_ORG_ID = Trim$(mCArray.Data(i, CONST_ORG_ID))
'      If Not SASDAddVar_Array(gSaSc, pSASD, "ORG_ID", in_ORG_ID, lngRowCount) Then GoTo BEFORE_EXIT
'      lngRowCount = lngRowCount + 1
'  End If
'Next
'
'If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
'If Not AddEXtra_Var(gSaSc, pSASD) Then GoTo BEFORE_EXIT
'
'mServiceName = "E9_CloneEQFrame"
'rcode = gSaSc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT_TRANSECTION)
'
'If rcode <= 0 Then
'   Call GetResMsg(0, sCaption, mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'   Call EndProgram
'   GoTo BEFORE_EXIT
'End If
'
'sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
'If val(sData) = RET_DUPLICATE_DATA Then
'
'   sDataThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
'   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
'   If sDataThai <> "" Then
'      sCaption = sCaption & " เนื่องจาก " & sDataThai
'   End If
'   Call GetResMsg(0, sCaption, sData, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'
'ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
'
'   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
'   Call GetResMsg(0, sCaption, sData, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'
'End If

CopyEquipFrame = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CopyEquipFrame")
   Err.Raise gErrhandler.LastErrNo, "CopyEquipFrame", gErrhandler.LastErrMsg
End Function


Private Function ValidateData_Before_Copy() As Boolean
On Error GoTo ErrHandle
   Dim blnNotFlag As Boolean
   Dim i As Long
   
   ValidateData_Before_Copy = False

   If txtYear.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtYear.enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtNo1.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblNo1.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtNo1.enabled Then txtNo1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtCopyYear.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblCopyYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtCopyYear.enabled Then txtCopyYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtNo2.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblNo2.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtNo2.enabled Then txtNo2.SetFocus
      GoTo BEFORE_EXIT
   End If

'blnNotFlag = False
'For i = 1 To mCArray.ItemCount
'   If val(mCArray.Data(i, CONST_SELECT)) <> 0 Then
'      blnNotFlag = True
'      Exit For
'   End If
'Next
'
'If Not blnNotFlag Then
'   Call GetResMsg(0, GetMsg(Require_Check_InGrid, "ศูนย์เครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'   mLock.UnlockUI
'   GoTo BEFORE_EXIT
'End If

   ValidateData_Before_Copy = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Before_Copy")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_Before_Copy", gErrhandler.LastErrMsg
End Function


Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
Dim errCode As Long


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

Private Function LoadData(ByRef errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngRowCount As Long, lngColCount As Long
Dim sData As String
Dim pdata() As String, pDataReturn() As String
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
ReDim pdata(CONST_COL_COUNT - 1) As String
   pdata(CONST_SELECT) = "0"
   pdata(CONST_ORG_CODE_SCODE) = "000-00"
   pdata(CONST_ORG_NAME) = "กรมทางหลวง"
   pdata(CONST_ORG_ID) = ""
   mCArray.Add pdata
   
   pdata(CONST_SELECT) = "0"
   pdata(CONST_ORG_CODE_SCODE) = "110-00"
   pdata(CONST_ORG_NAME) = "สำนักก่อสร้างทางที่ 1"
   pdata(CONST_ORG_ID) = ""
   mCArray.Add pdata
   
   pdata(CONST_SELECT) = "0"
   pdata(CONST_ORG_CODE_SCODE) = "240-00"
   pdata(CONST_ORG_NAME) = "สำนักเครื่องกลและสื่อสาร"
   pdata(CONST_ORG_ID) = ""
   mCArray.Add pdata

mCGridEX.Rebind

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
   If Not mLock.lockUI Then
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
   If Not mLock.lockUI Then
      Exit Sub
   End If

Call InitForm_Style(Me, True, True)
Call CenterForm(Me)
Call Change_CmdSelect(command_Select)
Call LockScreenDisPlay(False)
Call Enbled_Command(RET_DATA_NOT_FOUND)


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
On Error GoTo ErrHandle

' txtYear.Enabled = Not blnLock
txtYear.TabStop = Not blnLock

' txtCopyYear.Enabled  = blnLock
txtCopyYear.TabStop = blnLock

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LockScreenDisPlay")
   Err.Raise gErrhandler.LastErrNo, "LockScreenDisPlay", gErrhandler.LastErrMsg
End Sub

Private Sub Enbled_Command(ByVal errCode As Long)
On Error GoTo ErrHandle

If errCode = RET_DATA_NOT_FOUND Or errCode = ERR_CODE_NO_DATA Then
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

  'mConfirmOK = False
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
   If Not mCGridEX Is Nothing Then Set mCGridEX = Nothing
   Set frmEMSS175_5 = Nothing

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

Call SetHighLightTextBox(txtCopyYear)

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

Call SetHighLightTextBox(txtYear)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
