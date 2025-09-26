VERSION 5.00
Begin VB.Form frmEMSS251 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   2280
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5520
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2280
   ScaleWidth      =   5520
   StartUpPosition =   1  'CenterOwner
   Begin EMS.SmartTextBox txtRentGroupToName 
      Height          =   315
      Left            =   2640
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   1440
      Width           =   2775
      _ExtentX        =   4895
      _ExtentY        =   556
      BackColor       =   14737632
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      Enabled         =   0   'False
      MaxLength       =   100
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
      Id              =   ""
      FixLength       =   0
      BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin EMS.SmartTextBox txtRentGroupFromName 
      Height          =   315
      Left            =   2640
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   1035
      Width           =   2775
      _ExtentX        =   4895
      _ExtentY        =   556
      BackColor       =   14737632
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      Enabled         =   0   'False
      MaxLength       =   50
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
      Id              =   ""
      FixLength       =   0
      BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.CommandButton cmdRentGroupTo 
      Caption         =   "..."
      Height          =   300
      Left            =   2205
      Style           =   1  'Graphical
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   1440
      Width           =   375
   End
   Begin VB.CommandButton cmdEqType 
      Caption         =   "..."
      Height          =   300
      Left            =   2205
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   630
      Width           =   375
   End
   Begin VB.CommandButton cmdRentGroupFrom 
      Caption         =   "..."
      Height          =   300
      Left            =   2205
      Style           =   1  'Graphical
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   1035
      Width           =   375
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   2700
      TabIndex        =   6
      Top             =   1845
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   4095
      TabIndex        =   7
      Top             =   1845
      Width           =   1335
   End
   Begin EMS.SmartTextBox txtRentGroupCodeFrom 
      Height          =   315
      Left            =   1440
      TabIndex        =   2
      Top             =   1035
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   556
      Alignment       =   2
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   2
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
      Id              =   ""
      FixLength       =   0
      BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin EMS.SmartTextBox txtEqTypeCode 
      Height          =   315
      Left            =   1440
      TabIndex        =   0
      Top             =   630
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   556
      Alignment       =   2
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   2
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
      Id              =   ""
      FixLength       =   0
      BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin EMS.SmartTextBox txtEqTypeName 
      Height          =   315
      Left            =   2625
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   630
      Width           =   2805
      _ExtentX        =   4948
      _ExtentY        =   556
      BackColor       =   14737632
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      Enabled         =   0   'False
      Locked          =   -1  'True
      MaxValue        =   0
      MaxLength       =   50
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
      Id              =   ""
      FixLength       =   0
      BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin EMS.SmartTextBox txtRentGroupCodeTo 
      Height          =   315
      Left            =   1440
      TabIndex        =   4
      Top             =   1440
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   556
      Alignment       =   2
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   2
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
      Id              =   ""
      FixLength       =   0
      BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H80000014&
      Caption         =   "อัตราค่าเช่ากรมทางหลวง"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   1440
      TabIndex        =   12
      Top             =   270
      Width           =   1905
   End
   Begin VB.Label lblRentGroup2 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000014&
      Caption         =   "ถึง"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   405
      TabIndex        =   11
      Top             =   1485
      Width           =   960
   End
   Begin VB.Label lblEqType 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000014&
      Caption         =   "รหัสเครื่องจักรกล"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   90
      TabIndex        =   10
      Top             =   630
      Width           =   1275
   End
   Begin VB.Label lblRentGroup 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000014&
      Caption         =   "กลุ่มเครื่องจักรกล"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   60
      TabIndex        =   8
      Top             =   1080
      Width           =   1305
   End
End
Attribute VB_Name = "frmEMSS251"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS251"
Private Const SCREEN_ID = "EMSS251"
Private Const TITLE_NAME = "เพิ่มอัตราค่าเช่า"
Private mOk As Boolean

Private ValidateEqTypeCodeFlag As Boolean
Private mEqTypeCode As String
Private mRentGroupCodeFrom As String
Private mRentGroupCodeTo As String

Private mIsInside As Boolean
Public Property Get OK() As Boolean
   OK = mOk
End Property

Public Property Get IsInSide() As Boolean
   IsInSide = mIsInside
End Property


Public Property Get gEQ_TYPE_CODE() As String
   gEQ_TYPE_CODE = mEqTypeCode
End Property
Public Property Get gRENT_GROUP_CODE_FROM() As String
   gRENT_GROUP_CODE_FROM = mRentGroupCodeFrom
End Property

Public Property Get gRENT_GROUP_CODE_TO() As String
   gRENT_GROUP_CODE_TO = mRentGroupCodeTo
End Property

Private Sub cmdCancel_Click()
   Unload Me
End Sub

Private Sub cmdEqType_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS129
   frm.gOPTION_STATUS = True
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtEqTypeCode.Text = frm.gId
         txtEqTypeName.Text = frm.gDesc
         txtRentGroupCodeFrom.Text = ""
         txtRentGroupFromName.Text = ""
         txtRentGroupCodeTo.Text = ""
         txtRentGroupToName.Text = ""
         mEqTypeCode = frm.gId
      End If
   End If
   mLock.UnlockUI: If txtEqTypeCode.Enabled Then txtEqTypeCode.SetFocus
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOk_Click()
On Error GoTo ErrHandle

   
   If Not ValidateAll Then GoTo BEFORE_EXIT
   mIsInside = False
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOK_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRentGroupFrom_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS228
Dim sData As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   'If Not ValidateEqTypeCode Then GoTo BEFORE_EXIT
   If Not ValidateEqType Then GoTo BEFORE_EXIT
   
   Set frm = New frmEMSS228
   frm.gOPTION_STATUS = True
   frm.EQ_TYPE_CODE = Trim$(txtEqTypeCode.Text)
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtRentGroupCodeFrom.Text = frm.RENT_GROUP_CODE
         txtRentGroupFromName.Text = frm.RENT_GROUP_NAME
         mRentGroupCodeFrom = frm.RENT_GROUP_CODE
      End If
   End If
   'mLock.UnlockUI: If txtRentGroupCodeFrom.enabled Then txtRentGroupFromName.SetFocus
   mLock.UnlockUI: If txtRentGroupCodeFrom.Enabled Then txtRentGroupCodeFrom.SetFocus
   Unload frm
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentGroupFrom_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRentGroupTo_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS228
Dim sData As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   'If Not ValidateEqTypeCode Then GoTo BEFORE_EXIT
   If Not ValidateEqType Then GoTo BEFORE_EXIT
   Set frm = New frmEMSS228
   frm.gOPTION_STATUS = True
   frm.EQ_TYPE_CODE = Trim$(txtEqTypeCode.Text)
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtRentGroupCodeTo.Text = frm.RENT_GROUP_CODE
         txtRentGroupToName.Text = frm.RENT_GROUP_NAME
         mRentGroupCodeTo = frm.RENT_GROUP_CODE
      End If
   End If
   'mLock.UnlockUI: If txtRentGroupCodeTo.enabled Then txtRentGroupToName.SetFocus
   mLock.UnlockUI: If txtRentGroupCodeTo.Enabled Then txtRentGroupCodeTo.SetFocus
   Unload frm
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentGroupTo_Click")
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
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   mOk = False
   mIsInside = True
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

Private Function ValidateEqTypeCode() As Boolean
On Error GoTo ErrHandle
Dim sEngName As String

   ValidateEqTypeCodeFlag = False
   
   If Not Validate_Engid(txtEqTypeCode.Text, lblEqType.Caption) Then
      mLock.UnlockUI: If txtEqTypeCode.Enabled Then txtEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadData_Engid(txtEqTypeCode.Text, sEngName, lblEqType.Caption, True) Then
      mLock.UnlockUI: If txtEqTypeCode.Enabled Then txtEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   txtEqTypeName.Text = sEngName

   

   ValidateEqTypeCodeFlag = True
   ValidateEqTypeCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEqTypeCode")
   Err.Raise gErrhandler.LastErrNo, "ValidateEqTypeCode", gErrhandler.LastErrMsg
End Function

Private Function ValidateAll() As Boolean
On Error GoTo ErrHandle
Dim sEngName As String

   ValidateEqTypeCodeFlag = False
   
   If txtEqTypeCode.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEqType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqTypeCode.Enabled Then txtEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtEqTypeName.Text = "" Then
      If Not ValidateEqType Then GoTo BEFORE_EXIT
   End If
   
   If txtRentGroupCodeFrom.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRentGroup.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRentGroupCodeFrom.Enabled Then txtRentGroupCodeFrom.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtRentGroupFromName.Text = "" Then
      If Not ValidateRentGroup(0) Then txtRentGroupCodeFrom.Text = "": GoTo BEFORE_EXIT
   End If

   If txtRentGroupCodeTo.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRentGroup2.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRentGroupCodeTo.Enabled Then txtRentGroupCodeTo.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtRentGroupToName.Text = "" Then
      If Not ValidateRentGroup(1) Then txtRentGroupCodeFrom.Text = "": GoTo BEFORE_EXIT
   End If
   
   If txtRentGroupCodeTo.Text < txtRentGroupCodeFrom.Text Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblRentGroup2.Caption, " [ต้องไม่ค่าน้อยกว่าหรือเท่ากับ " & lblRentGroup.Caption & "(จาก) ]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRentGroupCodeTo.Enabled Then txtRentGroupCodeTo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   mEqTypeCode = txtEqTypeCode.Text
   mRentGroupCodeFrom = txtRentGroupCodeFrom.Text
   mRentGroupCodeTo = txtRentGroupCodeTo.Text
   ValidateAll = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateAll")
   Err.Raise gErrhandler.LastErrNo, "ValidateAll", gErrhandler.LastErrMsg

End Function

Private Sub txtEqTypeCode_Change()
On Error GoTo ErrHandle

   txtEqTypeName.Text = ""
   txtRentGroupCodeFrom.Text = ""
   txtRentGroupCodeTo.Text = ""
   mEqTypeCode = ""
   mRentGroupCodeFrom = ""
   mRentGroupCodeTo = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqTypeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = 13 Then
      If Trim$(txtEqTypeCode.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEqType Then GoTo BEFORE_EXIT
      mEqTypeCode = Trim$(txtEqTypeCode.Text)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateEqType() As Boolean
On Error GoTo ErrHandle
Dim sEngName As String

   ValidateEqType = False
   
   If txtEqTypeCode.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEqType.Caption), lblEqType.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqTypeCode.Enabled Then txtEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Len(txtEqTypeCode.Text) < 2 Then
      Call GetResMsg(0, GetMsg(No_Data_Match, lblEqType.Caption, "ข้อมูลต้องมี 2 หลัก"), lblEqType.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqTypeCode.Enabled Then txtEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not GetDataEqTypeCode(txtEqTypeCode.Text, sEngName) Then
      Call GetResMsg(0, GetMsg(No_Data_Found, lblEqType.Caption), lblEqType.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqTypeCode.Enabled Then txtEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   mEqTypeCode = Trim$(txtEqTypeCode.Text)
   txtEqTypeName.Text = sEngName
   
   ValidateEqType = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEqType")
   Err.Raise gErrhandler.LastErrNo, "ValidateEqType", gErrhandler.LastErrMsg
End Function

' ************************** EQ_TYPE_CODE **************************
Private Function GetDataEqTypeCode(ByRef sCode As String, sName As String) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim pEqTypeCode As String

   GetDataEqTypeCode = False
   
   pEqTypeCode = Trim$(sCode)

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", pEqTypeCode) Then GoTo BEFORE_EXIT
   
   ' Call Service
   If Not CallService(gSASc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Output Data
   sName = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   
   GetDataEqTypeCode = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetDataEqTypeCode")
   Err.Raise gErrhandler.LastErrNo, "GetDataEqTypeCode", gErrhandler.LastErrMsg
End Function
'*************************************************************************************************************



'************************************** RENT_GROUP_CODE ****************************************
Private Sub txtRentGroupCodeFrom_Change()
On Error GoTo ErrHandle

   txtRentGroupFromName.Text = ""
   mRentGroupCodeFrom = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCodeFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentGroupCodeTo_Change()
On Error GoTo ErrHandle

   txtRentGroupToName.Text = ""
   mRentGroupCodeTo = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCodeTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentGroupCodeFrom_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtRentGroupCodeFrom)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCodeFrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentGroupCodeTo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtRentGroupCodeTo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCodeTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentGroupCodeFrom_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Trim$(txtRentGroupCodeFrom.Text) = "" Then GoTo BEFORE_EXIT
   
   If KeyCode = 13 Then
      If Not ValidateEqType Then txtEqTypeName.Text = "":   GoTo BEFORE_EXIT
      If Not ValidateRentGroup(0) Then txtRentGroupCodeFrom.Text = "": GoTo BEFORE_EXIT
      mRentGroupCodeFrom = Trim$(txtRentGroupCodeFrom.Text)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCodeFrom_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentGroupCodeTo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Trim$(txtRentGroupCodeTo.Text) = "" Then GoTo BEFORE_EXIT
   
   If KeyCode = 13 Then
      If Not ValidateEqType Then txtEqTypeName.Text = "":   GoTo BEFORE_EXIT
      If txtRentGroupCodeFrom.Text <> "" Then If Not ValidateRentGroup(0) Then txtRentGroupCodeTo.Text = "": GoTo BEFORE_EXIT
      If Not ValidateRentGroup(1) Then txtRentGroupCodeTo.Text = "": GoTo BEFORE_EXIT
      mRentGroupCodeTo = Trim$(txtRentGroupCodeTo.Text)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCodeTo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateRentGroup(ByVal pIndex As Long) As Boolean
On Error GoTo ErrHandle
Dim sEngName As String

   ValidateRentGroup = False
   
   If pIndex = 0 Then
      If Trim$(txtRentGroupCodeFrom.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblRentGroup.Caption), lblRentGroup.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtRentGroupCodeFrom.Enabled Then txtRentGroupCodeFrom.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Len(Trim$(txtRentGroupCodeFrom.Text)) < 2 Then
         Call GetResMsg(0, GetMsg(No_Data_Match, lblRentGroup.Caption, "ข้อมูลต้องมี 2 หลัก"), lblRentGroup.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtRentGroupCodeFrom.Enabled Then txtRentGroupCodeFrom.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not GetDataRentGroup(txtEqTypeCode.Text, txtRentGroupCodeFrom.Text, "กลุ่มเครื่องจักรกล ", sEngName, False) Then
         mLock.UnlockUI: If txtRentGroupCodeFrom.Enabled Then txtRentGroupCodeFrom.SetFocus
         GoTo BEFORE_EXIT
      End If
      txtRentGroupFromName.Text = sEngName
   
   Else
      If Trim$(txtRentGroupCodeTo.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblRentGroup2.Caption), lblRentGroup2.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtRentGroupCodeTo.Enabled Then txtRentGroupCodeTo.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Len(Trim$(txtRentGroupCodeTo.Text)) < 2 Then
         Call GetResMsg(0, GetMsg(No_Data_Match, lblRentGroup2.Caption, "ข้อมูลต้องมี 2 หลัก"), lblRentGroup2.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtRentGroupCodeTo.Enabled Then txtRentGroupCodeTo.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not GetDataRentGroup(txtEqTypeCode.Text, txtRentGroupCodeTo.Text, "กลุ่มเครื่องจักรกล (ถึง)", sEngName, False) Then
         mLock.UnlockUI: If txtRentGroupCodeTo.Enabled Then txtRentGroupCodeTo.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      txtRentGroupToName.Text = sEngName
   
   End If

   ValidateRentGroup = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateRentGroup")
   Err.Raise gErrhandler.LastErrNo, "ValidateRentGroup", gErrhandler.LastErrMsg
End Function


Public Function GetDataRentGroup(ByRef sEqTypeCode As String, ByRef sRentGroupCode As String, _
                                 ByRef sDetail As String, ByRef sRentGroupName As String, _
                                 Optional isIncludeStatus_Yes As Boolean = False) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim pEqTypeCode As String
   Dim pRentGroupCode As String

   GetDataRentGroup = False
   
   sRentGroupName = ""
   
   pEqTypeCode = Trim$(sEqTypeCode)
   pRentGroupCode = Trim$(sRentGroupCode)

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", pEqTypeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE", pRentGroupCode) Then GoTo BEFORE_EXIT
   
   ' Call Service
   If Not CallService(gSASc, "E2_GetRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

'  Check data
   
   If Not SASDShow_Return_Get(gSASc, rcode, , , , sDetail) Then GoTo BEFORE_EXIT

   'Output Data
   If isIncludeStatus_Yes Then
      If gSASc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
         Call GetResMsg(0, "ข้อมูลกลุ่มค่าเช่าไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูลกลุ่มค่าเช่าเป็นสถานะยกเลิกใช้งาน" _
                         , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   sRentGroupName = gSASc.SASDGetValue(rcode, "RENT_GROUP_NAME") 'รายละเอียด

   GetDataRentGroup = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetDataRentGroup")
   Err.Raise gErrhandler.LastErrNo, "GetDataRentGroup", gErrhandler.LastErrMsg
End Function

