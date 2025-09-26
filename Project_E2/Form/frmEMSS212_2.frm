VERSION 5.00
Begin VB.Form frmEMSS212_2 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ชื่อ - กลุ่มเครื่องจักรกลทดแทน [EMSS212_2]"
   ClientHeight    =   1515
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8070
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1515
   ScaleWidth      =   8070
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   1575
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8145
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   1005
         Left            =   90
         TabIndex        =   3
         Top             =   30
         Width           =   7920
         Begin VB.CommandButton cmdRentGroup 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   320
            Left            =   2160
            TabIndex        =   10
            Top             =   570
            Width           =   375
         End
         Begin VB.CommandButton cmdEqType 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   320
            Left            =   2160
            TabIndex        =   5
            Top             =   210
            Width           =   375
         End
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Left            =   1530
            TabIndex        =   4
            Top             =   210
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
            Left            =   2580
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   210
            Width           =   4890
            _ExtentX        =   8625
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   1
            MaxLength       =   0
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
         Begin EMS.SmartTextBox txtRentGroupCode 
            Height          =   315
            Left            =   1530
            TabIndex        =   9
            Top             =   570
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtRentGroupName 
            Height          =   315
            Left            =   2580
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   570
            Width           =   4890
            _ExtentX        =   8625
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   1
            MaxLength       =   0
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
         Begin VB.Label lblRentGroupCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "กลุ่มเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   255
            TabIndex        =   8
            Top             =   570
            Width           =   1215
         End
         Begin VB.Label lblEqTypeCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   270
            TabIndex        =   7
            Top             =   210
            Width           =   1200
         End
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   60
         TabIndex        =   2
         Top             =   1050
         Width           =   1215
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   6780
         TabIndex        =   1
         Top             =   1050
         Width           =   1215
      End
   End
End
Attribute VB_Name = "frmEMSS212_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS212_2"
Private Const SCREEN_ID = "EMSS212_2"
Private Const TITLE_NAME = "ชื่อ - กลุ่มเครื่องจักรกลทดแทน"

Private mLock As clsLockUI

Private mEqTypeCode As String
Private mEqTypeName As String
Private mRentGroupCode As String
Private mRentGroupName As String
Private mCancel As Boolean

'======INPUT======
Public Property Let pInEqTypeCode(Val As String)
   mEqTypeCode = Val
End Property

Public Property Let pInEqTypeName(Val As String)
   mEqTypeName = Val
End Property

Public Property Let pInRentGroupCode(Val As String)
   mRentGroupCode = Val
End Property

Public Property Let pInRentGroupName(Val As String)
   mRentGroupName = Val
End Property

'======OUTPUT======
Public Property Get pEqtypeCode() As String
   pEqtypeCode = mEqTypeCode
End Property

Public Property Get pEqTypeName() As String
   pEqTypeName = mEqTypeName
End Property

Public Property Get pRentGroupCode() As String
   pRentGroupCode = mRentGroupCode
End Property

Public Property Get pRentGroupName() As String
   pRentGroupName = mRentGroupName
End Property

Public Property Get pCancel() As Boolean
   pCancel = mCancel
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEqType_Click()
On Error GoTo ErrHandle
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS129
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtEqTypeCode.Text = frm.gId
         txtEqTypeName.Text = frm.gDesc
         txtRentGroupCode.Text = ""
         txtRentGroupName.Text = ""
      End If
   End If
   
   Unload frm

BEFORE_EXIT:
   Set frm = Nothing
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

Private Sub cmdRentGroup_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

      Dim frm As frmEMSS228
      Set frm = New frmEMSS228
      
      If Not ValidateEqType Then
         GoTo BEFORE_EXIT
      End If
      
      frm.EQ_TYPE_CODE = Trim$(txtEqTypeCode.Text)
      Load frm
      If Not frm.LoadFormCancel Then
         frm.Show vbModal
         If Not frm.SelectCancel Then
            txtRentGroupCode.Text = frm.RENT_GROUP_CODE
            txtRentGroupName.Text = frm.RENT_GROUP_NAME
         End If
      End If
      
   Unload frm

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentGroup_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If Not ValidateEqType Then
      mLock.UnlockUI
      If txtEqTypeCode.Visible And txtEqTypeCode.Enabled Then
         txtEqTypeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateRentGroup Then
      mLock.UnlockUI
      If txtRentGroupCode.Visible And txtRentGroupCode.Enabled Then
         txtRentGroupCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function SelectData() As Boolean
On Error GoTo ErrHandle

   SelectData = False
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   mEqTypeCode = Trim$(txtEqTypeCode.Text)
   mEqTypeName = Trim$(txtEqTypeName.Text)
   mRentGroupCode = Trim$(txtRentGroupCode.Text)
   mRentGroupName = Trim$(txtRentGroupName.Text)
   
   mCancel = False
   Call DoExit
   
   SelectData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   
   If Not SelectData Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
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
   
   Call SetProperty
   Call SetTabIndex
   Call InitData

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
   Set frmEMSS212_2 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle

   txtEqTypeCode.alignment = vbCenter
   txtEqTypeCode.Enabled = True
   txtEqTypeCode.InputStyle = eNumberOnly
   txtEqTypeCode.MaxLength = 2
   txtEqTypeCode.MaxValue = 0
   
   txtEqTypeName.alignment = vbLeftJustify
   txtEqTypeName.Enabled = False
   
   txtRentGroupCode.alignment = vbCenter
   txtRentGroupCode.Enabled = True
   txtRentGroupCode.InputStyle = eNumberOnly
   txtRentGroupCode.MaxLength = 2
   txtRentGroupCode.MaxValue = 0
   
   txtRentGroupName.alignment = vbLeftJustify
   txtRentGroupName.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   Err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtEqTypeCode.TabIndex = Index
   Index = Index + 1
   cmdEqType.TabIndex = Index
   Index = Index + 1
   txtEqTypeName.TabIndex = Index
   Index = Index + 1
   txtRentGroupCode.TabIndex = Index
   Index = Index + 1
   cmdRentGroup.TabIndex = Index
   Index = Index + 1
   txtRentGroupName.TabIndex = Index
   Index = Index + 1
   cmdSave.TabIndex = Index
   Index = Index + 1
   cmdCancel.TabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Me.tag = SCREEN_ID
   
   Call InitForm_Style(Me, True, True)
   
   mCancel = True
   
   If mEqTypeCode <> "" Then
      txtEqTypeCode.Text = mEqTypeCode
   End If
   
   If mEqTypeName <> "" Then
      txtEqTypeName.Text = mEqTypeName
   End If
   
   If mRentGroupCode <> "" Then
      txtRentGroupCode.Text = mRentGroupCode
   End If
   
   If mRentGroupName <> "" Then
      txtRentGroupName.Text = mRentGroupName
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   Err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Function GetEqTypeName() As Boolean
On Error GoTo ErrHandle

   Dim pSasd As Long
   Dim rcode As Long
   
   GetEqTypeName = False
   
   pSasd = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSasd) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSasd, "EQ_TYPE_CODE", Trim$(txtEqTypeCode.Text)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E1_GetEquipType", pSasd, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, rcode, , , , lblEqTypeCode.Caption) Then GoTo BEFORE_EXIT
   
   txtEqTypeName.Text = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   
   GetEqTypeName = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSasd, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSasd, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetEqTypeName")
   Err.Raise gErrhandler.LastErrNo, "GetEqTypeName", gErrhandler.LastErrMsg
End Function

Private Function GetRentGroupName() As Boolean
On Error GoTo ErrHandle

   Dim pSasd As Long
   Dim rcode As Long

   GetRentGroupName = False
   
   pSasd = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSasd) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSasd, "EQ_TYPE_CODE", Trim$(txtEqTypeCode.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSasd, "RENT_GROUP_CODE", Trim$(txtRentGroupCode.Text)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_GetRentGroup", pSasd, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSASc, rcode, , , , lblRentGroupCode.Caption) Then GoTo BEFORE_EXIT

   txtRentGroupName.Text = gSASc.SASDGetValue(rcode, "RENT_GROUP_NAME")
   
   GetRentGroupName = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRentGroupName")
   Err.Raise gErrhandler.LastErrNo, "GetRentGroupName", gErrhandler.LastErrMsg
End Function

Private Function ValidateEqType() As Boolean
On Error GoTo ErrHandle

   ValidateEqType = False
   
   If Trim$(txtEqTypeCode.Text) = "" Then
      MsgBox GetMsg(Missing_Data, lblEqTypeCode.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtEqTypeCode.Visible And txtEqTypeCode.Enabled Then
         txtEqTypeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtEqTypeCode.Text)) <> 2 Then
      MsgBox GetMsg(Invalid_data, lblEqTypeCode.Caption, " " & lblEqTypeCode.Caption & " ต้องมี 2 ตัวอักษร"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtEqTypeCode.Visible And txtEqTypeCode.Enabled Then
         txtEqTypeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(Trim$(txtEqTypeCode.Text)) Then
      MsgBox GetMsg(Invalid_data, lblEqTypeCode.Caption, " " & lblEqTypeCode.Caption & " ต้องเป็นข้อมูลชนิดตัวเลข"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtEqTypeCode.Visible And txtEqTypeCode.Enabled Then
         txtEqTypeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetEqTypeName Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateEqType = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEqType")
   Err.Raise gErrhandler.LastErrNo, "ValidateEqType", gErrhandler.LastErrMsg
End Function

Private Function ValidateRentGroup() As Boolean
On Error GoTo ErrHandle
   
   ValidateRentGroup = False

   If Trim$(txtRentGroupCode.Text) = "" Then
      MsgBox GetMsg(Missing_Data, lblRentGroupCode.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtRentGroupCode.Visible And txtRentGroupCode.Enabled Then
         txtRentGroupCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtRentGroupCode.Text)) <> 2 Then
      MsgBox GetMsg(Invalid_data, lblRentGroupCode.Caption, " " & lblRentGroupCode.Caption & " ต้องมี 2 ตัวอักษร"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtRentGroupCode.Visible And txtRentGroupCode.Enabled Then
         txtRentGroupCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(Trim$(txtRentGroupCode.Text)) Then
      MsgBox GetMsg(Invalid_data, lblRentGroupCode.Caption, " " & lblRentGroupCode.Caption & " ต้องเป็นข้อมูลชนิดตัวเลข"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtRentGroupCode.Visible And txtRentGroupCode.Enabled Then
         txtRentGroupCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetRentGroupName Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateRentGroup = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateRentGroup")
   Err.Raise gErrhandler.LastErrNo, "ValidateRentGroup", gErrhandler.LastErrMsg
End Function

Private Sub txtEqTypeCode_Change()
On Error GoTo ErrHandle
   
   txtEqTypeName.Text = ""
   txtRentGroupCode.Text = ""
   txtRentGroupName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqTypeCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEqTypeCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqTypeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateEqType Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentGroupCode_Change()
On Error GoTo ErrHandle

   txtRentGroupName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentGroupCode_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtRentGroupCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentGroupCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateEqType Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateRentGroup Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
