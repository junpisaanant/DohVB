VERSION 5.00
Begin VB.Form frmEMSS256_2 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   3495
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5520
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3495
   ScaleWidth      =   5520
   StartUpPosition =   1  'CenterOwner
   Begin EMS.SmartTextBox txtEqYyyy 
      Height          =   315
      Left            =   1440
      TabIndex        =   9
      Top             =   2300
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   556
      Alignment       =   2
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      InputStyle      =   1
      MaxValue        =   9999
      MaxLength       =   4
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
   Begin EMS.SmartTextBox txtEqModelName 
      Height          =   315
      Left            =   2625
      TabIndex        =   19
      TabStop         =   0   'False
      Top             =   1870
      Width           =   2805
      _ExtentX        =   4948
      _ExtentY        =   556
      BackColor       =   14737632
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      Enabled         =   0   'False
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
   Begin VB.CommandButton cmdEqModel 
      Caption         =   "..."
      Height          =   300
      Left            =   2205
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   1870
      Width           =   375
   End
   Begin EMS.SmartTextBox txtEqModelCode 
      Height          =   315
      Left            =   1440
      TabIndex        =   7
      Top             =   1875
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   556
      Alignment       =   2
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   16777215
      MaxLength       =   5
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
   Begin VB.CommandButton cmdEqMake 
      Caption         =   "..."
      Height          =   300
      Left            =   2205
      Style           =   1  'Graphical
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   1440
      Width           =   375
   End
   Begin VB.CommandButton cmdEqType 
      Caption         =   "..."
      Height          =   300
      Left            =   2205
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   630
      Width           =   375
   End
   Begin VB.CommandButton cmdRentGroup 
      Caption         =   "..."
      Height          =   300
      Left            =   2205
      Style           =   1  'Graphical
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   1035
      Width           =   375
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   2640
      TabIndex        =   10
      Top             =   2880
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   4095
      TabIndex        =   11
      Top             =   2880
      Width           =   1335
   End
   Begin EMS.SmartTextBox txtRentGroupName 
      Height          =   315
      Left            =   2625
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   1035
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
      Left            =   1440
      TabIndex        =   3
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
      TabIndex        =   1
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
      TabIndex        =   13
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
   Begin EMS.SmartTextBox txtEqMakeName 
      Height          =   315
      Left            =   2625
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   1440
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
   Begin EMS.SmartTextBox txtEqMakeCode 
      Height          =   315
      Left            =   1440
      TabIndex        =   5
      Top             =   1440
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   556
      Alignment       =   2
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   3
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
   Begin VB.Label lblEqYyyy 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ปี ค.ศ."
      ForeColor       =   &H00FF0000&
      Height          =   240
      Left            =   840
      TabIndex        =   20
      Top             =   2320
      Width           =   495
   End
   Begin VB.Label lblEqModel 
      BackColor       =   &H00FFFFFF&
      Caption         =   "รุ่น"
      ForeColor       =   &H00FF0000&
      Height          =   375
      Left            =   1080
      TabIndex        =   18
      Top             =   1920
      Width           =   255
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
      TabIndex        =   17
      Top             =   270
      Width           =   1905
   End
   Begin VB.Label lblEqMake 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000014&
      Caption         =   "ยี่ห้อเครื่องจักรกล"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   165
      TabIndex        =   16
      Top             =   1485
      Width           =   1200
   End
   Begin VB.Label lblEqType 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000014&
      Caption         =   "รหัสเครื่องจักรกล"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   90
      TabIndex        =   14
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
      TabIndex        =   12
      Top             =   1080
      Width           =   1305
   End
End
Attribute VB_Name = "frmEMSS256_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS256_2"
Private Const SCREEN_ID = "EMSS256_2"
Private Const TITLE_NAME = "เพิ่มอัตราค่าเช่า"
Private mOk As Boolean

Private ValidateEqTypeCodeFlag As Boolean
Private ValidateEqMakeCodeFlag As Boolean
Private mEqTypeCode As String
Private mRentGroupCode As String
Private mEqMakeCode As String
Private mEqMakeName As String

Private mEqModelCode As String
Private mEqYyyy As String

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
Public Property Get gRENT_GROUP_CODE() As String
   gRENT_GROUP_CODE = mRentGroupCode
End Property

Public Property Get gEQ_MAKE_CODE() As String
   gEQ_MAKE_CODE = mEqMakeCode
End Property
Public Property Get gEQ_MODEL_CODE() As String
   gEQ_MODEL_CODE = mEqModelCode
End Property
Public Property Get gEQ_YYYY() As String
   gEQ_YYYY = mEqYyyy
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
         txtRentGroupCode.Text = ""
         txtRentGroupName.Text = ""
'         txtRentGroupCodeTo.Text = ""
'         txtRentGroupToName.Text = ""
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

Private Sub cmdRentGroup_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS228
Dim sData As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not ValidateEqTypeCode Then GoTo BEFORE_EXIT
   Set frm = New frmEMSS228
   frm.gOPTION_STATUS = True
   frm.EQ_TYPE_CODE = Trim$(txtEqTypeCode.Text)
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtRentGroupCode.Text = frm.RENT_GROUP_CODE
         txtRentGroupName.Text = frm.RENT_GROUP_NAME
         mRentGroupCode = frm.RENT_GROUP_CODE
      End If
   End If
   'mLock.UnlockUI: If txtRentGroupCodeFrom.enabled Then txtRentGroupFromName.SetFocus
   mLock.UnlockUI: If txtRentGroupCode.Enabled Then txtRentGroupCode.SetFocus
   Unload frm
BEFORE_EXIT:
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

Private Sub cmdEqMake_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS130
Dim sData As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   'If Not ValidateEqTypeCode Then GoTo BEFORE_EXIT
   Set frm = New frmEMSS130
   frm.gOPTION_STATUS = True
   'Frm.EQ_TYPE_CODE = Trim$(txtEqTypeCode.Text)
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtEqMakeCode.Text = frm.gBrandId
         txtEqMakeName.Text = frm.gBrandName
         mEqMakeCode = frm.gBrandId
'         txtEqMakeCode.Text = Frm.gEQ_MAKE_CODE
'         txtEqMakeName.Text = Frm.gEQ_MAKE_NAME
'         mEqMakeCode = Frm.gEQ_MAKE_CODE
      End If
   End If
   'mLock.UnlockUI: If txtRentGroupCodeTo.enabled Then txtRentGroupToName.SetFocus
   mLock.UnlockUI: If txtEqMakeCode.Enabled Then txtEqMakeCode.SetFocus
   Unload frm
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqMake_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdEqModel_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS135
Dim sData As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not ValidateEqMakeCode Then GoTo BEFORE_EXIT
   Set frm = New frmEMSS135
   frm.gOPTION_STATUS = True
   frm.EQ_MAKE_CODE = txtEqMakeCode.Text
   frm.EQ_MAKE_NAME = txtEqMakeName.Text

   'Frm.EQ_TYPE_CODE = Trim$(txtEqTypeCode.Text)
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtEqModelCode.Text = frm.EQ_MODEL_CODE
         txtEqModelName.Text = frm.EQ_MODEL_NAME
         mEqModelCode = frm.EQ_MODEL_CODE
'         mEqMakeCode = Frm.gBrandId
'         mEqMakeCode = Frm.gEQ_MAKE_CODE
      End If
   End If
   'mLock.UnlockUI: If txtRentGroupCodeTo.enabled Then txtRentGroupToName.SetFocus
   mLock.UnlockUI: If txtEqMakeCode.Enabled Then txtEqMakeCode.SetFocus
   Unload frm
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqMake_Click")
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


Private Function ValidateEqMakeCode() As Boolean
On Error GoTo ErrHandle
Dim sEngName As String

   ValidateEqMakeCodeFlag = False

   If Not Validate_Engid(txtEqMakeCode.Text, lblEqMake.Caption) Then
      mLock.UnlockUI: If txtEqMakeCode.Enabled Then txtEqMakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If

'      If Not LoadData_Engid(txtEqMakeCode.Text, sEngName, lblEqMake.Caption, True) Then
'         mLock.UnlockUI: If txtEqMakeCode.enabled Then txtEqMakeCode.SetFocus
'         GoTo BEFORE_EXIT
'      End If
      'txtEqMakeName.Text = sEngName



   ValidateEqMakeCodeFlag = True
   ValidateEqMakeCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEqMakeCode")
   Err.Raise gErrhandler.LastErrNo, "ValidateEqMakeCode", gErrhandler.LastErrMsg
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
   
   
   If txtRentGroupCode.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRentGroup.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRentGroupCode.Enabled Then txtRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If txtRentGroupName.Text = "" Then
      If Not ValidateRentGroup Then GoTo BEFORE_EXIT
   End If

   If txtEqMakeCode.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEqMake.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqMakeCode.Enabled Then txtEqMakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtEqMakeName.Text = "" Then
      If Not ValidateEqMake Then GoTo BEFORE_EXIT
   End If
   
   
   If txtEqModelCode.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEqModel.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqModelCode.Enabled Then txtEqModelCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If txtEqModelName.Text = "" Then
      If Not ValidateEqModel Then GoTo BEFORE_EXIT
   End If
      
   If txtEqYyyy.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEqYyyy.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqYyyy.Enabled Then txtEqYyyy.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtEqYyyy.Text) <> 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblEqYyyy.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqYyyy.Enabled Then txtEqYyyy.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   mEqTypeCode = txtEqTypeCode.Text
   mRentGroupCode = txtRentGroupCode.Text
   mEqMakeCode = txtEqMakeCode.Text
   mEqModelCode = txtEqModelCode.Text
   mEqYyyy = txtEqYyyy.Text
   
   ValidateAll = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateAll")
   Err.Raise gErrhandler.LastErrNo, "ValidateAll", gErrhandler.LastErrMsg

End Function




' **************************************** EQ_TYPE_CODE *****************************************
Private Sub txtEqTypeCode_Change()
On Error GoTo ErrHandle

   txtEqTypeName.Text = ""
   txtRentGroupCode.Text = ""
   txtRentGroupName.Text = ""
   txtEqMakeCode.Text = ""
   txtEqMakeName.Text = ""

   mEqTypeCode = ""
   mRentGroupCode = ""
   mEqMakeCode = ""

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

   If Trim$(txtEqTypeCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEqType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqTypeCode.Enabled Then txtEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Len(Trim$(txtEqTypeCode.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(No_Data_Match, lblEqType.Caption, "ข้อมูลต้องมี 2 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqTypeCode.Enabled Then txtEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not GetDataEqTypeCode(Trim$(txtEqTypeCode.Text), sEngName) Then
      Call GetResMsg(0, GetMsg(No_Data_Found, lblEqType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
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
Private Sub txtRentGroupCode_Change()
On Error GoTo ErrHandle

   txtRentGroupName.Text = ""
   mRentGroupCode = ""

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


Private Sub txtRentGroupCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtRentGroupCode.Text) = "" Then GoTo BEFORE_EXIT

   If KeyCode = 13 Then
      If Not ValidateEqType Then txtEqTypeName.Text = "":   GoTo BEFORE_EXIT
      If Not ValidateRentGroup Then txtRentGroupCode.Text = "": GoTo BEFORE_EXIT
      mRentGroupCode = Trim$(txtRentGroupCode.Text)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function ValidateRentGroup() As Boolean
On Error GoTo ErrHandle
Dim sEngName As String

   ValidateRentGroup = False

   If Trim$(txtRentGroupCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRentGroup.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRentGroupCode.Enabled Then txtRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtRentGroupCode.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(No_Data_Match, lblRentGroup.Caption, "ข้อมูลต้องมี 2 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqTypeCode.Enabled Then txtEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not GetDataRentGroup(txtEqTypeCode.Text, txtRentGroupCode.Text, "", sEngName, False) Then
      Call GetResMsg(0, GetMsg(No_Data_Found, lblRentGroup.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRentGroupCode.Enabled Then txtRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   mRentGroupCode = Trim$(txtRentGroupCode.Text)
   txtRentGroupName.Text = sEngName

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


' **************************************** EQ_MAKE_CODE ******************************************
Private Sub txtEqMakeCode_Change()
On Error GoTo ErrHandle

   txtEqMakeName.Text = ""
   txtEqModelCode.Text = ""
   txtEqModelName.Text = ""

   mEqMakeCode = ""
   mEqModelCode = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqMakeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = 13 Then
      If Trim$(txtEqMakeCode.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEqMake Then GoTo BEFORE_EXIT
      mEqMakeCode = Trim$(txtEqMakeCode.Text)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqMakeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateEqMake() As Boolean
On Error GoTo ErrHandle
Dim sEngName As String

   ValidateEqMake = False

   If txtEqMakeCode.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEqMake.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqMakeCode.Enabled Then txtEqMakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtEqMakeCode.Text)) < 3 Then
      Call GetResMsg(0, GetMsg(No_Data_Match, lblEqMake.Caption, "ข้อมูลต้องมี 3 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqMakeCode.Enabled Then txtEqMakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not GetDataEqMakeCode(txtEqMakeCode.Text, sEngName) Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEqMake.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqMakeCode.Enabled Then txtEqMakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   mEqMakeCode = Trim$(txtEqMakeCode.Text)
   txtEqMakeName.Text = sEngName

   ValidateEqMake = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEqMake")
   Err.Raise gErrhandler.LastErrNo, "ValidateEqMake", gErrhandler.LastErrMsg
End Function

' ************************** EQ_MAKE_CODE **************************
Private Function GetDataEqMakeCode(ByRef sCode As String, sName As String) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim pEqMakeCode As String

   GetDataEqMakeCode = False

   pEqMakeCode = Trim$(sCode)

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE", pEqMakeCode) Then GoTo BEFORE_EXIT

   ' Call Service
   If Not CallService(gSASc, "E1_GetEquipMake", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Output Data
   sName = gSASc.SASDGetValue(rcode, "EQ_MAKE_NAME")

   GetDataEqMakeCode = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetDataEqMakeCode")
   Err.Raise gErrhandler.LastErrNo, "GetDataEqMakeCode", gErrhandler.LastErrMsg
End Function
'*************************************************************************************************************


' **************************************** EQ_MODEL_CODE ******************************************
Private Sub txtEqModelCode_Change()
On Error GoTo ErrHandle

   txtEqModelName.Text = ""
   mEqModelCode = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqModelCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqModelCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = 13 Then
      If Trim$(txtEqMakeCode.Text) = "" Then GoTo BEFORE_EXIT
      If Trim$(txtEqModelCode.Text) = "" Then GoTo BEFORE_EXIT
      If txtEqMakeName.Text = "" Then If Not ValidateEqMake Then GoTo BEFORE_EXIT
      If Not ValidateEqModel Then GoTo BEFORE_EXIT
      mEqMakeCode = Trim$(txtEqMakeCode.Text)
      mEqMakeName = Trim$(txtEqMakeName.Text)
      mEqModelCode = Trim$(txtEqModelCode.Text)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqModelCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateEqModel() As Boolean
On Error GoTo ErrHandle
Dim sEngName As String

   ValidateEqModel = False

   If Trim$(txtEqMakeCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEqMake.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqMakeCode.Enabled Then txtEqMakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtEqMakeCode.Text)) < 3 Then
      Call GetResMsg(0, GetMsg(No_Data_Match, lblEqMake.Caption, "ข้อมูลต้องมี 3 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqMakeCode.Enabled Then txtEqMakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtEqModelCode.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEqModel.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqModelCode.Enabled Then txtEqModelCode.SetFocus
      GoTo BEFORE_EXIT
   End If

'   If Len(Trim$(txtEqModelCode.Text)) < 5 Then
'      Call GetResMsg(0, GetMsg(No_Data_Match, lblEqModel.Caption, "ข้อมูลต้องมี 5 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI: If txtEqModelCode.enabled Then txtEqModelCode.SetFocus
'      GoTo BEFORE_EXIT
'   End If

   If Not GetDataEqModelCode(Trim$(txtEqMakeCode.Text), Trim$(txtEqModelCode.Text), sEngName) Then
      mLock.UnlockUI: If txtEqModelCode.Enabled Then txtEqModelCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   txtEqModelName.Text = sEngName

   ValidateEqModel = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEqModel")
   Err.Raise gErrhandler.LastErrNo, "ValidateEqModel", gErrhandler.LastErrMsg
End Function

' ************************** EQ_MODEL_CODE **************************
Private Function GetDataEqModelCode(ByRef sEqMakeCode As String, ByRef sEqModelCode As String, sName As String) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim pEqMakeCode As String
   Dim pEqModelCode As String

   GetDataEqModelCode = False

   pEqMakeCode = Trim$(sEqMakeCode)
   pEqModelCode = Trim$(sEqModelCode)

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE", pEqMakeCode) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE_LIKE", pEqMakeCode) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "EQ_MODEL_CODE", pEqModelCode) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSASc, pSASD, "EQ_MODEL_NAME", sName) Then Call MsgBox("SASD AddVar Fail [EQ_MODEL_NAME]", vbCritical, "Error"): GoTo BEFORE_EXIT

'   If Trim$(sCode) <> "" Then
'      If Not SASDAddVar(gSASc, pSASD, "EQ_MODEL_CODE", sCode) Then Call MsgBox("SASD AddVar Fail [EQ_MODEL_CODE]", vbCritical, "Error"): GoTo BEFORE_EXIT
'   End If
'
'   If Not SASDAddVar(gSASc, pSASD, "EQ_MODEL_NAME_LIKE", sName_Like) Then Call MsgBox("SASD AddVar Fail [EQ_MODEL_NAME]", vbCritical, "Error"): GoTo BEFORE_EXIT
'   If Trim$(sName) <> "" Then
'      If Not SASDAddVar(gSASc, pSASD, "EQ_MODEL_NAME", sName) Then Call MsgBox("SASD AddVar Fail [EQ_MODEL_NAME]", vbCritical, "Error"): GoTo BEFORE_EXIT
'   End If


   ' Call Service
   If Not CallService(gSASc, "E1_GetEquipModel", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   '  Check data
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   sName = gSASc.SASDGetValue(rcode, "EQ_MODEL_NAME")

   GetDataEqModelCode = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetDataEqModelCode")
   Err.Raise gErrhandler.LastErrNo, "GetDataEqModelCode", gErrhandler.LastErrMsg
End Function
'*************************************************************************************************************


'***************************************** EQ_YYYY *****************************************
Private Sub txtEqYyyy_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim pLength As Long
   Dim pTmpYYYY As Long
      
   If KeyCode = 13 Then
      
      pLength = Len(txtEqYyyy.Text)
      pTmpYYYY = val(txtEqYyyy.Text)
      
      If pLength < 4 And pTmpYYYY <> 0 Then
         Call GetResMsg(0, GetMsg(No_Data_Match, lblEqYyyy.Caption, "ต้องเป็นรูปแบบ ปี ค.ศ.", lblEqYyyy.Caption), lblEqYyyy.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtEqYyyy.SetFocus
         GoTo BEFORE_EXIT
      End If
   
'      If pLength = 4 Then
'         If pTmpYyyy - 543 < 1980 Then
'            Call GetResMsg(0, GetMsg(No_Data_Match, lblEqYyyy.Caption, "ต้องเป็นรูปแบบ ปี ค.ศ.", lblEqYyyy.Caption), lblEqYyyy.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
'            mLock.UnlockUI
'            txtEqYyyy.SetFocus
'            GoTo BEFORE_EXIT
'         End If
'      ElseIf pLength < 4 And pTmpYyyy <> 0 Then
'         Call GetResMsg(0, GetMsg(No_Data_Match, lblEqYyyy.Caption, "ต้องเป็นรูปแบบ ปี ค.ศ.", lblEqYyyy.Caption), lblEqYyyy.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         txtEqYyyy.SetFocus
'         GoTo BEFORE_EXIT
'      End If
   
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqYyyy_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqYyyy_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim pLength As Long
   Dim pTmpYYYY As Long
      
   pLength = Len(txtEqYyyy.Text)
   pTmpYYYY = val(txtEqYyyy.Text)
   
   If pLength < 4 And pTmpYYYY <> 0 Then
      Call GetResMsg(0, GetMsg(No_Data_Match, lblEqYyyy.Caption, "ต้องเป็นรูปแบบ ปี ค.ศ.", lblEqYyyy.Caption), lblEqYyyy.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtEqYyyy.SetFocus
      GoTo BEFORE_EXIT
   End If
   
'   If pLength = 4 Then
'      If pTmpYyyy - 543 < 1980 Then
'         Call GetResMsg(0, GetMsg(No_Data_Match, lblEqYyyy.Caption, "ต้องเป็นรูปแบบ ปี ค.ศ.", lblEqYyyy.Caption), lblEqYyyy.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         txtEqYyyy.SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   ElseIf pLength < 4 And pTmpYyyy <> 0 Then
'      Call GetResMsg(0, GetMsg(No_Data_Match, lblEqYyyy.Caption, "ต้องเป็นรูปแบบ ปี ค.ศ.", lblEqYyyy.Caption), lblEqYyyy.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      txtEqYyyy.SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqYyyy_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
