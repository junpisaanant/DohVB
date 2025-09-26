VERSION 5.00
Begin VB.Form frmEMSS212_1 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "รายละเอียดอัตราค่าเช่า [EMSS212_1]"
   ClientHeight    =   2565
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8070
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2565
   ScaleWidth      =   8070
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   2595
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8145
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   2085
         Left            =   90
         TabIndex        =   3
         Top             =   30
         Width           =   7920
         Begin VB.CommandButton cmdRentGroup 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   320
            Left            =   2100
            TabIndex        =   10
            Top             =   570
            Width           =   375
         End
         Begin VB.CommandButton cmdEqType 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   320
            Left            =   2100
            TabIndex        =   5
            Top             =   210
            Width           =   375
         End
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Left            =   1470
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
            Left            =   2520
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
            Left            =   1470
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
            Left            =   2520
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
         Begin EMS.SmartTextBox txtNo 
            Height          =   315
            Left            =   1470
            TabIndex        =   12
            Top             =   930
            Width           =   1020
            _ExtentX        =   1799
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   6
            MaxValue        =   999999999
            MaxLength       =   11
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
         Begin EMS.SmartTextBox txtLeast 
            Height          =   315
            Left            =   1470
            TabIndex        =   13
            Top             =   1290
            Width           =   1020
            _ExtentX        =   1799
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   999999999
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
         Begin EMS.SmartTextBox txtTotal 
            Height          =   315
            Left            =   1470
            TabIndex        =   14
            Top             =   1650
            Width           =   1980
            _ExtentX        =   3493
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
            MaxLength       =   20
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
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3540
            TabIndex        =   20
            Top             =   1650
            Width           =   285
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "คัน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2640
            TabIndex        =   19
            Top             =   1290
            Width           =   225
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "คัน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2610
            TabIndex        =   18
            Top             =   930
            Width           =   225
         End
         Begin VB.Label lblTotal 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "อัตราค่าเช่ารวม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   345
            TabIndex        =   17
            Top             =   1650
            Width           =   1080
         End
         Begin VB.Label lblLeast 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เช่าขั้นต่ำ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   780
            TabIndex        =   16
            Top             =   1290
            Width           =   645
         End
         Begin VB.Label lblNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   900
            TabIndex        =   15
            Top             =   930
            Width           =   495
         End
         Begin VB.Label lblRentGroupCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "กลุ่มเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   195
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
            Left            =   210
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
         Top             =   2130
         Width           =   1215
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   6780
         TabIndex        =   1
         Top             =   2130
         Width           =   1215
      End
   End
End
Attribute VB_Name = "frmEMSS212_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS212_1"
Private Const SCREEN_ID = "EMSS212_1"
Private Const TITLE_NAME = "รายละเอียดอัตราค่าเช่า"

Private mLock As clsLockUI

Private mEqTypeCode As String
Private mEqTypeName As String
Private mRentGroupCode As String
Private mRentGroupName As String
Private mNo As String
Private mLeast As String
Private mRentRate As String
Private mCancel As Boolean

'======INPUT======
Public Property Let pEditEqTypeCode(Val As String)
   mEqTypeCode = Val
End Property

Public Property Let pEditEqTypeName(Val As String)
   mEqTypeName = Val
End Property

Public Property Let pEditRentGroupCode(Val As String)
   mRentGroupCode = Val
End Property

Public Property Let pEditRentGroupName(Val As String)
   mRentGroupName = Val
End Property

Public Property Let pEditQty(Val As String)
   mNo = Val
End Property

Public Property Let pEditLeast(Val As String)
   mLeast = Val
End Property

Public Property Let pEditRentRate(Val As String)
   mRentRate = Val
End Property

'=======OUTPUT======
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

Public Property Get pQty() As String
   pQty = mNo
End Property

Public Property Get pLeast() As String
   pLeast = mLeast
End Property

Public Property Get pRentRate() As String
   pRentRate = mRentRate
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
   Set frmEMSS212_1 = Nothing
   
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
   
   txtNo.Enabled = True
   txtNo.InputStyle = eNumberOnly
   txtNo.alignment = vbCenter
   txtNo.MaxLength = 3
   txtNo.MaxValue = 0
   
   txtLeast.Enabled = True
   txtLeast.InputStyle = eNumberOnly
   txtLeast.alignment = vbCenter
   txtLeast.MaxLength = 3
   txtLeast.MaxValue = 0
   
   txtTotal.alignment = vbRightJustify
   txtTotal.Enabled = True
   txtTotal.InputStyle = eCurrency
   txtTotal.MaxLength = 0
   txtTotal.MaxValue = 9999999.99
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   Err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim index As Integer
   
   index = 0
   txtEqTypeCode.TabIndex = index
   index = index + 1
   cmdEqType.TabIndex = index
   index = index + 1
   txtEqTypeName.TabIndex = index
   index = index + 1
   txtRentGroupCode.TabIndex = index
   index = index + 1
   cmdRentGroup.TabIndex = index
   index = index + 1
   txtRentGroupName.TabIndex = index
   index = index + 1
   txtNo.TabIndex = index
   index = index + 1
   txtLeast.TabIndex = index
   index = index + 1
   txtTotal.TabIndex = index
   index = index + 1
   cmdSave.TabIndex = index
   index = index + 1
   cmdCancel.TabIndex = index
   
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
   
   If mNo <> "" Then
      txtNo.Text = mNo
   End If
   
   If mLeast <> "" Then
      txtLeast.Text = mLeast
   End If
   
   If mRentRate <> "" Then
      txtTotal.Text = mRentRate
   End If
   
   mCancel = True
   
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

   Dim pSASD As Long
   Dim rcode As Long
   
   GetEqTypeName = False
   
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", Trim$(txtEqTypeCode.Text)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, rcode, , , , lblEqTypeCode.Caption) Then GoTo BEFORE_EXIT
   
   txtEqTypeName.Text = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   
   GetEqTypeName = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetEqTypeName")
   Err.Raise gErrhandler.LastErrNo, "GetEqTypeName", gErrhandler.LastErrMsg
End Function

Private Function GetRentGroupName() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   GetRentGroupName = False
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", Trim$(txtEqTypeCode.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE", Trim$(txtRentGroupCode.Text)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_GetRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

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
   
   If Trim$(txtNo.Text) = "" Then
      MsgBox GetMsg(Missing_Data, lblNo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtNo.Visible And txtNo.Enabled Then
         txtNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtLeast.Text) = "" Then
      MsgBox GetMsg(Missing_Data, lblLeast.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtLeast.Visible And txtLeast.Enabled Then
         txtLeast.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtTotal.Text) = "" Then
      MsgBox GetMsg(Missing_Data, lblTotal.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtTotal.Visible And txtTotal.Enabled Then
         txtTotal.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Val(txtNo.Text) < Val(txtLeast.Text) Then
      MsgBox GetMsg(Invalid_data, lblLeast.Caption, " " & lblLeast.Caption & "ต้องไม่มากกว่า" & lblNo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtLeast.Visible And txtLeast.Enabled Then
         txtLeast.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If CDbl(txtTotal.Text) = 0 Then
      MsgBox GetMsg(Invalid_data, lblTotal.Caption, " " & lblTotal.Caption & "ต้องมากกว่า 0"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtTotal.Visible And txtTotal.Enabled Then
         txtTotal.SetFocus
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
   mNo = Trim$(txtNo.Text)
   mLeast = Trim$(txtLeast.Text)
   mRentRate = Trim$(txtTotal.Text)
   
   mCancel = False
   Call DoExit
   
   SelectData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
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

Private Sub txtLeast_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtLeast)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtLeast_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtNo_GotFocus")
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

Private Sub txtTotal_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtTotal)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTotal_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
