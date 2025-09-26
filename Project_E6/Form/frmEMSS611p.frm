VERSION 5.00
Begin VB.Form frmEMSS611p 
   BackColor       =   &H00FFFFFF&
   Caption         =   "พิมพ์รหัสยี่ห้อพัสดุ"
   ClientHeight    =   4050
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7980
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4050
   ScaleWidth      =   7980
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   345
      Left            =   6570
      TabIndex        =   9
      Top             =   1260
      Width           =   1170
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "ก่อนพิมพ์"
      Height          =   345
      Left            =   210
      TabIndex        =   8
      Top             =   1260
      Width           =   1200
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00E8EFE0&
      Height          =   1700
      Left            =   60
      TabIndex        =   12
      Top             =   60
      Visible         =   0   'False
      Width           =   7880
      Begin EMS.SmartTextBox txtMakeNo 
         Height          =   315
         Left            =   1080
         TabIndex        =   3
         Top             =   300
         Width           =   795
         _ExtentX        =   1402
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtMakeName 
         Height          =   315
         Index           =   1
         Left            =   3730
         TabIndex        =   4
         Top             =   300
         Width           =   3975
         _ExtentX        =   7011
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtPartNo 
         Height          =   315
         Left            =   1080
         TabIndex        =   5
         Top             =   660
         Width           =   1845
         _ExtentX        =   3254
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtPartName 
         Height          =   315
         Left            =   3730
         TabIndex        =   7
         Top             =   660
         Width           =   3975
         _ExtentX        =   7011
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสยี่ห้อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   120
         TabIndex        =   16
         Top             =   360
         Width           =   900
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อยี่ห้อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   2880
         TabIndex        =   15
         Top             =   360
         Width           =   810
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   5
         Left            =   3075
         TabIndex        =   14
         Top             =   720
         Width           =   615
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   4
         Left            =   60
         TabIndex        =   13
         Top             =   720
         Width           =   960
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E8EFE0&
      Height          =   1700
      Left            =   60
      TabIndex        =   6
      Top             =   2190
      Visible         =   0   'False
      Width           =   5700
      Begin EMS.SmartTextBox txtMake_Code_To 
         Height          =   315
         Left            =   2865
         TabIndex        =   1
         Top             =   315
         Width           =   690
         _ExtentX        =   1217
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtMake_Code_Fr 
         Height          =   315
         Left            =   1500
         TabIndex        =   0
         Top             =   315
         Width           =   690
         _ExtentX        =   1217
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtMakeName 
         Height          =   315
         Index           =   0
         Left            =   1500
         TabIndex        =   2
         Top             =   670
         Width           =   3975
         _ExtentX        =   7011
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อยี่ห้อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   615
         TabIndex        =   17
         Top             =   730
         Width           =   810
      End
      Begin VB.Label lblCode_From 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00EECCAA&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสยี่ห้อพัสดุ จาก"
         Height          =   195
         Left            =   210
         TabIndex        =   11
         Top             =   375
         Width           =   1215
      End
      Begin VB.Label lblCode_To 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00EECCAA&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Left            =   2490
         TabIndex        =   10
         Top             =   375
         Width           =   180
      End
   End
End
Attribute VB_Name = "frmEMSS611p"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "frmEMSS611p"
Private Const FORM_TITLE = "พิมพ์รหัสยี่ห้อพัสดุ"
Private Const SCREEN_ID = "EMSS611"
Private mLock As clsLockUI
Private mSelectPrint As Boolean
Private mMake_code_Fr As String
Private mMAKE_CODE_TO As String
Private mSCREEN_ID As String
Private mMAKE_CODE As String
Private mMAKE_NAME As String
Private mPART_CODE As String
Private mPART_NAME As String

Public Property Let pSCREEN_ID(pVal As String)
   mSCREEN_ID = pVal
End Property
Public Property Get MAKE_CODE_FR() As String
   MAKE_CODE_FR = mMake_code_Fr
End Property
Public Property Get MAKE_CODE_TO() As String
   MAKE_CODE_TO = mMAKE_CODE_TO
End Property
Public Property Get SelectPrint() As Boolean
   SelectPrint = mSelectPrint
End Property
Public Property Get make_code() As String
   make_code = mMAKE_CODE
End Property
Public Property Get MAKE_NAME() As String
 MAKE_NAME = mMAKE_NAME
End Property
Public Property Get PART_CODE() As String
 PART_CODE = mPART_CODE
End Property
Public Property Get PART_NAME() As String
 PART_NAME = mPART_NAME
End Property


Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   mSelectPrint = False
   Me.Hide
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If


   'Screen.MousePointer = vbDefault
   If Not ValidateData Then GoTo BEFORE_EXIT
   Select Case mSCREEN_ID
      Case "EMSS611"
         mSelectPrint = True
         mMake_code_Fr = Trim$(txtMake_Code_Fr.Text)
         mMAKE_CODE_TO = Trim$(txtMake_Code_To.Text)
         mMAKE_NAME = Trim$(txtMAKENAME(0).Text)
      Case "EMSS634"
         mSelectPrint = True
         mMAKE_CODE = Trim$(txtMakeNo.Text)
         mMAKE_NAME = Trim$(txtMAKENAME(1).Text)
         mPART_CODE = Trim$(txtPartNo.Text)
         mPART_NAME = Trim$(txtPARTNAME.Text)
         
   End Select
   Me.Hide

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub Form_Activate()
'On Error GoTo ErrHandle
'
'
'   Select Case mSCREEN_ID
'      Case "EMSS611"
'         Me.Caption = "พิมพ์ข้อมูลรหัสยี่ห้อพัสดุ"
'      Case "EMSS634"
'         Me.Caption = "พิมพ์ข้อมูลรหัสพัสดุ"
'   End Select
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)

   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me)
   
   Select Case mSCREEN_ID
      Case "EMSS611"
         Me.Caption = "พิมพ์ข้อมูลรหัสยี่ห้อพัสดุ"
         Me.Width = 6030
         Me.Height = 2340
         Frame1.Top = 60
         Frame1.Left = 60
         Frame1.Visible = True
         cmdPrint.Left = 210
         cmdCancel.Left = 4410
         
      Case "EMSS634"
         Me.Caption = "พิมพ์ข้อมูลรหัสพัสดุ"
         Me.Width = 8220
         Me.Height = 2340
         Frame2.Visible = True
         Frame2.Top = 60
         Frame2.Left = 60
         cmdPrint.Left = 210
         cmdCancel.Left = 6570
   End Select
   
   Call CenterForm(Me)
   Screen.MousePointer = vbDefault
   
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

Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS611p = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub




Private Sub txtMake_Code_Fr_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtMake_Code_Fr)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_Code_Fr_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMake_Code_To_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtMake_Code_To)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_Code_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   Select Case mSCREEN_ID
      Case "EMSS611"
         If txtMake_Code_Fr.Text = "" And txtMake_Code_To.Text = "" And txtMAKENAME(0).Text = "" Then
            Call MsgBox(GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI: txtMake_Code_Fr.SetFocus
            GoTo BEFORE_EXIT
         End If
      
'         If (Trim$(txtMake_Code_Fr.Text) = "") Then
'            Call GetResMsg(0, GetMsg(Missing_Data, "รหัสยี่ห้อพัสดุจาก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            mLock.UnlockUI: If txtMake_Code_Fr.Enabled Then txtMake_Code_Fr.SetFocus
'            GoTo BEFORE_EXIT
'         End If
         If txtMake_Code_Fr.Text <> "" Then
            If Not IsNumeric(txtMake_Code_Fr.Text) Or Len(Trim$(txtMake_Code_Fr.Text)) < 4 Then
               Call GetResMsg(0, GetMsg(Invalid_Data), lblCode_From.Caption & "โปรดระบุเป็นตัวเลข 4 ตำแหน่ง", vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI: If txtMake_Code_Fr.Enabled Then txtMake_Code_Fr.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If txtMake_Code_To.Text <> "" Then
         
            If Trim$(txtMake_Code_Fr.Text) = "" Then
                Call GetResMsg(0, GetMsg(Missing_Data, "รหัสยี่ห้อพัสดุจาก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                mLock.UnlockUI: txtMake_Code_Fr.SetFocus
                GoTo BEFORE_EXIT
            End If
         
            If Not IsNumeric(txtMake_Code_To.Text) Or Len(Trim$(txtMake_Code_To.Text)) < 4 Then
               Call GetResMsg(0, GetMsg(Invalid_Data), lblCode_To.Caption & "โปรดระบุเป็นตัวเลข 4 ตำแหน่ง", vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI: If txtMake_Code_To.Enabled Then txtMake_Code_To.SetFocus
               GoTo BEFORE_EXIT
            End If
            
            If (val(Trim$(txtMake_Code_To.Text)) - val(Trim$(txtMake_Code_Fr.Text))) < 0 Then
               Call GetResMsg(0, GetMsg(Invalid_Data), lblCode_From.Caption & "มากกว่า" & lblCode_To.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI: If txtMake_Code_Fr.Enabled Then txtMake_Code_Fr.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         
      Case "EMSS634"
         If txtPartNo.Text = "" And txtPARTNAME.Text = "" And txtMakeNo.Text = "" And txtMAKENAME(1).Text = "" Then
            Call MsgBox(GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI: txtMakeNo.SetFocus
            GoTo BEFORE_EXIT
         End If
         
   End Select
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
