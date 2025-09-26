VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS321s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาแผนบริการหล่อลื่น"
   ClientHeight    =   1725
   ClientLeft      =   4155
   ClientTop       =   4020
   ClientWidth     =   6510
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1725
   ScaleWidth      =   6510
   Begin VB.Frame Sub 
      BackColor       =   &H00FFFFFF&
      Height          =   1605
      Left            =   60
      TabIndex        =   8
      Top             =   60
      Width           =   6375
      Begin VB.ComboBox cboModelType 
         Height          =   315
         ItemData        =   "frmEMSS321s.frx":0000
         Left            =   1740
         List            =   "frmEMSS321s.frx":000D
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   1140
         Width           =   3105
      End
      Begin VB.CommandButton cmdFrom 
         Caption         =   "..."
         Height          =   300
         Left            =   2010
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   270
         Width           =   300
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Left            =   1500
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   720
         Width           =   2175
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   300
         Left            =   5040
         TabIndex        =   7
         Top             =   630
         Width           =   1100
      End
      Begin VB.CommandButton cmdOK 
         Caption         =   "ตกลง"
         Height          =   300
         Left            =   5040
         TabIndex        =   6
         Top             =   270
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   4200
         TabIndex        =   4
         Top             =   720
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   4
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2370
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   270
         Width           =   2445
         _ExtentX        =   4313
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Left            =   1380
         TabIndex        =   0
         Top             =   270
         Width           =   585
         _ExtentX        =   1032
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         PromptChar      =   "_"
      End
      Begin VB.Label lblModelType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชนิดเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   450
         TabIndex        =   12
         Top             =   1200
         Width           =   1245
      End
      Begin VB.Label lblMonth 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำเดือน"
         Height          =   255
         Left            =   600
         TabIndex        =   10
         Top             =   720
         Width           =   855
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "พ.ศ."
         Height          =   255
         Left            =   3690
         TabIndex        =   9
         Top             =   720
         Width           =   435
      End
      Begin VB.Label lblPlace 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล"
         Height          =   195
         Left            =   75
         TabIndex        =   11
         Top             =   270
         Width           =   1260
      End
   End
End
Attribute VB_Name = "frmEMSS321s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mYEAR_MONTH As String
Private mOrgID As String
Private mSpID As String
Private mOrgCode As String
Private mOrgSubCode As String
Private mOrgName As String
Private mSelect As Boolean
Private mModeAdd As Boolean
Private mMP As Long

Private Const TITLE_NAME As String = "ค้นหาแผนบริการหล่อลื่น"
Private Const MODULE_NAME As String = "frmEMSS321s"
Private mLock As clsLockUI

Private Sub AddItem()
   Dim i As Integer
   cboMonth.Clear
   Call InitializeDateData
   For i = 1 To 12
      cboMonth.AddItem (LongMonthTH(i))
   Next i
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   mSelect = False
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFrom_Click()
On Error GoTo ErrHandle

   Call SelectOrg
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFrom_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOK_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   If Len(txtOrgName.Text) = 0 Then
      If Not GetOrg Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   mSelect = True
   mYEAR_MONTH = Trim$(txtYear.Text) & Format$(cboMonth.listindex + 1, "00")
   mSpID = cboModelType.listindex + 1
   
   Me.Hide

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOK_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   mMP = Screen.MousePointer
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True)
   Call CenterForm(Me)
   Call SETUI
   mskOrgCode.enabled = Not mModeAdd
   cmdFrom.enabled = Not mModeAdd
   Me.Caption = TITLE_NAME & " [" & SCREENNO(MODULE_NAME) & "]"
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Screen.MousePointer = mMP
   Set frmEMSS321s = Nothing
   Screen.MousePointer = mMP

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SETUI()
On Error GoTo ErrHandle

   Dim i As Long
   Dim strDate As String
   Dim lngMonth As Long
      
   mOrgID = gUser.ORG_ID
   mOrgCode = gUser.Org_Code
   mOrgSubCode = gUser.Org_SubCode
   mOrgName = gUser.ORG_NAME
      
   mskOrgCode.Mask = "###-##"
   mskOrgCode.Text = mOrgCode & "-" & mOrgSubCode
   txtOrgName.Text = mOrgName
   
   cboMonth.Clear
   For i = 1 To UBound(LongMonthTH)
      cboMonth.AddItem LongMonthTH(i)
   Next i
   
   strDate = ThaiDate(frmMain.cStatusBar1.CurrentTime, True)
   lngMonth = val(mID$(strDate, 4, 5))
   txtYear.Text = Right$(strDate, 4)
   
   cboMonth.listindex = lngMonth - 1
   
   cboModelType.Clear
   cboModelType.AddItem SP_DESC1
   cboModelType.AddItem SP_DESC2
   cboModelType.AddItem SP_DESC3
   
   cboModelType.listindex = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectOrg()
On Error GoTo ErrHandle

   Dim Frm As frmEMSS815
   Set Frm = New frmEMSS815
   
   Frm.gAMPHUR_LEVEL = "N" 'ไม่แสดงหมวด
   Frm.gSCREEN_ID = "frmEMSS815"
   Frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
   Frm.gService_Type = gUser.Org_Level
   Frm.show vbModal
   If Not Frm.SelectCancel Then
      mOrgID = Frm.gOrg_ID
      mOrgCode = Frm.gOrg_Code
      mOrgSubCode = Frm.gORG_SUBCODE
      mOrgName = Frm.gOrg_Name
      mskOrgCode.Text = mOrgCode & "-" & mOrgSubCode
      txtOrgName.Text = mOrgName
   End If
   Unload Frm
      
   Me.enabled = True
   If mskOrgCode.enabled Then
      mskOrgCode.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectOrg")
   err.Raise gErrhandler.LastErrNo, "SelectOrg", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If Not ValidateOrgCode Then
      GoTo BEFORE_EXIT
   End If
   
'   If Len(Trim$(txtYear.Text)) <> 4 Then
'      MsgBox GetMsg(Missing_Data, " พ.ศ."), vbExclamation, MSG_TITLE_EXCLAMATION
'      txtYear.SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
   If Not Validate_Year(txtYear, True, " พ.ศ.") Then
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateOrgCode Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateOrgCode() As Boolean
On Error GoTo ErrHandle

   Dim strOrg As String

   ValidateOrgCode = False
   
   If mskOrgCode.Text = gConstOrgAddressFormat Then
      MsgBox GetMsg(Missing_Data, "หน่วยงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      If mskOrgCode.enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   strOrg = ReplaceMask(mskOrgCode.Text)
   If Len(strOrg) <> 3 And Len(strOrg) <> 5 Then
      MsgBox GetMsg(Invalid_Data, "หน่วยงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      If mskOrgCode.enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateOrgCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateOrgCode")
   err.Raise gErrhandler.LastErrNo, "ValidateOrgCode", gErrhandler.LastErrMsg
End Function

Private Sub txtOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetOrg() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim strData As String
   Dim mServiceName As String
   Dim strOrgCode As String
   Dim strOrgSubCode As String
   Dim strTemp As String

   GetOrg = False

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   strTemp = ReplaceMask(mskOrgCode.Text)
   strOrgCode = Left$(strTemp, 3)
   If Len(strTemp) = 5 Then
      strOrgSubCode = Right$(strTemp, 2)
   Else
      strOrgSubCode = "00"
      mskOrgCode.Text = strOrgCode & "-" & strOrgSubCode
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", strOrgCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", strOrgSubCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
   
   mServiceName = "E1_GetOrg"
   If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "หน่วยงาน") Then
      GoTo BEFORE_EXIT
   End If

   mOrgID = SASDGetValue(gSASc, rcode, "ORG_ID")
   mOrgCode = SASDGetValue(gSASc, rcode, "ORG_CODE")
   mOrgSubCode = SASDGetValue(gSASc, rcode, "ORG_SUBCODE")
   mOrgName = SASDGetValue(gSASc, rcode, "ORG_NAME")
   txtOrgName.Text = mOrgName
   
   GetOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg")
   err.Raise gErrhandler.LastErrNo, "GetOrg", gErrhandler.LastErrMsg
End Function

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   
'   mOrgID = ""
'   mOrgCode = ""
'   mOrgSubCode = ""
'   mOrgName = ""
   txtOrgName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii = vbKeyReturn Then
      If Not ValidateOrgCode Then
         GoTo BEFORE_EXIT
      End If
      If Not GetOrg Then
         GoTo BEFORE_EXIT
      End If
      
      Me.enabled = True
      If mskOrgCode.enabled Then
         Call SetHighLightMaskEdBox(mskOrgCode)
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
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

Public Property Get Year_Month() As String
   Year_Month = mYEAR_MONTH
End Property

Public Property Get PlanOrgID() As String
   PlanOrgID = mOrgID
End Property

Public Property Get PlanOrgName() As String
   PlanOrgName = mOrgName
End Property

Public Property Get PlanOrgCode() As String
   PlanOrgCode = mOrgCode
End Property

Public Property Get PlanOrgSubCode() As String
   PlanOrgSubCode = mOrgSubCode
End Property

Public Property Get SpID() As String
   SpID = mSpID
End Property

Public Property Get HaveSelect() As Boolean
   HaveSelect = mSelect
End Property

Public Property Let ModeAdd(pBln As Boolean)
   mModeAdd = pBln
End Property
