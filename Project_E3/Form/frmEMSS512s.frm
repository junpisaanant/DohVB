VERSION 5.00
Begin VB.Form frmEMSS512s 
   BackColor       =   &H00FFFFFF&
   Caption         =   "ประมวลผลสรุปค่าใช้จ่ายการซ่อม"
   ClientHeight    =   1680
   ClientLeft      =   4005
   ClientTop       =   4410
   ClientWidth     =   6045
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   1680
   ScaleWidth      =   6045
   Begin VB.Frame fra1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "สรุปค่าใช้จ่ายการซ่อม"
      Height          =   1545
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   5925
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   780
         Width           =   1545
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ยกเลิก"
         Height          =   390
         Left            =   4470
         TabIndex        =   5
         Top             =   720
         Width           =   1100
      End
      Begin VB.CommandButton cmdOk 
         Caption         =   "ตกลง"
         Height          =   390
         Left            =   4470
         TabIndex        =   4
         Top             =   270
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   1830
         TabIndex        =   1
         Top             =   330
         Width           =   645
         _extentx        =   1138
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disablebackcolor=   14936298
         disableforecolor=   0
         enabled         =   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS512s.frx":0000
         textfont        =   "frmEMSS512s.frx":002C
         alignment       =   2
         alignment       =   2
      End
      Begin VB.Label lblPlace 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำเดือน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   60
         TabIndex        =   3
         Top             =   810
         Width           =   1635
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ปี"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   330
         TabIndex        =   2
         Top             =   360
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmEMSS512s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmEMSS512s"
Private Const TITLE_NAME = "ประมวลผลสรุปค่าใช้จ่ายการซ่อม"
Private Const SCREEN_ID = "EMSS512s"
Private mblnCmdOK As Boolean
Private mYEAR_MONTH As String
Private mYear As String

Public Property Let gYear(pData As String)
   mYear = pData
End Property

Public Property Get gYEAR_MONTH() As String
   gYEAR_MONTH = mYEAR_MONTH
End Property

Public Property Get gConfirm() As Boolean
   gConfirm = mblnCmdOK
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   mblnCmdOK = False
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

mblnCmdOK = False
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

Private Sub cmdOK_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim i As Long
Dim sMonth As String

   If Not Validate_Data Then GoTo BEFORE_EXIT
   
   For i = 1 To 12
      If Trim$(cboMonth.Text) = LongMonthTH(i) Then
         sMonth = Format$(CStr(i), "00")
         Exit For
      End If
   Next
   
   mYEAR_MONTH = Trim$(txtYear.Text) & sMonth
   mblnCmdOK = True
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

Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
Dim sOrgCode As String, sOrgSubCode As String
Validate_Data = False

If Not Validate_Year(txtYear, True, "ปี") Then
   mLock.UnlockUI
   txtYear.SetFocus
   GoTo BEFORE_EXIT
End If

If cboMonth.ListIndex = -1 Then
   Call GetResMsg(0, GetMsg(Require_Data_Combo, "ประจำเดือน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If cboMonth.Enabled Then cboMonth.SetFocus
   GoTo BEFORE_EXIT
End If

Validate_Data = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Me.Caption = TITLE_NAME & space(1) & "[" & SCREEN_ID & "]"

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

Call InitForm_Style(Me, True, True, True)
Call CenterForm(Me)
Call SET_UI
mblnCmdOK = False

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

Private Sub SET_UI()
On Error GoTo ErrHandle
Dim i As Long, ListIndex As Long

cboMonth.Clear
For i = 1 To 12
   If i = month(Now) Then
      ListIndex = i
   End If
   cboMonth.AddItem LongMonthTH(i)
Next

cboMonth.ListIndex = ListIndex - 1

txtYear.Text = mYear

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

If Not mLock Is Nothing Then Set mLock = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

