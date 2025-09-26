VERSION 5.00
Begin VB.Form frmMainMenu 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7905
   ClientLeft      =   1365
   ClientTop       =   1755
   ClientWidth     =   12285
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7905
   ScaleWidth      =   12285
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdLogOut 
      Caption         =   "ออกจากระบบ"
      Height          =   435
      Left            =   1710
      TabIndex        =   4
      Top             =   6600
      Width           =   1575
   End
   Begin VB.CommandButton cmdChangePWD 
      Caption         =   "เปลี่ยนรหัสผ่าน"
      Height          =   435
      Left            =   60
      TabIndex        =   3
      Top             =   6600
      Width           =   1575
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "จบโปรแกรม"
      Height          =   435
      Left            =   10050
      TabIndex        =   6
      Top             =   6600
      Width           =   1575
   End
   Begin VB.Frame Fra1 
      BackColor       =   &H00E8EFE0&
      Height          =   6500
      Index           =   2
      Left            =   60
      TabIndex        =   5
      Top             =   60
      Width           =   11600
      Begin VB.CommandButton cmdB02 
         Caption         =   "ระบบจัดจ้าง"
         Height          =   645
         Left            =   3660
         TabIndex        =   2
         Top             =   3220
         Width           =   4245
      End
      Begin VB.CommandButton cmdB00 
         Caption         =   "ระบบจัดซื้อเครื่องจักรกล"
         Height          =   645
         Left            =   3660
         TabIndex        =   0
         Top             =   1515
         Width           =   4245
      End
      Begin VB.CommandButton cmdB01 
         Caption         =   "ระบบจัดซื้อครุภัณฑ์สำนักงาน"
         Height          =   645
         Left            =   3660
         TabIndex        =   1
         Top             =   2355
         Width           =   4245
      End
   End
   Begin VB.Label lblExpire 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   285
      Left            =   3630
      TabIndex        =   7
      Top             =   6660
      Width           =   6255
   End
End
Attribute VB_Name = "frmMainMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmMainMenu"
   
Private mLock As New clsLockUI
Private mScreenNo As String
Private Const FORM_TITLE = "ระบบจัดซื้อ"

Private WithEvents frmB01 As frmEMSMB01
Attribute frmB01.VB_VarHelpID = -1
Private WithEvents frmB28 As frmEMSSB28
Attribute frmB28.VB_VarHelpID = -1

Private Sub CmdChangePWD_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Screen.MousePointer = vbDefault
   frmChangePassword.Show vbModal
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdChangePWD_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdB00_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   'PartType "E"
   
   gCurrAppType = gAppType.App_E11_Code
   gCurrAppDesc = gAppType.App_E11_Desc
   gCurrAppPartType = gAppType.App_Part_Type_E

   If ChkWarning Then
      Set frmB28 = New frmEMSSB28
      Call Openform_Child(frmB28, , True)
   Else
      Set frmB01 = New frmEMSMB01
      Call Openform_Child(frmB01, , True)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdB00_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdB01_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   'PartType "P"
   
   gCurrAppType = gAppType.App_E12_Code
   gCurrAppDesc = gAppType.App_E12_Desc
   gCurrAppPartType = gAppType.App_Part_Type_P
   
   If ChkWarning Then
      Set frmB28 = New frmEMSSB28
      Call Openform_Child(frmB28, , True)
   Else
      Set frmB01 = New frmEMSMB01
      Call Openform_Child(frmB01, , True)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdB01_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdB02_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   'PartType "S"
   
   gCurrAppType = gAppType.App_E13_Code
   gCurrAppDesc = gAppType.App_E13_Desc
   gCurrAppPartType = gAppType.App_Part_Type_S

   If ChkWarning Then
      Set frmB28 = New frmEMSSB28
      Call Openform_Child(frmB28, , True)
   Else
      Set frmB01 = New frmEMSMB01
      Call Openform_Child(frmB01, , True)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdB02_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdLogout_Click()
On Error GoTo ErrHandle

   If Not modUtil.logOut Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdLogOut_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   If Not MsgBox_UnloadProgram Then
      GoTo BEFORE_EXIT
   End If

   Call DisConnect(gSaSc)
   Unload frmMain
   Unload Me
   Call TerminateMain
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = FORM_TITLE
   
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

   Dim i As Integer
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   mScreenNo = "EMSMB00"
   
   Call InitForm_Style(Me)
   Call InitCtrlProperty
   'Call InitButton
  
   lblExpire.Caption = glblExpire
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitButton()
On Error GoTo ErrHandle
   
   Dim blnCenter As Boolean
   
'   cmdB00.Enabled = cBoolTag(cmdB00.tag) And blnCenter
'   cmdB01.Enabled = cBoolTag(cmdB01.tag) And blnCenter
'   cmdB02.Enabled = cBoolTag(cmdB02.tag) And blnCenter
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitButton")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
   
   Dim Index As Integer

   Call SetCtrlProperty(cmdB00, Index)
   Call SetCtrlProperty(cmdB01, Index)
   Call SetCtrlProperty(cmdB02, Index)
   Call SetCtrlProperty(cmdChangePWD, Index)
   Call SetCtrlProperty(cmdLogOut, Index)
   Call SetCtrlProperty(cmdExit, Index)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Function ChkWarning() As Boolean
On Error GoTo ErrHandle

   ChkWarning = False
   
   Dim pSASD As Long
   Dim rcode As Long

   If Not E11_LstWarning(pSASD, rcode) Then GoTo BEFORE_EXIT
   
   If val(SASDGetValue(gSaSc, rcode, "ROW_COUNT")) > 0 Then
      If MsgBox("มีงานค้าง ต้องการดำเนินการต่อหรือไม่", vbYesNo, "แจ้งเตือนงานค้างดำเนินการ") = vbNo Then
         GoTo BEFORE_EXIT
      End If
   Else
      GoTo BEFORE_EXIT
   End If
  
   ChkWarning = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function E11_LstWarning(pSASD As Long, rcode As Long) As Boolean
On Error GoTo ErrHandle
   
   E11_LstWarning = False
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "E11_LstWarning", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   E11_LstWarning = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub frmB01_UnloadForm()
   Set frmB01 = Nothing
   Call Me.Show
End Sub

Private Sub frmB28_UnloadForm()
On Error GoTo ErrHandle

   Set frmB28 = Nothing
   Call Openform_Child(frmEMSMB01, frmMain.hwnd, True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "frmB28_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmMainMenu = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
